"""Обработка еженедельных выгрузок NRFS из Гермеса (движок).

Запускать не напрямую, а через nrfs_run.py (ярлык «Отчёт NRFS»).
Нужен только openpyxl; python-docx — по желанию (без него итоги будут в .txt).
"""
import datetime
import glob
import os
import re
from collections import Counter, defaultdict

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter as L

FTR = 'формирование технического решения'
GREEN = PatternFill('solid', fgColor='FF92D050')
YEL = PatternFill('solid', fgColor='FFFFFF00')
RED = PatternFill('solid', fgColor='FFFF7C80')
GREY = PatternFill('solid', fgColor='FFD9D9D9')
PAL = ['FFF2CC', 'DDEBF7', 'E2EFDA', 'FCE4D6', 'EDE2F6', 'D9F2F2', 'FFE0EC', 'EDEDED']

# Колонки рабочей таблицы, которые обновляет скрипт. Ищутся по названию в 1-й строке,
# поэтому столбцы можно двигать, но названия менять нельзя.
WT_COLS = ['этап в гермес', 'номер адресной заявки nrfs', 'номер заявки хс / подрядчик nrfs',
           'итого затраты', 'затраты на оборудование', 'ип']
# Колонки выгрузки, которые нужны скрипту.
EXP_COLS = ['этап в гермес', 'адрес', 'номер адресной заявки nrfs', 'номер заявки хс nrfs',
            'номер заявки подрядчик nrfs', 'итого затраты', 'затраты на оборудование', 'ип']

# Если «новых» заявок по филиалу больше этой доли от всей выгрузки — пишем замечание:
# скорее всего, сравнили не с той выгрузкой.
NEW_SHARE_WARN = 0.3


class Stop(Exception):
    """Понятная ошибка для пользователя: обработка остановлена, ничего не изменено."""


def norm(s):
    return re.sub(r'\s+', ' ', str(s or '')).strip().lower()


# ---------------------------------------------------------------- выгрузки
def list_xlsx(folder):
    return [f for f in sorted(glob.glob(os.path.join(folder, '*'))) if os.path.isfile(f)
            and f.lower().endswith('.xlsx') and not os.path.basename(f).startswith(('~', '.'))]


def read_export(f):
    name = os.path.basename(f)
    try:
        ws = openpyxl.load_workbook(f).active
    except Exception as e:
        raise Stop(f'Не удалось открыть файл «{name}».\nВозможно, он повреждён или скачан не полностью.\n({e})')
    hdr = [ws.cell(7, c).value for c in range(1, ws.max_column + 1)]
    while hdr and hdr[-1] is None:
        hdr.pop()
    if not hdr or norm(hdr[0]) != 'номер заявки проблема nrfs':
        raise Stop(f'Файл «{name}» не похож на выгрузку из Гермеса:\n'
                   'в 7-й строке нет заголовка «Номер заявки Проблема NRFS».')
    nc = len(hdr)
    rows = []
    for r in ws.iter_rows(min_row=8, max_col=nc):
        if r[0].value in (None, ''):
            continue
        # значения + форматы ячеек (форматы храним последним элементом)
        rows.append([c.value for c in r] + [[c.number_format for c in r]])
    rf = str(ws.cell(5, 2).value or (rows[0][3] if rows else '')).strip()
    when = str(ws.cell(1, 2).value or '')
    try:
        date = datetime.datetime.strptime(when[:10], '%d.%m.%Y')
    except ValueError:
        raise Stop(f'В файле «{name}» не найдена дата выгрузки (ячейка B1).')
    return dict(file=f, rf=rf, hdr=hdr, nc=nc, rows=rows, date=date, start=start_date(ws),
                top=[[ws.cell(r, c).value for c in range(1, 4)] for r in range(1, 5)])


def start_date(ws):
    """«Начальная дата» периода выгрузки (ячейка B3) или None, если её нет."""
    try:
        if norm(ws.cell(3, 1).value) != 'начальная дата':
            return None
        return datetime.datetime.strptime(str(ws.cell(3, 2).value or '')[:10], '%d.%m.%Y')
    except ValueError:
        return None


def read_exports(folder):
    files = list_xlsx(folder)
    if not files:
        raise Stop(f'В папке нет выгрузок (.xlsx):\n{folder}')
    data = {}
    for f in files:
        e = read_export(f)
        if e['rf'] in data:
            raise Stop(f'Две выгрузки по одному филиалу «{e["rf"]}»:\n'
                       f'{os.path.basename(data[e["rf"]]["file"])}\n{os.path.basename(f)}\n\nОставьте одну.')
        data[e['rf']] = e
    return data


def peek_rf(f):
    """Быстро узнать филиал (B5) и «Начальную дату» (B3) выгрузки, не читая весь файл."""
    wb = openpyxl.load_workbook(f, read_only=True)
    try:
        ws = wb.active
        rf = str(ws.cell(5, 2).value or '').strip()
        if not rf:
            rf = str(ws.cell(8, 4).value or '').strip()
        return rf, start_date(ws)
    finally:
        wb.close()


def read_prev_exports(dirs_newest_first, cur):
    """Для каждого филиала из cur — его самая свежая ПОЛНОЦЕННАЯ выгрузка из архива.
    dirs_newest_first — папки от новой к старой (только раньше текущей даты).
    • Если в какой-то папке нет филиала — ищем его в более ранних папках.
    • Выгрузки за более короткий период (их «Начальная дата» позже, чем у текущей) пропускаем:
      сравнение с ними даёт тысячи ложных «новых» заявок.
    Возвращает (prev, skipped): prev = {филиал: выгрузка},
    skipped = [(филиал, файл, дата выгрузки, начальная дата)] — пропущенные короткие выгрузки."""
    need = set(cur)
    out = {}
    skipped = []
    for d in dirs_newest_first:
        if not need:
            break
        for f in list_xlsx(d):
            if not need:
                break
            try:
                rf, st = peek_rf(f)
            except Exception:
                continue
            if rf not in need:
                continue
            cst = cur[rf].get('start')
            if st and cst and st > cst:
                skipped.append((rf, f, os.path.basename(d), st))
                continue
            try:
                out[rf] = read_export(f)
            except Stop:
                continue
            need.discard(rf)
    return out, skipped


def check_start_dates(cur):
    """Все свежие выгрузки должны быть за один и тот же период. Если «Начальная дата» у файлов
    разная — останавливаемся (иначе рабочая таблица и ФТР будут неполными)."""
    starts = {os.path.basename(e['file']): e['start'] for e in cur.values() if e.get('start')}
    if len(set(starts.values())) > 1:
        earliest = min(starts.values())
        bad = [f'{n} — с {d:%d.%m.%Y}' for n, d in sorted(starts.items()) if d != earliest]
        raise Stop('У выгрузок разная «Начальная дата» (строка 3 в файле):\n\n' + '\n'.join(bad) +
                   f'\n\nУ остальных — с {earliest:%d.%m.%Y}.\n'
                   'Скачайте эти филиалы из Гермеса заново с той же начальной датой, что и остальные.')


def check_not_narrower(cur, prev):
    """Свежая выгрузка не должна быть за более короткий период, чем прошлая по этому же филиалу
    (например, «Начальная дата» 01.05.2026 вместо 01.05.2025) — иначе часть заявок пропадёт
    из таблицы и ФТР. В этом случае останавливаемся."""
    bad = []
    for rf, e in cur.items():
        p = prev.get(rf)
        if p and e.get('start') and p.get('start') and e['start'] > p['start']:
            bad.append(f'{rf}: с {e["start"]:%d.%m.%Y} (в прошлый раз было с {p["start"]:%d.%m.%Y})')
    if bad:
        raise Stop('Свежие выгрузки скачаны за более короткий период, чем прошлые '
                   '(«Начальная дата», строка 3 в файле):\n\n' + '\n'.join(bad) +
                   '\n\nСкачайте их из Гермеса заново с прежней начальной датой — '
                   'иначе часть заявок пропадёт из отчёта, а «новых» насчитается неправильно.')


def export_date(data):
    return max(e['date'] for e in data.values())


# ---------------------------------------------------------------- адреса
PFX = r'^(город|рабочий поселок|поселок городского типа|поселок|село|деревня|г\.|пгт|станица|хутор)\s+'


def key(a):
    """Ключ адреса (населённый пункт, улица, дом) для поиска совпадений с рабочей таблицей."""
    s = str(a or '').lower().replace('ё', 'е')
    parts = [re.sub(r'\s+', ' ', p.strip()) for p in s.split(',') if p.strip()]
    if parts and re.fullmatch(r'[а-я-]+(ская|ский)', parts[0]):
        parts = parts[1:]
    parts = [p for p in parts if not re.match(r'^(область|республика|район|край|автономный|ханты|ямало)', p)]
    parts = [re.sub(PFX, '', p) for p in parts]
    hi = max([i for i, p in enumerate(parts) if p.startswith('д.')], default=None)
    if hi is None:
        return None
    street = parts[hi - 1] if hi >= 1 else ''
    loc = parts[hi - 2] if hi >= 2 else ''
    return loc, street, parts[hi].replace(' ', '')


def short_addr(a):
    """'Область Пензенская, Город Пенза, ул Окружная, д. 119А' -> 'Пенза, Окружная, 119А'"""
    parts = [p.strip() for p in str(a or '').split(',') if p.strip()]
    parts = [p for p in parts if not re.match(r'^(область|республика|район|край|автономный|ханты|ямало)', p.lower())
             and not re.fullmatch(r'[А-Яа-я-]+(ская|ский)', p)]
    parts = [re.sub(r'^(Город|Рабочий поселок|Поселок городского типа|Поселок|Село|Деревня|Станица|Хутор|г\.|пгт)\s+',
                    '', p) for p in parts]
    parts = [re.sub(r'^(ул|улица)\.?\s+', '', p) for p in parts]
    parts = [re.sub(r'^д\.\s*', '', p) for p in parts]
    return ', '.join(parts[-3:])


# ---------------------------------------------------------------- обработка
def run(cur, prev, table_path, out_dir, table_out, progress=lambda s: None, skipped=()):
    """cur — результат read_exports; prev — {филиал: прошлая выгрузка этого филиала}
    (read_prev_exports) или None; skipped — пропущенные короткие прошлые выгрузки.
    Рабочая таблица читается из table_path, обновлённая пишется в table_out.
    Отчёты — в out_dir. Возвращает статистику для итогов."""
    date = export_date(cur)
    D = date.strftime('%d.%m')
    warn = []
    sk = defaultdict(list)
    for rf, f, folder, st in skipped:
        sk[(folder, st)].append(re.sub(r'^РФ\s*', '', rf))
    for (folder, st), names in sorted(sk.items()):
        warn.append(f'Выгрузки из архива «{folder}» не использованы для сравнения: они скачаны с '
                    f'{st:%d.%m.%Y}, то есть за более короткий период ({", ".join(names)}). '
                    'Сравнение сделано с более ранними полными выгрузками.')

    progress('Открываю рабочую таблицу…')
    try:
        wb = openpyxl.load_workbook(table_path)
    except Exception as e:
        raise Stop(f'Не удалось открыть рабочую таблицу:\n{os.path.basename(table_path)}\n({e})')

    # филиал выгрузки -> вкладка таблицы ('РФ Пензенский' -> 'Пензенский')
    tabs = {}
    for rf in cur:
        name = norm(re.sub(r'^РФ\s*', '', rf))
        t = [s for s in wb.sheetnames if norm(s) == name]
        if not t:
            raise Stop(f'В рабочей таблице нет вкладки для «{rf}».\n'
                       f'Нужна вкладка с названием «{rf[3:] if rf.startswith("РФ ") else rf}».\n\n'
                       f'Сейчас вкладки: {", ".join(wb.sheetnames)}')
        tabs[rf] = t[0]
    tabs = dict(sorted(tabs.items(), key=lambda kv: wb.sheetnames.index(kv[1])))
    for s in wb.sheetnames:
        if s not in tabs.values() and norm(wb[s]['A1'].value).startswith('номер заявки'):
            warn.append(f'Нет свежей выгрузки для вкладки «{s}» — вкладка не обновлялась.')

    H = {norm(h): i for i, h in enumerate(next(iter(cur.values()))['hdr'])}
    lost = [n for n in EXP_COLS if n not in H]
    if lost:
        raise Stop('В выгрузке не найдены колонки:\n' + '\n'.join(lost) +
                   '\n\nВозможно, в Гермесе поменялся формат выгрузки.')
    for e in cur.values():
        if [norm(h) for h in e['hdr']] != [norm(h) for h in next(iter(cur.values()))['hdr']]:
            raise Stop(f'У выгрузки «{os.path.basename(e["file"])}» другой набор колонок, чем у остальных.')
    iST, iADDR, iADR, iXC, iPOD, iITOG, iOB, iIP = (H[n] for n in EXP_COLS)
    src = {str(r[0]).strip(): r for e in cur.values() for r in e['rows']}

    # ---- 1. рабочая таблица
    progress('Обновляю рабочую таблицу…')
    stat1 = {}
    wt_idx = defaultdict(lambda: defaultdict(list))
    wt_nums = {}
    for rf, tab in tabs.items():
        ws = wb[tab]
        hdr = [norm(c.value) for c in ws[1]]
        miss_cols = [n for n in WT_COLS if n not in hdr]
        if miss_cols:
            raise Stop(f'На вкладке «{tab}» в 1-й строке не найдены колонки:\n' + '\n'.join(miss_cols) +
                       '\n\nПроверьте, что заголовки не переименованы.')
        cols = [hdr.index(n) + 1 for n in WT_COLS]
        iaddr = next((i + 1 for i, h in enumerate(hdr) if h.startswith('адрес')), 4)
        n_rows = chg = 0
        miss = []
        allnums = []
        for r in range(2, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if a in (None, ''):
                continue
            n_rows += 1
            allnums.append(str(a).strip())
            s = src.get(str(a).strip())
            if s is None:
                miss.append(str(a).strip())
            else:
                new = [s[iST], s[iADR], s[iXC] or s[iPOD], s[iITOG], s[iOB], s[iIP]]
                for j, c in enumerate(cols):
                    v = new[j]
                    if v in (None, ''):
                        continue          # пустое в выгрузке не затирает то, что в таблице
                    cell = ws.cell(r, c)
                    if str(cell.value).strip() != str(v).strip():
                        chg += 1
                    cell.value = v
                    cell.number_format = '#,##0.00' if j in (3, 4) else 'General'
                if s[iXC]:
                    ws.cell(r, cols[2]).fill = GREEN
                elif s[iPOD]:
                    ws.cell(r, cols[2]).fill = YEL
            k = key(ws.cell(r, iaddr).value)
            if k:
                wt_idx[tab][(k[1], k[2])].append((k[0], a, ws.cell(r, cols[0]).value))
        wt_nums[tab] = set(allnums)
        dups = sorted(n for n, k in Counter(allnums).items() if k > 1)
        if dups:
            warn.append(f'«{tab}»: номера заявок повторяются в таблице ({len(dups)}): ' + ', '.join(dups))
        stat1[tab] = dict(rows=n_rows, changed=chg, missing=miss)
    os.makedirs(out_dir, exist_ok=True)
    wb.save(table_out)

    def lookup(tab, addr):
        k = key(addr)
        if not k:
            return []
        return [x for x in wt_idx[tab].get((k[1], k[2]), [])
                if x[0] and k[0] and (x[0] in k[0] or k[0] in x[0])]

    def write_sheet(ws, E, rows, extra_hdr, extra_fn, color_groups):
        nc = E['nc']
        for r_, row in enumerate(E['top'], 1):
            for c, v in enumerate(row, 1):
                ws.cell(r_, c, v)
        for c, v in enumerate(E['hdr'] + extra_hdr, 1):
            h = ws.cell(7, c, v)
            h.font = Font(bold=True)
            h.fill = GREY
            h.alignment = Alignment(wrap_text=True, vertical='top')
        cnt = Counter(str(d[iADDR]).strip() for d in rows)
        prev_a = None
        gi = -1
        for i, d in enumerate(rows):
            r = 8 + i
            a = str(d[iADDR]).strip()
            if a != prev_a:
                gi += 1
                prev_a = a
            fill = PatternFill('solid', fgColor=PAL[gi % 8]) if color_groups and cnt[a] > 1 else None
            for c, (v, fm) in enumerate(zip(d[:nc], d[nc]), 1):
                cell = ws.cell(r, c, v)
                cell.number_format = fm
                if fill:
                    cell.fill = fill
            for j, (v, f) in enumerate(extra_fn(d)):
                cell = ws.cell(r, nc + 1 + j, v)
                if f:
                    cell.fill = f
                    cell.font = Font(bold=True)
        for c, w in {1: 12, 2: 22, 4: 18, 5: 18, iADDR + 1: 55}.items():
            ws.column_dimensions[L(c)].width = w
        for j in range(len(extra_hdr)):
            ws.column_dimensions[L(nc + 1 + j)].width = [14, 60, 14][j] if j < 3 else 20
        ws.auto_filter.ref = f'A7:{L(nc + len(extra_hdr))}{7 + max(len(rows), 1)}'
        ws.freeze_panes = 'A8'

    def mark(tab):
        def fn(d):
            m = lookup(tab, d[iADDR])
            return [('Да', RED) if m else (None, None),
                    ('; '.join(f'{n} – {st or ""}' for _, n, st in m), None)]
        return fn

    # ---- 2. ФТР по филиалам
    stat2 = {}
    files = []
    for rf, tab in tabs.items():
        progress(f'ФТР: {tab}…')
        E = cur[rf]
        ftr = [d for d in E['rows'] if norm(d[iST]) == FTR]
        cnt = Counter(str(d[iADDR]).strip() for d in ftr)
        ftr.sort(key=lambda d: (-cnt[str(d[iADDR]).strip()], str(d[iADDR]).strip(), str(d[0])))
        nb = openpyxl.Workbook()
        ws = nb.active
        ws.title = 'ФТР'
        write_sheet(ws, E, ftr, ['Адрес есть в проблема_NRFS', 'Заявки в проблема_NRFS (номер – этап)'],
                    mark(tab), True)
        fn = os.path.join(out_dir, f'ФТР_{tab}_{D}.xlsx')
        nb.save(fn)
        files.append(fn)
        top_n = max(cnt.values(), default=0)
        tops = [a for a, n in cnt.items() if n == top_n] if top_n > 1 else []
        stat2[tab] = dict(ftr=len(ftr), addrs=len(cnt), hit=sum(1 for d in ftr if lookup(tab, d[iADDR])),
                          top_n=top_n, tops=tops)

    # ---- 3. новые заявки: каждый филиал сравнивается со СВОЕЙ последней выгрузкой из архива
    stat3 = {}
    prev_date = None
    new_file = None
    prev = prev or {}
    have_prev = {rf: prev[rf] for rf in tabs if rf in prev}
    if not have_prev:
        warn.append('Нет прошлых выгрузок ни по одному филиалу — файл «Новые заявки» не сформирован.')
    else:
        progress('Новые заявки…')
        prev_date = min(e['date'] for e in have_prev.values())
        nb = openpyxl.Workbook()
        ws0 = nb.active
        ws0.title = 'Сводка'
        ws0.append(['Филиал', 'Сравнение с выгрузкой от', 'Новых заявок', 'Из них ФТР',
                    'Адрес уже есть в проблема_NRFS'])
        for c in range(1, 6):
            ws0.cell(1, c).font = Font(bold=True)
        for rf, tab in tabs.items():
            E = cur[rf]
            P = have_prev.get(rf)
            if P is None:
                warn.append(f'«{tab}»: в архиве нет прошлой выгрузки по этому филиалу — '
                            'новые заявки по нему не считались.')
                ws0.append([tab, 'нет прошлой выгрузки', None, None, None])
                continue
            prev_nums = {str(r[0]).strip() for r in P['rows']}
            nw = sorted([d for d in E['rows'] if str(d[0]).strip() not in prev_nums], key=lambda d: str(d[0]))
            if len(nw) > 100 and len(nw) > NEW_SHARE_WARN * len(E['rows']):
                warn.append(f'«{tab}»: подозрительно много новых заявок — {len(nw)} из {len(E["rows"])} '
                            f'(сравнение с выгрузкой от {P["date"]:%d.%m.%Y}, файл '
                            f'{os.path.basename(P["file"])}). Проверьте, что та выгрузка полная.')

            def fn(d, tab=tab):
                m = lookup(tab, d[iADDR])
                return [('Да', RED) if m else (None, None),
                        ('; '.join(f'{n} – {st or ""}' for _, n, st in m), None),
                        ('Да' if str(d[0]).strip() in wt_nums[tab] else 'Нет', None)]
            ws = nb.create_sheet(tab[:31])
            write_sheet(ws, E, nw, ['Адрес есть в проблема_NRFS', 'Заявки на адресе в проблема_NRFS',
                                    'Сама заявка уже в проблема_NRFS'], fn, False)
            ftrn = sum(1 for d in nw if norm(d[iST]) == FTR)
            hit = sum(1 for d in nw if lookup(tab, d[iADDR]))
            stat3[tab] = dict(new=len(nw), ftr=ftrn, hit=hit, since=P['date'])
            ws0.append([tab, P['date'].strftime('%d.%m.%Y'), len(nw), ftrn, hit])
        n = ws0.max_row
        ws0.append(['Итого', '', f'=SUM(C2:C{n})', f'=SUM(D2:D{n})', f'=SUM(E2:E{n})'])
        for c in range(1, 6):
            ws0.cell(n + 1, c).font = Font(bold=True)
        ws0.column_dimensions['A'].width = 26
        for c in 'BCDE':
            ws0.column_dimensions[c].width = 22
        p1 = (prev_date + datetime.timedelta(days=1)).strftime('%d.%m')
        new_file = os.path.join(out_dir, f'Новые_заявки_NRFS_{p1}-{D}.xlsx')
        nb.save(new_file)
        files.append(new_file)

    res = dict(date=date, prev_date=prev_date, tabs=tabs, stat1=stat1, stat2=stat2, stat3=stat3,
               warn=warn, files=files, new_file=new_file, table_name=os.path.basename(table_path))
    progress('Итоги…')
    res['summary'] = write_summary(summary(res), out_dir, D)
    files.append(res['summary'])
    return res


# ---------------------------------------------------------------- итоги
def summary(R):
    S = [('h', f'NRFS: обработка выгрузок от {R["date"]:%d.%m.%Y}'),
         ('p', f'Выгрузки по {len(R["tabs"])} филиалам. Сформировано '
               f'{datetime.datetime.now():%d.%m.%Y %H:%M}.')]
    for w in R['warn']:
        S.append(('p', '⚠ ' + w))
    tot_miss = sum(len(v['missing']) for v in R['stat1'].values())
    S.append(('h2', f'1. Рабочая таблица — {R["table_name"]}'))
    S.append(('p', 'Колонки «Этап в Гермес» … «ИП» обновлены по номеру заявки. Если в выгрузке поле пустое, '
                   'старое значение сохранено. Копия таблицы до обновления лежит в папке «архив». ' +
              ('Все заявки найдены в выгрузке.' if not tot_miss else
               f'Не найдено в выгрузке: {tot_miss} заявок (номера в таблице ниже).')))
    S.append(('t', [['Вкладка', 'Заявок', 'Изменено ячеек', 'Нет в выгрузке']] +
              [[t, v['rows'], v['changed'],
                (', '.join(v['missing'][:15]) + (' …' if len(v['missing']) > 15 else '')) if v['missing'] else '—']
               for t, v in R['stat1'].items()]))
    if R['stat3']:
        st = R['stat3']
        tn = sum(v['new'] for v in st.values())
        S.append(('h2', f'2. Новые заявки — {tn} шт. ({os.path.basename(R["new_file"])})'))
        S.append(('p', 'Новые — заявки, которых не было в прошлой выгрузке этого же филиала '
                       '(дата прошлой выгрузки — в таблице).'))
        rows = sorted(st.items(), key=lambda kv: -kv[1]['new'])
        S.append(('t', [['Филиал', 'Сравнение с выгрузкой от', 'Новых', 'Из них ФТР',
                         'Адрес уже есть в рабочей таблице']] +
                  [[t, f'{v["since"]:%d.%m.%Y}', v['new'], v['ftr'], v['hit']] for t, v in rows] +
                  [['Итого', '', tn, sum(v['ftr'] for v in st.values()), sum(v['hit'] for v in st.values())]]))
    else:
        S.append(('h2', '2. Новые заявки — не сформированы (нет выгрузок прошлой недели)'))
    st = R['stat2']
    S.append(('h2', f'3. Файлы ФТР — {len(st)} шт.'))
    S.append(('p', f'Только этап «Формирование технического решения», всего {sum(v["ftr"] for v in st.values())} '
                   'заявок. Адреса отсортированы по количеству заявок, повторяющиеся выделены цветом, '
                   'в конце листа отметка, есть ли адрес в рабочей таблице.'))
    rows = sorted(st.items(), key=lambda kv: -kv[1]['ftr'])
    S.append(('t', [['Филиал', 'Заявок ФТР', 'Адресов', 'Адрес есть в рабочей таблице (заявок)',
                     'Самый частый адрес']] +
              [[t, v['ftr'], v['addrs'], v['hit'],
                ('; '.join(short_addr(a) for a in v['tops'][:3]) +
                 (f' — {v["top_n"]}' if len(v['tops']) == 1 else f' — по {v["top_n"]}')) if v['tops'] else '—']
               for t, v in rows]))
    return S


def write_summary(S, out_dir, D):
    try:
        import docx
    except ImportError:
        fn = os.path.join(out_dir, f'NRFS_итоги_{D}.txt')
        with open(fn, 'w', encoding='utf-8') as f:
            for kind, x in S:
                if kind == 't':
                    for r in x:
                        f.write('\t'.join(str(c) for c in r) + '\n')
                else:
                    f.write(x + '\n')
                f.write('\n')
        return fn
    d = docx.Document()
    for kind, x in S:
        if kind == 'h':
            d.add_heading(x, 1)
        elif kind == 'h2':
            d.add_heading(x, 2)
        elif kind == 'p':
            d.add_paragraph(x)
        else:
            t = d.add_table(rows=len(x), cols=len(x[0]))
            t.style = 'Table Grid'
            for i, r in enumerate(x):
                for j, v in enumerate(r):
                    t.cell(i, j).text = str(v)
                    if i == 0:
                        t.cell(i, j).paragraphs[0].runs[0].bold = True
    fn = os.path.join(out_dir, f'NRFS_итоги_{D}.docx')
    d.save(fn)
    return fn
