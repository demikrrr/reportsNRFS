#!/usr/bin/env python3
"""Отчёт NRFS — запуск по ярлыку.

Порядок работы:
  1. Берёт выгрузки из «1_новые_выгрузки».
  2. Для каждого филиала находит в «2_архив_выгрузок» его последнюю выгрузку до текущей даты
     (даже если на прошлой неделе выгружали не все филиалы).
  3. Делает копию рабочей таблицы в «3_рабочая_таблица/архив» и обновляет таблицу.
  4. Кладёт отчёты в «4_результаты/<дата>».
  5. Переносит обработанные выгрузки в «2_архив_выгрузок/<дата>».
Если что-то не так — останавливается с понятным сообщением, ничего не меняя.
"""
import datetime
import glob
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
import traceback

PROG = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(PROG)
INBOX = os.path.join(BASE, '1_новые_выгрузки')
ARCH = os.path.join(BASE, '2_архив_выгрузок')
TDIR = os.path.join(BASE, '3_рабочая_таблица')
TARCH = os.path.join(TDIR, 'архив')
RES = os.path.join(BASE, '4_результаты')
LOG = os.path.join(PROG, 'журнал.txt')
LOCK = os.path.join(PROG, '.идёт_обработка')
KEEP_TABLE_COPIES = 30
NOGUI = os.environ.get('NRFS_NOGUI') == '1'      # для проверки без окон
TITLE = 'Отчёт NRFS'


def log(msg):
    try:
        with open(LOG, 'a', encoding='utf-8') as f:
            f.write(f'{datetime.datetime.now():%Y-%m-%d %H:%M:%S}  {msg}\n')
    except OSError:
        pass


# ---------------------------------------------------------------- окна
class UI:
    def __init__(self):
        self.tk = None
        if NOGUI:
            return
        try:
            import tkinter
            from tkinter import messagebox, ttk
            self.tkinter, self.mb, self.ttk = tkinter, messagebox, ttk
            self.tk = tkinter.Tk()
            self.tk.withdraw()
            self.tk.title(TITLE)
        except Exception:
            self.tk = None

    def _kdialog(self, *args):
        try:
            return subprocess.run(['kdialog', '--title', TITLE, *args]).returncode
        except FileNotFoundError:
            print(*args)
            return 0

    def info(self, text):
        if NOGUI:
            print('[ИНФО]', text)
        elif self.tk:
            self.mb.showinfo(TITLE, text, parent=self.tk)
        else:
            self._kdialog('--msgbox', text)

    def error(self, text):
        if NOGUI:
            print('[ОШИБКА]', text)
        elif self.tk:
            self.mb.showerror(TITLE, text, parent=self.tk)
        else:
            self._kdialog('--error', text)

    def ask(self, text):
        if NOGUI:
            print('[ВОПРОС]', text, '->', os.environ.get('NRFS_YES', '1'))
            return os.environ.get('NRFS_YES', '1') == '1'
        if self.tk:
            return self.mb.askyesno(TITLE, text, parent=self.tk)
        return self._kdialog('--yesno', text) == 0

    def run_with_progress(self, fn):
        """Выполняет fn(progress) в фоне, показывая окно «Идёт обработка»."""
        if NOGUI or not self.tk:
            return fn(lambda s: print('  …', s) if NOGUI else None)
        tk, ttk = self.tkinter, self.ttk
        q = queue.Queue()
        out = {}

        def work():
            try:
                out['res'] = fn(lambda s: q.put(('msg', s)))
            except BaseException as e:      # передаём ошибку в основной поток
                out['err'] = e
                out['tb'] = traceback.format_exc()
            q.put(('done', None))

        win = tk.Toplevel(self.tk)
        win.title(TITLE)
        win.resizable(False, False)
        win.protocol('WM_DELETE_WINDOW', lambda: None)    # не закрывать посреди работы
        tk.Label(win, text='Идёт обработка, это займёт около минуты.\nНе закрывайте окно.',
                 font=('', 11), padx=24, pady=12).pack()
        lbl = tk.Label(win, text='Начинаю…', fg='#555', padx=24)
        lbl.pack()
        pb = ttk.Progressbar(win, mode='indeterminate', length=320)
        pb.pack(padx=24, pady=(8, 20))
        pb.start(12)
        win.update_idletasks()
        x = (win.winfo_screenwidth() - win.winfo_reqwidth()) // 2
        y = (win.winfo_screenheight() - win.winfo_reqheight()) // 3
        win.geometry(f'+{x}+{y}')
        threading.Thread(target=work, daemon=True).start()

        def poll():
            try:
                while True:
                    kind, val = q.get_nowait()
                    if kind == 'msg':
                        lbl.config(text=val)
                    else:
                        pb.stop()
                        win.destroy()
                        self.tk.quit()
                        return
            except queue.Empty:
                pass
            self.tk.after(150, poll)
        self.tk.after(150, poll)
        self.tk.mainloop()
        if 'err' in out:
            out['err'].tb = out['tb']
            raise out['err']
        return out['res']


def open_folder(path):
    try:
        subprocess.Popen(['xdg-open', path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except OSError:
        pass


# ---------------------------------------------------------------- помощники
def quick_date(folder):
    """Дата выгрузки по первому файлу в папке (быстро, без чтения всех данных)."""
    import openpyxl
    for f in R.list_xlsx(folder):
        try:
            ws = openpyxl.load_workbook(f, read_only=True).active
            v = str(ws.cell(1, 2).value or '')[:10]
            return datetime.datetime.strptime(v, '%d.%m.%Y')
        except Exception:
            continue
    return None


def archive_weeks():
    """[(дата, папка)] по архиву выгрузок, старые → новые. Папки «…_заменено…» пропускаем."""
    weeks = []
    for d in sorted(glob.glob(os.path.join(ARCH, '*'))):
        if os.path.isdir(d) and '_заменено' not in os.path.basename(d):
            dt = quick_date(d)
            if dt:
                weeks.append((dt, d))
    return sorted(weeks)


def find_table():
    os.makedirs(TDIR, exist_ok=True)
    xs = [f for f in R.list_xlsx(TDIR)]
    if not xs:
        raise R.Stop('В папке «3_рабочая_таблица» нет рабочей таблицы.\n\n'
                     'Положите туда ваш файл проблема_NRFS (.xlsx) и запустите снова.')
    if len(xs) > 1:
        raise R.Stop('В папке «3_рабочая_таблица» должна лежать ОДНА таблица, а там:\n\n' +
                     '\n'.join(os.path.basename(x) for x in xs) +
                     '\n\nЛишние перенесите в папку «архив» внутри неё.')
    t = xs[0]
    lock = os.path.join(TDIR, '.~lock.' + os.path.basename(t) + '#')
    if os.path.exists(lock):
        raise R.Stop('Рабочая таблица сейчас открыта в LibreOffice.\n\n'
                     'Сохраните и закройте её, потом запустите снова.\n\n'
                     '(Если таблица точно закрыта, а сообщение повторяется — откройте её '
                     'и закройте ещё раз.)')
    return t


def check_inbox():
    os.makedirs(INBOX, exist_ok=True)
    bad = [os.path.basename(f) for f in glob.glob(os.path.join(INBOX, '*'))
           if f.lower().endswith(('.xls', '.xlsm', '.csv', '.ods'))]
    if bad:
        raise R.Stop('В папке «1_новые_выгрузки» есть файлы не в формате .xlsx:\n\n' + '\n'.join(bad) +
                     '\n\nСкачайте выгрузку из Гермеса заново в формате .xlsx '
                     'или удалите эти файлы из папки.')
    return R.list_xlsx(INBOX)


# ---------------------------------------------------------------- основное
def main(ui):
    for d in (INBOX, ARCH, TDIR, TARCH, RES):
        os.makedirs(d, exist_ok=True)
    table = find_table()
    inbox_files = check_inbox()
    weeks = archive_weeks()

    if inbox_files:
        mode = 'new'
        cur_dir = INBOX
    else:
        if not weeks:
            raise R.Stop('В папке «1_новые_выгрузки» нет выгрузок.\n\n'
                         'Скачайте выгрузки по филиалам из Гермеса, положите их туда и запустите снова.')
        last = weeks[-1]
        if not ui.ask('В папке «1_новые_выгрузки» нет новых выгрузок.\n\n'
                      f'Пересобрать отчёты по последней обработанной неделе ({last[0]:%d.%m.%Y})?\n\n'
                      'Рабочая таблица обновится по этим же выгрузкам.'):
            return None
        mode = 'rebuild'
        cur_dir = last[1]

    def work(progress):
        progress('Читаю свежие выгрузки…')
        cur = R.read_exports(cur_dir)
        dates = {os.path.basename(e['file']): e['date'] for e in cur.values()}
        cdate = R.export_date(cur)
        R.check_start_dates(cur)        # у всех свежих файлов одна «Начальная дата»
        old = [f'{n} — {d:%d.%m.%Y}' for n, d in dates.items() if (cdate - d).days > 3]
        if old:
            raise R.Stop('Среди новых выгрузок есть файлы от другой даты:\n\n' + '\n'.join(old) +
                         f'\n\nОстальные — от {cdate:%d.%m.%Y}. Уберите старые файлы и запустите снова.')
        if mode == 'new' and weeks and cdate.date() < weeks[-1][0].date():
            raise R.Stop(f'Выгрузки в папке «1_новые_выгрузки» от {cdate:%d.%m.%Y} — это раньше, '
                         f'чем последняя обработанная неделя ({weeks[-1][0]:%d.%m.%Y}).\n\n'
                         'Похоже, положены старые файлы. Скачайте свежие выгрузки.')
        # неделя с этой датой уже обрабатывалась -> докладываем новые файлы к ней
        added_to = None
        replaced = []
        same = [w for w in weeks if w[0].date() == cdate.date()]
        if mode == 'new' and same:
            added_to = same[-1][1]
            progress('Добавляю к уже обработанной неделе…')
            base = R.read_exports(added_to)
            replaced = [base[rf]['file'] for rf in cur if rf in base]
            merged = {rf: e for rf, e in base.items() if rf not in cur}
            merged.update(cur)
            cur_new_files = [e['file'] for e in cur.values()]
            cur = merged
        else:
            cur_new_files = [e['file'] for e in cur.values()]

        # прошлые выгрузки: для КАЖДОГО филиала — его последняя полноценная выгрузка раньше
        # текущей даты. Выгрузки за более короткий период (позже «Начальная дата») пропускаются.
        prev_list = [w for w in weeks if w[0].date() < cdate.date()]
        prev = None
        skipped = []
        if prev_list:
            progress('Ищу прошлые выгрузки по каждому филиалу…')
            prev, skipped = R.read_prev_exports([d for _, d in reversed(prev_list)], cur)
            R.check_not_narrower(cur, prev)     # свежие не должны быть короче прошлых

        # копия таблицы до изменений
        stamp = datetime.datetime.now().strftime('%Y-%m-%d_%H%M%S')
        stem = os.path.splitext(os.path.basename(table))[0]
        backup = os.path.join(TARCH, f'{stem}_до_{stamp}.xlsx')
        shutil.copy2(table, backup)

        out_dir = os.path.join(RES, cdate.strftime('%Y-%m-%d'))
        out_tmp = os.path.join(RES, '.' + cdate.strftime('%Y-%m-%d') + '.tmp')
        tmp = os.path.join(TDIR, '.обновление.tmp.xlsx')
        shutil.rmtree(out_tmp, ignore_errors=True)
        try:
            res = R.run(cur, prev, table, out_tmp, tmp, progress, skipped)
            # подмена таблицы и папки результатов — только после успеха
            os.replace(tmp, table)
            if os.path.isdir(out_dir):
                os.rename(out_dir, out_dir + datetime.datetime.now().strftime('_прежний_%H%M%S'))
            os.rename(out_tmp, out_dir)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)
            shutil.rmtree(out_tmp, ignore_errors=True)
        res['files'] = [os.path.join(out_dir, os.path.basename(f)) for f in res['files']]
        res.update(out_dir=out_dir, backup=backup, mode=mode, cur_dir=cur_dir,
                   prev_files={rf: e['file'] for rf, e in (prev or {}).items()})

        # обработанные выгрузки -> архив
        if mode == 'new':
            dest = added_to or os.path.join(ARCH, cdate.strftime('%Y-%m-%d'))
            os.makedirs(dest, exist_ok=True)
            if replaced:
                old = os.path.join(dest, datetime.datetime.now().strftime('_заменено_%Y-%m-%d_%H%M%S'))
                os.makedirs(old)
                for f in replaced:
                    shutil.move(f, old)
            for f in cur_new_files:
                target = os.path.join(dest, os.path.basename(f))
                if os.path.exists(target):          # совпало имя с файлом другого филиала
                    b, ext = os.path.splitext(target)
                    target = f'{b}_{datetime.datetime.now():%H%M%S}{ext}'
                shutil.move(f, target)
            res['moved_to'] = dest
            res['added'] = len(cur_new_files) if added_to else 0

        # старые копии таблицы: оставляем последние KEEP_TABLE_COPIES
        copies = sorted(glob.glob(os.path.join(TARCH, '*_до_*.xlsx')))
        for f in copies[:-KEEP_TABLE_COPIES]:
            try:
                os.remove(f)
            except OSError:
                pass
        return res

    return ui.run_with_progress(work)


def report_text(res):
    s1, s3, s2 = res['stat1'], res['stat3'], res['stat2']
    lines = [f'Готово! Выгрузки от {res["date"]:%d.%m.%Y}.']
    if res.get('added'):
        lines.append(f'(Новые файлы: {res["added"]} — добавлены к уже обработанной неделе.)')
    lines += ['',
             f'• Рабочая таблица обновлена: изменено ячеек — {sum(v["changed"] for v in s1.values())}.']
    miss = sum(len(v['missing']) for v in s1.values())
    if miss:
        lines.append(f'  Не найдено в выгрузке заявок: {miss} (номера — в итогах).')
    if s3:
        lines.append(f'• Новых заявок: {sum(v["new"] for v in s3.values())} '
                     '(каждый филиал — по сравнению с его прошлой выгрузкой).')
    lines.append(f'• ФТР: {sum(v["ftr"] for v in s2.values())} заявок, {len(s2)} файлов.')
    if res['warn']:
        lines += ['', f'⚠ Замечаний: {len(res["warn"])} — смотрите в начале файла итогов.']
    lines += ['', f'Отчёты в папке: 4_результаты/{os.path.basename(res["out_dir"])}', '',
              'Открыть папку с отчётами?']
    return '\n'.join(lines)


if __name__ == '__main__':
    ui = UI()
    # защита от двойного запуска
    if os.path.exists(LOCK) and time.time() - os.path.getmtime(LOCK) < 15 * 60:
        ui.info('Обработка уже идёт. Дождитесь окна «Готово».')
        sys.exit(0)
    try:
        open(LOCK, 'w').close()
    except OSError:
        pass
    try:
        sys.path.insert(0, PROG)
        try:
            import nrfs_report as R
        except ImportError as e:
            ui.error('Не хватает модуля Python: ' + str(e) +
                     '\n\nВыполните в терминале:\npip3.13 install --user openpyxl')
            sys.exit(1)
        log('--- запуск')
        res = main(ui)
        if res is None:
            log('отменено пользователем')
        else:
            log(f'готово: {res["date"]:%d.%m.%Y}, режим {res["mode"]}, результаты {res["out_dir"]}, '
                f'замечаний {len(res["warn"])}')
            for rf, f in sorted(res.get('prev_files', {}).items()):
                log(f'  прошлая выгрузка {rf}: {f}')
            for w in res['warn']:
                log('  ' + w)
            if ui.ask(report_text(res)):
                open_folder(res['out_dir'])
    except Exception as e:
        if type(e).__name__ == 'Stop':
            log('остановлено: ' + str(e).replace('\n', ' | '))
            ui.error(str(e) + '\n\nНичего не изменено.')
        else:
            log('ОШИБКА: ' + getattr(e, 'tb', traceback.format_exc()))
            ui.error(f'Непредвиденная ошибка:\n{type(e).__name__}: {e}\n\n'
                     'Рабочая таблица не изменена. Подробности записаны в файл '
                     'программа/журнал.txt — перешлите его тому, кто настраивал скрипт.')
    finally:
        try:
            os.remove(LOCK)
        except OSError:
            pass
