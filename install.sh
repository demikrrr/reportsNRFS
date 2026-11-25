#!/bin/bash
# Установка «Отчёт NRFS»: проверка Python, создание папок и ярлыка на рабочем столе.
# Запуск (один раз):   bash ~/nrfs_auto/install.sh

BASE="$(cd "$(dirname "$0")" && pwd)"
echo "Папка программы: $BASE"

# 1. Python с библиотекой openpyxl
PY=""
for p in python3.13 python3.12 python3.11 python3; do
    if command -v "$p" >/dev/null 2>&1 && "$p" -c "import openpyxl" 2>/dev/null; then
        PY="$(command -v "$p")"; break
    fi
done
if [ -z "$PY" ]; then
    echo "ОШИБКА: не найден Python с библиотекой openpyxl."
    echo "Выполните:  pip3.13 install --user openpyxl   и запустите установку снова."
    exit 1
fi
echo "Python: $PY ($("$PY" --version 2>&1))"

# 2. python-docx для файла итогов (необязательно: без него итоги будут в .txt)
if ! "$PY" -c "import docx" 2>/dev/null; then
    echo "Ставлю python-docx для файла итогов…"
    "$PY" -m pip install --user python-docx >/dev/null 2>&1 \
        && echo "python-docx установлен." \
        || echo "Не удалось поставить python-docx — итоги будут в формате .txt (это не страшно)."
fi
"$PY" -c "import tkinter" 2>/dev/null || echo "Внимание: нет tkinter, окна будут через kdialog."

# 3. Папки
mkdir -p "$BASE/1_новые_выгрузки" "$BASE/2_архив_выгрузок" "$BASE/3_рабочая_таблица/архив" "$BASE/4_результаты"

# 4. Ярлык на рабочем столе
DESK="$(xdg-user-dir DESKTOP 2>/dev/null)"
[ -d "$DESK" ] || DESK="$HOME/Рабочий стол"
[ -d "$DESK" ] || DESK="$HOME/Desktop"
LNK="$DESK/Отчёт NRFS.desktop"
cat > "$LNK" <<EOF
[Desktop Entry]
Type=Application
Name=Отчёт NRFS
Comment=Обработка еженедельных выгрузок NRFS
Exec="$PY" "$BASE/программа/nrfs_run.py"
Icon=x-office-spreadsheet
Terminal=false
EOF
chmod +x "$LNK"
chmod +x "$BASE/программа/nrfs_run.py"
echo "Ярлык создан: $LNK"

# 5. Ярлык на папку — тоже на рабочий стол, чтобы быстро класть выгрузки
ln -sfn "$BASE" "$DESK/Папка NRFS"
echo "Ссылка на папку: $DESK/Папка NRFS"
echo
echo "Готово. Положите рабочую таблицу в папку 3_рабочая_таблица и запускайте ярлык «Отчёт NRFS»."
