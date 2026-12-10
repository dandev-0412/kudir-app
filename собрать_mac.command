#!/bin/bash
# Собирает на Mac обычное приложение «Выписки в КУДиР.app» (двойной клик, Python потом не нужен).
cd "$(dirname "$0")"
pause() { read -n 1 -s -r -p "Нажмите любую клавишу..."; echo; }
if ! command -v python3 >/dev/null 2>&1; then
  echo "На этом Mac нет Python. Скачайте его на https://www.python.org/downloads/ , установите и запустите этот файл ещё раз."; pause; exit 1
fi
echo "Готовлю окружение (нужен интернет, 2-4 минуты)..."
rm -rf .venv_build build dist VypiskiKUDiR.spec
python3 -m venv .venv_build || { echo "Не получилось создать окружение."; pause; exit 1; }
. .venv_build/bin/activate
pip install -q pdfplumber openpyxl pyinstaller || { echo "Не получилось установить. Проверьте интернет."; pause; exit 1; }
pip install -q pywebview >/dev/null 2>&1 || echo "Окно-обёртка не поставилась: программа будет открываться в браузере."
echo "Собираю приложение..."
pyinstaller --noconfirm --onedir --windowed --name VypiskiKUDiR \
  --collect-all pdfplumber --collect-all pdfminer --collect-all pypdfium2 --collect-all webview \
  --hidden-import app --hidden-import statement_to_kudir --hidden-import updater \
  --add-data "counterparties.json:." --add-data "kudir_template.xlsx:." run.py > build.log 2>&1 \
  || { echo "Сборка не удалась. Файл build.log рядом — пришлите его мне."; pause; exit 1; }
rm -rf "Выписки в КУДиР.app"
mv dist/VypiskiKUDiR.app "Выписки в КУДиР.app"
rm -rf build dist .venv_build VypiskiKUDiR.spec
echo
echo "Готово! Рядом появилось приложение «Выписки в КУДиР». Открывайте двойным кликом."
echo "Если Mac скажет, что приложение от неизвестного разработчика: правый клик по нему -> Открыть."
pause
