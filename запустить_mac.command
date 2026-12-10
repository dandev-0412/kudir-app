#!/bin/bash
# Запуск программы на Mac без сборки. Первый раз ставит нужное (нужен интернет), потом стартует мгновенно.
cd "$(dirname "$0")"
if ! command -v python3 >/dev/null 2>&1; then
  echo "На этом Mac нет Python. Скачайте его на https://www.python.org/downloads/ , установите и запустите этот файл ещё раз."
  read -n 1 -s -r -p "Нажмите любую клавишу..."; exit 1
fi
if [ ! -d .venv ]; then
  echo "Первый запуск: устанавливаю нужное (1-2 минуты)..."
  python3 -m venv .venv || { echo "Не получилось создать окружение."; read -n 1 -s -r -p "Нажмите любую клавишу..."; exit 1; }
  .venv/bin/pip install -q pdfplumber openpyxl || { echo "Не получилось установить. Проверьте интернет."; rm -rf .venv; read -n 1 -s -r -p "Нажмите любую клавишу..."; exit 1; }
fi
.venv/bin/python -c "import webview" 2>/dev/null || .venv/bin/pip install -q pywebview >/dev/null 2>&1
.venv/bin/python run.py
