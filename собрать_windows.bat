@echo off
chcp 65001 >nul
title Сборка Выписки в КУДиР
cd /d "%~dp0"
set PY=
py -3 -c "import sys" >nul 2>nul && set PY=py -3
if not defined PY python -c "import sys" >nul 2>nul && set PY=python
if not defined PY goto nopython
echo Python найден: %PY%
echo Готовлю окружение (нужен интернет, 2-6 минут). Ниже будет видно, что происходит.
if exist .venv_build rmdir /s /q .venv_build
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
set RUNPY=
%PY% -m venv .venv_build
if errorlevel 1 goto noenv
set RUNPY=.venv_build\Scripts\python.exe
%RUNPY% -m pip install pdfplumber openpyxl pyinstaller
if errorlevel 1 goto noenv
goto build

:noenv
echo.
echo Отдельное окружение не получилось - ставлю напрямую в Python (запасной способ).
if exist .venv_build rmdir /s /q .venv_build
set RUNPY=%PY%
%RUNPY% -m pip install --user pdfplumber openpyxl pyinstaller
if errorlevel 1 goto fail

:build
echo.
%RUNPY% -m pip install pywebview >nul 2>nul
%RUNPY% -c "import webview" >nul 2>nul || set NOWEB=1
echo Собираю программу (это самый долгий шаг, 2-5 минут, окно может долго молчать)...
%RUNPY% -m PyInstaller --noconfirm --onedir --noconsole --name VypiskiKUDiR --collect-all pdfplumber --collect-all pdfminer --collect-all pypdfium2 --collect-all webview --hidden-import app --hidden-import statement_to_kudir --hidden-import updater --add-data "counterparties.json;." --add-data "kudir_template.xlsx;." run.py > build.log 2>&1
if errorlevel 1 goto fail
if exist build rmdir /s /q build
if exist .venv_build rmdir /s /q .venv_build
echo.
echo Готово! Папка dist\VypiskiKUDiR - это и есть программа.
echo Запуск: dist\VypiskiKUDiR\VypiskiKUDiR.exe
echo Чтобы передать бухгалтеру, отправьте ему всю папку VypiskiKUDiR (лучше в zip).
echo.
pause
exit /b 0

:nopython
echo.
echo Не найден Python. Скачайте его на https://www.python.org/downloads/ (галочка "Add python.exe to PATH") и запустите файл ещё раз.
pause
exit /b 1

:fail
echo.
echo Не получилось. Скопируйте весь текст из этого окна и пришлите мне. Если рядом есть файл build.log - тоже пришлите.
pause
exit /b 1
