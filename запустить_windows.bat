@echo off
chcp 65001 >nul
title Выписки в КУДиР
cd /d "%~dp0"
set PY=
py -3 -c "import sys" >nul 2>nul && set PY=py -3
if not defined PY python -c "import sys" >nul 2>nul && set PY=python
if not defined PY goto nopython
echo Python найден: %PY%
if exist .venv\Scripts\python.exe goto venvrun
echo Первый запуск: готовлю окружение, 1-2 минуты. Нужен интернет.
%PY% -m venv .venv
if errorlevel 1 goto noenv
.venv\Scripts\python.exe -m pip install pdfplumber openpyxl
if errorlevel 1 goto noenv
:venvrun
echo.
echo Запускаю программу. Это окно не закрывайте: пока оно открыто, программа работает.
.venv\Scripts\python.exe -c "import webview" >nul 2>nul || .venv\Scripts\python.exe -m pip install pywebview >nul 2>nul
.venv\Scripts\python.exe run.py
if errorlevel 1 goto fail
exit /b 0

:noenv
echo.
echo Отдельное окружение создать не получилось - ставлю нужное напрямую в Python (запасной способ).
if exist .venv rmdir /s /q .venv
%PY% -m pip install --user pdfplumber openpyxl
if errorlevel 1 goto fail
echo.
echo Запускаю программу. Это окно не закрывайте: пока оно открыто, программа работает.
%PY% -c "import webview" >nul 2>nul || %PY% -m pip install --user pywebview >nul 2>nul
%PY% run.py
if errorlevel 1 goto fail
exit /b 0

:nopython
echo.
echo На этом компьютере не найден Python.
echo Скачайте его на https://www.python.org/downloads/ и при установке поставьте галочку "Add python.exe to PATH".
echo Потом запустите этот файл ещё раз.
echo.
pause
exit /b 1

:fail
echo.
echo Не получилось запустить. Скопируйте весь текст из этого окна и пришлите мне.
echo Если рядом есть файл журнал.txt - пришлите и его.
echo.
pause
exit /b 1
