@echo off
rem Double-click to start WSR Automation. The first time, it sets itself up (asks for your key once).
rem Close this window to stop the app.
setlocal
title WSR Automation
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" goto setup
if not exist ".env" goto setup
goto run

:setup
set "PY="
py -3 -c "import sys; sys.exit(0 if sys.version_info[:2] >= (3, 10) else 1)" >nul 2>nul && set "PY=py -3"
if not defined PY python -c "import sys; sys.exit(0 if sys.version_info[:2] >= (3, 10) else 1)" >nul 2>nul && set "PY=python"
if not defined PY goto nopython
%PY% setup_app.py
if errorlevel 1 goto failed
goto run

:run
".venv\Scripts\python.exe" run_app.py
if errorlevel 1 goto failed
exit /b 0

:nopython
echo.
echo Python 3.10 or newer was not found on this computer.
echo Install it from https://www.python.org/downloads/ and tick "Add python.exe to PATH",
echo then double-click this file again.
echo.
pause
exit /b 1

:failed
echo.
echo Something did not finish. Read the message above, fix it, and double-click this file again.
echo.
pause
exit /b 1
