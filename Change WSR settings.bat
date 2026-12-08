@echo off
rem Re-enter the Claude key, gateway address or model. Restart the app afterwards.
setlocal
title WSR Automation settings
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Please double-click "Start WSR.bat" first: it does the one-time setup.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" setup_app.py --reconfigure --no-test
echo.
echo If the app is running, close it and start it again so it picks up the new settings.
pause
