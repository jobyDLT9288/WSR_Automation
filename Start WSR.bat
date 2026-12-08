@echo off
rem Double-click to start WSR Automation. Close this window to stop it.
title WSR Automation
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo First-time setup has not been done. Open the Help page's "Before you start" section,
  echo or run:  python -m venv .venv  then  .venv\Scripts\pip install -r requirements.txt
  pause
  exit /b 1
)
".venv\Scripts\python.exe" run_app.py
if errorlevel 1 pause
