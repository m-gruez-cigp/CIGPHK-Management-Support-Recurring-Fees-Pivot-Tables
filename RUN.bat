@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo [ERROR] Missing .venv\Scripts\python.exe
  echo Please complete the first-time setup in docs\USER_GUIDE.md, then run again.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" -m src.app
