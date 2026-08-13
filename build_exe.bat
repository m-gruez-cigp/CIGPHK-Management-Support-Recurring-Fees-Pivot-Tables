@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\pyinstaller.exe" (
  echo [ERROR] Missing .venv\Scripts\pyinstaller.exe
  echo Install build dependencies first: .\.venv\Scripts\python.exe -m pip install -r requirements.txt
  pause
  exit /b 1
)

".venv\Scripts\pyinstaller.exe" --noconfirm --clean --onefile --windowed --name RecurringFeesAutomation --distpath dist --workpath build --specpath build src\app.py
