@echo off
rem HR portal launcher for Windows. First run creates .venv and installs packages.
chcp 65001 > nul
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo [setup] Creating virtual environment...
  python -m venv .venv
  if errorlevel 1 (
    echo Python 3.10+ is required: https://www.python.org/downloads/
    pause
    exit /b 1
  )
  if exist "wheels" (
    ".venv\Scripts\python.exe" -m pip install --no-index --find-links wheels -r requirements.txt
  ) else (
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
  )
)
".venv\Scripts\python.exe" run.py serve %*
pause
