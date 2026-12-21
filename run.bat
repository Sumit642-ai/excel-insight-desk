@echo off
rem Excel Insight - sets itself up on first run, then starts the widget.
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Setting up Excel Insight for the first time...
  py -3 -m venv .venv 2>nul || python -m venv .venv
)
if not exist ".venv\Scripts\python.exe" (
  echo Python was not found. Install Python 3.10+ from https://www.python.org/downloads/
  echo and tick "Add python.exe to PATH", then run this file again.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" -c "import PySide6.QtWidgets, openpyxl, mcp" 2>nul
if errorlevel 1 (
  echo Installing packages. This takes a few minutes - please wait...
  ".venv\Scripts\python.exe" -m ensurepip --upgrade >nul 2>&1
  ".venv\Scripts\python.exe" -m pip install --upgrade pip
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt
  if errorlevel 1 (
    echo Installing failed. Check your internet connection and run this file again.
    pause
    exit /b 1
  )
)
start "" ".venv\Scripts\pythonw.exe" "excel_insight.py" %*
