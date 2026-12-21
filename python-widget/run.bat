@echo off
rem Excel Insight - first run sets everything up, later runs just start the widget.
cd /d "%~dp0"
if not exist ".venv\Scripts\pythonw.exe" (
  echo Setting up Excel Insight for the first time. This takes a few minutes...
  py -3 -m venv .venv 2>nul || python -m venv .venv
  if not exist ".venv\Scripts\python.exe" (
    echo.
    echo Python was not found. Install Python 3.10 or newer from https://www.python.org/downloads/
    echo and tick "Add python.exe to PATH" during setup, then run this file again.
    pause
    exit /b 1
  )
  ".venv\Scripts\python.exe" -m pip install --upgrade pip
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt
  if errorlevel 1 (
    echo Installing the packages failed. Check your internet connection and run this file again.
    pause
    exit /b 1
  )
)
start "" ".venv\Scripts\pythonw.exe" "excel_insight.py" %*
