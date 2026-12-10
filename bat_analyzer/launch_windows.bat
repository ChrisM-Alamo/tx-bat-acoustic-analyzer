@echo off
setlocal
cd /d "%~dp0.."

if not exist ".venv\Scripts\python.exe" (
    echo Setting up local Python environment for TX Bat Acoustic Analyzer...
    py -3 -m venv .venv 2>nul || python -m venv .venv
    if errorlevel 1 (
        echo ERROR: Python 3 is required. Download from https://www.python.org/downloads/
        pause
        exit /b 1
    )
    .venv\Scripts\pip install --quiet openpyxl python-docx tzdata
)

.venv\Scripts\python -m bat_analyzer gui
if errorlevel 1 pause
