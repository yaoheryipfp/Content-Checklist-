@echo off
REM Double-click this file to launch the Content Upload Validator (Windows).
cd /d "%~dp0DO NOT TOUCH"
echo Setting up (first run only, may take a minute)...
where python >nul 2>nul
if errorlevel 1 (
  echo Python is not installed. Get it from https://www.python.org/downloads/ and tick "Add Python to PATH", then re-run.
  pause
  exit /b 1
)
if not exist .venv ( python -m venv .venv )
call .venv\Scripts\activate
pip install -q --disable-pip-version-check -r requirements.txt
python app.py
pause
