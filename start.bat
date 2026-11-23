@echo off
REM Textile Mill Production Manager: first run creates a private Python environment, later runs just start the app.
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Setting up for the first time. This needs internet once and takes about a minute...
  py -3 -m venv .venv || (echo Python 3.10 or newer is required. Install it from python.org and try again. & pause & exit /b 1)
  ".venv\Scripts\python.exe" -m pip install -q -r requirements.txt || (echo Install failed. & pause & exit /b 1)
)
".venv\Scripts\python.exe" -m app %*
pause
