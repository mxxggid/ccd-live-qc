@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    echo Environment is not installed. Run install_env.bat first.
    pause
    exit /b 1
)
".venv\Scripts\python.exe" -B preflight_check.py
pause
