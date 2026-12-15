@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\pythonw.exe" (
    echo First run detected. Starting environment setup...
    call install_env.bat
    if not exist ".venv\Scripts\pythonw.exe" exit /b 1
)

if not exist "feishu_config.json" (
    echo ERROR: feishu_config.json was not found.
    pause
    exit /b 1
)

start "" ".venv\Scripts\pythonw.exe" -B "log_viewer.py"
exit /b 0
