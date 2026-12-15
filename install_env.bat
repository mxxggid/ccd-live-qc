@echo off
setlocal
cd /d "%~dp0"
title Live QC - Environment Setup

python -c "import sys; assert (3,9) <= sys.version_info[:2] < (3,12); assert sys.maxsize > 2**32" >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python 3.9-3.11 x64 was not found.
    echo Please install Python 3.9.13 x64 and enable Add Python to PATH.
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo [1/4] Creating virtual environment...
    python -m venv .venv
    if errorlevel 1 goto failed
)

echo [2/4] Updating pip...
".venv\Scripts\python.exe" -m pip install --upgrade pip setuptools wheel
if errorlevel 1 goto failed

echo [3/4] Installing dependencies. This may take 10-30 minutes...
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto failed

echo [4/4] Running system check...
".venv\Scripts\python.exe" -B preflight_check.py
if errorlevel 1 goto failed

echo.
echo SETUP COMPLETED. Run start_live_qc.bat.
pause
exit /b 0

:failed
echo.
echo SETUP FAILED. Please keep this window and capture the last error lines.
pause
exit /b 1
