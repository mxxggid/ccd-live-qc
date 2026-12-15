@echo off
chcp 65001 >nul
cd /d "%~dp0"
title BBP直播质检 - 首次安装

set "PY_CMD="
py -3.9 -c "import sys" >nul 2>&1 && set "PY_CMD=py -3.9"
if not defined PY_CMD (
    python -c "import sys; assert sys.version_info >= (3,9) and sys.version_info < (3,12)" >nul 2>&1 && set "PY_CMD=python"
)

if not defined PY_CMD (
    echo [错误] 未找到兼容的 64 位 Python 3.9-3.11。
    echo 推荐安装 Python 3.9.13 x64，并勾选 Add Python to PATH。
    echo 下载地址：https://www.python.org/downloads/release/python-3913/
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo [1/4] 正在创建独立运行环境...
    %PY_CMD% -m venv .venv
    if errorlevel 1 goto :failed
)

echo [2/4] 正在升级安装工具...
".venv\Scripts\python.exe" -m pip install --upgrade pip setuptools wheel
if errorlevel 1 goto :failed

echo [3/4] 正在安装质检依赖，首次安装时间较长...
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto :failed

echo [4/4] 正在执行系统自检...
".venv\Scripts\python.exe" -B preflight_check.py
if errorlevel 1 goto :failed

echo.
echo [完成] 环境安装成功。现在可以双击“启动BBP直播质检系统.bat”。
pause
exit /b 0

:failed
echo.
echo [失败] 安装未完成，请检查网络和上方错误信息。
pause
exit /b 1
