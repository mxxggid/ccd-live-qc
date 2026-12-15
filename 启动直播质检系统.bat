@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv\Scripts\pythonw.exe" (
    echo 检测到首次运行，正在进入环境安装...
    call "安装环境.bat"
    if not exist ".venv\Scripts\pythonw.exe" exit /b 1
)

if not exist "feishu_config.json" (
    echo 未找到 feishu_config.json，请完成飞书配置后再启动。
    pause
    exit /b 1
)

start "" ".venv\Scripts\pythonw.exe" -B "log_viewer.py"
