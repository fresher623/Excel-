@echo off
rem 双击这个文件即可启动「Excel 合并助手」（不显示黑色控制台窗口）
chcp 65001 >nul
cd /d "%~dp0"

where pythonw >nul 2>nul
if %errorlevel%==0 (
    start "" pythonw "%~dp0main.pyw"
) else (
    echo 没有找到 pythonw，改用 python 启动...
    python "%~dp0main.py"
)
