@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

if not exist "main.py" (
    echo [错误] 未找到 main.py，请确认项目文件完整。
    pause
    exit /b 1
)

if exist ".venv\Scripts\pythonw.exe" (
    start "" ".venv\Scripts\pythonw.exe" "main.py"
    exit /b 0
)

echo [错误] 未找到 .venv 虚拟环境。
echo.
echo 请在项目目录依次执行：
echo   python -m venv .venv
echo   .venv\Scripts\python.exe -m pip install -r requirements.txt
echo.
pause
exit /b 1
