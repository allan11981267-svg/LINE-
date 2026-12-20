@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PY=%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
if not exist "%PY%" set "PY=python"

echo 正在打包 LINE預約撥號小工具.exe ...
"%PY%" -m PyInstaller --noconfirm --onefile --windowed --name "LINE預約撥號小工具" --icon "app_icon.ico" --add-data "app_icon.ico;." app.py

if %errorlevel% neq 0 (
    echo 打包失敗，請先確認已安裝 PyInstaller (pip install pyinstaller)。
    pause
    exit /b 1
)

echo.
echo 打包完成！執行檔位置：dist\LINE預約撥號小工具.exe
pause
