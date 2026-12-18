@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PYW=%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe"
if exist "%PYW%" (
    start "" "%PYW%" "%~dp0app.py"
    exit /b 0
)

where pythonw >nul 2>&1
if %errorlevel%==0 (
    start "" pythonw "%~dp0app.py"
    exit /b 0
)

python "%~dp0app.py"
if %errorlevel% neq 0 (
    echo 啟動失敗，請確認已安裝 Python。
    pause
)
