@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"

echo ======================================================================
echo           KIEM TRA TRANG THAI WEB PORTAL
echo ======================================================================
echo.

set "PID="
for /f "tokens=5" %%a in ('netstat -aon ^| findstr /r ":8501.*LISTENING"') do set "PID=%%a"

if defined PID (
    echo [OK] Web Portal dang CHAY NEN tren cong 8501!
    echo       PID tien trinh: %PID%
    echo.
    echo Link truy cap:
    echo   - May nay: http://localhost:8501
    for /f "tokens=*" %%i in ('".venv\Scripts\python.exe" -c "import socket; print(socket.gethostbyname(socket.gethostname()))" 2^>nul') do (
        echo   - Mang LAN: http://%%i:8501
    )
) else (
    echo [OFF] Web Portal HIEN KHONG CHAY.
    echo       De bat chay nen, ban hay bam dup vao: chay_web_an.vbs
)
echo.
pause
