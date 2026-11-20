@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"

echo ======================================================================
echo           KHOI DONG WEB PORTAL CHAY NEN (KHONG HIEN CUA SO)
echo ======================================================================
echo.

wscript.exe "chay_web_an.vbs"
timeout /t 3 >nul

set "PID="
for /f "tokens=5" %%a in ('netstat -aon ^| findstr /r ":8501.*LISTENING"') do set "PID=%%a"

if defined PID (
    echo [OK] Web Portal da khoi dong thanh cong trong che do chay nen!
    echo       PID tien trinh: %PID%
    echo.
    echo Link truy cap:
    echo   - May nay: http://localhost:8501
    for /f "tokens=*" %%i in ('".venv\Scripts\python.exe" -c "import socket; print(socket.gethostbyname(socket.gethostname()))" 2^>nul') do (
        echo   - Mang LAN: http://%%i:8501
    )
    echo.
    echo He thong dang chay ngam hoan toan, ban co the dong cua so nay.
) else (
    echo [CANH BAO] Dang khoi dong, vui long kiem tra lai sau giay lat bang kiem_tra_web.bat.
)
echo.
timeout /t 5
