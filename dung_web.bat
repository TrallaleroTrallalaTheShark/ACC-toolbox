@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"

echo ======================================================================
echo           DUNG HE THONG WEB DOI CHIEU (PORT 8501)
echo ======================================================================
echo.

set "FOUND=0"
for /f "tokens=5" %%a in ('netstat -aon ^| findstr /r ":8501.*LISTENING"') do (
    set "FOUND=1"
    echo Dang tat tien trinh PID: %%a...
    taskkill /F /PID %%a >nul 2>&1
)

if "%FOUND%"=="1" (
    echo.
    echo [OK] Da dung Web Portal thanh cong!
) else (
    echo.
    echo [INFO] Khong tim thay tien trinh Web Portal nao dang chay tren cong 8501.
)
echo.
pause
