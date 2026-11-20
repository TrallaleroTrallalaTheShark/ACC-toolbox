@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"

echo ======================================================================
echo           TAO LINK CHIA SE TRUY CAP AN TOAN (HTTPS)
echo ======================================================================
echo.

if not exist ".venv\Scripts\python.exe" (
    echo Chua cai dat moi truong! Vui long chay cai_dat.bat truoc.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" tools\share.py
pause
