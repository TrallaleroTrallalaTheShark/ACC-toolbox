@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
rem Cai dat mot lan, khong can quyen admin: tao moi truong ao .venv ngay trong thu muc nay
where python >nul 2>&1
if errorlevel 1 (echo Chua thay Python. Cai Python 3.10 tro len, nho tich "Add python.exe to PATH" & pause & exit /b 1)
if not exist ".venv\Scripts\python.exe" python -m venv .venv
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (echo Cai thu vien bi loi, xem thong bao o tren. & pause & exit /b 1)
echo Cai dat xong. Tu gio bam chay_web.bat de mo cong cu.
pause
