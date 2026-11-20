@echo off
setlocal EnableExtensions
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

rem Cai dat rieng cua ban (ket noi Odoo, thu muc luu...) nam trong cau_hinh.bat, file nay khong bi ghi de khi cap nhat.
rem Xem mau trong cau_hinh.mau.bat
if exist "cau_hinh.bat" call "cau_hinh.bat"

rem ===== Thong tin ket noi Odoo (khong bat buoc) =====
if not defined ODOO_URL set "ODOO_URL=https://erp.vietmro.com"
if not defined ODOO_DB  set "ODOO_DB=vmoerp_prod"
rem ===================================================

if not exist ".venv\Scripts\python.exe" call cai_dat.bat
if not exist ".venv\Scripts\python.exe" exit /b 1

set "LAN_IP=10.10.60.128"
for /f "tokens=*" %%i in ('".venv\Scripts\python.exe" -c "import socket; print(socket.gethostbyname(socket.gethostname()))" 2^>nul') do set "LAN_IP=%%i"

cls
echo ======================================================================
echo           HE THONG DOI CHIEU DU LIEU KE TOAN - VIETMRO
echo ======================================================================
echo.
echo  * Link truy cap tren may cua ban:
echo      http://localhost:8501
echo.
echo  * Link gui cho dong nghiep cung phong (mang LAN):
echo      http://%LAN_IP%:8501
echo      hoac: http://%COMPUTERNAME%:8501
echo.
echo  Luu y: Giu cua so nay mo de ung dung hoat dong. Khi khoa man hinh,
echo  may tinh van tiep tuc phuc vu cac may khac binh thuong.
echo ======================================================================
echo.

start "" cmd /c "timeout /t 3 >nul & start http://localhost:8501"
".venv\Scripts\python.exe" -m streamlit run app.py --server.address 0.0.0.0 --server.port 8501
pause
