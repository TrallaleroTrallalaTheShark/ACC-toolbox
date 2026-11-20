@echo off
setlocal EnableExtensions
chcp 65001 >nul
set "PYTHONIOENCODING=utf-8"
set "PYTHONUTF8=1"
cd /d "%~dp0"

if exist "cau_hinh.bat" call "cau_hinh.bat"

if not defined ODOO_URL set "ODOO_URL=https://erp.vietmro.com"
if not defined ODOO_DB  set "ODOO_DB=vmoerp_prod"

if not exist ".venv\Scripts\python.exe" exit /b 1

".venv\Scripts\python.exe" -m streamlit run app.py --server.address 0.0.0.0 --server.port 8501 --server.headless true > "streamlit_server.log" 2>&1
