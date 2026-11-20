@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
rem Cach dung: keo file doichieu_web.zip moi tai ve tha len file cap_nhat.bat nay,
rem hoac chay:  cap_nhat.bat "duong\dan\doichieu_web.zip"
rem Giu nguyen: thu muc .venv va file cau_hinh.bat cua ban. Cac file con lai duoc thay bang ban moi.
set "ZIP=%~1"
if not defined ZIP set /p "ZIP=Keo file zip ban moi vao day roi nhan Enter: "
set "ZIP=%ZIP:"=%"
if not exist "%ZIP%" (echo Khong thay file: %ZIP% & pause & exit /b 1)
set "TMPD=%TEMP%\doichieu_capnhat"
set "DEST=%~dp0"
if "%DEST:~-1%"=="\" set "DEST=%DEST:~0,-1%"
echo Neu cong cu dang chay, hay dong cua so den cua chay_web truoc.
pause
rem Toan bo khoi lenh duoi day duoc doc mot lan, nen an toan khi chinh file nay bi thay trong luc dang chay
(
  if exist "%TMPD%" rmdir /s /q "%TMPD%"
  powershell -NoProfile -Command "Expand-Archive -LiteralPath '%ZIP%' -DestinationPath '%TMPD%' -Force"
  if errorlevel 1 (echo Giai nen bi loi. & pause & exit /b 1)
  if not exist "%TMPD%\doichieu_web\app.py" (echo File zip khong dung cau truc doichieu_web. & pause & exit /b 1)
  robocopy "%TMPD%\doichieu_web" "%DEST%" /E /XD .venv __pycache__ /XF cau_hinh.bat /NFL /NDL /NJH /NJS /NP
  if errorlevel 8 (echo Chep file bi loi. & pause & exit /b 1)
  rmdir /s /q "%TMPD%"
  echo Da cap nhat xong, dang kiem tra thu vien...
  call "%DEST%\cai_dat.bat"
  exit /b
)
