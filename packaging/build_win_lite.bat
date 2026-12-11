@echo off
chcp 65001 >nul
echo ============================================
echo   BUILD VSTARORC - BAN LITE (Windows)
echo ============================================
cd /d "%~dp0\.."
call venv\Scripts\activate
set BUILD_EDITION=lite
pyinstaller --clean --noconfirm packaging\vstarorc.spec
echo.
echo XONG! File tai: dist\VSTARORC\VSTARORC.exe
pause