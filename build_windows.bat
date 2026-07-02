@echo off
setlocal
cd /d "%~dp0"

echo Step 1 of 4: Creating virtual environment...
if exist .venv rmdir /s /q .venv
py -3.8 --version
if errorlevel 1 goto python38_error
py -3.8 -m venv .venv
if errorlevel 1 goto error

echo Step 2 of 4: Installing dependencies...
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
python -m pip install -r requirements-build.txt
if errorlevel 1 goto error

echo Step 3 of 4: Building Windows executable...
python -m PyInstaller --clean --noconfirm flight_audit_web.spec
if errorlevel 1 goto error

echo Step 4 of 4: Done.
echo.
echo EXE path:
echo %CD%\dist\flight_dynamic_audit.exe
echo.
pause
exit /b 0

:error
echo.
echo Build failed. Please check the error messages above.
pause
exit /b 1

:python38_error
echo.
echo Python 3.8 is required for the legacy-compatible Windows exe.
echo Please install Python 3.8.10 64-bit, then run this script again.
pause
exit /b 1
