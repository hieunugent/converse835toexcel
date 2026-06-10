@echo off
title 835 EDI to Excel - Setup and Launch
color 1F
cls

echo ============================================================
echo   835 EDI to Excel Converter - First Time Setup
echo ============================================================
echo.

REM ── Check if Python is installed ────────────────────────────
echo [1/4] Checking for Python...
python --version >nul 2>&1
IF %ERRORLEVEL% NEQ 0 (
    echo.
    echo  Python is NOT installed on this computer.
    echo  Opening the Python download page now...
    echo.
    echo  INSTRUCTIONS:
    echo    1. Download Python 3.x (Windows installer 64-bit)
    echo    2. CHECK the box "Add Python to PATH"  (IMPORTANT!)
    echo    3. Click Install Now
    echo    4. After install, close this window and run this
    echo       file again.
    echo.
    pause
    start https://www.python.org/downloads/
    exit /b 1
)

FOR /F "tokens=*" %%i IN ('python --version 2^>^&1') DO SET PYVER=%%i
echo  Found: %PYVER%
echo.

REM ── Upgrade pip silently ────────────────────────────────────
echo [2/4] Updating pip...
python -m pip install --upgrade pip --quiet
echo  pip updated.
echo.

REM ── Install required packages ────────────────────────────────
echo [3/4] Installing required packages...
echo  Installing openpyxl...
python -m pip install openpyxl --quiet
IF %ERRORLEVEL% NEQ 0 (
    echo.
    echo  ERROR: Failed to install openpyxl.
    echo  Please check your internet connection and try again.
    pause
    exit /b 1
)
echo  openpyxl installed successfully.
echo.

REM ── Launch the app ──────────────────────────────────────────
echo [4/4] Launching 835 to Excel Converter...
echo.
echo ============================================================
echo   Setup complete! The app window will open now.
echo ============================================================
echo.

REM Check that the main Python file exists
IF NOT EXIST "%~dp0835_to_excel.py" (
    echo  ERROR: 835_to_excel.py not found in the same folder.
    echo  Make sure setup_and_run.bat and 835_to_excel.py are
    echo  in the same folder.
    echo.
    pause
    exit /b 1
)

start "" python "%~dp0835_to_excel.py"
timeout /t 3 >nul
exit /b 0
