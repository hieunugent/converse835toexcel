@echo off
title 835 EDI to Excel Converter
color 1F

REM Check if Python is installed
python --version >nul 2>&1
IF %ERRORLEVEL% NEQ 0 (
    echo Python not found. Please run setup_and_run.bat first.
    pause
    exit /b 1
)

REM Check if openpyxl is installed, install silently if missing
python -c "import openpyxl" >nul 2>&1
IF %ERRORLEVEL% NEQ 0 (
    echo Installing missing package: openpyxl...
    python -m pip install openpyxl --quiet
)

REM Launch app
IF NOT EXIST "%~dp0835_to_excel.py" (
    echo ERROR: 835_to_excel.py not found in the same folder.
    pause
    exit /b 1
)

start "" python "%~dp0835_to_excel.py"
exit /b 0
