@echo off
setlocal
title Launching Attendance GUI...

echo ===================================================
echo   LNJ Corporate Attendance Report GUI Launcher
echo ===================================================
echo.

:: 1. Check for Python
where python >nul 2>nul
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not added to your system PATH.
    echo Please install Python (3.7+) and try again.
    pause
    exit /b
)

:: 2. Check and install dependencies
echo Checking dependencies...
python -c "import pandas, openpyxl" >nul 2>nul
if %errorlevel% neq 0 (
    echo Dependencies missing. Installing pandas and openpyxl...
    pip install pandas openpyxl
    if %errorlevel% neq 0 (
        echo [ERROR] Failed to install python dependencies.
        pause
        exit /b
    )
)

:: 3. Launch GUI
echo Launching GUI...
python generate_report_gui.py
if %errorlevel% neq 0 (
    echo.
    echo [ERROR] The GUI program exited with an error code.
    echo Please see the error messages above for details.
    echo.
    pause
)
