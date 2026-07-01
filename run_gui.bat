@echo off
setlocal
title Launching Attendance GUI...

:: Check for Python
where python >nul 2>nul
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not added to your system PATH.
    echo Please install Python (3.7+) and try again.
    pause
    exit /b
)

:: Check and install dependencies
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

:: Launch GUI in background (using pythonw) and exit console
echo Launching GUI...
start pythonw generate_report_gui.py
exit
