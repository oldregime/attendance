@echo off
setlocal enabledelayedexpansion
title Attendance Report Generator

echo ===================================================
echo   LNJ Corporate Attendance Report Generator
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
    if !errorlevel! neq 0 (
        echo [ERROR] Failed to install python dependencies. Please check your internet connection.
        pause
        exit /b
    )
    echo Dependencies installed successfully.
) else (
    echo Dependencies are OK.
)
echo.

:: 3. Find CSV file in inputs/ directory
set "csv_file="
set /a csv_count=0

if not exist "inputs" mkdir "inputs"

for %%f in (inputs\*.csv) do (
    set "csv_file=%%f"
    set /a csv_count+=1
)

if %csv_count% equ 0 (
    echo [ERROR] No CSV file found in the "inputs" folder.
    echo Please copy your raw check-in/check-out CSV file into the "inputs" folder and run again.
    pause
    exit /b
)

if %csv_count% gtr 1 (
    echo Multiple CSV files found in the "inputs" folder:
    set /a idx=1
    for %%f in (inputs\*.csv) do (
        echo   [!idx!] %%f
        set "file_!idx!=%%f"
        set /a idx+=1
    )
    echo.
    set /p choice="Enter the number of the CSV file you want to use: "
    if not defined file_!choice! (
        echo [ERROR] Invalid selection.
        pause
        exit /b
    )
    set "csv_file=!file_%choice%!"
)

echo Selected CSV: !csv_file!
echo.

:: 4. Find Template Excel File
set "template_file=templates\Attendance_Report_LNJ_Corporate.xlsx"
if not exist "%template_file%" (
    echo [ERROR] Reference template "%template_file%" not found.
    echo Please ensure the original template is in the "templates" folder.
    pause
    exit /b
)

:: 5. Define Output Path
if not exist "outputs" mkdir "outputs"

:: Extract base name from CSV to make a nice default name
for /f "delims=" %%i in ("!csv_file!") do set "csv_name=%%~ni"
set "output_file=outputs\Attendance_Report_LNJ_Corporate_!csv_name!.xlsx"

echo Default output file: %output_file%
set /p custom_out="Press Enter to use default, or type a custom output filename (e.g., outputs\June_Report.xlsx): "
if defined custom_out (
    set "output_file=%custom_out%"
)
echo.

:: 6. Run the report generator
echo Generating report, please wait...
python src\generate_report.py --csv "!csv_file!" --template "%template_file%" --output "!output_file!"
if %errorlevel% equ 0 (
    echo.
    echo ===================================================
    echo  SUCCESS: Report generated successfully at:
    echo  !output_file!
    echo ===================================================
) else (
    echo.
    echo [ERROR] Something went wrong during report generation. Please review the errors above.
)
echo.
pause
