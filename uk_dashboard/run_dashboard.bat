@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo UK dashboard refresh
echo ============================================================
echo.

where py >nul 2>nul
if %errorlevel%==0 (
    set "PYTHON_CMD=py"
) else (
    set "PYTHON_CMD=python"
)

echo Checking Python packages...
%PYTHON_CMD% -c "import pandas, openpyxl" >nul 2>nul
if errorlevel 1 (
    echo Installing required Python packages...
    %PYTHON_CMD% -m pip install -r requirements.txt
    if errorlevel 1 goto :error
)

echo.
echo Rebuilding chart-ready CSV files...
%PYTHON_CMD% pipeline.py
if errorlevel 1 goto :error

echo.
echo CSV outputs have been refreshed successfully.
echo Opening graphs.pbix...
if exist "graphs.pbix" (
    start "" "graphs.pbix"
) else (
    echo WARNING: graphs.pbix was not found in this folder.
)

echo.
echo In Power BI Desktop, select Home ^> Refresh to reload the updated CSV files.
echo.
pause
exit /b 0

:error
echo.
echo ERROR: The dashboard refresh did not complete.
echo Review the message above, fix the issue, and run this file again.
echo.
pause
exit /b 1
