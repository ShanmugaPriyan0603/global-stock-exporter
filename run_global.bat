@echo off
setlocal

REM =============================================================================
REM Global Stock Data Exporter - Runner Script
REM =============================================================================

cd /d "%~dp0"

echo ================================================================================
echo GLOBAL STOCK DATA EXPORTER
echo ================================================================================
echo.

REM Detect Python interpreter (same logic as setup)
if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" "get_global_data.py"
    goto :end
)

where py >nul 2>nul
if %errorlevel%==0 (
    py -3 "get_global_data.py"
    goto :end
)

where python >nul 2>nul
if %errorlevel%==0 (
    python "get_global_data.py"
    goto :end
)

echo ERROR: Python not found!
echo Run setup-environment.bat first to install dependencies.
goto :fail

:end
if %errorlevel%==0 (
    echo.
    echo Done! Check the output_data folder for Excel files.
    exit /b 0
)

:fail
echo.
echo Script failed with error code %errorlevel%
exit /b %errorlevel%
