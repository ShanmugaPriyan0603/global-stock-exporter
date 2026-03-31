@echo off
setlocal enabledelayedexpansion

REM =============================================================================
REM Global Stock Data Exporter - Setup Script
REM Installs Python dependencies and creates configuration file
REM =============================================================================

cd /d "%~dp0"

echo ================================================================================
echo GLOBAL STOCK DATA EXPORTER - Setup
echo ================================================================================
echo.

REM Detect Python interpreter
set "PYTHON_EXE="

if exist ".venv\Scripts\python.exe" (
    set "PYTHON_EXE=.venv\Scripts\python.exe"
    goto :python_found
)

where py >nul 2>nul
if %errorlevel%==0 (
    set "PYTHON_EXE=py -3"
    goto :python_found
)

where python >nul 2>nul
if %errorlevel%==0 (
    set "PYTHON_EXE=python"
    goto :python_found
)

echo ERROR: Python not found!
echo Please install Python 3.8+ from https://www.python.org/downloads/
echo.
pause
exit /b 1

:python_found
echo Using Python: %PYTHON_EXE%
echo.

REM Create virtual environment if it doesn't exist
if not exist ".venv" (
    echo Creating virtual environment...
    call %PYTHON_EXE% -m venv .venv
    if %errorlevel% neq 0 (
        echo Failed to create virtual environment.
        echo Trying to continue with system Python...
        if exist "py" (
            set "PYTHON_EXE=py -3"
        ) else (
            set "PYTHON_EXE=python"
        )
    ) else (
        set "PYTHON_EXE=.venv\Scripts\python.exe"
        echo Virtual environment created successfully.
        echo.
    )
)

REM Upgrade pip
echo Upgrading pip...
call "%PYTHON_EXE%" -m pip install --upgrade pip --quiet
if %errorlevel% neq 0 (
    echo Warning: Could not upgrade pip, continuing...
)

REM Install required packages
echo.
echo Installing required packages...
echo   - pandas (data processing)
echo   - yfinance (stock data fetching)
echo   - openpyxl (Excel export)
echo.

call "%PYTHON_EXE%" -m pip install pandas yfinance openpyxl --quiet
if %errorlevel% neq 0 (
    echo.
    echo ERROR: Failed to install packages.
    echo Try running: %PYTHON_EXE% -m pip install pandas yfinance openpyxl
    echo.
    pause
    exit /b %errorlevel%
)

echo Packages installed successfully.
echo.

REM Currency selection menu
:currency_menu
echo ================================================================================
echo CURRENCY SELECTION
echo ================================================================================
echo.
echo Select your default currency for stock data:
echo.
echo   1. USD - US Dollar ($)
echo   2. EUR - Euro (€)
echo   3. GBP - British Pound (£)
echo   4. INR - Indian Rupee (₹)
echo   5. JPY - Japanese Yen (¥)
echo   6. CAD - Canadian Dollar (C$)
echo   7. AUD - Australian Dollar (A$)
echo   8. CHF - Swiss Franc (CHF)
echo   9. CNY - Chinese Yuan (¥)
echo  10. Other (edit config manually later)
echo.

set /p CURRENCY_CHOICE="Enter choice (1-10, default=1): "

if "%CURRENCY_CHOICE%"=="" set CURRENCY_CHOICE=1

if "%CURRENCY_CHOICE%"=="1" set DEFAULT_CURRENCY=USD
if "%CURRENCY_CHOICE%"=="2" set DEFAULT_CURRENCY=EUR
if "%CURRENCY_CHOICE%"=="3" set DEFAULT_CURRENCY=GBP
if "%CURRENCY_CHOICE%"=="4" set DEFAULT_CURRENCY=INR
if "%CURRENCY_CHOICE%"=="5" set DEFAULT_CURRENCY=JPY
if "%CURRENCY_CHOICE%"=="6" set DEFAULT_CURRENCY=CAD
if "%CURRENCY_CHOICE%"=="7" set DEFAULT_CURRENCY=AUD
if "%CURRENCY_CHOICE%"=="8" set DEFAULT_CURRENCY=CHF
if "%CURRENCY_CHOICE%"=="9" set DEFAULT_CURRENCY=CNY
if "%CURRENCY_CHOICE%"=="10" set DEFAULT_CURRENCY=USD

echo.
echo Auto-detect currency based on stock exchange?
echo   Y - Yes (recommended) - e.g., RELIANCE.NS uses INR, AAPL uses USD
echo   N - No - Use default currency for all stocks
echo.
set /p AUTO_DETECT="Enable auto-detect? (Y/N, default=Y): "

if /i "%AUTO_DETECT%"=="" set AUTO_DETECT=Y
if /i "%AUTO_DETECT%"=="Y" set AUTO_DETECT_TRUE=true
if /i "%AUTO_DETECT%"=="N" set AUTO_DETECT_TRUE=false

REM Generate config file
echo.
echo Creating config.json...

(
echo {
echo   "default_currency": "%DEFAULT_CURRENCY%",
echo   "auto_detect_currency": %AUTO_DETECT_TRUE%,
echo   "output_directory": "output_data",
echo   "input_file": "input_data/companies.txt",
echo   "date_range": "1y",
echo   "include_sheets": {
echo     "basic": true,
echo     "income_annual": true,
echo     "income_quarterly": true,
echo     "balance_annual": true,
echo     "balance_quarterly": true,
echo     "cashflow_annual": true,
echo     "price_data": true
echo   }
echo }
) > config.json

echo Config file created: config.json
echo   Default Currency: %DEFAULT_CURRENCY%
echo   Auto-Detect: %AUTO_DETECT_TRUE%
echo.

REM Create input_data folder and sample file
if not exist "input_data" mkdir input_data

if not exist "input_data\companies.txt" (
    echo Creating sample companies.txt...
    (
        echo # Global Stock Data Exporter - Sample Companies
        echo # Add your stock symbols below (one per line)
        echo # Lines starting with # are comments
        echo.
        echo # US Stocks
        echo AAPL
        echo MSFT
        echo GOOGL
        echo.
        echo # Indian Stocks
        echo RELIANCE.NS
        echo INFY.NS
        echo TCS.NS
        echo.
        echo # UK Stocks
        echo BP.L
        echo HSBA.L
    ) > "input_data\companies.txt"
    echo Sample companies.txt created in input_data\
)

echo.
echo ================================================================================
echo SETUP COMPLETE
echo ================================================================================
echo.
echo Next steps:
echo   1. Edit input_data\companies.txt to add your stock symbols
echo   2. Edit config.json to customize settings (optional)
echo   3. Run: run_global.bat
echo.
echo For help, see README.md
echo.

set /p DELETE_SETUP="Delete this setup file now? (Y/N, default=N): "
if /i "%DELETE_SETUP%"=="Y" (
    del "%~f0" >nul 2>nul
    if exist "%~f0" (
        start "" cmd /c "ping 127.0.0.1 -n 2 >nul & del \"%~f0\""
        echo Setup file will be deleted shortly.
    ) else (
        echo Setup file deleted.
    )
) else (
    echo Setup file kept for future use.
)

echo.
pause
