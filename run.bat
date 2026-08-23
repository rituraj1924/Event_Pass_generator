@echo off
title Freshers Party 2026 - Pass Generator Setup and Launch
color 0A

echo.
echo  ================================================
echo    FRESHERS' PARTY 2026 - Pass Generator
echo    Kasturba DSEU Pitampura Campus
echo  ================================================
echo.

:: ─────────────────────────────────────────────
:: STEP 1: Check if Python is installed
:: ─────────────────────────────────────────────
echo  [1/4] Checking Python installation...
python --version >nul 2>&1
if %errorlevel% NEQ 0 goto :NoPython
goto :HasPython

:NoPython
echo.
echo  [!] Python not found on this PC.
echo  [*] Downloading Python 3.12 installer... please wait.
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.12.4/python-3.12.4-amd64.exe' -OutFile '%TEMP%\python_installer.exe' -UseBasicParsing"
echo  Installing Python (this may take a minute)...
"%TEMP%\python_installer.exe" /quiet InstallAllUsers=0 PrependPath=1 Include_pip=1
echo  Python installed. Please close this window and run run.bat again.
echo  (Python needs a new terminal session to be recognized.)
pause
exit /b 1

:HasPython
python --version
echo.

:: ─────────────────────────────────────────────
:: STEP 2: Upgrade pip silently
:: ─────────────────────────────────────────────
echo  [2/4] Upgrading pip...
python -m pip install --upgrade pip --quiet

:: ─────────────────────────────────────────────
:: STEP 3: Install all required libraries
:: ─────────────────────────────────────────────
echo.
echo  [3/4] Installing required libraries...
echo        (pandas, pillow, reportlab, openpyxl, qrcode)
echo.
python -m pip install -r requirements.txt --quiet

if %errorlevel% NEQ 0 (
    echo.
    echo  [ERROR] Some libraries failed to install.
    echo  [*] Trying one more time with verbose output...
    echo.
    python -m pip install -r requirements.txt
    if %errorlevel% NEQ 0 (
        echo.
        echo  [FAIL] Installation failed. Please check your internet connection.
        pause
        exit /b 1
    )
)

echo.
echo  [OK] All libraries installed successfully!

:: ─────────────────────────────────────────────
:: STEP 4: Launch the GUI
:: ─────────────────────────────────────────────
echo.
echo  [4/4] Launching Pass Generator GUI...
echo.
echo  ================================================
echo    Opening Freshers' Party 2026 Pass Generator
echo  ================================================
echo.

python gui_app.py

if %errorlevel% NEQ 0 (
    echo.
    echo  [ERROR] The app encountered an error.
    echo  Check the message above for details.
    echo.
    pause
)
