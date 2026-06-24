@echo off
title Exam Results Corrector & Analyzer
echo ========================================================
echo   Launching Exam Results Corrector & Analyzer...
echo ========================================================
echo.

:: Check if Python is installed
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not added to your system PATH.
    echo Please install Python from https://www.python.org/ and try again.
    echo.
    pause
    exit /b 1
)

:: Check and install dependencies
echo Checking dependencies...
python -c "import pandas, openpyxl, thefuzz" >nul 2>&1
if %errorlevel% neq 0 (
    echo.
    echo [INFO] Dependencies not found. Installing now...
    python -m pip install -r requirements.txt
    if %errorlevel% neq 0 (
        echo [WARNING] Failed to install dependencies automatically.
        echo Make sure you have an internet connection and pip is working.
        echo.
    )
)

:: Run GUI silently without leaving terminal window open
echo Starting application...
start "" pythonw main.py
echo Application started. Closing this window.
exit /b 0
