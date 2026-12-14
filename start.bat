@echo off
title Receipt OCR Local
echo ========================================
echo   Receipt OCR Local Server
echo ========================================
echo.

REM Try to find Python 3.12 specifically
py -3.12 --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Cannot find Python 3.12
    echo.
    echo Please run this command and send me the result:
    echo   py -0
    echo.
    pause
    exit /b 1
)

echo Found Python 3.12:
py -3.12 --version
echo.

if exist "venv" (
    echo Removing old venv...
    rmdir /s /q venv
)

echo Creating new virtual environment with Python 3.12...
py -3.12 -m venv venv
if errorlevel 1 (
    echo [ERROR] Failed to create venv with Python 3.12
    pause
    exit /b 1
)

call venv\Scripts\activate.bat

echo.
echo Python version in venv:
python --version
echo.

echo Installing packages...
pip install -r requirements.txt
if errorlevel 1 (
    echo [ERROR] Package installation failed.
    pause
    exit /b 1
)

echo.
echo Starting server...
python app.py

echo.
echo Server stopped.
pause
