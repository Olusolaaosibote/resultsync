@echo off
title ResultSync
echo.
echo  ==========================================
echo   ResultSync - Starting...
echo  ==========================================
echo.

:: Check Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo  ERROR: Python is not installed or not in PATH.
    echo  Please install Python 3.8 or higher from https://python.org
    echo  Make sure to check "Add Python to PATH" during installation.
    pause
    exit /b 1
)

:: Install dependencies if needed
echo  Checking dependencies...
pip install -r requirements.txt -q --break-system-packages 2>nul || pip install -r requirements.txt -q

echo.
echo  Opening ResultSync in your browser...
echo  If the browser does not open automatically, go to:
echo  http://127.0.0.1:5000
echo.
echo  Press Ctrl+C to stop ResultSync.
echo.

:: Open browser after short delay
start /b cmd /c "timeout /t 2 /nobreak >nul && start http://127.0.0.1:5000"

:: Run the app
python server.py

pause
