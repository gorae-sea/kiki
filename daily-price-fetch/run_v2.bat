@echo off
chcp 65001 >nul
title Price Tracker fetch_v2
setlocal
cd /d "%~dp0"

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found in PATH.
    echo Install Python 3.10+ from https://www.python.org/downloads/
    echo Make sure to check "Add Python to PATH" during installation.
    pause
    exit /b 1
)

python "%~dp0fetch_v2.py"
set RC=%ERRORLEVEL%
if not "%RC%"=="0" (
    echo.
    echo [bat] python exit code: %RC%
    pause
)
endlocal
