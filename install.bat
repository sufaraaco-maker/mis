@echo off
chcp 65001 >nul
title File Manager System - Installation
color 0A

echo.
echo ============================================================
echo   File Manager System - Automatic Installation
echo ============================================================
echo.

REM Check if Node.js is installed
node --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Node.js is not installed
    echo.
    echo Please install Node.js from: https://nodejs.org
    pause
    exit /b 1
)

echo OK: Node.js found

REM Create data directory
if not exist "data" mkdir data
echo OK: Data folder created

REM Install dependencies
echo.
echo Installing dependencies... (This may take a few minutes)
echo.

call npm install --legacy-peer-deps

if errorlevel 1 (
    echo ERROR: Installation failed
    pause
    exit /b 1
)

echo.
echo SUCCESS: Installation completed!
echo.
echo You can now run the system by clicking: start.bat
echo.
pause
