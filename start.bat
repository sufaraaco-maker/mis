@echo off
chcp 65001 >nul
title File Manager System - Running
color 0B

echo.
echo ============================================================
echo   File Manager System - Starting
echo ============================================================
echo.

REM Check if node_modules exists
if not exist "node_modules" (
    echo ERROR: Dependencies not installed
    echo.
    echo Please run: install.bat first
    pause
    exit /b 1
)

REM Check if data directory exists
if not exist "data" mkdir data

echo Starting server...
echo.

REM Start the server
node server.js
