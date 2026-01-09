@echo off
:: This line ensures the script always runs relative to its actual location
cd /d "%~dp0"
title TTL CBT V2 - MASTER CONTROL
color 0B
cls

echo ===================================================
echo           TTL CBT SYSTEM - INITIALIZING
echo ===================================================
echo.

:: 1. RUN THE IMPORTER
echo [STEP 1/2] Rebuilding Student Database...
node importer.js

if %errorlevel% neq 0 (
    echo.
    echo !!!!!!!!! ERROR DURING IMPORT !!!!!!!!!
    echo Please ensure no Excel files are open.
    pause
    exit
)

echo ✅ All Student Records Refreshed!
echo.

:: 2. GET SYSTEM IP ADDRESS
for /f "tokens=2 delims=:" %%a in ('ipconfig ^| find "IPv4" ^| find "192."') do set IP=%%a
if "%IP%"=="" (set IP=localhost) else (set IP=%IP: =%)

:: 3. START THE SERVER
echo [STEP 2/2] Launching Exam Server...
echo ---------------------------------------------------
echo 👨‍🎓 STUDENT LOGIN:  http://%IP%:3000
echo 👨‍🏫 ADMIN PORTAL:   http://%IP%:3000/admin
echo ---------------------------------------------------
node server.js
pause