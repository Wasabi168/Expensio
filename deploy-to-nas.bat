@echo off
setlocal EnableDelayedExpansion

REM ========== NAS path (edit if needed) ==========
set "NAS_PATH=\\192.168.8.235\PrecitecTaiwan\docker\expensio"
REM ==============================================

set "SRC=%~dp0"

echo.
echo  ========================================
echo    Expensio deploy to NAS
echo  ========================================
echo.
echo  Source: %SRC%
echo  Target: %NAS_PATH%
echo.

if not exist "%NAS_PATH%\" (
    echo  [ERROR] Cannot reach NAS folder
    echo.
    echo  Please check:
    echo    - You are on the company network
    echo    - You can open %NAS_PATH% in File Explorer
    echo.
    pause
    exit /b 1
)

set "FAILED=0"

echo  [1/3] Copy app ...
robocopy "%SRC%app" "%NAS_PATH%\app" /E /XD __pycache__ /R:2 /W:3 /NFL /NDL /NJH /NJS /NP
if errorlevel 8 set "FAILED=1"

echo  [2/3] Copy static ...
robocopy "%SRC%static" "%NAS_PATH%\static" /E /R:2 /W:3 /NFL /NDL /NJH /NJS /NP
if errorlevel 8 set "FAILED=1"

echo  [3/3] Copy config files ...
copy /Y "%SRC%requirements.txt" "%NAS_PATH%\" >nul 2>&1
if errorlevel 1 set "FAILED=1"
copy /Y "%SRC%start.sh" "%NAS_PATH%\" >nul 2>&1
if errorlevel 1 set "FAILED=1"
copy /Y "%SRC%Dockerfile" "%NAS_PATH%\" >nul 2>&1
if errorlevel 1 set "FAILED=1"
copy /Y "%SRC%docker-compose.yml" "%NAS_PATH%\" >nul 2>&1
if errorlevel 1 set "FAILED=1"

echo.
echo  ========================================
if "%FAILED%"=="1" (
    echo  [FAILED] Some files could not be copied. Check network and permissions.
) else (
    echo  [DONE] Files copied to NAS.
    echo.
    echo  Next steps:
    echo    1. DSM -^> Task Scheduler -^> expensio-start -^> Run
    echo    2. Open http://192.168.8.235:8000 and press Ctrl+F5
    echo.
    echo  If you changed Python backend, also restart the expensio container in DSM Docker.
)
echo  ========================================
echo.
pause
