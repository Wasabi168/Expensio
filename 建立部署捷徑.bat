@echo off
chcp 65001 >nul
setlocal

set "SCRIPT_DIR=%~dp0"
set "TARGET=%SCRIPT_DIR%deploy-to-nas.bat"

cscript //nologo "%SCRIPT_DIR%create-shortcut.vbs" "%TARGET%" "%SCRIPT_DIR%"

if errorlevel 1 (
    echo.
    echo Failed to create shortcut.
    pause
    exit /b 1
)

echo.
echo Done! Desktop shortcut created:
echo   Expensio NAS Deploy
echo.
echo Note: This script only creates the shortcut, it does NOT deploy files.
echo Double-click "Expensio NAS Deploy" on the desktop to copy files to NAS.
echo.
pause
