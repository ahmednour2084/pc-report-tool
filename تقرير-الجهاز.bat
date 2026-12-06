@echo off
setlocal
chcp 65001 >nul 2>&1
title Hardware Report
cd /d "%~dp0"

if not exist "%~dp0HardwareReport.ps1" (
    echo.
    echo  [!] HardwareReport.ps1 not found in this folder.
    echo      Keep the .bat and the .ps1 together in the same folder.
    echo.
    pause
    exit /b 1
)

set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PS%" set "PS=powershell.exe"

"%PS%" -NoProfile -NoLogo -ExecutionPolicy Bypass -File "%~dp0HardwareReport.ps1"
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo  [OK] Done. The PDF report is on your Desktop.
) else if "%RC%"=="2" (
    echo  [i] Report opened in the browser. Press Ctrl+P then "Save as PDF".
) else (
    echo  [!] Finished with code %RC%. Read the message above.
)
echo.
pause
endlocal
exit /b %RC%
