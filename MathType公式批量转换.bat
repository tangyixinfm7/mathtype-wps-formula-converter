@echo off
chcp 65001 >nul
setlocal
set "ROOT=%~dp0"
set "SCRIPT=%ROOT%MathTypeAuto.ps1"

if not exist "%SCRIPT%" (
    echo MathTypeAuto.ps1 not found next to this bat.
    echo Please extract the whole zip and keep all files in the same folder.
    pause
    exit /b 1
)

where powershell.exe >nul 2>nul
if errorlevel 1 (
    echo Windows PowerShell was not found.
    pause
    exit /b 1
)

if "%~1"=="" (
    powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%SCRIPT%"
) else (
    powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%SCRIPT%" "%~1"
)
set "RC=%ERRORLEVEL%"
echo.
echo Finished. Exit code: %RC%
pause
exit /b %RC%
