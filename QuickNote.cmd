@echo off
setlocal
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0QuickNote.ps1"
set "rc=%errorlevel%"
if not "%rc%"=="0" (
    echo.
    echo [QuickNote] Exit code: %rc%
    echo.
)
pause >nul
endlocal & exit /b %rc%
