@echo off
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Check-1C.ps1"
if errorlevel 1 (
    echo.
    echo The 1C connection check could not start.
    pause
)
