@echo off
setlocal
cd /d "%~dp0"
echo Requesting administrator privileges (please approve the Windows UAC prompt)...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Repair-WpsHijack.ps1" -Elevate -RestartExplorer %*
echo.
echo Exit code from elevated run: %errorlevel%
pause
