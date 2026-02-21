@echo off
echo ============================================================
echo  DSSI Email Updater - Open Chrome for Automation
echo  Run this BEFORE running 2_run.bat
echo ============================================================
echo.
echo Closing any existing Chrome windows...

powershell -ExecutionPolicy Bypass -Command "Get-Process chrome -ErrorAction SilentlyContinue | Stop-Process -Force"
powershell -ExecutionPolicy Bypass -Command "Start-Sleep 3"

echo Starting Chrome with remote debugging on port 9222...

powershell -ExecutionPolicy Bypass -Command "Start-Process 'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe' -ArgumentList '--remote-debugging-port=9222','--no-first-run','--user-data-dir=C:\Temp\ChromeDebug'"

powershell -ExecutionPolicy Bypass -Command "Start-Sleep 3"

echo.
echo Chrome should now be open.
echo.
echo Next steps:
echo   1. Log in to DSSI in the Chrome window that just opened
echo   2. Navigate to Settings ^> Users
echo   3. Once the Filter Users page is visible, run 2_run.bat
echo.
pause
