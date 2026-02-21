@echo off
echo ============================================================
echo  DSSI Email Updater
echo ============================================================
echo.
echo Running automation script...
echo (A Chrome window will open — do NOT close it manually)
echo.

python "%~dp0update_dssi_emails.py"

echo.
echo Script finished.
pause
