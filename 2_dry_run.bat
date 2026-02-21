@echo off
echo ============================================================
echo  DSSI Email Updater - DRY RUN (no changes made)
echo ============================================================
echo.
echo This will PREVIEW which users would be updated without
echo opening Chrome or saving anything.
echo.

python "%~dp0update_dssi_emails.py" --dry-run

echo.
pause
