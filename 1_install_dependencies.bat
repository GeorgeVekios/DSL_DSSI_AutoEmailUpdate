@echo off
echo ============================================================
echo  DSSI Email Updater - Dependency Installer
echo  Run this ONCE after installing Python.
echo ============================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python not found.
    echo.
    echo Please install Python first:
    echo   1. Go to https://www.python.org/downloads/
    echo   2. Download the latest Python 3.x installer
    echo   3. Run it and CHECK "Add Python to PATH"
    echo   4. Close this window and re-run this file.
    echo.
    pause
    exit /b 1
)

echo Python found. Installing required packages...
echo.
pip install -r "%~dp0requirements.txt"

if errorlevel 1 (
    echo.
    echo ERROR: Package installation failed. See output above.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo  All packages installed successfully!
echo  You can now run:  2_run.bat
echo ============================================================
pause
