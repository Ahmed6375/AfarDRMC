@echo off
echo ==========================================
echo  Payroll System - Easy Setup
echo ==========================================
echo.

REM Check if running as admin
echo Checking permissions...

REM Create folder if not exists
if not exist "C:\payroll_system" (
    echo Creating folder C:\payroll_system...
    mkdir "C:\payroll_system"
)

cd /d C:\payroll_system

echo.
echo Installing required packages...
pip install Flask Flask-SQLAlchemy Werkzeug

echo.
echo Starting Payroll System...
echo Open your browser and go to: http://localhost:5000
echo.
echo Press Ctrl+C to stop the server
echo.

python app.py

pause
