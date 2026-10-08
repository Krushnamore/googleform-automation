@echo off
setlocal
cd /d "%~dp0"
if not exist venv (
    echo Please run setup.bat first.
    pause
    exit /b 1
)
call venv\Scripts\activate
python farmer_registration.py
pause
