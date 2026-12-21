@echo off
setlocal
cd /d "%~dp0" || exit /b 1
set "PYTHON=.venv\Scripts\python.exe"
if not exist "%PYTHON%" goto create_env
if exist ".venv\Scripts\pip.exe" goto launch
:create_env
echo Creating .venv...
python -m venv .venv
if errorlevel 1 (
    echo Failed to create .venv. Check your Python installation.
    pause
    exit /b 1
)
:launch
"%PYTHON%" updater.py
if errorlevel 1 (
    pause
    exit /b 1
)
