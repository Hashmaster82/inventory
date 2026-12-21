@echo off
setlocal
cd /d "%~dp0" || exit /b 1
set "PYTHON=python"
if exist ".venv\Scripts\python.exe" set "PYTHON=.venv\Scripts\python.exe"
"%PYTHON%" updater.py
if errorlevel 1 (
    pause
    exit /b 1
)
