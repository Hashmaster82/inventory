@echo off
setlocal
cd /d "%~dp0" || exit /b 1
if not exist ".venv\Scripts\python.exe" goto install
".venv\Scripts\python.exe" -c "import PySide6, openpyxl, fpdf, defusedxml" 2>nul
if not errorlevel 1 goto launch
:install
call install_requirements.bat
if errorlevel 1 exit /b 1
:launch
".venv\Scripts\python.exe" app.py
if errorlevel 1 pause
