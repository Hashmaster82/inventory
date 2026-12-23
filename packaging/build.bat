@echo off
setlocal
cd /d "%~dp0.." || exit /b 1
if exist ".venv\Scripts\python.exe" set "PATH=%CD%\.venv\Scripts;%PATH%"
python -m PyInstaller --noconfirm --windowed --onedir --name Inventory --icon assets\icons\app.ico --add-data "assets;assets" --add-data "LICENSE;." --add-data "inventory\schema.sql;inventory" --exclude-module pandas --exclude-module matplotlib --exclude-module numpy --exclude-module tkinter app.py
if errorlevel 1 exit /b 1

python packaging\make_msi.py
