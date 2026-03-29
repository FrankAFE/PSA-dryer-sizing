@echo off
REM Build standalone .exe with PyInstaller (install first: pip install pyinstaller)
cd /d "%~dp0"
pip install pyinstaller -q
pyinstaller --onefile --windowed --name "VEHDD-Dryer-Sizing" --add-data "app;app" app\main.py
echo.
echo .exe is in: dist\VEHDD-Dryer-Sizing.exe
pause
