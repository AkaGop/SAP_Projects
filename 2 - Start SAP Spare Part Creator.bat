@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\pythonw.exe" (
    echo.
    echo  The tool is not installed on this PC yet.
    echo  Double-click "1 - Install (run once).bat" first.
    echo.
    pause
    exit /b 1
)
start "" ".venv\Scripts\pythonw.exe" "%~dp0sap_gui_app.py"
