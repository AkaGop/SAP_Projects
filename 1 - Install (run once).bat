@echo off
title SAP Spare Part Creator - setup
cd /d "%~dp0"
echo.
echo  SAP Spare Part Creator - one-time setup
echo  =======================================
echo.

rem --- find Python ------------------------------------------------------
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY where python >nul 2>nul && set "PY=python"
if not defined PY (
    echo  Python is not installed on this PC.
    echo  Install Python 3.10 or newer ^(Software Center or python.org^),
    echo  tick "Add python.exe to PATH", then run this file again.
    echo.
    pause
    exit /b 1
)

rem --- private Python environment in this folder -------------------------
if not exist ".venv\Scripts\python.exe" (
    echo  Creating the Python environment ...
    %PY% -m venv .venv
    if errorlevel 1 ( echo  Could not create the environment. & pause & exit /b 1 )
)

echo  Installing the required packages ^(pywin32, openpyxl, pdfplumber, tkinterdnd2^) ...
".venv\Scripts\python.exe" -m pip install --quiet --upgrade pip
".venv\Scripts\python.exe" -m pip install --quiet pywin32 openpyxl pdfplumber tkinterdnd2
if errorlevel 1 (
    echo.
    echo  Package installation failed. If your company uses a proxy, ask IT
    echo  for the proxy address and run:   set HTTPS_PROXY=http://proxy:port
    echo  in this window before starting this file again.
    pause
    exit /b 1
)

rem --- desktop shortcut ---------------------------------------------------
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\SAP Spare Part Creator.lnk');" ^
  "$s.TargetPath='%~dp0.venv\Scripts\pythonw.exe'; $s.Arguments='\"%~dp0sap_gui_app.py\"';" ^
  "$s.WorkingDirectory='%~dp0'; $s.IconLocation='%SystemRoot%\System32\imageres.dll,109'; $s.Save()"

echo.
echo  Done. Start the tool with the desktop icon "SAP Spare Part Creator"
echo  or with "2 - Start SAP Spare Part Creator.bat" in this folder.
echo.
pause
