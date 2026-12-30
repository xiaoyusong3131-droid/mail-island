@echo off
setlocal
cd /d "%~dp0"

rem Prefer the Python launcher if it exists; otherwise use python on PATH.
set "PY=python"
where py >nul 2>nul && set "PY=py -3"
%PY% -m pip --version >nul 2>nul
if errorlevel 1 (
  echo ERROR: Python with pip was not found. Install Python 3 and retry.
  pause
  exit /b 1
)

%PY% -m pip install --upgrade pyinstaller pillow
if errorlevel 1 (
  echo ERROR: Could not install PyInstaller.
  pause
  exit /b 1
)

%PY% -m PyInstaller --noconfirm --clean --noconsole --onefile --name MailIsland --icon mail_island.ico --add-data "mail_island.ico;." --exclude-module numpy --exclude-module pandas --exclude-module scipy --exclude-module matplotlib --exclude-module PyQt5 --exclude-module PyQt6 --exclude-module PySide6 --version-file mail_island_version.txt mail_island.py
if errorlevel 1 (
  echo ERROR: Packaging failed.
  pause
  exit /b 1
)

echo Build complete: dist\MailIsland.exe
pause
