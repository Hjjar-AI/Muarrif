@echo off
REM Build a portable Windows directory using the active Python architecture.
setlocal
cd /d "%~dp0"
chcp 65001 >nul
python -m pip install -r requirements.txt "pyinstaller>=6"
if errorlevel 1 goto :fail
python packaging\build_bundle.py
if errorlevel 1 goto :fail
exit /b 0

:fail
echo Build failed - see the messages above.
exit /b 1
