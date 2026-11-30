@echo off
setlocal
cd /d "%~dp0"
title DigiKey Pull From Stock Tool V1.0_beta10 - Build
where py >nul 2>nul || (echo ERROR: Python 3 not found.& pause & exit /b 1)
echo [1/3] Installing build dependencies...
py -m pip install --user --upgrade requests beautifulsoup4 openpyxl truststore pyinstaller
if errorlevel 1 goto fail
echo [2/3] Checking source...
py -m py_compile "digikey_pull_from_stock_tool_V1_0_beta10.py"
if errorlevel 1 goto fail
echo [3/3] Building portable EXE with application icon...
py -m PyInstaller --noconfirm --clean --onefile --windowed --name "DigiKey Pull From Stock Tool" --icon "pull_from_stock_icon.ico" --add-data "digikey_logo.png;." --add-data "pull_from_stock_icon.png;." --collect-all truststore --collect-all certifi "digikey_pull_from_stock_tool_V1_0_beta10.py"
if errorlevel 1 goto fail
echo BUILD COMPLETE: %CD%\dist\DigiKey Pull From Stock Tool.exe
pause
exit /b 0
:fail
echo BUILD FAILED. Copy the error above when requesting help.
pause
exit /b 1
