@echo off
setlocal EnableDelayedExpansion
title Excel Form Manager - Build EXE
color 0A

echo.
echo ============================================================
echo   Excel Form Manager - Build to .EXE
echo   This will create a standalone Windows application
echo ============================================================
echo.

:: Check if virtual environment exists, if not create it
if not exist ".venv" (
    echo [0/4] Creating virtual environment...
    python -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Failed to create virtual environment.
        pause
        exit /b 1
    )
)

:: Use virtual environment's Python
set PYTHON=.venv\Scripts\python.exe
set PIP=.venv\Scripts\python.exe -m pip
set PYINSTALLER=.venv\Scripts\pyinstaller.exe
set APP_NAME=ExcelFormManager

:: Check Python is installed
%PYTHON% --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python is not installed or not in PATH.
    echo Please download Python from https://www.python.org/downloads/
    echo Make sure to check "Add Python to PATH" during installation.
    pause
    exit /b 1
)

echo [1/4] Python found. Installing required packages...
%PIP% install openpyxl pyinstaller --quiet
if errorlevel 1 (
    echo [ERROR] Failed to install packages. Check your internet connection.
    pause
    exit /b 1
)

echo [2/4] Packages installed successfully.

:: Ensure previous EXE is not running/locked
if exist "dist\ExcelFormManager.exe" (
    echo [2.5/4] Checking existing EXE lock...
    taskkill /IM "ExcelFormManager.exe" /F >nul 2>&1
    del /F /Q "dist\ExcelFormManager.exe" >nul 2>&1
    if exist "dist\ExcelFormManager.exe" (
        set APP_NAME=ExcelFormManager_New
        echo [WARN] dist\ExcelFormManager.exe is in use.
        echo [WARN] Building alternate output: dist\!APP_NAME!.exe
    )
)

echo [3/4] Building EXE (this may take 1-2 minutes)...
echo.

:: Build with PyInstaller
%PYINSTALLER% ^
        --onefile ^
  --windowed ^
    --noupx ^
    --clean ^
    --name "%APP_NAME%" ^
  --hidden-import openpyxl ^
  --hidden-import openpyxl.styles ^
  --hidden-import openpyxl.utils ^
  --hidden-import tkinter ^
  --hidden-import tkinter.ttk ^
  --hidden-import tkinter.filedialog ^
  --hidden-import tkinter.messagebox ^
  main.py

if errorlevel 1 (
    echo.
    echo [ERROR] Build failed. See error messages above.
    pause
    exit /b 1
)

echo.
echo [4/4] Build complete!
echo.
echo ============================================================
echo   Your app is in:   dist\%APP_NAME%.exe
echo.
echo   Share the single EXE file.
echo ============================================================
echo.

exit /b 0
