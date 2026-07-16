@echo off
title OfficeConverterPro Build Script
echo ===================================================
echo    Building OfficeConverterPro Standalone App
echo ===================================================
echo.

:: Ensure PyInstaller is installed
pip show pyinstaller >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] PyInstaller is not installed. Installing...
    pip install pyinstaller
)

:: Clear previous build artifacts
echo Cleaning old build artifacts...
if exist build rd /s /q build
if exist dist rd /s /q dist

echo.
echo Running PyInstaller...
pyinstaller --clean --noconfirm --windowed --name="OfficeConverterPro" ^
    --icon="assets/icon.ico" ^
    --add-data "ui/styles.qss;ui" ^
    --add-data "assets/logo.png;assets" ^
    --add-data "assets/splash.png;assets" ^
    --add-data "assets/icon.ico;assets" ^
    --add-data "assets/check.png;assets" ^
    main.py

echo.
echo ===================================================
echo  Build complete! Executable is at:
echo  dist/OfficeConverterPro/OfficeConverterPro.exe
echo ===================================================
echo.
pause
