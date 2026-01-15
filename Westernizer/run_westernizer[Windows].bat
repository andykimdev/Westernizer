@echo off
REM Westernizer Launcher Script for Windows
REM This file can be double-clicked to run the application

cd /d "%~dp0"

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    msg "%username%" "Python is not installed. Please install Python 3.7 or higher from python.org"
    exit /b 1
)

REM Check if dependencies are installed
python -c "import PIL, openpyxl, pptx, pandas, tkinter" >nul 2>&1
if errorlevel 1 (
    echo Installing required dependencies...
    pip install -r requirements.txt
)

REM Run the application
python project.py

REM Keep window open if there was an error
if errorlevel 1 (
    echo.
    echo Press any key to exit...
    pause >nul
)
