@echo off
REM Build script for Westernizer application (Windows)
REM This creates a standalone executable using PyInstaller

echo Building Westernizer application...

REM Clean previous builds
echo Cleaning previous builds...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist

REM Build the application
echo Running PyInstaller...
pyinstaller --name=Westernizer ^
    --onefile ^
    --windowed ^
    --add-data "README.md;." ^
    --hidden-import=PIL._tkinter_finder ^
    --collect-all openpyxl ^
    --collect-all pptx ^
    project.py

if %errorlevel% equ 0 (
    echo.
    echo Build successful!
    echo Executable location: dist\Westernizer.exe
    echo.
    echo You can now run the application from: dist\Westernizer.exe
) else (
    echo.
    echo Build failed. Please check the error messages above.
    exit /b 1
)
