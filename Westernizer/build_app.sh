#!/bin/bash

# Build script for Westernizer application
# This creates a standalone executable using PyInstaller

echo "Building Westernizer application..."

# Clean previous builds
echo "Cleaning previous builds..."
rm -rf build dist

# Build the application
echo "Running PyInstaller..."
pyinstaller --name="Westernizer" \
    --onefile \
    --windowed \
    --add-data "README.md:." \
    --hidden-import="PIL._tkinter_finder" \
    --collect-all openpyxl \
    --collect-all pptx \
    project.py

if [ $? -eq 0 ]; then
    echo ""
    echo "Build successful!"
    echo "Executable location: dist/Westernizer"
    echo ""
    echo "You can now run the application from: ./dist/Westernizer"
else
    echo ""
    echo "Build failed. Please check the error messages above."
    exit 1
fi
