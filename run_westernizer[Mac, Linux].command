#!/bin/bash

# Westernizer Launcher Script for macOS
# This file can be double-clicked to run the application

cd "$(dirname "$0")"

# Check if Python 3 is installed
if ! command -v python3 &> /dev/null
then
    osascript -e 'display dialog "Python 3 is not installed. Please install Python 3.7 or higher from python.org" buttons {"OK"} default button "OK" with icon stop'
    exit 1
fi

# Check if dependencies are installed
python3 -c "import PIL, openpyxl, pptx, pandas, tkinter" 2>/dev/null
if [ $? -ne 0 ]; then
    osascript -e 'display dialog "Installing required dependencies. This may take a moment..." buttons {"OK"} default button "OK"'
    pip3 install -r requirements.txt
fi

# Run the application
python3 project.py

# Keep terminal open if there was an error
if [ $? -ne 0 ]; then
    echo ""
    echo "Press any key to exit..."
    read -n 1
fi
