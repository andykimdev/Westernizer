# Westernizer
#### Description:

# Westernizer (OS)

Westernizer (OS) is a Python-based desktop utility designed to automate the preparation of Western blot documentation for research presentations and experimental recordkeeping. It combines data entry, image organization, and slide generation into a single, interactive pipeline. The tool outputs a structured PowerPoint presentation and a companion Excel file for experimental metadata.

Westernizer (OS) is ideal for researchers who frequently prepare Western blot figures and associated metadata for meetings, lab reports, or publications. By automating routine formatting and layout tasks, the tool saves time, ensures consistent presentation, and reduces human error in documentation.

## Architecture

The application follows an object-oriented design with clear separation of concerns:

- Config: Centralized configuration and constants
- FileManager: File and directory operations with cross-platform support
- ExcelHandler: Excel template creation and formatting
- PowerPointHandler: PowerPoint presentation generation
- UserInterface: User interaction via dialog boxes
- WesternBlotProcessor: Main orchestrator coordinating the workflow

## Features

- Automated Image Processing: Scans a folder of Western blot images and extracts image metadata to infer antibody names
- Excel Template Generation: Creates a formatted Excel spreadsheet with prefilled antibody names and placeholder columns for experimental data
- PowerPoint Generation: Builds a clean, slide-based summary with Western blot images, marker images, and condition labels
- Marker Matching: Matches Western blot images with marker images based on user input from the Excel sheet
- Condition Annotations: Places experimental condition labels as aligned text boxes with visual connectors
- Interactive Prompts: Uses dialog boxes to guide users through the workflow
- Cross-Platform Support: Works on macOS, Windows, and Linux
- Comprehensive Logging: Detailed logging for troubleshooting and debugging
- Error Handling: Robust error handling with user-friendly error messages
- Formatted Output: Professional Excel and PowerPoint outputs with consistent styling

---

## How It Works

1. The script begins by creating a directory structure with folders for inserting Western blot images (`Insert WB`), marker images (`Insert MARKER`), and for saving outputs (`Output Excel` and `Output PowerPoint`).
2. A GUI message prompts the user to place all Western blot images into the `Insert WB` folder.
3. The script scans the folder, removes any image with `'lad'` in the filename (usually ladder markers), and extracts the filenames (without extensions) to use as antibody names.
4. These names are used to auto-generate an Excel sheet (`WB Template.xlsx`) where users can fill in volumes, gel percentages, marker names, antibody catalog numbers, dilutions, and experimental conditions.
5. The Excel file is opened automatically for user input. After the user finishes and clicks "OK" in a pop-up, the script rereads the file.
6. The conditions column is extracted and used to annotate slides with text labels and lines.
7. A PowerPoint is generated:
   - The title slide contains the antibody names and the current date.
   - Each subsequent slide contains a Western blot image centered and scaled to fit.
   - If a matching marker image is found (based on Excel input), it is added to the same slide, usually aligned to the right or bottom.
   - On the second slide, condition labels are added in a structured and evenly spaced fashion for visual clarity.
   - Each slide also receives annotations like filenames and size markers (e.g., "kDa") near the image.

## Installation

### Option 1: Download Standalone Application (Recommended)

Download the pre-built executable for your operating system:

- macOS: Download Westernizer.app or Westernizer executable
- Windows: Download Westernizer.exe
- Linux: Download Westernizer executable

Simply double-click the application to run it. No Python installation required.

### Option 2: Quick Launch (Click to Run)

For users who have Python installed:

macOS:
- Double-click run_westernizer.command

Windows:
- Double-click run_westernizer.bat

The launcher will automatically install dependencies if needed and run the application.

### Option 3: Run from Source

If you prefer to run from command line:

Requirements:
- Python 3.7 or higher
- Required packages: PIL, openpyxl, python-pptx, pandas, tkinter

Install dependencies:
```bash
pip install -r requirements.txt
```

Run the program:
```bash
python3 project.py
```

## Building the Application

To create a standalone executable from source:

1. Install dependencies including PyInstaller:
```bash
pip install -r requirements.txt
```

2. Run the build script:

For macOS and Linux:
```bash
chmod +x build_app.sh
./build_app.sh
```

For Windows:
```bash
build_app.bat
```

3. The executable will be created in the dist/ directory:
   - macOS: dist/Westernizer.app (app bundle) or dist/Westernizer (executable)
   - Windows: dist/Westernizer.exe
   - Linux: dist/Westernizer

Alternative: Use the spec file directly:
```bash
pyinstaller Westernizer.spec
```

## Usage

1.	A pop-up will appear prompting you to place your Western blot images into the Insert WB directory. Supported formats include .tif, .jpg, .png, and .jpeg.

2.	After clicking OK, the script will:
    - Scan the Insert WB directory.
    - Ignore any image files containing 'lad' in the filename.
    - Use the remaining filenames (excluding extensions) as antibody names.
3.	An Excel file named WB Template.xlsx will be generated automatically in the Output Excel folder. Open it and fill in the following columns:
    - Volume (uL): Enter the sample volume used per lane.
    - Gel (%): Specify the gel concentration (e.g., 10, 12.5).
    - Marker: Provide the marker image filename (without file extension) corresponding to each blot.
    - 1′ Antibody Catalog #: Enter the catalog number of the primary antibody.
    - 1′ Antibody Dilution (1:x): Input the dilution ratio (e.g., 1:1000).
    - (Optional placeholder column): A spacer column is included but unused.
    - Conditions: Define experimental conditions for labeling (e.g., Control, KO, Drug A, etc.).
4.	After completing the Excel sheet, save it and click OK on the second pop-up window.
5.	The script will now:
    - Parse the filled Excel sheet.
    - Generate a dictionary linking antibody names to their marker image identifiers.
    - Extract and sanitize the list of experimental conditions.
    - Create a PowerPoint presentation that includes:
    - A title slide summarizing all antibody names and the current date.
    - One slide per Western blot image, centered and scaled.
    - A marker image placed in the lower-right corner (if matched).
    - A “kDa” size label and line annotation near the top left.
    - On the second slide, a row of condition labels with connector lines, evenly spaced and center-aligned.
    - A small header on each image slide showing the original filename.
6.	The generated .pptx file will be saved to the Output PowerPoint directory. A message will confirm completion, and the file will open automatically.
7.	The Excel and PowerPoint files are timestamped with the current date and time for traceability.

## Example Use Case
Imagine you performed five Western blot experiments probing different antibodies (e.g., GAPDH, beta-actin, pERK) and saved the images to Insert WB/. After filling in volumes and conditions in the Excel file, Westernizer (OS) will produce a polished PowerPoint presentation showing each blot with its label, size standard (if available), and clearly annotated condition groups. You can now use this in lab meetings or figure supplements with minimal editing.

## Code Structure

The refactored codebase includes:

- Type hints throughout for better code clarity
- Dataclasses for configuration and data management
- Pathlib for cross-platform path handling
- Comprehensive logging with configurable levels
- Modular classes with single responsibilities
- Error handling with user-friendly messages
- Subprocess-based file opening for security

## Configuration

All configuration constants are centralized in the Config class at the top of project.py. You can easily modify:

- Image dimensions and scaling
- Font sizes and styles
- Colors and highlighting
- Directory names
- Supported file extensions

## Logging

The application logs all operations to the console. Log messages include:

- Directory creation and file operations
- Image processing status
- Marker matching results
- Error conditions and warnings

Set the logging level in the logging.basicConfig call to control verbosity.
