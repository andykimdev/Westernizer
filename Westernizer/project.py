"""
Western Blot PowerPoint Generator

This application automates the creation of Western Blot presentation slides
by processing images and generating formatted PowerPoint presentations with
markers and annotations.
"""

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
import logging
import platform
import subprocess
import sys
import tkinter as tk
from tkinter import messagebox

from PIL import Image
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, PatternFill, Side
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Cm, Pt
import pandas as pd
import os

os.environ["TK_SILENCE_DEPRECATION"] = "1"

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


@dataclass
class Config:
    """Configuration constants for the application."""

    IMAGE_EXTENSIONS: List[str] = None
    SLIDE_WIDTH_CM: float = 33.87
    SLIDE_HEIGHT_CM: float = 19.05
    TARGET_IMAGE_HEIGHT_CM: float = 19.05
    MARKER_IMAGE_HEIGHT_CM: float = 8.61

    LABEL_TOP_SCALE: float = 15.0 * 0.7
    LINE_Y_OFFSET_SCALE: float = 0.1 * 0.7
    LINE_WIDTH_SCALE: float = 1.1 * 0.7
    LINE_SPACING_SCALE: float = 1.33 * 0.7
    LABEL_WIDTH_SCALE: float = 1.5 * 0.7
    LABEL_HEIGHT_SCALE: float = 0.3 * 0.7

    TITLE_FONT_SIZE: int = 32
    SUBTITLE_FONT_SIZE: int = 16
    CONDITION_FONT_SIZE: int = 6
    FONT_NAME: str = 'Arial'

    LINE_WIDTH_PT: int = 2
    COLUMN_WIDTH: int = 25

    HIGHLIGHT_COLOR: str = 'FFFF00'
    LINE_COLOR: Tuple[int, int, int] = (0, 0, 0)

    EXCLUDED_FILENAME_KEYWORD: str = 'lad'

    DIR_WB: str = 'Insert WB'
    DIR_MARKER: str = 'Insert MARKER'
    DIR_PPT_OUTPUT: str = 'Output PowerPoint'
    DIR_EXCEL_OUTPUT: str = 'Output Excel'

    def __post_init__(self):
        if self.IMAGE_EXTENSIONS is None:
            self.IMAGE_EXTENSIONS = ['.tif', '.jpg', '.png', '.jpeg']


@dataclass
class AntibodyData:
    """Container for antibody information from Excel."""
    antibody_names: List[str]
    volumes: List[any]
    gel_percentages: List[any]
    markers: List[any]
    catalog_numbers: List[any]
    dilutions: List[any]
    conditions: List[str]

    def create_protein_dict(self) -> Dict[str, str]:
        """Create a mapping of antibody names to marker names."""
        return {
            str(self.antibody_names[i]).strip().lower(): self._clean_marker(self.markers[i])
            for i in range(len(self.antibody_names))
        }

    @staticmethod
    def _clean_marker(val: any) -> str:
        """Clean and format marker values."""
        if pd.isna(val):
            return ""
        try:
            f = float(val)
            if f.is_integer():
                return str(int(f))
            return str(f)
        except (ValueError, TypeError):
            return str(val).strip()


class FileManager:
    """Handles file and directory operations."""

    def __init__(self, config: Config):
        self.config = config
        self.base_dir = self._get_base_directory()
        self.wb_dir = self.base_dir / config.DIR_WB
        self.marker_dir = self.base_dir / config.DIR_MARKER
        self.ppt_dir = self.base_dir / config.DIR_PPT_OUTPUT
        self.excel_dir = self.base_dir / config.DIR_EXCEL_OUTPUT

    @staticmethod
    def _get_base_directory() -> Path:
        """Determine the base directory for the application."""
        if getattr(sys, 'frozen', False):
            return Path(sys.executable).parent
        return Path(__file__).parent.absolute()

    def create_directories(self) -> None:
        """Create all necessary directories if they don't exist."""
        for directory in [self.wb_dir, self.marker_dir, self.ppt_dir, self.excel_dir]:
            directory.mkdir(parents=True, exist_ok=True)
            logger.info(f"Ensured directory exists: {directory}")

    def get_image_files(self) -> List[str]:
        """Get list of image files excluding those with the keyword."""
        image_files = [
            file.stem.lower()
            for file in self.wb_dir.iterdir()
            if file.suffix.lower() in self.config.IMAGE_EXTENSIONS
            and self.config.EXCLUDED_FILENAME_KEYWORD not in file.stem.lower()
        ]
        logger.info(f"Found {len(image_files)} image files")
        return image_files

    def has_images(self) -> bool:
        """Check if the WB directory contains any images."""
        return any(
            file.suffix.lower() in self.config.IMAGE_EXTENSIONS
            for file in self.wb_dir.iterdir()
        )

    def find_marker_image(self, marker_name: str) -> Optional[Path]:
        """Find the marker image file with any valid extension."""
        if not marker_name:
            return None

        for ext in self.config.IMAGE_EXTENSIONS:
            marker_path = self.marker_dir / f"{marker_name}{ext}"
            if marker_path.exists():
                return marker_path
        return None

    @staticmethod
    def open_file(file_path: Path) -> None:
        """Open a file using the system's default application (cross-platform)."""
        try:
            system = platform.system()
            if system == 'Darwin':
                subprocess.run(['open', str(file_path)], check=True)
            elif system == 'Windows':
                os.startfile(str(file_path))
            elif system == 'Linux':
                subprocess.run(['xdg-open', str(file_path)], check=True)
            else:
                logger.warning(f"Unsupported platform: {system}")
        except (subprocess.CalledProcessError, OSError) as e:
            logger.error(f"Failed to open file {file_path}: {e}")


class ExcelHandler:
    """Manages Excel workbook creation and formatting."""

    def __init__(self, config: Config):
        self.config = config

    def create_template(self, image_files: List[str], output_path: Path) -> None:
        """Create and format the Excel template."""
        n = len(image_files)
        data = {
            "Antibody Name": [name.upper() for name in image_files],
            "Volume (uL)": [""] * n,
            "Gel (%)": [""] * n,
            "Marker": [""] * n,
            "1' Antibody Catalog #": [""] * n,
            "1' Antibody Dilution (1 : x)": [""] * n,
            "": [""] * n,
            "Conditions": [""] * n
        }

        df = pd.DataFrame(data)
        df.to_excel(output_path, index=False)
        logger.info(f"Created Excel template at {output_path}")

        self._format_workbook(output_path)

    def _format_workbook(self, file_path: Path) -> None:
        """Apply formatting to the Excel workbook."""
        wb = load_workbook(file_path)
        ws = wb.active

        self._set_column_widths(ws)
        self._apply_highlights(ws)
        self._apply_borders(ws)
        self._apply_alignment(ws)

        wb.save(file_path)
        logger.info("Applied formatting to Excel workbook")

    def _set_column_widths(self, ws: Any) -> None:
        """Set column widths for all columns."""
        for col in ws.columns:
            col_letter = col[0].column_letter
            ws.column_dimensions[col_letter].width = self.config.COLUMN_WIDTH

    def _apply_highlights(self, ws: Any) -> None:
        """Apply highlighting to specific columns."""
        highlight = PatternFill(
            start_color=self.config.HIGHLIGHT_COLOR,
            end_color=self.config.HIGHLIGHT_COLOR,
            fill_type='solid'
        )

        for column in ['A', 'D', 'H']:
            for cell in ws[column]:
                cell.fill = highlight

    def _apply_borders(self, ws: Any) -> None:
        """Apply borders to all cells."""
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin_border

    def _apply_alignment(self, ws: Any) -> None:
        """Apply center alignment to all cells."""
        center_alignment = Alignment(horizontal='center', vertical='center')

        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = center_alignment

    def read_data(self, file_path: Path) -> AntibodyData:
        """Read and parse data from the Excel file."""
        df = pd.read_excel(file_path)

        conditions = df["Conditions"].dropna()
        if conditions.empty:
            raise ValueError("No conditions found in the Excel file.")

        conditions = conditions.astype(str).str.strip()
        conditions = conditions[conditions != ""].tolist()

        return AntibodyData(
            antibody_names=df["Antibody Name"].dropna().tolist(),
            volumes=df["Volume (uL)"].tolist(),
            gel_percentages=df["Gel (%)"].tolist(),
            markers=df["Marker"].tolist(),
            catalog_numbers=df["1' Antibody Catalog #"].tolist(),
            dilutions=df["1' Antibody Dilution (1 : x)"].tolist(),
            conditions=conditions
        )


class PowerPointHandler:
    """Manages PowerPoint presentation creation."""

    def __init__(self, config: Config, file_manager: FileManager):
        self.config = config
        self.file_manager = file_manager
        self.ppt = self._create_presentation()
        self.blank_layout = self.ppt.slide_layouts[6]
        self.first_data_slide: Optional[Any] = None

    def _create_presentation(self) -> Presentation:
        """Create a new presentation with custom dimensions."""
        ppt = Presentation()
        ppt.slide_width = Cm(self.config.SLIDE_WIDTH_CM)
        ppt.slide_height = Cm(self.config.SLIDE_HEIGHT_CM)
        return ppt

    def add_title_slide(self, protein_dict: Dict[str, str], date_str: str) -> None:
        """Add the title slide to the presentation."""
        slide = self.ppt.slides.add_slide(self.blank_layout)

        title_text = "WB Summary: " + ", ".join([k.upper() for k in protein_dict.keys()])
        self._add_centered_textbox(
            slide, Cm(0), Cm(5.7), Cm(33.87), Cm(5),
            title_text, self.config.TITLE_FONT_SIZE, bold=True
        )

        self._add_centered_textbox(
            slide, Cm(0), Cm(12), Cm(33.87), Cm(1),
            date_str, self.config.SUBTITLE_FONT_SIZE, bold=True
        )

        logger.info("Added title slide")

    def _add_centered_textbox(
        self, slide: Any, left, top, width, height,
        text: str, font_size: int, bold: bool = False
    ) -> None:
        """Add a centered textbox to a slide."""
        textbox = slide.shapes.add_textbox(left, top, width, height)
        text_frame = textbox.text_frame
        text_frame.text = text
        text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        text_frame.paragraphs[0].font.size = Pt(font_size)
        text_frame.paragraphs[0].font.bold = bold
        text_frame.paragraphs[0].font.name = self.config.FONT_NAME
        text_frame.word_wrap = True
        text_frame.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT

    def process_wb_images(
        self, protein_dict: Dict[str, str], conditions: List[str]
    ) -> None:
        """Process all Western Blot images and create slides."""
        for filename in sorted(self.file_manager.wb_dir.iterdir()):
            if filename.suffix.lower() not in self.config.IMAGE_EXTENSIONS:
                continue

            try:
                self._add_image_slide(filename, protein_dict, conditions)
            except Exception as e:
                logger.error(f"Error processing image {filename}: {e}")
                continue

    def _add_image_slide(
        self, image_path: Path, protein_dict: Dict[str, str], conditions: List[str]
    ) -> None:
        """Add a slide for a single WB image."""
        dimensions = self._get_image_dimensions(image_path)
        if not dimensions:
            return

        width, height = dimensions
        slide = self.ppt.slides.add_slide(self.blank_layout)

        left = (self.ppt.slide_width - width) / 2
        top = (self.ppt.slide_height - height) / 2
        slide.shapes.add_picture(str(image_path), left, top, width=width, height=height)

        self._add_marker_image(slide, image_path.name, protein_dict)

        if self.first_data_slide is None:
            self.first_data_slide = slide
            self._add_condition_labels(slide, conditions)

        self._add_slide_labels(slide, image_path.stem)

        logger.info(f"Added slide for image: {image_path.name}")

    def _get_image_dimensions(self, image_path: Path) -> Optional[Tuple[any, any]]:
        """Calculate image dimensions maintaining aspect ratio."""
        try:
            with Image.open(image_path) as img:
                width_px, height_px = img.size
        except Exception as e:
            logger.error(f"Could not open image {image_path}: {e}")
            return None

        aspect_ratio = width_px / height_px
        height_cm = self.config.TARGET_IMAGE_HEIGHT_CM
        width_cm = height_cm * aspect_ratio

        return Cm(width_cm), Cm(height_cm)

    def _add_marker_image(
        self, slide: Any, filename: str, protein_dict: Dict[str, str]
    ) -> None:
        """Add marker image to the slide if available."""
        marker_path = self._find_marker_for_image(filename, protein_dict)

        if not marker_path:
            logger.info(f"No marker found for {filename}")
            return

        try:
            with Image.open(marker_path) as marker_img:
                marker_width_px, marker_height_px = marker_img.size
        except Exception as e:
            logger.error(f"Could not open marker image {marker_path}: {e}")
            return

        marker_aspect_ratio = marker_width_px / marker_height_px
        marker_height_cm = self.config.MARKER_IMAGE_HEIGHT_CM
        marker_width_cm = marker_height_cm * marker_aspect_ratio

        marker_width = Cm(marker_width_cm)
        marker_height = Cm(marker_height_cm)

        left = self.ppt.slide_width - marker_width
        top = self.ppt.slide_height - marker_height
        slide.shapes.add_picture(str(marker_path), left, top, width=marker_width, height=marker_height)

        logger.info(f"Added marker image for {filename}")

    def _find_marker_for_image(
        self, filename: str, protein_dict: Dict[str, str]
    ) -> Optional[Path]:
        """Find the appropriate marker image for a WB image."""
        filename_lower = filename.lower()

        for antibody_name, marker_name in protein_dict.items():
            if antibody_name in filename_lower and marker_name:
                marker_path = self.file_manager.find_marker_image(marker_name)
                if marker_path:
                    return marker_path

        return None

    def _add_condition_labels(self, slide: Any, conditions: List[str]) -> None:
        """Add condition labels to the first data slide."""
        conditions_count = len(conditions)

        label_top = Cm(self.config.LABEL_TOP_SCALE)
        line_y = label_top - Cm(self.config.LINE_Y_OFFSET_SCALE)
        line_width = Cm(self.config.LINE_WIDTH_SCALE)
        line_spacing = Cm(self.config.LINE_SPACING_SCALE)
        label_width = Cm(self.config.LABEL_WIDTH_SCALE)
        label_height = Cm(self.config.LABEL_HEIGHT_SCALE)

        for i, condition in enumerate(conditions):
            x = Cm(16.935 - (conditions_count * line_spacing.cm / 2) + i * line_spacing.cm)

            self._add_condition_line(slide, x, line_y, line_width)
            self._add_condition_text(
                slide, x, label_top, line_width, label_width, label_height, condition
            )

    def _add_condition_line(self, slide: Any, x, y, width) -> None:
        """Add a condition marker line."""
        connector = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            begin_x=x,
            begin_y=y,
            end_x=x + width,
            end_y=y
        )
        line_format = connector.line
        line_format.width = Pt(self.config.LINE_WIDTH_PT)
        line_format.fill.solid()
        line_format.fill.fore_color.rgb = RGBColor(*self.config.LINE_COLOR)
        connector.shadow.inherit = False

    def _add_condition_text(
        self, slide: Any, x, label_top, line_width, label_width, label_height, condition
    ) -> None:
        """Add condition text label."""
        textbox = slide.shapes.add_textbox(
            x - (abs(line_width - label_width) / 2),
            label_top,
            label_width,
            label_height
        )
        text_frame = textbox.text_frame
        p = text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()

        if pd.notna(condition):
            text_val = str(condition)
            if text_val.endswith(".0"):
                text_val = text_val[:-2]
        else:
            text_val = ""

        run.text = text_val
        run.font.size = Pt(self.config.CONDITION_FONT_SIZE)
        text_frame.word_wrap = True
        text_frame.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT

    def _add_slide_labels(self, slide: Any, filename: str) -> None:
        """Add filename and kDa labels to the slide."""
        textbox = slide.shapes.add_textbox(Cm(0), Cm(0), Cm(24), Cm(2))
        textbox.text_frame.text = filename
        textbox.text_frame.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT

        kda_box = slide.shapes.add_textbox(Cm(0), Cm(10), Cm(3), Cm(1))
        kda_frame = kda_box.text_frame
        kda_frame.text = 'kDa'
        kda_frame.auto_size = MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT
        kda_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
        kda_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

        connector = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            begin_x=Cm(3),
            begin_y=Cm(10.5),
            end_x=Cm(4),
            end_y=Cm(10.5)
        )
        line_format = connector.line
        line_format.width = Pt(self.config.LINE_WIDTH_PT)
        line_format.fill.solid()
        line_format.fill.fore_color.rgb = RGBColor(*self.config.LINE_COLOR)
        connector.shadow.inherit = False

    def save(self, output_path: Path) -> None:
        """Save the presentation to a file."""
        self.ppt.save(str(output_path))
        logger.info(f"Saved presentation to {output_path}")


class UserInterface:
    """Handles user interaction through dialogs."""

    def __init__(self):
        self.root = tk.Tk()
        self.root.withdraw()

    def show_info(self, title: str, message: str) -> None:
        """Show an information dialog."""
        messagebox.showinfo(title, message)

    def show_error(self, title: str, message: str) -> None:
        """Show an error dialog."""
        messagebox.showerror(title, message)

    def cleanup(self) -> None:
        """Clean up UI resources."""
        try:
            self.root.destroy()
        except Exception:
            pass


class WesternBlotProcessor:
    """Main orchestrator for the Western Blot processing workflow."""

    def __init__(self):
        self.config = Config()
        self.file_manager = FileManager(self.config)
        self.excel_handler = ExcelHandler(self.config)
        self.ui = UserInterface()

        self.current_datetime = datetime.now().strftime('%y%m%d %H:%M')
        self.current_date = datetime.now().strftime('%y.%m.%d')

        self.excel_path = (
            self.file_manager.excel_dir / f'{self.current_datetime} WB Template.xlsx'
        )
        self.ppt_path = (
            self.file_manager.ppt_dir / f'{self.current_datetime} SUM.pptx'
        )

    def run(self) -> None:
        """Execute the complete workflow."""
        try:
            self._setup()
            self._prepare_excel_template()
            antibody_data = self._get_user_input()
            self._create_presentation(antibody_data)
            self._finalize()
        except Exception as e:
            logger.error(f"Error during processing: {e}")
            self.ui.show_error("Error", f"An error occurred: {e}")
            sys.exit(1)
        finally:
            self.ui.cleanup()

    def _setup(self) -> None:
        """Setup directories and initial checks."""
        self.file_manager.create_directories()

        self.ui.show_info(
            "Insert WB Images",
            'Place Western Blot images in "Insert WB" and click OK when done.'
        )

        if not self.file_manager.has_images():
            error_msg = (
                f"No images found in '{self.file_manager.wb_dir}'. "
                f"Please add images with extensions {self.config.IMAGE_EXTENSIONS}"
            )
            logger.error(error_msg)
            self.ui.show_error("No Images Found", error_msg)
            sys.exit(1)

    def _prepare_excel_template(self) -> List[str]:
        """Create and prepare the Excel template."""
        image_files = self.file_manager.get_image_files()

        if not image_files:
            error_msg = "No valid image files found after filtering."
            logger.error(error_msg)
            self.ui.show_error("No Images", error_msg)
            sys.exit(1)

        self.excel_handler.create_template(image_files, self.excel_path)
        FileManager.open_file(self.excel_path)

        return image_files

    def _get_user_input(self) -> AntibodyData:
        """Get user input from the Excel file."""
        self.ui.show_info(
            "Fill Excel",
            "Fill out 'WB Template.xlsx' and SAVE it. Click OK when done."
        )

        try:
            antibody_data = self.excel_handler.read_data(self.excel_path)
            protein_dict = antibody_data.create_protein_dict()

            logger.info("Antibody data loaded:")
            for antibody_name in antibody_data.antibody_names:
                logger.info(f"  - {antibody_name}")

            logger.info("Protein-to-marker mapping:")
            for key, value in protein_dict.items():
                logger.info(f"  {key}: {value}")

            return antibody_data

        except Exception as e:
            error_msg = f"Error reading Excel file: {e}"
            logger.error(error_msg)
            self.ui.show_error("Excel Error", error_msg)
            sys.exit(1)

    def _create_presentation(self, antibody_data: AntibodyData) -> None:
        """Create the PowerPoint presentation."""
        ppt_handler = PowerPointHandler(self.config, self.file_manager)
        protein_dict = antibody_data.create_protein_dict()

        ppt_handler.add_title_slide(protein_dict, self.current_date)
        ppt_handler.process_wb_images(protein_dict, antibody_data.conditions)
        ppt_handler.save(self.ppt_path)

    def _finalize(self) -> None:
        """Finalize and open the presentation."""
        self.ui.show_info(
            "Opening Completed PPT",
            'Presentation is completed and saved in "Output PPT".'
        )
        FileManager.open_file(self.ppt_path)


def main() -> None:
    """Application entry point."""
    processor = WesternBlotProcessor()
    processor.run()


if __name__ == "__main__":
    main()
