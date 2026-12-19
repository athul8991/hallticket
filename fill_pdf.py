"""Automated Hall Ticket Generator.

Reads student records from an Excel workbook and prints the values onto a copy
of the original ``front.pdf`` template.  The template itself is never altered:
every generated ticket is a clone of the original front page with a transparent
text overlay merged on top of it, followed by the static ``back.pdf`` page when
one is provided.

The application can be used from the command line (default) or with a small
Tkinter desktop GUI (``python fill_pdf.py --gui``).

Tested with Python 3.13, pandas 2.x, openpyxl 3.x, pypdf 7.x and reportlab 4+/5.x.
"""

from __future__ import annotations

import argparse
import os
import queue
import re
import subprocess
import sys
import threading
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import Callable, Optional

import pandas as pd
from pypdf import PdfReader, PdfWriter, Transformation
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from datetime import date, datetime

# ============================================================================
# CONFIGURATION
# ============================================================================

BASE_DIR = Path(__file__).resolve().parent

# Copies of the final A4 templates supplied by the user.  Each is already a
# full two-panel portrait sheet: page 1 holds two ticket panels, page 2 holds
# the matching back instructions.  The originals are left untouched.
DEFAULT_PDF = BASE_DIR / "front_template.pdf"
DEFAULT_BACK = BASE_DIR / "back_template.pdf"
DEFAULT_EXCEL = BASE_DIR / "data.xlsx"
DEFAULT_OUTPUT = BASE_DIR / "output"

# The pair templates are the final A4 sheets, used directly as backgrounds.
DEFAULT_PAIR_FRONT = DEFAULT_PDF
DEFAULT_PAIR_BACK = DEFAULT_BACK

# Legacy one-student-per-PDF mode uses the original single-panel templates.
SINGLE_PDF = BASE_DIR / "front_single.pdf"
SINGLE_BACK = BASE_DIR / "back_single.pdf"

# Date shown by default in the GUI/CLI and used as the PDF date format.
DATE_FORMAT = "%d-%m-%Y"

# Organiser is fixed in code; it is never requested in the GUI or CLI.
ORGANISER_NAME = "JESSIN JS"


def today_text() -> str:
    """Return today's date in the format printed on the hall ticket."""
    return date.today().strftime(DATE_FORMAT)


# Excel column names that must be present (order is used for error messages).
REQUIRED_COLUMNS = (
    "Name",
    "School Name",
    "Hall Ticket No",
    "School Code",
    "Participation Category",
    "Category Code",
    "Group Code",
    "In-charge Name",
)

# Optional extra rows in the newer reference template.  "Call" is accepted as
# an alias for "Class" so either header name works in the Excel sheet.  A Date
# column, when present, is only a fallback for callers that do not pass a date.
OPTIONAL_COLUMNS = ("Class", "Call", "Date")

ROMAN = {
    1: "I",
    2: "II",
    3: "III",
    4: "IV",
    5: "V",
    6: "VI",
    7: "VII",
    8: "VIII",
    9: "IX",
    10: "X",
}


def display_text(value: object) -> str:
    """Text shown on the PDF; empty/missing values become 'NA'."""
    text = clean_text(value)
    return text if text else "NA"


@dataclass(frozen=True)
class FieldConfig:
    """Where one Excel value is written on the PDF page.

    Coordinates are PDF points with the origin at the bottom-left corner
    (the same coordinate system used by reportlab).  ``y`` is the text
    *baseline*.  It is set about 6 pt above the printed dotted placeholder
    line so the value appears neatly above the line instead of on top of it.
    """

    column: str
    x: float
    y: float
    max_width: float
    font_size: float = 10.0
    min_font_size: float = 5.0
   

# ----------------------------------------------------------------------------
# CENTRAL FIELD POSITION TABLE
#
# Measured from the final A4 templates supplied by the user.  Unlike the old
# single-panel design, every value field in the new design starts at its own
# dotted line around x = 375-380 pt (a uniform left alignment), so the old
# per-field x offsets (340, 311, ...) leave the text far to the left of the
# blank.  ``x`` is just before the first dot and ``max_width`` ends before the
# last dot.  ``y`` keeps the text baseline just above the dotted line.
#
# Change only this table if the template layout ever changes.
# ----------------------------------------------------------------------------
FIELDS: tuple[FieldConfig, ...] = (
    FieldConfig("Name",                 377.5, 294.1, 180.0),
    FieldConfig("School Name",          378.0, 273.9, 183.5),
    FieldConfig("Hall Ticket No",       378.5, 253.8, 179.0),
    FieldConfig("School Code",          378.5, 233.7, 179.0),
    FieldConfig("Date",                 378.5, 213.1, 179.0),
    FieldConfig("Participation Category", 379.0, 169.0, 178.5),
    FieldConfig("Category Code",        378.5, 148.9, 179.0),
    FieldConfig("Group Code",           376.5, 128.8, 166.0),
    FieldConfig("Class",                376.5, 107.6, 166.0),
    FieldConfig("In-charge Name",       318.5,  66.5,  95.0),
    FieldConfig("Organiser Name",       487.5,  66.5,  80.0),
)

# Font selection: Arial Bold is required for the hall-ticket values.  Other
# bold Windows fonts and regular Arial are fallbacks, followed by reportlab's
# bundled Vera font.  Using TrueType keeps accented characters working.
FONT_CANDIDATES = (
    Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "arialbd.ttf",
    Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "seguisb.ttf",
    Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "calibrib.ttf",
    Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "arial.ttf",
    Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "segoeui.ttf",
    Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "calibri.ttf",
)
FONT_NAME = "HallTicketUnicodeFont"


# ============================================================================
# EXCEPTIONS
# ============================================================================

class TemplateError(Exception):
    """The PDF template is missing, unreadable or invalid."""


class DataError(Exception):
    """The Excel workbook is missing, unreadable or malformed."""


class GenerationError(Exception):
    """A hall ticket could not be written."""


# ============================================================================
# RESULT OBJECT
# ============================================================================

@dataclass
class Summary:
    total: int = 0                 # records found in the spreadsheet
    eligible: int = 0              # records that passed validation
    generated: int = 0
    errors: list[str] = field(default_factory=list)
    files: list[Path] = field(default_factory=list)

    @property
    def error_count(self) -> int:
        return len(self.errors)


# Progress callback: (current, total, message, succeeded)
ProgressCallback = Optional[Callable[[int, int, str, bool], None]]


# ============================================================================
# SMALL HELPERS
# ============================================================================

def clean_text(value: object) -> str:
    """Convert any Excel cell value to a single-line, displayable string."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    text = str(value)
    text = text.replace("\r", " ").replace("\n", " ").replace("\t", " ")
    return re.sub(r"\s+", " ", text).strip()


_INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def safe_filename(value: object, fallback: str = "Student") -> str:
    """Return a Windows-safe filename fragment (no extension)."""
    text = _INVALID_FILENAME_CHARS.sub("_", clean_text(value))
    text = text.strip(" .")
    if not text:
        text = fallback
    if text.upper() in _RESERVED_NAMES:
        text = "_" + text
    # Leave room for the ticket number, separator and ".pdf".
    return text[:120]


def unique_path(path: Path) -> Path:
    """Return a path that does not exist yet, adding _1, _2, ... if needed."""
    if not path.exists():
        return path
    for number in range(1, 100000):
        candidate = path.with_name(f"{path.stem}_{number}{path.suffix}")
        if not candidate.exists():
            return candidate
    raise GenerationError(f"Cannot find a free filename for {path.name}")


def register_font() -> str:
    """Register one Unicode font with reportlab and return its family name."""
    if FONT_NAME in pdfmetrics.getRegisteredFontNames():
        return FONT_NAME

    for candidate in FONT_CANDIDATES:
        try:
            if candidate.is_file():
                pdfmetrics.registerFont(TTFont(FONT_NAME, str(candidate)))
                return FONT_NAME
        except Exception:
            continue

    # Portable fallback shipped with reportlab.
    try:
        import reportlab
        vera = Path(reportlab.__file__).resolve().parent / "fonts" / "Vera.ttf"
        if vera.is_file():
            pdfmetrics.registerFont(TTFont(FONT_NAME, str(vera)))
            return FONT_NAME
    except Exception:
        pass

    return "Helvetica"


def load_image_page_size(image_path: str | os.PathLike) -> tuple[float, float]:
    """Return an image's size in PDF points, using its DPI when available."""
    path = Path(image_path)
    if not path.exists():
        raise TemplateError(f"Image not found: {path}")
    if not path.is_file():
        raise TemplateError(f"Image is not a file: {path}")

    try:
        from PIL import Image
    except ImportError as exc:
        raise TemplateError(
            "Pillow is required to use JPG/PNG ticket sheets."
        ) from exc

    try:
        with Image.open(path) as image:
            width_px, height_px = image.size
            dpi = image.info.get("dpi") or (300, 300)
            dpi_x = float(dpi[0]) if dpi[0] else 300.0
            dpi_y = float(dpi[1]) if dpi[1] else 300.0
            if dpi_x <= 0 or dpi_y <= 0:
                dpi_x = dpi_y = 300.0
            return width_px * 72.0 / dpi_x, height_px * 72.0 / dpi_y
    except Exception as exc:
        raise TemplateError(
            f"Could not read image '{path.name}': {exc}"
        ) from exc


def image_to_pdf(
    image_path: str | os.PathLike, page_width: float, page_height: float
) -> BytesIO:
    """Render an image as a single PDF page of the requested size."""
    buffer = BytesIO()
    pdf = canvas.Canvas(
        buffer, pagesize=(page_width, page_height), pageCompression=1
    )
    try:
        pdf.drawImage(
            str(image_path), 0, 0, width=page_width, height=page_height
        )
    except Exception as exc:
        raise TemplateError(
            f"Could not place image '{Path(image_path).name}' on a PDF page: {exc}"
        ) from exc
    pdf.save()
    buffer.seek(0)
    return buffer


def template_dimensions(path: str | os.PathLike) -> tuple[float, float]:
    """Return a template's (width, height) for either a PDF or an image."""
    source = Path(path)
    if source.suffix.lower() == ".pdf":
        return load_template(source)
    return load_image_page_size(source)


def template_is_full_sheet(path: str | os.PathLike) -> bool:
    """True when a template is already a full two-panel portrait sheet."""
    width, height = template_dimensions(path)
    return height > width


def pair_sheet_dimensions(path: str | os.PathLike) -> tuple[float, float, float]:
    """Return (sheet_width, sheet_height, panel_height) for a pair template."""
    width, height = template_dimensions(path)
    if height > width:
        # Final A4 template: both panels are already on one page.
        return width, height, height / 2.0
    # Older single-panel template: two copies are stacked to make a sheet.
    return width, height * 2.0, height


def pair_sheet_background(
    path: str | os.PathLike,
    sheet_width: float,
    sheet_height: float,
    panel_height: float,
) -> BytesIO:
    """Build page 1 from the supplied front template."""
    source = Path(path)
    if source.suffix.lower() != ".pdf":
        return image_to_pdf(source, sheet_width, sheet_height)

    if template_is_full_sheet(source):
        # Already a complete two-panel A4 page: use it unchanged.
        writer = PdfWriter(clone_from=str(source))
    else:
        writer = PdfWriter()
        sheet = writer.add_blank_page(width=sheet_width, height=sheet_height)
        for y_offset in (panel_height, 0.0):
            # merge_transformed_page applies the offset while merging.
            # add_transformation() + merge_page() silently loses the first
            # copy in pypdf 7.x when both come from the same source file.
            source_writer = PdfWriter(clone_from=str(source))
            sheet.merge_transformed_page(
                source_writer.pages[0],
                Transformation().translate(0, y_offset),
                over=True,
                expand=False,
            )

    buffer = BytesIO()
    writer.write(buffer)
    buffer.seek(0)
    return buffer


def add_back_sheet(
    writer: PdfWriter,
    back_path: str | os.PathLike | None,
    sheet_width: float,
    sheet_height: float,
    panel_height: float,
) -> None:
    """Append page 2 from the supplied back template."""
    if back_path is None or not str(back_path).strip():
        return

    source = Path(back_path)
    if not source.exists():
        if source == DEFAULT_PAIR_BACK:
            return
        raise TemplateError(f"Back template not found: {source}")
    if not source.is_file():
        raise TemplateError(f"Back template is not a file: {source}")

    if source.suffix.lower() != ".pdf":
        back_pdf = image_to_pdf(source, sheet_width, sheet_height)
        writer.add_page(PdfReader(back_pdf).pages[0])
        return

    if template_is_full_sheet(source):
        source_writer = PdfWriter(clone_from=str(source))
        writer.add_page(source_writer.pages[0])
        return

    sheet = writer.add_blank_page(width=sheet_width, height=sheet_height)
    for y_offset in (panel_height, 0.0):
        source_writer = PdfWriter(clone_from=str(source))
        sheet.merge_transformed_page(
            source_writer.pages[0],
            Transformation().translate(0, y_offset),
            over=True,
            expand=False,
        )


# ============================================================================
# INPUT VALIDATION
# ============================================================================

def load_template(pdf_path: str | os.PathLike) -> tuple[float, float]:
    """Validate the template and return (page_width, page_height)."""
    path = Path(pdf_path)
    if not path.exists():
        raise TemplateError(f"PDF template not found: {path}")
    if not path.is_file():
        raise TemplateError(f"PDF template is not a file: {path}")

    try:
        reader = PdfReader(str(path))
        if len(reader.pages) == 0:
            raise TemplateError("The PDF template has no pages.")

        page = reader.pages[0]
        width = float(page.mediabox.width)
        height = float(page.mediabox.height)
        if width <= 0 or height <= 0:
            raise TemplateError("The PDF template has invalid page dimensions.")
        return width, height
    except TemplateError:
        raise
    except Exception as exc:
        raise TemplateError(
            f"Could not read PDF template '{path.name}': {exc}"
        ) from exc


def resolve_back_pdf(back_pdf: str | os.PathLike | None) -> Optional[Path]:
    """Return a usable back-page PDF path, or None when no back page is wanted."""
    if back_pdf is None:
        return None

    raw = str(back_pdf).strip()
    if not raw:
        return None

    path = Path(raw)
    if not path.exists():
        if path == DEFAULT_BACK:
            # The default back page is optional; front-only generation still works.
            return None
        raise TemplateError(f"Back-page PDF not found: {path}")
    if not path.is_file():
        raise TemplateError(f"Back-page PDF is not a file: {path}")

    try:
        reader = PdfReader(str(path))
        if len(reader.pages) == 0:
            raise TemplateError("The back-page PDF has no pages.")
    except TemplateError:
        raise
    except Exception as exc:
        raise TemplateError(
            f"Could not read back-page PDF '{path.name}': {exc}"
        ) from exc

    return path


def _normalised_columns(df: pd.DataFrame) -> dict[str, object]:
    result: dict[str, object] = {}
    for column in df.columns:
        key = re.sub(r"\s+", " ", str(column)).strip().casefold()
        result[key] = column
    return result


def _resolve_column(columns: dict[str, object], wanted: str) -> object | None:
    """Find a column by name, ignoring case, extra spaces and dash/underscore."""
    if wanted.casefold() in columns:
        return columns[wanted.casefold()]

    def canonical(value: str) -> str:
        value = value.replace("-", " ").replace("_", " ")
        return re.sub(r"\s+", " ", value).strip()

    target = canonical(wanted.casefold())
    for key, original in columns.items():
        if canonical(key) == target:
            return original
    return None


def load_students(excel_path: str | os.PathLike) -> list[dict[str, object]]:
    """Read the workbook and return one cleaned dictionary per row."""
    path = Path(excel_path)
    if not path.exists():
        raise DataError(f"Excel file not found: {path}")
    if not path.is_file():
        raise DataError(f"Excel file is not a file: {path}")

    try:
        df = pd.read_excel(path, engine="openpyxl")
    except ImportError as exc:
        raise DataError(
            "The 'openpyxl' package is required to read .xlsx files."
        ) from exc
    except Exception as exc:
        raise DataError(
            f"Could not read Excel file '{path.name}' "
            f"(it may be corrupt or not a valid workbook): {exc}"
        ) from exc

    if df.empty:
        raise DataError("The Excel file contains no student records.")

    columns = _normalised_columns(df)
    resolved: dict[str, object] = {}
    missing: list[str] = []
    for name in (*REQUIRED_COLUMNS, *OPTIONAL_COLUMNS):
        actual = _resolve_column(columns, name)
        if actual is None:
            if name in REQUIRED_COLUMNS:
                missing.append(name)
        else:
            resolved[name] = actual

    if missing:
        raise DataError(
            "Missing required Excel column(s): " + ", ".join(missing)
        )

    records: list[dict[str, object]] = []
    for excel_row, (_, row) in enumerate(df.iterrows(), start=2):
        record: dict[str, object] = {"_row": excel_row}
        for name in (*REQUIRED_COLUMNS, *OPTIONAL_COLUMNS):
            actual = resolved.get(name)
            record[name] = clean_text(row[actual]) if actual is not None else "NA"
        # Treat a "Call" column as an alias for the extra "Class" row.
        if not record["Class"] and record["Call"]:
            record["Class"] = record["Call"]
        records.append(record)
    return records


def validate_records(
    records: list[dict[str, object]],
) -> tuple[list[dict[str, object]], list[str]]:
    """Skip rows without a name/ticket number and duplicate ticket numbers."""
    valid: list[dict[str, object]] = []
    errors: list[str] = []
    seen: dict[str, int] = {}

    for record in records:
        row = record["_row"]
        name = clean_text(record.get("Name"))
        ticket = clean_text(record.get("Hall Ticket No"))

        if not name:
            errors.append(f"Row {row}: missing student name - skipped.")
            continue
        if not ticket:
            errors.append(
                f"Row {row} ({name}): missing hall ticket number - skipped."
            )
            continue

        key = ticket.casefold()
        if key in seen:
            errors.append(
                f"Row {row} ({name}): duplicate hall ticket number "
                f"'{ticket}' (already used in row {seen[key]}) - skipped."
            )
            continue

        seen[key] = row
        valid.append(record)

    return valid, errors

# inch_name = input('enter a incharge name : ')
# ============================================================================
# PDF OVERLAY AND MERGING
# ============================================================================

def fit_text(text: str, config: FieldConfig) -> tuple[str, float]:
    """Shrink (and, as a last resort, truncate) text to fit the field."""
    font = register_font()
    size = config.font_size

    while (
        size > config.min_font_size
        and pdfmetrics.stringWidth(text, font, size) > config.max_width
    ):
        size = round(size - 0.25, 2)

    if pdfmetrics.stringWidth(text, font, size) <= config.max_width:
        return text, size

    # Still too wide at the minimum size: truncate with an ellipsis.
    shortened = text
    while shortened and pdfmetrics.stringWidth(
        shortened + "...", font, size
    ) > config.max_width:
        shortened = shortened[:-1]
    shortened = shortened.rstrip()
    return (shortened + "..." if shortened else ""), size


def create_overlay(
    record: dict[str, object],
    page_width: float,
    page_height: float,
    date_text: str | None = None,
    y_offset: float = 0.0,
) -> BytesIO:
    """Build a one-page transparent PDF containing only the student values."""
    font = register_font()
    buffer = BytesIO()
    pdf = canvas.Canvas(
        buffer, pagesize=(page_width, page_height), pageCompression=1
    )
    # The date is supplied by the GUI/CLI; PDF generation never reads the
    # system clock for this field.  An empty value is rendered as "NA" below.
    if date_text is not None:
        record["Date"] = clean_text(date_text)

    # Organiser name is hardcoded in the application, not read from Excel,
    # the GUI, or command-line arguments.
    record["Organiser Name"] = ORGANISER_NAME

    class_value = clean_text(record.get("Class"))
    if class_value:
        try:
            class_num = int(float(class_value))
        except ValueError:
            class_num = None
            
        if class_num in ROMAN:
            record["Class"] = ROMAN[class_num]
            if 1 <= class_num <= 3:
                cat_gp_code = generate_category_code(category=record['Participation Category'],cl_no=1)
                # print(cat_gp_code)
                record["Group Code"] = cat_gp_code.get('gp_code')
                record['Category Code'] = cat_gp_code.get('cat_code')
                record['Hall Ticket No'] = cat_gp_code.get('htNo')
                
                # record[]
            elif 4 <= class_num <= 6:
                cat_gp_code = generate_category_code(category=record['Participation Category'],cl_no=2)
                # print(cat_gp_code)
                record["Group Code"] = cat_gp_code.get('gp_code')
                record['Category Code'] = cat_gp_code.get('cat_code')
                record['Hall Ticket No'] = cat_gp_code.get('htNo')
            elif 7 <= class_num <= 8:
                cat_gp_code = generate_category_code(category=record['Participation Category'],cl_no=3)
                # print(cat_gp_code)
                record["Group Code"] = cat_gp_code.get('gp_code')
                record['Category Code'] = cat_gp_code.get('cat_code')
                record['Hall Ticket No'] = cat_gp_code.get('htNo')
            elif 9 <= class_num <= 10:
                cat_gp_code = generate_category_code(category=record['Participation Category'],cl_no=4)
                # print(cat_gp_code)
                record["Group Code"] = cat_gp_code.get('gp_code')
                record['Category Code'] = cat_gp_code.get('cat_code')
                record['Hall Ticket No'] = cat_gp_code.get('htNo')
        else:
            record["Class"] = class_value
    for config in FIELDS:
        text = display_text(record.get(config.column))
        text, size = fit_text(text, config)
        if not text:
            continue

        # The dotted placeholder line stays fully visible; the value is
        # printed just above it.  No background patch is needed.
        pdf.setFillColorRGB(0, 0, 0)
        pdf.setFont(font, size)
        pdf.drawString(config.x, config.y + y_offset, text)

    pdf.save()
    buffer.seek(0)
    return buffer


def open_data(cat):
    """Read/update the hall-ticket counter file safely.

    The file lives in the current working directory (same as before).  Blank
    or malformed lines are ignored so a trailing newline does not break
    generation.
    """
    data = {"AT": 0, "HW": 0, "EW": 0, "PT": 0}
    data_path = Path("data.txt")
    if data_path.exists():
        with open(data_path, "r", encoding="utf-8") as file:
            for line in file:
                line = line.strip()
                if not line or "=" not in line:
                    continue
                key, value = line.split("=", 1)
                key = key.strip().upper()
                value = value.strip()
                if key in data:
                    try:
                        data[key] = int(value)
                    except ValueError:
                        data[key] = 0

    match cat:
        case "AT":
            data["AT"] = data["AT"] + 1
            ht_no = generate_ht_no("AT", data["AT"])
        case "HW":
            data["HW"] = data["HW"] + 1
            ht_no = generate_ht_no("HW", data["HW"])
        case "EW":
            data["EW"] = data["EW"] + 1
            ht_no = generate_ht_no("EW", data["EW"])
        case "PT":
            data["PT"] = data["PT"] + 1
            ht_no = generate_ht_no("PT", data["PT"])
        case _:
            ht_no = "NA"

    save_data(data=data)
    return ht_no


def save_data(data):
    with open("data.txt", "w", encoding="utf-8") as file:
        for key in ("AT", "HW", "EW", "PT"):
            file.write(f"{key} = {int(data.get(key, 0))}\n")

def generate_ht_no (cat,no):
    year = datetime.now().year
    if no<=9:
        return f'{cat}{year}000{no}'
    elif no<=99:
        return f'{cat}{year}00{no}'
    elif no<=999:
       return f'{cat}{year}0{no}'
    elif no<=9999:
        return f'{cat}{year}{no}'
    else :
        return 'xx'
# hw_code = 
def generate_category_code (category,cl_no):
    match category:
        case 'Drawing':
            cat_code = 'AT26'
            gp_code  =generate_group_code(clNo=cl_no,cat='AT')
            htno = open_data(cat='AT') 
            # print(f"file data : {file_data}")
            return {'gp_code' : gp_code, 'cat_code' :cat_code,'htNo':htno}
            
        case 'Poetry' :
            cat_code = 'PT26'
            gp_code = generate_group_code(clNo=cl_no,cat='PT')
            htno = open_data(cat='PT') 
            # print(f"file data : {file_data}")
            return {'gp_code' : gp_code, 'cat_code' :cat_code,'htNo':htno}
        case 'Handwriting':
            cat_code = 'HW26'
            gp_code = generate_group_code(clNo=cl_no,cat='HW')
            htno = open_data(cat='HW') 
            # print(f"file data : {file_data}")
            return {'gp_code' : gp_code, 'cat_code':cat_code,'htNo':htno}
        case 'Essay Writing' :
            cat_code = 'EW26'
            gp_code = generate_group_code(clNo=cl_no,cat='EW')
            htno = open_data(cat='EW') 
            # print(f"file data : {file_data}")
            return {'gp_code' :gp_code, 'cat_code':cat_code,'htNo':htno}

def generate_group_code (clNo,cat):
        return str(cat)+'26G'+str(clNo)
# def generate_hall_ticket (cat):


def generate_ticket(
    record: dict[str, object],
    pdf_path: str | os.PathLike,
    output_dir: Path,
    page_width: float,
    page_height: float,
    back_pdf_path: str | os.PathLike | None = None,
    date_text: str | None = None,
) -> Path:
    """Create one merged hall ticket PDF and return its path."""
    overlay = create_overlay(record, page_width, page_height, date_text=date_text)

    # clone_from copies every page, image, logo and background from the
    # original file.  This is the pypdf 7.x compatible replacement for the
    # deprecated reader/writer page-copy pattern.
    writer = PdfWriter(clone_from=str(pdf_path))
    overlay_page = PdfReader(overlay).pages[0]
    writer.pages[0].merge_page(overlay_page, over=True, expand=False)

    if back_pdf_path:
        writer.append(str(back_pdf_path))

    ticket_no = safe_filename(record.get("Hall Ticket No"), "STUDENT")
    school_name = safe_filename(record.get("School Name"))
    student_name = safe_filename(record.get("Name"))
    filename = f"{ticket_no}_{student_name}_{school_name}.pdf"
    output_path = unique_path(output_dir / filename)

    try:
        with open(output_path, "wb") as handle:
            writer.write(handle)
    except Exception as exc:
        raise GenerationError(f"Could not save '{output_path.name}': {exc}") from exc

    return output_path


def _pair_filename(records: list[dict[str, object]]) -> str:
    """Build a readable filename for a two-student sheet."""
    parts: list[str] = []
    for record in records:
        parts.append(safe_filename(record.get("Hall Ticket No"), "STUDENT"))
        parts.append(safe_filename(record.get("Name")))
    return "_".join(parts)[:180] + ".pdf"


def generate_pair_ticket(
    records: list[dict[str, object]],
    front_template: str | os.PathLike,
    back_template: str | os.PathLike | None,
    output_dir: Path,
    date_text: str | None = None,
) -> Path:
    """Create one A4 PDF: two students on page 1 and the back side on page 2."""
    if not records or len(records) > 2:
        raise GenerationError("A two-person ticket needs one or two students.")

    sheet_width, sheet_height, panel_height = pair_sheet_dimensions(front_template)
    front_pdf = pair_sheet_background(
        front_template, sheet_width, sheet_height, panel_height
    )
    writer = PdfWriter()
    writer.add_page(PdfReader(front_pdf).pages[0])

    # Top panel first, bottom panel second.
    for index, record in enumerate(records):
        y_offset = panel_height if index == 0 else 0.0
        overlay = create_overlay(
            record,
            sheet_width,
            sheet_height,
            date_text=date_text,
            y_offset=y_offset,
        )
        writer.pages[0].merge_page(
            PdfReader(overlay).pages[0], over=True, expand=False
        )

    add_back_sheet(
        writer, back_template, sheet_width, sheet_height, panel_height
    )

    output_path = unique_path(output_dir / _pair_filename(records))
    try:
        with open(output_path, "wb") as handle:
            writer.write(handle)
    except Exception as exc:
        raise GenerationError(
            f"Could not save '{output_path.name}': {exc}"
        ) from exc

    return output_path


# ============================================================================
# BATCH GENERATION
# ============================================================================

def generate_all(
    pdf_path: str | os.PathLike,
    excel_path: str | os.PathLike,
    output_dir: str | os.PathLike,
    progress: ProgressCallback = None,
    back_pdf: str | os.PathLike | None = None,
    incharge_name: str | None = None,
    date_text: str | None = None,
    single: bool = False,
    pair_front: str | os.PathLike = DEFAULT_PAIR_FRONT,
    pair_back: str | os.PathLike | None = DEFAULT_PAIR_BACK,
) -> Summary:
    """Generate tickets: two students per A4 page by default, or one per PDF."""
    records = load_students(excel_path)
    valid, errors = validate_records(records)

    # GUI/CLI can override these common fields for all tickets.
    incharge_override = clean_text(incharge_name)
    date_override = clean_text(date_text) if date_text is not None else None
    for record in valid:
        if incharge_override:
            record["In-charge Name"] = incharge_override
        if date_override is not None:
            record["Date"] = date_override

    output = Path(output_dir)
    try:
        output.mkdir(parents=True, exist_ok=True)
    except Exception as exc:
        raise GenerationError(
            f"Could not create output folder '{output}': {exc}"
        ) from exc

    summary = Summary(total=len(records), eligible=len(valid), errors=errors)

    if single:
        # The pair templates are full A4 sheets with two panels already,
        # so single-ticket mode must use the original single-panel templates.
        single_front = SINGLE_PDF if Path(pdf_path) == DEFAULT_PDF else pdf_path
        single_back = SINGLE_BACK if Path(back_pdf or "") == DEFAULT_BACK else back_pdf
        page_width, page_height = load_template(single_front)
        back_path = resolve_back_pdf(single_back)
        count = len(valid)

        for index, record in enumerate(valid, start=1):
            try:
                path = generate_ticket(
                    record,
                    single_front,
                    output,
                    page_width,
                    page_height,
                    back_pdf_path=back_path,
                    date_text=date_text,
                )
                summary.generated += 1
                summary.files.append(path)
                message = f"[{index}/{count}] Generated: {path.name}"
                succeeded = True
            except Exception as exc:
                message = (
                    f"[{index}/{count}] Row {record['_row']} "
                    f"({record.get('Name')}): {exc}"
                )
                summary.errors.append(message)
                succeeded = False

            if progress:
                progress(index, count, message, succeeded)

        return summary

    pairs = [valid[index:index + 2] for index in range(0, len(valid), 2)]
    count = len(pairs)

    for index, pair in enumerate(pairs, start=1):
        try:
            path = generate_pair_ticket(
                pair,
                pair_front,
                pair_back,
                output,
                date_text=date_text,
            )
            summary.generated += 1
            summary.files.append(path)
            message = (
                f"[{index}/{count}] Generated: {path.name} "
                f"({len(pair)} student(s))"
            )
            succeeded = True
        except Exception as exc:
            rows = ", ".join(str(record["_row"]) for record in pair)
            names = ", ".join(
                clean_text(record.get("Name")) for record in pair
            )
            message = f"[{index}/{count}] Rows {rows} ({names}): {exc}"
            summary.errors.append(message)
            succeeded = False

        if progress:
            progress(index, count, message, succeeded)

    return summary


# ============================================================================
# COMMAND LINE INTERFACE
# ============================================================================

def print_summary(summary: Summary) -> None:
    print("\n" + "=" * 58)
    print("HALL TICKET GENERATION COMPLETE")
    print("=" * 58)
    print(f"Students found     : {summary.total}")
    print(f"Eligible students  : {summary.eligible}")
    print(f"Tickets generated  : {summary.generated}")
    print(f"Errors / skipped   : {summary.error_count}")
    if summary.errors:
        print("\nMessages:")
        for error in summary.errors:
            print(f"  - {error}")
    print("=" * 58)


def run_cli(args: argparse.Namespace) -> int:
    def report(current: int, total: int, message: str, succeeded: bool) -> None:
        print(message)

    try:
        if args.preview:
            records = load_students(args.excel)
            valid, errors = validate_records(records)
            if not valid:
                print("No valid student records to preview.", file=sys.stderr)
                for error in errors:
                    print(f"  - {error}", file=sys.stderr)
                return 2
            output = Path(args.output)
            output.mkdir(parents=True, exist_ok=True)
            preview_records = valid[:1] if args.single else valid[:2]
            incharge_override = clean_text(args.incharge)
            date_override = clean_text(args.date)
            for record in preview_records:
                if incharge_override:
                    record["In-charge Name"] = incharge_override
                record["Date"] = date_override

            if args.single:
                single_front = (
                    SINGLE_PDF if Path(args.pdf) == DEFAULT_PDF else args.pdf
                )
                single_back = (
                    SINGLE_BACK if Path(args.back or "") == DEFAULT_BACK
                    else args.back
                )
                page_width, page_height = load_template(single_front)
                back_path = resolve_back_pdf(single_back)
                path = generate_ticket(
                    preview_records[0],
                    single_front,
                    output,
                    page_width,
                    page_height,
                    back_pdf_path=back_path,
                    date_text=date_override,
                )
            else:
                path = generate_pair_ticket(
                    preview_records,
                    args.pair_front,
                    args.pair_back,
                    output,
                    date_text=date_override,
                )
            print(f"Preview ticket created: {path}")
            for error in errors:
                print(f"  - {error}", file=sys.stderr)
            return 1 if errors else 0

        summary = generate_all(
            args.pdf,
            args.excel,
            args.output,
            progress=report,
            back_pdf=args.back,
            incharge_name=args.incharge,
            date_text=args.date,
            single=args.single,
            pair_front=args.pair_front,
            pair_back=args.pair_back,
        )
        print_summary(summary)
        return 1 if summary.errors else 0
    except (TemplateError, DataError, GenerationError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    except Exception as exc:  # unexpected failures still get a clear message
        print(f"UNEXPECTED ERROR: {exc}", file=sys.stderr)
        return 2


# ============================================================================
# TKINTER GUI
# ============================================================================

class HallTicketApp:
    """Small desktop front-end for the same generation functions."""

    def __init__(self, root, defaults: argparse.Namespace) -> None:
        import tkinter as tk
        from tkinter import filedialog, messagebox, ttk

        self.tk = tk
        self.filedialog = filedialog
        self.messagebox = messagebox
        self.ttk = ttk
        self.root = root
        self.queue: queue.Queue = queue.Queue()
        self.running = False

        root.title("UHSAF Hall Ticket Generator Jessin")
        root.geometry("760x520")
        root.minsize(680, 460)

        main = ttk.Frame(root, padding=12)
        main.pack(fill=tk.BOTH, expand=True)

        # Template/back PDFs are fixed defaults; only data and names are shown.
        self.template_var = tk.StringVar(value=str(defaults.pdf))
        self.back_var = tk.StringVar(value=str(defaults.back))
        self.excel_var = tk.StringVar(value=str(defaults.excel))
        self.output_var = tk.StringVar(value=str(defaults.output))
        self.incharge_var = tk.StringVar(value=str(getattr(defaults, "incharge", "")))
        self.date_var = tk.StringVar(
            value=str(getattr(defaults, "date", None) or today_text())
        )
        # Hidden fixed sheet images; the GUI layout stays unchanged.
        self.pair_front_var = tk.StringVar(
            value=str(getattr(defaults, "pair_front", DEFAULT_PAIR_FRONT))
        )
        self.pair_back_var = tk.StringVar(
            value=str(getattr(defaults, "pair_back", DEFAULT_PAIR_BACK))
        )

        self._path_row(main, "Excel File:", self.excel_var,
                       self._browse_excel, 0)
        self._path_row(main, "Output Folder:", self.output_var,
                       self._browse_output, 1)
        self._text_row(main, "In-charge Name:", self.incharge_var, 2)
        self._text_row(main, "Date:", self.date_var, 3)

        actions = ttk.Frame(main)
        actions.grid(row=4, column=0, columnspan=3, pady=(6, 4), sticky="ew")
        self.generate_button = ttk.Button(
            actions, text="Generate Hall Tickets", command=self.start_generation
        )
        self.generate_button.pack(side=tk.LEFT)
        ttk.Button(
            actions, text="Open Output Folder", command=self.open_output
        ).pack(side=tk.LEFT, padx=(8, 0))

        self.progress = ttk.Progressbar(main, mode="determinate", maximum=1)
        self.progress.grid(row=5, column=0, columnspan=3, sticky="ew", pady=4)
        self.status_var = tk.StringVar(value="Ready.")
        ttk.Label(main, textvariable=self.status_var).grid(
            row=6, column=0, columnspan=3, sticky="w"
        )

        stats = ttk.LabelFrame(main, text="Summary", padding=8)
        stats.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(8, 4))
        self.total_var = tk.StringVar(value="Total students: 0")
        self.generated_var = tk.StringVar(value="Generated: 0")
        self.errors_var = tk.StringVar(value="Errors: 0")
        for variable in (self.total_var, self.generated_var, self.errors_var):
            ttk.Label(stats, textvariable=variable).pack(side=tk.LEFT, padx=(0, 24))

        self.log = tk.Text(main, height=10, wrap="word")
        self.log.grid(row=8, column=0, columnspan=3, sticky="nsew", pady=(4, 0))
        scrollbar = ttk.Scrollbar(
            main, orient=tk.VERTICAL, command=self.log.yview
        )
        scrollbar.grid(row=8, column=3, sticky="ns", pady=(4, 0))
        self.log.configure(yscrollcommand=scrollbar.set)

        main.columnconfigure(1, weight=1)
        main.rowconfigure(8, weight=1)

    # -- UI helpers ---------------------------------------------------------
    def _path_row(self, parent, label: str, variable, command, row: int) -> None:
        self.ttk.Label(parent, text=label).grid(
            row=row, column=0, sticky="w", pady=3
        )
        self.ttk.Entry(parent, textvariable=variable).grid(
            row=row, column=1, sticky="ew", padx=(6, 6), pady=3
        )
        self.ttk.Button(parent, text="Browse...", command=command).grid(
            row=row, column=2, pady=3
        )

    def _text_row(self, parent, label: str, variable, row: int) -> None:
        self.ttk.Label(parent, text=label).grid(
            row=row, column=0, sticky="w", pady=3
        )
        self.ttk.Entry(parent, textvariable=variable).grid(
            row=row, column=1, sticky="ew", padx=(6, 6), pady=3
        )

    def _write(self, message: str) -> None:
        self.log.insert(self.tk.END, message + "\n")
        self.log.see(self.tk.END)

    def _browse_pdf(self) -> None:
        path = self.filedialog.askopenfilename(
            title="Select PDF template",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
        )
        if path:
            self.template_var.set(path)

    def _browse_back(self) -> None:
        path = self.filedialog.askopenfilename(
            title="Select back-page PDF (leave empty to disable)",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
        )
        if path:
            self.back_var.set(path)

    def _browse_excel(self) -> None:
        path = self.filedialog.askopenfilename(
            title="Select Excel file",
            filetypes=[
                ("Excel files", "*.xlsx *.xlsm"),
                ("All files", "*.*"),
            ],
        )
        if path:
            self.excel_var.set(path)

    def _browse_output(self) -> None:
        path = self.filedialog.askdirectory(title="Select output folder")
        if path:
            self.output_var.set(path)

    def open_output(self) -> None:
        path = Path(self.output_var.get().strip())
        if not path.exists():
            self.messagebox.showwarning(
                "Output folder", f"Folder does not exist yet:\n{path}"
            )
            return
        try:
            if hasattr(os, "startfile"):
                os.startfile(str(path))  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(path)])
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except Exception as exc:
            self.messagebox.showerror("Output folder", str(exc))

    # -- Generation ---------------------------------------------------------
    def start_generation(self) -> None:
        if self.running:
            return
        self.running = True
        self.generate_button.configure(state=self.tk.DISABLED)
        self.status_var.set("Generating hall tickets...")
        self.log.delete("1.0", self.tk.END)
        self.total_var.set("Total students: 0")
        self.generated_var.set("Generated: 0")
        self.errors_var.set("Errors: 0")
        self.progress.configure(maximum=1, value=0)

        generated = [0]
        errors = [0]

        def worker() -> None:
            def report(current, total, message, succeeded):
                self.queue.put(("progress", current, total, message, succeeded))

            try:
                summary = generate_all(
                    self.template_var.get().strip(),
                    self.excel_var.get().strip(),
                    self.output_var.get().strip(),
                    progress=report,
                    back_pdf=self.back_var.get().strip(),
                    incharge_name=self.incharge_var.get().strip(),
                    date_text=self.date_var.get().strip(),
                    single=False,
                    pair_front=self.pair_front_var.get().strip(),
                    pair_back=self.pair_back_var.get().strip(),
                )
                self.queue.put(("done", summary, generated[0], errors[0]))
            except Exception as exc:
                self.queue.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()
        self.root.after(80, self._poll, generated, errors)

    def _poll(self, generated: list[int], errors: list[int]) -> None:
        try:
            while True:
                item = self.queue.get_nowait()
                kind = item[0]
                if kind == "progress":
                    _, current, total, message, succeeded = item
                    self.progress.configure(maximum=max(total, 1), value=current)
                    self.status_var.set(f"Processing {current} of {total}")
                    self._write(message)
                    if succeeded:
                        generated[0] += 1
                        self.generated_var.set(f"Generated: {generated[0]}")
                    else:
                        errors[0] += 1
                        self.errors_var.set(f"Errors: {errors[0]}")
                        self.total_var.set(f"Total students: {total}")
                elif kind == "done":
                    _, summary, gen_count, err_count = item
                    self.total_var.set(f"Total students: {summary.total}")
                    self.generated_var.set(f"Generated: {summary.generated}")
                    self.errors_var.set(f"Errors: {summary.error_count}")
                    self.status_var.set(
                        f"Finished: {summary.generated} ticket(s), "
                        f"{summary.error_count} error(s)."
                    )
                    for error in summary.errors:
                        self._write(f"  - {error}")
                    self.running = False
                    self.generate_button.configure(state=self.tk.NORMAL)
                    self.messagebox.showinfo(
                        "Generation complete",
                        f"Generated {summary.generated} hall ticket(s).\n"
                        f"Errors / skipped rows: {summary.error_count}\n\n"
                        f"Output: {self.output_var.get().strip()}",
                    )
                    return
                elif kind == "error":
                    self._write(f"ERROR: {item[1]}")
                    self.status_var.set("Generation failed.")
                    self.running = False
                    self.generate_button.configure(state=self.tk.NORMAL)
                    self.messagebox.showerror("Generation failed", item[1])
                    return
        except queue.Empty:
            pass

        if self.running:
            self.root.after(80, self._poll, generated, errors)

    def run(self) -> None:
        self.root.mainloop()


def run_gui(defaults: argparse.Namespace) -> int:
    try:
        import tkinter as tk
    except ImportError:
        print(
            "Tkinter is not available in this Python installation. "
            "Use the command-line mode instead.",
            file=sys.stderr,
        )
        return 2

    root = tk.Tk()
    HallTicketApp(root, defaults).run()
    return 0


# ============================================================================
# ENTRY POINT
# ============================================================================

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Generate hall-ticket sheets from an Excel file, with "
                    "two students on page 1 and the back side on page 2."
    )
    parser.add_argument(
        "--pdf", default=str(DEFAULT_PDF),
        help="Front PDF template, already a two-panel A4 sheet "
             "(default: front_template.pdf)",
    )
    parser.add_argument(
        "--back", default=str(DEFAULT_BACK),
        help="Back PDF template, already a two-panel A4 sheet "
             "(default: back_template.pdf; pass an empty string to disable)",
    )
    parser.add_argument(
        "--excel", default=str(DEFAULT_EXCEL),
        help="Excel data file (default: data.xlsx)",
    )
    parser.add_argument(
        "--output", default=str(DEFAULT_OUTPUT),
        help="Folder for generated tickets (default: output)",
    )
    parser.add_argument(
        "--incharge", default="",
        help="Override the In-charge Name field for every generated ticket.",
    )
    parser.add_argument(
        "--date", default=today_text(),
        help="Date printed on every ticket in DD-MM-YYYY format "
             "(default: today's date).",
    )
    parser.add_argument(
        "--single", action="store_true",
        help="Use one student per PDF with the original single-panel templates.",
    )
    parser.add_argument(
        "--pair-front", default=str(DEFAULT_PAIR_FRONT),
        help="Front A4 sheet containing two ticket panels "
             "(default: front_template.pdf).",
    )
    parser.add_argument(
        "--pair-back", default=str(DEFAULT_PAIR_BACK),
        help="Back A4 sheet appended as page 2 (default: back_template.pdf; "
             "pass an empty string to disable).",
    )
    parser.add_argument(
        "--gui", action="store_true", help="Open the Tkinter desktop window."
    )
    parser.add_argument(
        "--preview", action="store_true",
        help="Generate one sheet for the first two valid students only.",
    )
    return parser


def main(argv: Optional[list[str]] = None) -> int:
    args = build_parser().parse_args(argv)
    if args.gui:
        return run_gui(args)
    return run_cli(args)


if __name__ == "__main__":
    raise SystemExit(main())
