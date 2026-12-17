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
from pypdf import PdfReader, PdfWriter
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas


# ============================================================================
# CONFIGURATION
# ============================================================================

BASE_DIR = Path(__file__).resolve().parent

# front_reference.pdf is the newer design supplied as a reference; it adds a
# "Class" row.  The original front.pdf is left untouched and can still be
# selected via --pdf / the GUI.
DEFAULT_PDF = BASE_DIR / "front_reference.pdf"
DEFAULT_BACK = BASE_DIR / "back.pdf"
DEFAULT_EXCEL = BASE_DIR / "data.xlsx"
DEFAULT_OUTPUT = BASE_DIR / "output"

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
    "Organiser Name",
)

# Optional extra row in the newer reference template.  "Call" is accepted as
# an alias for "Class" so either header name works in the Excel sheet.
OPTIONAL_COLUMNS = ("Class", "Call")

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
# These values were measured directly from the supplied front.pdf
# (page size 595.2 x 420.96 pt).  The template places a colon followed by a
# dotted line for each value; ``x`` starts immediately after the colon and
# ``max_width`` ends just before the last dot.  Y values are the PDF text
# baselines shifted 7 pt upward (reportlab_y = page_height - origin_y + 7)
# so the typed value sits clearly above its dotted line.
#
# Change only this table if the template layout ever changes.
# ----------------------------------------------------------------------------
FIELDS: tuple[FieldConfig, ...] = (
    # FieldConfig("Name",                 372.0, 297.1, 187.0),
    # FieldConfig("Name",                 372.0, 294.1, 187.0),
    FieldConfig("Name",                 380.0, 294.1, 187.0),
    FieldConfig("School Name",          345.0, 273.9, 214.0),
    FieldConfig("Hall Ticket No",       347.5, 253.8, 210.0),
    FieldConfig("School Code",          342.0, 233.7, 217.0),
    FieldConfig("Participation Category", 384.0, 169.0, 174.0),
    FieldConfig("Category Code",        352.0, 148.9, 207.0),
    FieldConfig("Group Code",           340.5, 128.8, 217.0),
    # Measured from the supplied reference front.pdf: dotted line origin
    # (top-left) y = 316.4, first dot x = 310.5, last dot x = 561.1.
    FieldConfig("Class",                311.0, 107.6, 247.0),
    FieldConfig("In-charge Name",       323.5,  66.5,  77.0),
    FieldConfig("Organiser Name",       492.0,  66.5,  93.0),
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
    record: dict[str, object], page_width: float, page_height: float
) -> BytesIO:
    """Build a one-page transparent PDF containing only the student values."""
    font = register_font()
    buffer = BytesIO()
    pdf = canvas.Canvas(
        buffer, pagesize=(page_width, page_height), pageCompression=1
    )
    class_num = int(record.get('Class'))
    if 1<= class_num <=3:
        record['Group Code'] = str('GRP - 1')
        record['Class'] = ROMAN[class_num]
    elif 4<= class_num <=6:
        record['Group Code'] = str('GRP - 2')
        record['Class'] = ROMAN[class_num]
    elif 7<= class_num <=8:
        record['Group Code'] = str ('GRP - 3')
        record['Class'] = ROMAN[class_num]
    elif 9<= class_num <=10:
        record['Group Code'] = str('GRP - 4')
        record['Class'] = ROMAN[class_num]
    else :
        record['Group Code'] = str('NA')
        record["Class"] = str('NA')

    for config in FIELDS:
        text = clean_text(record.get(config.column))
        # print(config)
        if not text:
            continue

        text, size = fit_text(text, config)
        if not text:
            continue

        # The dotted placeholder line stays fully visible; the value is
        # printed just above it.  No background patch is needed.
        pdf.setFillColorRGB(0, 0, 0)
        pdf.setFont(font, size)
        pdf.drawString(config.x, config.y, text)

    pdf.save()
    buffer.seek(0)
    return buffer


def generate_ticket(
    record: dict[str, object],
    pdf_path: str | os.PathLike,
    output_dir: Path,
    page_width: float,
    page_height: float,
    back_pdf_path: str | os.PathLike | None = None,
) -> Path:
    """Create one merged hall ticket PDF and return its path."""
    overlay = create_overlay(record, page_width, page_height)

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
    organiser_name: str | None = None,
) -> Summary:
    """Generate a ticket for every valid student row."""
    page_width, page_height = load_template(pdf_path)
    back_path = resolve_back_pdf(back_pdf)
    records = load_students(excel_path)
    valid, errors = validate_records(records)

    # GUI/CLI can override these common fields for all tickets.
    incharge_override = clean_text(incharge_name)
    organiser_override = clean_text(organiser_name)
    for record in valid:
        if incharge_override:
            record["In-charge Name"] = incharge_override
        if organiser_override:
            record["Organiser Name"] = organiser_override

    output = Path(output_dir)
    try:
        output.mkdir(parents=True, exist_ok=True)
    except Exception as exc:
        raise GenerationError(
            f"Could not create output folder '{output}': {exc}"
        ) from exc

    summary = Summary(total=len(records), eligible=len(valid), errors=errors)
    count = len(valid)

    for index, record in enumerate(valid, start=1):
        try:
            path = generate_ticket(
                record,
                pdf_path,
                output,
                page_width,
                page_height,
                back_pdf_path=back_path,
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
            page_width, page_height = load_template(args.pdf)
            back_path = resolve_back_pdf(args.back)
            records = load_students(args.excel)
            valid, errors = validate_records(records)
            if not valid:
                print("No valid student records to preview.", file=sys.stderr)
                for error in errors:
                    print(f"  - {error}", file=sys.stderr)
                return 2
            output = Path(args.output)
            output.mkdir(parents=True, exist_ok=True)
            record = valid[0]
            incharge_override = clean_text(args.incharge)
            organiser_override = clean_text(args.organiser)
            if incharge_override:
                record["In-charge Name"] = incharge_override
            if organiser_override:
                record["Organiser Name"] = organiser_override
            path = generate_ticket(
                record,
                args.pdf,
                output,
                page_width,
                page_height,
                back_pdf_path=back_path,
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
            organiser_name=args.organiser,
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

        root.title("Automated Hall Ticket Generator")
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
        self.organiser_var = tk.StringVar(value=str(getattr(defaults, "organiser", "")))

        self._path_row(main, "Excel File:", self.excel_var,
                       self._browse_excel, 0)
        self._path_row(main, "Output Folder:", self.output_var,
                       self._browse_output, 1)
        self._text_row(main, "In-charge Name:", self.incharge_var, 2)
        self._text_row(main, "Organiser Name:", self.organiser_var, 3)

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
                    organiser_name=self.organiser_var.get().strip(),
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
        description="Generate individual hall tickets from an Excel file "
                    "and the original front.pdf template."
    )
    parser.add_argument(
        "--pdf", default=str(DEFAULT_PDF), help="PDF template (default: front.pdf)"
    )
    parser.add_argument(
        "--back", default=str(DEFAULT_BACK),
        help="Static back-page PDF appended to every ticket "
             "(default: back.pdf if present; pass an empty string to disable)",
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
        "--organiser", default="",
        help="Override the Organiser Name field for every generated ticket.",
    )
    parser.add_argument(
        "--gui", action="store_true", help="Open the Tkinter desktop window."
    )
    parser.add_argument(
        "--preview", action="store_true",
        help="Generate one ticket for the first valid student only.",
    )
    return parser


def main(argv: Optional[list[str]] = None) -> int:
    args = build_parser().parse_args(argv)
    if args.gui:
        return run_gui(args)
    return run_cli(args)


if __name__ == "__main__":
    raise SystemExit(main())
