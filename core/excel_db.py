from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from gp_document_system.config import DB_XLSX

COLUMNS = [
    "Letter Type",
    "Reference Number",
    "Subject",
    "Date",
    "Issued By",
    "Attention",
    "Sign",
    "Tracking Number",
    "Processed Timestamp",
    "Source File Name",
    "Letter Link"
]

HEADER_FILL = PatternFill(start_color="87CEEB", end_color="87CEEB", fill_type="solid")  # skyblue
HEADER_FONT = Font(bold=True)
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP_ALIGN = Alignment(wrap_text=True, vertical="top")


def ensure_db_exists():
    if DB_XLSX.exists():
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Letters"

    ws.append(COLUMNS)

    # Style header
    for col_idx in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGN

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}1"

    # Column widths
    widths = {
        "A": 14, "B": 28, "C": 55, "D": 14, "E": 28,
        "F": 34, "G": 28, "H": 18, "I": 22, "J": 30, "K": 16
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    wb.save(DB_XLSX)


def append_record(record: dict, stored_file_path: Path):
    ensure_db_exists()

    wb = load_workbook(DB_XLSX)
    ws = wb["Letters"] if "Letters" in wb.sheetnames else wb.active

    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # tracking: only take extracted value (no random)
    tracking = record.get("tracking_number") or ""

    row_values = [
        record.get("letter_type"),
        record.get("reference_number"),
        record.get("subject"),
        record.get("date"),
        record.get("issued_by"),
        record.get("attention"),
        record.get("sign"),
        tracking,
        ts,
        stored_file_path.name,
        "Open Letter"
    ]

    ws.append(row_values)
    last_row = ws.max_row

    # hyperlink in last column
    link_col = COLUMNS.index("Letter Link") + 1
    cell = ws.cell(row=last_row, column=link_col)
    cell.hyperlink = str(stored_file_path)
    cell.style = "Hyperlink"

    # Wrap text for all cells in this row
    for col in range(1, len(COLUMNS) + 1):
        ws.cell(row=last_row, column=col).alignment = WRAP_ALIGN

    wb.save(DB_XLSX)
