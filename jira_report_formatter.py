"""
JIRA Report Formatter  (core library)
======================================
Reads a JIRA CSV export and produces a formatted Excel (.xlsx) workbook
matching the GSIT CORE defect report format.

This module is imported by app.py (Streamlit UI).
It can also be run directly from the command line:

    python jira_report_formatter.py
    python jira_report_formatter.py --input my_export.csv
"""

import sys
import re
import io
import argparse
import logging
from pathlib import Path
from datetime import date, datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.filters import AutoFilter

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

DEFAULT_INPUT_CSV = "GSIT_MD1_CORE_bugs (Jira).csv"

# Columns A-N in the desired final order.
# Values are (source_name_in_csv, output_header).
# source_name=None means the column is newly created (empty).
FIXED_COLUMNS = [
    ("Issue key",                           "Issue key"),         # A
    ("Outward issue link (Depends)",        "Dependent on"),      # B  ← "Depends" outward link
    ("Summary",                             "Summary"),           # C
    ("Assignee",                            "Assignee"),          # D
    ("Reporter",                            "Reporter"),          # E
    ("Status",                              "Status"),            # F
    ("Created",                             "Created"),           # G
    (None,                                  "Days Outstanding"),  # H  ← formula column
    ("Updated",                             "Updated"),           # I
    ("Custom field (Target end)",           "Target End"),        # J
    ("Custom field (Platform)",             "Platform"),          # K  (may not exist)
    ("Custom field (Root Cause)",           "Root Cause"),        # L  (may not exist)
    ("Priority",                            "Priority"),          # M
    (None,                                  "Remarks"),           # N  ← empty column
]

# Date format strings for openpyxl number formats
FMT_DATETIME = "m/d/yyyy hh:mm"    # Created, Updated
FMT_DATE     = "m/d/yyyy"          # Target End

# Jira date formats seen in the CSV
JIRA_DATE_FMTS = [
    "%d/%b/%y %I:%M %p",   # 06/Jul/26 8:31 AM
    "%d/%b/%y %H:%M",      # 06/Jul/26 08:31
    "%d/%b/%Y %I:%M %p",   # 06/Jul/2026 8:31 AM
    "%d/%b/%Y %H:%M",      # 06/Jul/2026 08:31
    "%Y-%m-%dT%H:%M:%S.%fZ",
    "%Y-%m-%dT%H:%M:%SZ",
    "%Y-%m-%d",
]

# Header row styling
HEADER_FILL  = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT  = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
BODY_FONT    = Font(name="Calibri", size=11)

# Max column width cap to avoid extremely wide columns
MAX_COL_WIDTH = 60

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
log = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Helper utilities
# ---------------------------------------------------------------------------

def parse_jira_date(value: str) -> datetime | None:
    """Try to parse a Jira date string into a Python datetime object."""
    if not value or str(value).strip() == "":
        return None
    value = str(value).strip()
    for fmt in JIRA_DATE_FMTS:
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    log.debug("Could not parse date value: %r", value)
    return None


def read_csv_with_dedup_headers(source) -> pd.DataFrame:
    """
    Read a JIRA CSV export from a file path or a file-like object.

    Accepts:
        source: Path | str  — file path on disk
                io.IOBase   — any file-like object (e.g. Streamlit UploadedFile)

    JIRA exports duplicate column names (e.g. many 'Watchers', 'Comment',
    'Attachment' columns).  pandas renames duplicates to 'Col', 'Col.1', …
    We keep the first occurrence of each base name and also expose the raw
    deduplicated headers so callers can locate any column by its original name.
    """
    label = getattr(source, "name", str(source))
    log.info("Reading CSV: %s", label)
    df = pd.read_csv(
        source,
        encoding="utf-8-sig",   # strips BOM if present
        dtype=str,
        keep_default_na=False,
        low_memory=False,
    )
    log.info("Loaded %d rows × %d columns", len(df), len(df.columns))
    return df


def locate_column(df: pd.DataFrame, name: str) -> str | None:
    """
    Return the actual column label in *df* that corresponds to *name*.

    Handles:
      - exact match
      - pandas duplicate suffix  (e.g. 'Outward issue link (Depends).1')
      - case-insensitive match
    """
    if name is None:
        return None

    # 1. Exact match
    if name in df.columns:
        return name

    # 2. First pandas-deduplicated suffix variant (.1, .2, …)
    suffixed = name + ".1"
    if suffixed in df.columns:
        return suffixed

    # 3. Any column that *starts with* the name (for suffix variants)
    pattern = re.escape(name)
    for col in df.columns:
        if re.match(r"^" + pattern + r"(\.\d+)?$", col):
            return col

    # 4. Case-insensitive
    lower = name.lower()
    for col in df.columns:
        if col.lower() == lower:
            return col

    return None


def build_ordered_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """
    Construct the output DataFrame with columns ordered as per the spec:
      - Columns A-N (FIXED_COLUMNS)
      - All remaining original columns not already placed, in original order
    """
    # ---- Resolve fixed columns ----
    placed_source_cols: set[str] = set()   # original df labels that are used
    output_frames: list[pd.Series | None] = []
    output_headers: list[str] = []

    for source_name, output_header in FIXED_COLUMNS:
        if source_name is None:
            # New empty / formula column — filled with empty strings for now
            output_frames.append(pd.Series([""] * len(df), name=output_header))
        else:
            actual = locate_column(df, source_name)
            if actual is None:
                log.warning(
                    "Column %r not found in CSV — creating empty column %r",
                    source_name,
                    output_header,
                )
                output_frames.append(pd.Series([""] * len(df), name=output_header))
            else:
                output_frames.append(df[actual].rename(output_header))
                placed_source_cols.add(actual)
        output_headers.append(output_header)

    # ---- Remaining columns (preserve original order) ----
    for col in df.columns:
        if col not in placed_source_cols:
            output_frames.append(df[col])

    result = pd.concat(output_frames, axis=1)
    log.info("Output DataFrame: %d rows × %d columns", len(result), len(result.columns))
    return result


def write_raw_to_excel(df: pd.DataFrame, dest) -> None:
    """
    Write the DataFrame to Excel using openpyxl (no formatting yet).

    dest: Path | str | io.BytesIO
    """
    label = getattr(dest, "name", str(dest))
    log.info("Writing raw data to %s", label)
    with pd.ExcelWriter(dest, engine="openpyxl", date_format=FMT_DATE) as writer:
        df.to_excel(writer, index=False, sheet_name="GSIT CORE Defects")


def format_workbook(df: pd.DataFrame, xlsx_path: Path) -> None:
    """
    Open the workbook written by write_raw_to_excel and apply all formatting:
      - cell alignment (left/top/wrap)
      - bold + coloured headers
      - date number formats
      - NETWORKDAYS formula in Days Outstanding column
      - auto-filter on row 1
      - freeze row 1
      - auto-fit column widths
    """
    log.info("Applying formatting …")
    wb = load_workbook(xlsx_path)
    ws = wb.active

    # ---- Identify key column positions (1-based) ----
    header_row = [cell.value for cell in ws[1]]

    def col_idx(header: str) -> int | None:
        try:
            return header_row.index(header) + 1   # 1-based
        except ValueError:
            return None

    created_col         = col_idx("Created")
    updated_col         = col_idx("Updated")
    target_end_col      = col_idx("Target End")
    days_col            = col_idx("Days Outstanding")
    total_rows          = ws.max_row          # includes header

    # ---- Shared alignment objects ----
    header_align = Alignment(horizontal="left", vertical="top", wrap_text=True)
    body_align   = Alignment(horizontal="left", vertical="top", wrap_text=True)

    # ---- Header row formatting ----
    for cell in ws[1]:
        cell.font      = HEADER_FONT
        cell.fill      = HEADER_FILL
        cell.alignment = header_align

    # ---- Body row formatting ----
    created_col_letter     = get_column_letter(created_col)     if created_col     else None
    updated_col_letter     = get_column_letter(updated_col)     if updated_col     else None
    target_end_col_letter  = get_column_letter(target_end_col)  if target_end_col  else None
    days_col_letter        = get_column_letter(days_col)        if days_col        else None

    for row_idx in range(2, total_rows + 1):
        for cell in ws[row_idx]:
            cell.font      = BODY_FONT
            cell.alignment = body_align

        # -- Date formatting --
        if created_col:
            _set_date_cell(ws, row_idx, created_col, FMT_DATETIME)
        if updated_col:
            _set_date_cell(ws, row_idx, updated_col, FMT_DATETIME)
        if target_end_col:
            _set_date_cell(ws, row_idx, target_end_col, FMT_DATE)

        # -- Days Outstanding formula --
        if days_col and created_col_letter:
            cell = ws.cell(row=row_idx, column=days_col)
            cell.value = f"=NETWORKDAYS({created_col_letter}{row_idx},TODAY())-2"

    # ---- Auto-filter on header row ----
    ws.auto_filter.ref = ws.dimensions

    # ---- Freeze first row ----
    ws.freeze_panes = "A2"

    # ---- Auto-fit column widths ----
    _autofit_columns(ws, header_row)

    wb.save(xlsx_path)
    log.info("Workbook saved: %s", xlsx_path)


def _set_date_cell(ws, row_idx: int, col_idx: int, number_format: str) -> None:
    """
    Convert a cell's string value to a Python datetime and apply a number format.
    If the value is already a datetime (e.g. openpyxl read it correctly), just
    apply the format.  If it cannot be parsed, leave the raw string.
    """
    cell = ws.cell(row=row_idx, column=col_idx)
    raw = cell.value
    if raw is None or str(raw).strip() == "":
        return
    if isinstance(raw, (datetime, date)):
        cell.number_format = number_format
        return
    parsed = parse_jira_date(str(raw))
    if parsed:
        cell.value         = parsed
        cell.number_format = number_format


def _autofit_columns(ws, header_row: list) -> None:
    """Set each column width to fit the widest content (capped at MAX_COL_WIDTH)."""
    for col_idx_0, col_cells in enumerate(ws.columns):
        max_len = 0
        for cell in col_cells:
            if cell.value is not None:
                # For formula cells use a short placeholder width
                val_str = str(cell.value)
                if val_str.startswith("="):
                    val_str = "NETWORKDAYS(G2,TODAY())-2"
                max_len = max(max_len, len(val_str))
        # Add a small padding and cap
        width = min(max_len + 2, MAX_COL_WIDTH)
        width = max(width, 8)   # minimum readable width
        col_letter = get_column_letter(col_idx_0 + 1)
        ws.column_dimensions[col_letter].width = width


# ---------------------------------------------------------------------------
# Public API  (used by app.py)
# ---------------------------------------------------------------------------

def build_output_filename() -> str:
    """Return the output filename: 'CORE GSIT defects YYYYMMDD.xlsx'."""
    today = date.today().strftime("%Y%m%d")
    return f"CORE GSIT defects {today}.xlsx"


def process_csv_to_excel_bytes(csv_source) -> bytes:
    """
    End-to-end pipeline: CSV source → formatted Excel bytes.

    csv_source: anything accepted by read_csv_with_dedup_headers()
                (file path, file-like object, or Streamlit UploadedFile)

    Returns raw bytes of the .xlsx file — ready to stream to a browser.
    """
    # 1. Read CSV
    df = read_csv_with_dedup_headers(csv_source)

    # 2. Rearrange / build output columns
    df_out = build_ordered_dataframe(df)

    # 3. Write raw data to an in-memory buffer
    buffer = io.BytesIO()
    write_raw_to_excel(df_out, buffer)
    buffer.seek(0)

    # 4. Formatting requires a real file (openpyxl load_workbook needs seekable bytes)
    #    Write the buffer to a temp file, format it, read it back.
    import tempfile, os
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(buffer.read())
        tmp_path = Path(tmp.name)

    try:
        format_workbook(df_out, tmp_path)
        return tmp_path.read_bytes()
    finally:
        os.unlink(tmp_path)


# ---------------------------------------------------------------------------
# CLI entry-point (optional — can still be run from the command line)
# ---------------------------------------------------------------------------

def main(input_csv: str = DEFAULT_INPUT_CSV) -> None:
    csv_path  = Path(input_csv)
    out_name  = build_output_filename()
    xlsx_path = Path(out_name)

    if not csv_path.exists():
        log.error("Input CSV not found: %s", csv_path)
        sys.exit(1)

    xlsx_bytes = process_csv_to_excel_bytes(csv_path)
    xlsx_path.write_bytes(xlsx_bytes)
    log.info("Done → %s", xlsx_path.resolve())


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="JIRA CSV → formatted Excel report")
    parser.add_argument(
        "--input",
        default=DEFAULT_INPUT_CSV,
        help=f"Path to JIRA CSV export (default: {DEFAULT_INPUT_CSV})",
    )
    args = parser.parse_args()
    main(input_csv=args.input)
