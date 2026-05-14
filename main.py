"""
consolidate_signups.py

Consolidates multiple CSV/XLSX signup files into a single Excel workbook with:
  - Sheet 1 "All Unique Entries":  deduplicated rows (unique Email + Date combos)
  - Sheet 2 "Person Summary":      one row per email, appearance count, latest date

Usage:
    python consolidate_signups.py <folder_path> [output_file]

    folder_path  - directory containing the CSV/XLSX input files
    output_file  - (optional) path for the output xlsx; defaults to
                   <folder_path>/signup_analysis.xlsx

Supported input formats
-----------------------
Format 1 - No "End Date/Time" column.
    Date is embedded in the "Item" column, e.g.
        "Tuesday, April 29 from 3:30-5:30"
    The date portion is extracted as a (Month Day) string, then combined with
    the year from "Start Date/Time (mm/dd/yyyy)" when that column is present,
    otherwise the current year is assumed.

Format 2 - Has both "Start Date/Time (mm/dd/yyyy)" AND "End Date/Time (mm/dd/yyyy)".
    The canonical date is taken directly from "Start Date/Time (mm/dd/yyyy)".
"""

import argparse
import logging
import re
import sys
from pathlib import Path

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.DEBUG,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
COL_START = "Start Date/Time (mm/dd/yyyy)"
COL_END   = "End Date/Time (mm/dd/yyyy)"
COL_ITEM  = "Item"
COL_EMAIL = "Email"
COL_FNAME = "First Name"
COL_LNAME = "Last Name"
COL_DATE  = "Date"          # synthetic column added during processing
COL_PHONE = "Phone"

# Month name → number for Format-1 date parsing
MONTH_MAP = {
    "january": 1,  "february": 2,  "march": 3,    "april": 4,
    "may": 5,      "june": 6,      "july": 7,     "august": 8,
    "september": 9,"october": 10,  "november": 11, "december": 12,
}

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def detect_format(df: pd.DataFrame) -> int:
    """Return 1 or 2 based on which columns are present."""
    if COL_END in df.columns:
        log.debug("    → Format 2 detected (End Date/Time column present)")
        return 2
    log.debug("    → Format 1 detected (no End Date/Time column)")
    return 1


def parse_item_date(item_str: str, fallback_year: int | None = None) -> pd.Timestamp | None:
    """
    Extract a date from a Format-1 Item string such as
    'Tuesday, April 29 from 3:30-5:30'.

    Returns a pandas Timestamp or None if parsing fails.
    """
    if not isinstance(item_str, str):
        return None

    # Match optional weekday, month name, day number
    pattern = re.compile(
        r"(?:monday|tuesday|wednesday|thursday|friday|saturday|sunday),?\s+"
        r"([a-z]+)\s+(\d{1,2})",
        re.IGNORECASE,
    )
    m = pattern.search(item_str)
    if not m:
        log.debug("      Could not parse date from Item value: %r", item_str)
        return None

    month_name, day = m.group(1).lower(), int(m.group(2))
    month_num = MONTH_MAP.get(month_name)
    if month_num is None:
        log.debug("      Unknown month name %r in Item: %r", month_name, item_str)
        return None

    import datetime
    year = fallback_year or datetime.date.today().year
    try:
        return pd.Timestamp(year=year, month=month_num, day=day)
    except ValueError as exc:
        log.debug("      Invalid date (year=%s month=%s day=%s): %s", year, month_num, day, exc)
        return None


def extract_date_series(df: pd.DataFrame, fmt: int) -> pd.Series:
    """Return a Series of pd.Timestamp (or NaT) representing the canonical date."""
    if fmt == 2:
        log.debug("    Parsing dates from '%s'", COL_START)
        return pd.to_datetime(df[COL_START], errors="coerce")

    # Format 1 - derive year from Start Date/Time when available
    log.debug("    Parsing dates from '%s' column (Format 1)", COL_ITEM)
    fallback_years: list[int | None] = []
    if COL_START in df.columns:
        start_dt = pd.to_datetime(df[COL_START], errors="coerce")
        fallback_years = [ts.year if pd.notna(ts) else None for ts in start_dt]
    else:
        fallback_years = [None] * len(df)

    dates = []
    for item_val, yr in zip(df[COL_ITEM], fallback_years):
        dates.append(parse_item_date(item_val, yr))
    return pd.Series(dates, index=df.index)


def read_file(path: Path) -> pd.DataFrame:
    """Read a single CSV or XLSX file into a DataFrame."""
    suffix = path.suffix.lower()
    if suffix == ".csv":
        df = pd.read_csv(path, dtype=str)
    elif suffix in (".xlsx", ".xls"):
        df = pd.read_excel(path, dtype=str)
    else:
        raise ValueError(f"Unsupported file type: {suffix}")
    log.debug("    Loaded %d rows, %d columns", len(df), len(df.columns))
    return df


def process_file(path: Path) -> pd.DataFrame | None:
    """
    Read one file, detect its format, extract a canonical Date column,
    and return a tidy DataFrame.  Returns None if the file should be skipped.
    """
    log.info("Processing: %s", path.name)
    try:
        df = read_file(path)
    except Exception as exc:
        log.error("  Failed to read %s - %s", path.name, exc)
        return None

    # Normalise column names (strip extra whitespace)
    df.columns = [c.strip() for c in df.columns]

    required = {COL_EMAIL, COL_FNAME, COL_LNAME, COL_ITEM}
    missing  = required - set(df.columns)
    if missing:
        log.warning("  Skipping %s - missing columns: %s", path.name, missing)
        return None

    fmt = detect_format(df)
    df[COL_DATE] = extract_date_series(df, fmt)

    # Tag source file for debugging
    df["_source_file"] = path.name

    null_date_count = df[COL_DATE].isna().sum()
    if null_date_count:
        log.warning("  %d row(s) with unparseable dates in %s - they will be dropped",
                    null_date_count, path.name)
    df = df.dropna(subset=[COL_DATE])

    # Drop rows with missing or blank email
    df[COL_EMAIL] = df[COL_EMAIL].fillna("").str.strip()
    null_email_count = (df[COL_EMAIL] == "").sum()
    if null_email_count:
        log.warning("  %d row(s) with missing/blank Email in %s - they will be dropped",
                    null_email_count, path.name)
    df = df[df[COL_EMAIL] != ""]

    log.info("  → %d usable rows after cleaning", len(df))
    return df


# ---------------------------------------------------------------------------
# Main processing
# ---------------------------------------------------------------------------

def load_all_files(folder: Path) -> pd.DataFrame:
    patterns = ["*.csv", "*.xlsx", "*.xls"]
    paths: list[Path] = []
    for pat in patterns:
        paths.extend(folder.glob(pat))
    paths = sorted(set(paths))

    log.info("Found %d input file(s) in %s", len(paths), folder)
    if not paths:
        log.error("No CSV/XLSX files found in %s", folder)
        sys.exit(1)

    frames: list[pd.DataFrame] = []
    for p in paths:
        result = process_file(p)
        if result is not None and not result.empty:
            frames.append(result)

    if not frames:
        log.error("No usable data extracted from any file.")
        sys.exit(1)

    combined = pd.concat(frames, ignore_index=True)
    log.info("Combined total rows (pre-dedup): %d", len(combined))
    return combined


def deduplicate(df: pd.DataFrame) -> pd.DataFrame:
    """
    Deduplicate on (Email, Date).  When duplicates exist, keep the row that
    appears first (arbitrary but deterministic).
    """
    before = len(df)
    df[COL_EMAIL] = df[COL_EMAIL].str.strip().str.lower()
    df = df.drop_duplicates(subset=[COL_EMAIL, COL_DATE], keep="first")
    after = len(df)
    log.info("Deduplication: %d → %d rows (dropped %d duplicates)", before, after, before - after)
    return df


def build_summary(unique_df: pd.DataFrame) -> pd.DataFrame:
    """Build per-person summary: count of unique date entries and latest date."""
    summary = (
        unique_df.groupby(COL_EMAIL, sort=False)
        .agg(
            **{
                COL_FNAME:      (COL_FNAME, "first"),
                COL_LNAME:      (COL_LNAME, "first"),
                COL_PHONE:      (COL_PHONE, "first"),
                "Appearances":  (COL_DATE, "count"),
                "Latest Date":  (COL_DATE, "max"),
            }
        )
        .reset_index()
        .sort_values("Appearances", ascending=False)
    )
    log.info("Summary: %d unique persons", len(summary))
    return summary


# ---------------------------------------------------------------------------
# Excel output
# ---------------------------------------------------------------------------

HEADER_FILL   = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
HEADER_FONT   = Font(bold=True, color="FFFFFF", name="Arial", size=11)
ALT_FILL      = PatternFill("solid", start_color="D6E4F0", end_color="D6E4F0")
BODY_FONT     = Font(name="Arial", size=10)
CENTER_ALIGN  = Alignment(horizontal="center", vertical="center")
LEFT_ALIGN    = Alignment(horizontal="left",   vertical="center")


def style_header_row(ws, row_idx: int, n_cols: int) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.font      = HEADER_FONT
        cell.fill      = HEADER_FILL
        cell.alignment = CENTER_ALIGN


def style_data_rows(ws, start_row: int, end_row: int, n_cols: int) -> None:
    for row in range(start_row, end_row + 1):
        fill = ALT_FILL if row % 2 == 0 else None
        for col in range(1, n_cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.font      = BODY_FONT
            cell.alignment = LEFT_ALIGN
            if fill:
                cell.fill = fill


def auto_width(ws, min_width: int = 10, max_width: int = 45) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        width = max(
            (len(str(c.value)) if c.value is not None else 0) for c in col_cells
        )
        ws.column_dimensions[col_letter].width = min(max(width + 2, min_width), max_width)


def write_excel(unique_df: pd.DataFrame, summary_df: pd.DataFrame, output_path: Path) -> None:
    log.info("Writing Excel output to %s", output_path)

    wb = openpyxl.Workbook()

    # ------------------------------------------------------------------
    # Sheet 1 - All Unique Entries
    # ------------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "All Unique Entries"

    # Select and order display columns
    display_cols = [COL_DATE, COL_FNAME, COL_LNAME, COL_EMAIL, COL_ITEM]
    # Add any remaining original columns (excluding internals)
    skip = {COL_DATE, "_source_file"}
    for c in unique_df.columns:
        if c not in display_cols and c not in skip:
            display_cols.append(c)

    # Keep only columns that actually exist
    display_cols = [c for c in display_cols if c in unique_df.columns]

    import datetime as dt_mod
    out_df = unique_df[display_cols].copy()
    # Convert to proper pandas Timestamps first; keep as Timestamp series (not pydatetime array)
    out_df[COL_DATE] = pd.to_datetime(out_df[COL_DATE], errors="coerce")

    # Write headers
    ws1.append(display_cols)
    style_header_row(ws1, 1, len(display_cols))
    ws1.freeze_panes = "A2"

    # Write data rows; write date cells explicitly as Python datetime objects
    date_col_idx = display_cols.index(COL_DATE) + 1  # 1-based
    for row_idx, (_, row_data) in enumerate(out_df.iterrows(), start=2):
        row_list = list(row_data)
        # Convert Timestamp/NaT at the date position to a plain Python datetime
        raw_date = row_list[date_col_idx - 1]
        if pd.notna(raw_date):
            ts = pd.Timestamp(raw_date)
            row_list[date_col_idx - 1] = dt_mod.datetime(ts.year, ts.month, ts.day)
            log.debug("    Row %d: writing date %s", row_idx, row_list[date_col_idx - 1])
        else:
            row_list[date_col_idx - 1] = None
            log.debug("    Row %d: date is NaT/None", row_idx)
        ws1.append(row_list)
        ws1.cell(row=row_idx, column=date_col_idx).number_format = "mm/dd/yyyy"

    n_data_rows = len(out_df)
    style_data_rows(ws1, 2, 1 + n_data_rows, len(display_cols))
    auto_width(ws1)

    log.debug("Sheet 'All Unique Entries': %d data rows written", n_data_rows)

    # ------------------------------------------------------------------
    # Sheet 2 - Person Summary  (uses Excel formulas for count & latest date)
    # ------------------------------------------------------------------
    ws2 = wb.create_sheet("Person Summary")

    # Find which column indices correspond to Email and Date in Sheet1
    try:
        email_col_letter = get_column_letter(display_cols.index(COL_EMAIL) + 1)
        date_col_letter  = get_column_letter(display_cols.index(COL_DATE)  + 1)
    except ValueError:
        log.error("Email or Date column missing from display columns - cannot build formulas.")
        sys.exit(1)

    s1_data_range_email = f"'All Unique Entries'!${email_col_letter}$2:${email_col_letter}$10000"
    s1_data_range_date  = f"'All Unique Entries'!${date_col_letter}$2:${date_col_letter}$10000"

    summary_headers = [COL_EMAIL, COL_FNAME, COL_LNAME, COL_PHONE, "Appearances", "Latest Date"]
    ws2.append(summary_headers)
    style_header_row(ws2, 1, len(summary_headers))
    ws2.freeze_panes = "A2"

    # Write static email / name columns, dynamic formula columns for count & latest date
    for i, (_, row) in enumerate(summary_df.iterrows(), start=2):
        email = str(row[COL_EMAIL]).strip()
        fname = str(row[COL_FNAME])
        lname = str(row[COL_LNAME])

        phone = str(row[COL_PHONE]) if pd.notna(row.get(COL_PHONE)) else ""

        ws2.cell(row=i, column=1).value = email
        ws2.cell(row=i, column=2).value = fname
        ws2.cell(row=i, column=3).value = lname
        ws2.cell(row=i, column=4).value = phone

        email_cell = f"A{i}"

        # COUNTIF - counts how many times this email appears in Sheet1
        ws2.cell(row=i, column=8).value = (
            f"=COUNTIF({s1_data_range_email},{email_cell})"
        )

        # MAXIFS - latest date for this email in Sheet1
        ws2.cell(row=i, column=5).value = (
            f"=IFERROR(MAXIFS({s1_data_range_date},{s1_data_range_email},{email_cell}),\"\")"
        )
        ws2.cell(row=i, column=6).number_format = "mm/dd/yyyy"

    n_summary_rows = len(summary_df)
    style_data_rows(ws2, 2, 1 + n_summary_rows, len(summary_headers))

    # Bold the Appearances column for emphasis
    for row in range(2, 2 + n_summary_rows):
        ws2.cell(row=row, column=5).font = Font(name="Arial", size=10, bold=True)

    auto_width(ws2)

    log.debug("Sheet 'Person Summary': %d rows written", n_summary_rows)

    wb.save(output_path)
    log.info("Excel file saved: %s", output_path)


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Consolidate signup CSV/XLSX files into an analysis workbook."
    )
    parser.add_argument(
        "folder",
        type=Path,
        help="Directory containing the input CSV/XLSX files.",
    )
    parser.add_argument(
        "output",
        nargs="?",
        type=Path,
        help="Output XLSX file path (default: <folder>/signup_analysis.xlsx).",
    )
    parser.add_argument(
        "--log-level",
        default="DEBUG",
        choices=["DEBUG", "INFO", "WARNING", "ERROR"],
        help="Logging verbosity (default: DEBUG).",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    logging.getLogger().setLevel(getattr(logging, args.log_level))

    folder = args.folder.resolve()
    if not folder.is_dir():
        log.error("Not a directory: %s", folder)
        sys.exit(1)

    output_path = args.output or (folder / "signup_analysis.xlsx")

    # 1. Load & merge all files
    combined = load_all_files(folder)

    # 2. Deduplicate on Email + Date
    unique = deduplicate(combined)

    # 3. Build per-person summary
    summary = build_summary(unique)

    # 4. Write Excel output
    write_excel(unique, summary, output_path)

    print(f"\nDone!  Output written to: {output_path}")
    print(f"  Unique entries : {len(unique)}")
    print(f"  Unique persons : {len(summary)}")


if __name__ == "__main__":
    main()