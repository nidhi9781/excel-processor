"""
Table → DataFrame
==================
Uses Stage 1 + Stage 2 to auto-detect where the data table starts in ANY
Excel file, then uses pandas to build a proper DataFrame from that table.

Also extracts and displays all metadata found above the table
(titles, labels, account numbers, names, dates — anything in the header block).

Usage:
    python create_dataframe.py your_file.xlsx
    python create_dataframe.py your_file.xlsx --header-row 13
    python create_dataframe.py your_file.xlsx --save-csv
"""

from __future__ import annotations

import logging
import sys
from pathlib import Path

import pandas as pd

from loader   import load_workbook
from analyzer import analyze_sheet

logging.basicConfig(level=logging.WARNING)
logger = logging.getLogger(__name__)

CSV_SUFFIX:       str = "_table.csv"
LABEL_COL_RATIO: float = 0.4   # cells in the left 40% of columns are treated as labels


# ──────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────

# What: CLI entry point — runs Stage 1, Stage 2, metadata extraction, and DataFrame creation
# Input: sys.argv — file path required; optional --header-row N and --save-csv flags
# Output: None — prints metadata + DataFrame to stdout; exits with code 1 on error
def main() -> None:
    logger.info('[main] START')

    # Step 1: Validate and parse arguments
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    file_path, header_row_override, save_csv = _parse_args()

    # Step 2: Run Stage 1 once — load all cell data for all sheets
    stage1_result = _run_stage1(file_path)

    # Step 3: Process each sheet
    for sheet_name, sheet_data in stage1_result["sheets"].items():
        print(f"\n{'═' * 62}")
        print(f"  Sheet: '{sheet_name}'")
        print(f"{'═' * 62}")

        # Step 3a: Run Stage 2 once per sheet — reuse analysis for both metadata and header row
        analysis   = _run_stage2(sheet_data, sheet_name)
        hints      = analysis["structural_hints"]

        # Step 3b: Extract and display metadata from the header block
        _print_metadata_section(sheet_data, hints)

        # Step 3c: Determine header row and build the DataFrame
        header_row = _resolve_header_row(hints, sheet_name, header_row_override)
        df         = _build_dataframe(file_path, sheet_name, header_row)
        df         = _clean_dataframe(df)
        _print_dataframe_section(df, sheet_name, header_row)

        if save_csv:
            _save_to_csv(df, file_path, sheet_name)

    logger.info('[main] END')


# What: Parses CLI arguments into typed values
# Input: sys.argv — command-line argument list
# Output: tuple[Path, int|None, bool] — (file_path, header_row_override or None, save_csv flag)
def _parse_args() -> tuple[Path, int | None, bool]:
    logger.debug('[_parse_args] START')
    file_path = Path(sys.argv[1])
    save_csv  = "--save-csv" in sys.argv
    header_row_override: int | None = None
    if "--header-row" in sys.argv:
        idx = sys.argv.index("--header-row")
        try:
            header_row_override = int(sys.argv[idx + 1])
        except (IndexError, ValueError):
            print("ERROR: --header-row requires a row number, e.g. --header-row 13")
            sys.exit(1)
    logger.debug('[_parse_args] END')
    return file_path, header_row_override, save_csv


# ──────────────────────────────────────────────────────────
# Stage 1 + Stage 2 runners
# ──────────────────────────────────────────────────────────

# What: Runs Stage 1 loader and exits cleanly if it raises
# Input: file_path (Path) — path to the Excel file
# Output: dict — complete Stage 1 result from load_workbook()
def _run_stage1(file_path: Path) -> dict:
    logger.debug('[_run_stage1] START')
    print(f"\nStage 1 — loading '{file_path.name}' ...")
    try:
        result = load_workbook(file_path, include_empty_cells=False)
        print(f"  {result['sheet_count']} sheet(s): {', '.join(result['sheet_names'])}")
        return result
    except Exception as exc:
        logger.error('[_run_stage1] failed — %s', exc, exc_info=True)
        print(f"\nERROR: {exc}")
        sys.exit(1)


# What: Runs Stage 2 on one sheet and returns the full analysis dict
# Input: sheet_data (dict) — one sheet's Stage 1 output
#        sheet_name (str) — for display messages
# Output: dict — Stage 2 analysis including structural_hints, route, and distributions
def _run_stage2(sheet_data: dict, sheet_name: str) -> dict:
    logger.debug('[_run_stage2] START — sheet: %s', sheet_name)
    print(f"  Stage 2 — analysing structure ...")
    try:
        analysis = analyze_sheet(sheet_data)
        hints    = analysis["structural_hints"]
        print(f"  Header block   : rows {hints['likely_header_block_rows']}")
        print(f"  Column headers : row  {hints['likely_column_header_row']}")
        print(f"  Data starts    : row  {hints['likely_data_start_row']}")
        logger.debug('[_run_stage2] END — route: %s', analysis["route"])
        return analysis
    except Exception as exc:
        logger.warning('[_run_stage2] Stage 2 failed — %s', exc)
        return {"structural_hints": {
            "likely_header_block_rows": [], "likely_column_header_row": None,
            "likely_data_start_row": None, "likely_total_rows": [],
            "empty_rows": [], "bold_rows": [], "formula_rows": [], "wide_merge_rows": [],
        }}


# ──────────────────────────────────────────────────────────
# Metadata extraction
# ──────────────────────────────────────────────────────────

# What: Extracts all label-value information from the header block rows
# Input: sheet_data (dict) — Stage 1 sheet output
#        hints (dict) — structural hints from Stage 2
# Output: list[dict] — each dict has "label" (str|None) and "value" (str) for one row
def _extract_metadata(sheet_data: dict, hints: dict) -> list[dict]:
    logger.debug('[_extract_metadata] START')

    header_block_rows = set(hints.get("likely_header_block_rows", []))
    if not header_block_rows:
        logger.debug('[_extract_metadata] END — no header block rows detected')
        return []

    max_col   = sheet_data["max_col"] or 1
    label_col = int(max_col * LABEL_COL_RATIO)

    # Build row → sorted list of non-empty, non-secondary cells
    row_cell_map: dict[int, list[dict]] = {}
    for cell in sheet_data["cells"]:
        if cell["row"] not in header_block_rows:
            continue
        if cell["is_empty"] or cell["is_merged_secondary"]:
            continue
        row_cell_map.setdefault(cell["row"], []).append(cell)

    metadata: list[dict] = []
    for row in sorted(row_cell_map.keys()):
        row_cells = sorted(row_cell_map[row], key=lambda c: c["col"])
        entry     = _parse_row_into_entry(row_cells, label_col, row)
        if entry:
            metadata.append(entry)

    logger.debug('[_extract_metadata] END — %d entries', len(metadata))
    return metadata


# What: Parses one row's cells into a single metadata entry with an optional label and a value
# Input: row_cells (list[dict]) — non-empty cells for one row, sorted by column
#        label_col (int) — column number threshold; cells at or below this are labels
#        row (int) — row number for reference
# Output: dict | None — {"label": str|None, "value": str, "row": int} or None if no values
def _parse_row_into_entry(
    row_cells: list[dict],
    label_col: int,
    row:       int,
) -> dict | None:

    # Extract display values for each cell, skipping empty strings
    values = [str(c["value"] or "").strip() for c in row_cells if str(c.get("value") or "").strip()]
    if not values:
        return None

    if len(values) == 1:
        # Single cell — title or standalone info line (often a wide merged cell)
        return {"label": None, "value": values[0], "row": row}

    first_cell = row_cells[0]
    if first_cell["col"] <= label_col:
        # First cell is in the left portion — treat it as the label for this row
        label = values[0]
        value = "  ".join(values[1:])
        return {"label": label, "value": value, "row": row}

    # All cells are in the right portion — just concatenate as a value line
    return {"label": None, "value": "  ".join(values), "row": row}


# What: Prints the metadata section header and all extracted label-value pairs to stdout
# Input: sheet_data (dict) — Stage 1 sheet output
#        hints (dict) — structural hints from Stage 2
# Output: None — prints to stdout; skips silently if no metadata found
def _print_metadata_section(sheet_data: dict, hints: dict) -> None:
    logger.debug('[_print_metadata_section] START')

    metadata = _extract_metadata(sheet_data, hints)
    if not metadata:
        logger.debug('[_print_metadata_section] END — no metadata to display')
        return

    hb = hints.get("likely_header_block_rows", [])
    row_range = f"rows {hb[0]}–{hb[-1]}" if hb else "header block"

    print(f"\n  ── Metadata ({row_range}) {'─' * 30}")
    for entry in metadata:
        _print_metadata_entry(entry)
    print(f"  {'─' * 58}")

    logger.debug('[_print_metadata_section] END — %d entries printed', len(metadata))


# What: Prints one metadata entry as "  Label  :  Value" or "  Value" for title lines
# Input: entry (dict) — {"label": str|None, "value": str, "row": int}
# Output: None — prints one line to stdout
def _print_metadata_entry(entry: dict) -> None:
    if entry["label"]:
        print(f"  {entry['label']:<28}:  {entry['value']}")
    else:
        # Title or standalone line — indent slightly more for visual distinction
        print(f"  {entry['value']}")


# ──────────────────────────────────────────────────────────
# Header row resolution
# ──────────────────────────────────────────────────────────

# What: Resolves the header row — user override wins, then Stage 2 detection, then row 1
# Input: hints (dict) — Stage 2 structural hints
#        sheet_name (str) — for display messages
#        override (int | None) — user-supplied --header-row value
# Output: int — final 1-indexed header row number to pass to pandas
def _resolve_header_row(hints: dict, sheet_name: str, override: int | None) -> int:
    logger.debug('[_resolve_header_row] START — override: %s', override)

    if override is not None:
        return override

    detected = hints.get("likely_column_header_row")
    if detected is not None:
        return detected

    logger.warning('[_resolve_header_row] no header detected — defaulting to row 1')
    print(f"  ⚠  Could not detect table position. Reading from row 1.")
    print(f"     Use --header-row N to specify manually.")
    return 1


# ──────────────────────────────────────────────────────────
# DataFrame creation and cleaning
# ──────────────────────────────────────────────────────────

# What: Uses pandas to read the sheet starting from the detected header row
# Input: file_path (Path) — path to the Excel file
#        sheet_name (str) — sheet to read
#        header_row (int) — 1-indexed row number of the column header row
# Output: pd.DataFrame — raw DataFrame with string dtypes (cleaned in next step)
def _build_dataframe(file_path: Path, sheet_name: str, header_row: int) -> pd.DataFrame:
    logger.debug('[_build_dataframe] START — header_row: %d', header_row)
    try:
        df = pd.read_excel(
            file_path,
            sheet_name=sheet_name,
            skiprows=header_row - 1,   # skip everything above the header row
            header=0,                   # first remaining row becomes column headers
            dtype=str,                  # read all as strings; infer types in _clean_dataframe
        )
        logger.debug('[_build_dataframe] END — raw shape: %s', df.shape)
        return df
    except Exception as exc:
        logger.error('[_build_dataframe] failed — %s', exc, exc_info=True)
        print(f"\nERROR reading '{sheet_name}': {exc}")
        sys.exit(1)


# What: Drops empty rows/columns, strips whitespace, and infers numeric types
# Input: df (pd.DataFrame) — raw DataFrame from _build_dataframe
# Output: pd.DataFrame — cleaned DataFrame with reset index
def _clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    logger.debug('[_clean_dataframe] START — shape before: %s', df.shape)

    # Step 1: Drop columns and rows that are entirely NaN
    df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")

    # Step 2: Strip whitespace from string columns
    df = df.apply(lambda col: col.str.strip() if col.dtype == object else col)

    # Step 3: Try to infer numeric types from text-stored numbers (e.g. "1,234.56")
    df = df.apply(_infer_column_type)

    # Step 4: Reset index after dropping empty rows so numbering is clean
    df = df.reset_index(drop=True)

    logger.debug('[_clean_dataframe] END — shape after: %s', df.shape)
    return df


# What: Converts one column to numeric if ≥50% of non-null values parse as numbers
# Input: col (pd.Series) — one DataFrame column
# Output: pd.Series — numeric Series if conversion threshold met, original otherwise
def _infer_column_type(col: pd.Series) -> pd.Series:
    if col.dtype != object:
        return col

    # Remove common financial formatting before attempting conversion
    cleaned = (col.str.replace(",", "", regex=False)
                  .str.replace("(", "-", regex=False)
                  .str.replace(")", "",  regex=False)
                  .str.strip())
    numeric  = pd.to_numeric(cleaned, errors="coerce")
    non_null = col.notna().sum()

    # Only convert if majority of values are numeric — avoids corrupting text columns
    if non_null > 0 and numeric.notna().sum() / non_null >= 0.5:
        return numeric
    return col


# ──────────────────────────────────────────────────────────
# DataFrame display
# ──────────────────────────────────────────────────────────

# What: Prints the DataFrame section header, column types, and the full DataFrame
# Input: df (pd.DataFrame) — cleaned DataFrame
#        sheet_name (str) — for display label
#        header_row (int) — row the table was read from (shown for reference)
# Output: None — prints to stdout
def _print_dataframe_section(df: pd.DataFrame, sheet_name: str, header_row: int) -> None:
    logger.debug('[_print_dataframe_section] START')

    print(f"\n  ── Table (from row {header_row}) {'─' * 31}")
    print(f"  Shape  : {df.shape[0]} rows × {df.shape[1]} columns")
    print(f"\n  Column dtypes:")
    for col in df.columns:
        dtype  = str(df[col].dtype)
        sample = df[col].dropna().iloc[0] if df[col].notna().any() else "—"
        print(f"    {str(col):<28}  {dtype:<12}  e.g. {sample}")

    print(f"\n  DataFrame:")
    print(f"  {'─' * 58}")
    print(df.to_string(index=True))
    print(f"  {'─' * 58}")

    logger.debug('[_print_dataframe_section] END')


# ──────────────────────────────────────────────────────────
# CSV export
# ──────────────────────────────────────────────────────────

# What: Saves the DataFrame to a CSV file named after the source file and sheet
# Input: df (pd.DataFrame) — cleaned DataFrame
#        source_path (Path) — used to derive the output filename
#        sheet_name (str) — appended to distinguish multiple sheets
# Output: None — writes CSV to disk and prints the path
def _save_to_csv(df: pd.DataFrame, source_path: Path, sheet_name: str) -> None:
    logger.debug('[_save_to_csv] START')
    safe_sheet = sheet_name.replace(" ", "_").replace("/", "_")
    out        = source_path.with_stem(f"{source_path.stem}_{safe_sheet}{CSV_SUFFIX}")
    df.to_csv(out, index=False)
    print(f"\n  CSV saved → {out}")
    logger.debug('[_save_to_csv] END — %s', out)


if __name__ == "__main__":
    main()
