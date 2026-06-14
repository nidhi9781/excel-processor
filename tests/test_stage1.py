"""
Stage 1 Test Runner
===================
CLI tool to test the OpenPyXL Loader against a real Excel file.
Prints a full grid view of each sheet and optionally saves JSON output.

Usage:
    python test_stage1.py your_file.xlsx
    python test_stage1.py your_file.xlsx --save-json
"""

from __future__ import annotations

import json
import logging
import sys
from pathlib import Path

from loader import load_workbook

logging.basicConfig(level=logging.WARNING)
logger = logging.getLogger(__name__)

CELL_WIDTH:    int = 20
ROW_NUM_PAD:   int = 4
SEP_HEAVY:     str = "═" * 70
SEP_LIGHT:     str = "─" * 66


# ──────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────

# What: CLI entry point — validates args, runs Stage 1, prints results, optionally saves JSON
# Input: sys.argv — expects at minimum the Excel file path as the first argument
# Output: None — prints to stdout; exits with code 1 on error
def main() -> None:
    logger.info('[main] START')

    # Step 1: Guard against missing arguments before attempting any file IO
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    file_path = Path(sys.argv[1])
    save_json = "--save-json" in sys.argv

    # Step 2: Run Stage 1 loader and handle errors gracefully
    print(f"\nStage 1 — loading '{file_path.name}' ...")
    result = _run_loader(file_path)

    # Step 3: Print file header, then per-sheet stats and table view
    print_file_header(result)
    for sheet in result["sheets"].values():
        print_sheet_stats(sheet)
        print_sheet_table(sheet)

    # Step 4: Surface any sheets that failed to load
    _print_load_errors(result)
    print(f"\n{SEP_HEAVY}\n")

    # Step 5: Optionally save JSON output alongside the source file
    if save_json:
        _save_json_outputs(result, file_path)

    logger.info('[main] END')


# What: Calls load_workbook and exits with a clear message if it raises
# Input: file_path (Path) — validated path to the Excel file
# Output: dict — Stage 1 result from load_workbook()
def _run_loader(file_path: Path) -> dict:
    logger.debug('[_run_loader] START — %s', file_path)
    try:
        result = load_workbook(file_path, include_empty_cells=True)
        logger.debug('[_run_loader] END — %d sheet(s)', result["sheet_count"])
        return result
    except (FileNotFoundError, ValueError, RuntimeError) as exc:
        logger.error('[_run_loader] load failed — %s', exc, exc_info=True)
        print(f"\nERROR: {exc}")
        sys.exit(1)


# ──────────────────────────────────────────────────────────
# File-level display
# ──────────────────────────────────────────────────────────

# What: Prints the top-level file metadata banner to stdout
# Input: result (dict) — Stage 1 output from load_workbook()
# Output: None — prints to stdout
def print_file_header(result: dict) -> None:
    logger.debug('[print_file_header] START')
    print(f"\n{SEP_HEAVY}")
    print(f"  FILE   : {result['filename']}")
    print(f"  PATH   : {result['file_path']}")
    print(f"  SIZE   : {result['file_size_bytes']:,} bytes")
    print(f"  SHEETS : {result['sheet_count']}  →  {', '.join(result['sheet_names'])}")
    print(SEP_HEAVY)
    logger.debug('[print_file_header] END')


# ──────────────────────────────────────────────────────────
# Sheet-level display
# ──────────────────────────────────────────────────────────

# What: Prints summary statistics for one sheet — dimensions, cell counts, type distribution
# Input: sheet (dict) — one sheet's data from Stage 1 output
# Output: None — prints to stdout
def print_sheet_stats(sheet: dict) -> None:
    logger.debug('[print_sheet_stats] START — sheet: %s', sheet["name"])

    print(f"\n  Sheet: '{sheet['name']}'")
    print(f"  {SEP_LIGHT}")
    print(f"  Dimensions    : {sheet['dimensions']}")
    print(f"  Rows × Cols   : {sheet['max_row']} × {sheet['max_col']}")
    print(f"  Non-empty     : {sheet['non_empty_count']:,} / {sheet['cell_count']:,} cells")
    print(f"  Merged ranges : {len(sheet['merged_cells'])}")

    # Show merged ranges inline when present, truncating at 8 to avoid clutter
    if sheet["merged_cells"]:
        shown = sheet["merged_cells"][:8]
        suffix = " ..." if len(sheet["merged_cells"]) > 8 else ""
        print(f"    → {', '.join(shown)}{suffix}")

    _print_type_distribution(sheet)

    logger.debug('[print_sheet_stats] END')


# What: Prints the data type distribution as a bar chart for one sheet
# Input: sheet (dict) — one sheet's data from Stage 1 output
# Output: None — prints to stdout
def _print_type_distribution(sheet: dict) -> None:
    logger.debug('[_print_type_distribution] START')

    print(f"\n  Data type distribution:")
    total = sheet["cell_count"] or 1

    # Render a simple block-character bar proportional to the percentage
    for dtype, count in sheet["data_type_distribution"].items():
        pct = count / total * 100
        bar = "█" * int(pct / 4)
        print(f"    {dtype:<10} {count:>6,}  ({pct:>5.1f}%)  {bar}")

    logger.debug('[_print_type_distribution] END')


# ──────────────────────────────────────────────────────────
# Grid / table view
# ──────────────────────────────────────────────────────────

# What: Prints all sheet data as a grid with row numbers and column letters — mirrors Excel layout
# Input: sheet (dict) — one sheet's data from Stage 1 output
# Output: None — prints to stdout; shows [↑ merged] for secondary cells, dots for empty rows
def print_sheet_table(sheet: dict) -> None:
    logger.debug('[print_sheet_table] START — sheet: %s', sheet["name"])

    # Step 1: Build a fast (row, col) → cell lookup to avoid repeated list scans
    cell_map = {(c["row"], c["col"]): c for c in sheet["cells"]}

    # Step 2: Determine the occupied cell range — skip if the sheet is empty
    visible = [c for c in sheet["cells"] if not c["is_empty"]
               or (c["is_merged"] and not c["is_merged_secondary"])]
    if not visible:
        print("\n  (sheet is empty)")
        return

    min_row, max_row, min_col, max_col = _get_used_range(visible)
    col_range   = range(min_col, max_col + 1)
    col_widths  = _compute_column_widths(col_range, min_row, max_row, cell_map)
    total_width = ROW_NUM_PAD + 3 + sum(col_widths[c] + 3 for c in col_range)

    # Step 3: Print column letter header row then the data rows
    _print_column_header(col_range, col_widths, total_width)
    _print_data_rows(min_row, max_row, col_range, col_widths, total_width, cell_map)

    print(f"  {'─' * total_width}")
    logger.debug('[print_sheet_table] END')


# What: Calculates the min/max row and column from the list of visible cells
# Input: visible (list[dict]) — non-empty cells to consider
# Output: tuple[int, int, int, int] — (min_row, max_row, min_col, max_col)
def _get_used_range(visible: list[dict]) -> tuple[int, int, int, int]:
    rows = [c["row"] for c in visible]
    cols = [c["col"] for c in visible]
    return min(rows), max(rows), min(cols), max(cols)


# What: Computes the display width for each column based on maximum content length
# Input: col_range (range) — column numbers to measure
#        min_row, max_row (int) — row bounds to scan
#        cell_map (dict) — (row, col) → cell dict
# Output: dict[int, int] — column number → display width (capped at CELL_WIDTH)
def _compute_column_widths(
    col_range: range,
    min_row:   int,
    max_row:   int,
    cell_map:  dict,
) -> dict[int, int]:
    col_widths: dict[int, int] = {}
    for col in col_range:
        letter_w  = len(_col_letter(col))
        content_w = max(
            (len(_display(cell_map.get((row, col)))) for row in range(min_row, max_row + 1)),
            default=0,
        )
        col_widths[col] = max(letter_w, min(content_w, CELL_WIDTH))
    return col_widths


# What: Prints the column letter header row and the separator line beneath it
# Input: col_range, col_widths, total_width — layout metrics from print_sheet_table
# Output: None — prints to stdout
def _print_column_header(
    col_range:   range,
    col_widths:  dict[int, int],
    total_width: int,
) -> None:
    print(f"\n  Table view:")

    # Build the header row: row-number padding + one cell per column
    header = " " * (ROW_NUM_PAD + 1) + "│"
    for col in col_range:
        letter = _col_letter(col)
        header += f"  {letter:<{col_widths[col]}} │"
    print(f"  {header}")

    # Separator below the column letter row
    separator = "─" * (ROW_NUM_PAD + 1) + "┼" + "─" * (total_width - ROW_NUM_PAD - 2)
    print(f"  {separator}")


# What: Prints each data row in the used range, showing dots for fully empty rows
# Input: min_row, max_row — row bounds; col_range, col_widths, total_width — layout;
#        cell_map (dict) — (row, col) → cell dict
# Output: None — prints to stdout
def _print_data_rows(
    min_row:     int,
    max_row:     int,
    col_range:   range,
    col_widths:  dict[int, int],
    total_width: int,
    cell_map:    dict,
) -> None:
    for row in range(min_row, max_row + 1):
        row_cells = [cell_map.get((row, col)) for col in col_range]

        # Render empty rows as a dot line so gaps in the data remain visible
        if all(c is None or c["is_empty"] for c in row_cells):
            print(f"  {str(row):<{ROW_NUM_PAD}}│  {'·' * (total_width - ROW_NUM_PAD - 4)}")
            continue

        row_str = f"  {str(row):<{ROW_NUM_PAD}}│"
        for col in col_range:
            text = _display(cell_map.get((row, col)))
            # Truncate to column width and add ellipsis if content is longer
            if len(text) > col_widths[col]:
                text = text[: col_widths[col] - 1] + "…"
            row_str += f"  {text:<{col_widths[col]}} │"
        print(row_str)


# ──────────────────────────────────────────────────────────
# Cell display helpers
# ──────────────────────────────────────────────────────────

# What: Returns a human-readable display string for a cell
# Input: cell (dict | None) — cell dict from Stage 1, or None if cell does not exist
# Output: str — formula string, value string, "[↑ merged]", or ""
def _display(cell: dict | None) -> str:
    if cell is None:
        return ""
    # Secondary merged cells are stubs — indicate that the value lives in the master cell
    if cell["is_merged_secondary"]:
        return "[↑ merged]"
    if cell["is_empty"]:
        return ""
    if cell["is_formula"]:
        return cell["formula"] or ""
    val = cell["value"]
    return "" if val is None else str(val)


# What: Converts a column number to its Excel letter representation
# Input: col (int) — 1-based column number (1 → A, 27 → AA, etc.)
# Output: str — Excel column letter string
def _col_letter(col: int) -> str:
    result = ""
    while col:
        col, rem = divmod(col - 1, 26)
        result = chr(65 + rem) + result
    return result


# ──────────────────────────────────────────────────────────
# Error display
# ──────────────────────────────────────────────────────────

# What: Prints any sheet-level load errors that were recorded during extraction
# Input: result (dict) — Stage 1 output from load_workbook()
# Output: None — prints to stdout only if errors are present
def _print_load_errors(result: dict) -> None:
    if not result["load_errors"]:
        return
    logger.warning('[_print_load_errors] %d load error(s)', len(result["load_errors"]))
    print(f"\n  ⚠  ERRORS ({len(result['load_errors'])}):")
    for err in result["load_errors"]:
        print(f"     {err}")


# ──────────────────────────────────────────────────────────
# JSON export
# ──────────────────────────────────────────────────────────

# What: Saves summary and full JSON outputs and prints their paths
# Input: result (dict) — Stage 1 output
#        file_path (Path) — source Excel file path (used to derive output filenames)
# Output: None — writes two JSON files alongside the source file and prints their paths
def _save_json_outputs(result: dict, file_path: Path) -> None:
    logger.info('[_save_json_outputs] START')

    summary_path = _save_summary_json(result, file_path)
    print(f"Summary JSON : {summary_path}")

    full_path = _save_full_json(result, file_path)
    print(f"Full JSON    : {full_path}\n")

    logger.info('[_save_json_outputs] END')


# What: Saves metadata and distribution counts only (no per-cell list) for quick inspection
# Input: result (dict) — Stage 1 output
#        source_path (Path) — used to derive the output filename
# Output: Path — path to the written summary JSON file
def _save_summary_json(result: dict, source_path: Path) -> Path:
    logger.debug('[_save_summary_json] START')

    # Strip the per-cell list so the summary file stays small and human-readable
    summary = {k: v for k, v in result.items() if k != "sheets"}
    summary["sheets"] = {
        name: {k: v for k, v in sheet.items() if k != "cells"}
        for name, sheet in result["sheets"].items()
    }
    out = source_path.with_suffix(".stage1_summary.json")
    out.write_text(json.dumps(summary, indent=2, default=str))

    logger.debug('[_save_summary_json] END — %s', out)
    return out


# What: Saves the complete extraction output including every cell and all fields
# Input: result (dict) — Stage 1 output
#        source_path (Path) — used to derive the output filename
# Output: Path — path to the written full JSON file
def _save_full_json(result: dict, source_path: Path) -> Path:
    logger.debug('[_save_full_json] START')
    out = source_path.with_suffix(".stage1_full.json")
    out.write_text(json.dumps(result, indent=2, default=str))
    logger.debug('[_save_full_json] END — %s', out)
    return out


if __name__ == "__main__":
    main()
