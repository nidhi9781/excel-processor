"""
Stage 1 — OpenPyXL Loader
==========================
Loads an Excel workbook twice:
  data_only=False  →  raw formula strings
  data_only=True   →  computed cell values

Extracts per-cell: value, formula, data type, coordinates,
font, fill colour, number format, alignment, and merge info.

Output feeds directly into Stage 2 (Pandas Analyzer).
"""

from __future__ import annotations

import datetime
import logging
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)

SUPPORTED_EXTENSIONS: frozenset[str] = frozenset({".xlsx", ".xlsm", ".xltx", ".xltm"})


# ──────────────────────────────────────────────────────────
# Public entry point
# ──────────────────────────────────────────────────────────

# What: Stage 1 entry point — validates file, opens workbook twice, extracts all sheets
# Input: file_path (str | Path) — path to the Excel file
#        include_empty_cells (bool) — include empty cells so Stage 2 can detect gaps
# Output: dict — filename, file_path, file_size_bytes, sheet_names,
#                sheet_count, sheets (per-sheet data), load_errors
def load_workbook(
    file_path: str | Path,
    include_empty_cells: bool = True,
) -> dict[str, Any]:
    logger.info('[load_workbook] START — file: %s, include_empty: %s',
                file_path, include_empty_cells)

    # Step 1: Resolve and validate the file path before attempting any IO
    file_path = _validate_file_path(file_path)

    # Step 2: Open twice — data_only=True gives computed values,
    #         data_only=False gives raw formula strings
    wb_values, wb_formulas = _open_workbooks(file_path)

    # Step 3: Seed the result structure with file-level metadata
    result = _build_result_skeleton(file_path, wb_values.sheetnames)

    # Step 4: Extract cell data from every sheet; log but never crash on a single sheet failure
    for sheet_name in wb_values.sheetnames:
        logger.debug('[load_workbook] extracting sheet: %s', sheet_name)
        try:
            result["sheets"][sheet_name] = _extract_sheet(
                wb_values[sheet_name],
                wb_formulas[sheet_name],
                include_empty_cells,
            )
        except Exception as exc:
            logger.error('[load_workbook] sheet "%s" failed — %s', sheet_name, exc, exc_info=True)
            result["load_errors"].append(f"Sheet '{sheet_name}': {type(exc).__name__}: {exc}")

    # Step 5: Close workbooks to release file handles and free memory
    wb_values.close()
    wb_formulas.close()

    logger.info('[load_workbook] END — %d sheet(s), %d error(s)',
                result["sheet_count"], len(result["load_errors"]))
    return result


# ──────────────────────────────────────────────────────────
# File validation and opening
# ──────────────────────────────────────────────────────────

# What: Checks that the file exists and has a supported Excel extension
# Input: file_path (str | Path) — raw path provided by the caller
# Output: Path — resolved Path object, guaranteed to exist and be supported
def _validate_file_path(file_path: str | Path) -> Path:
    logger.debug('[_validate_file_path] START — path: %s', file_path)

    # Step 1: Normalise to a Path object so we get consistent behaviour
    resolved = Path(file_path)

    # Step 2: Guard against missing files early to give a clear error message
    if not resolved.exists():
        logger.error('[_validate_file_path] file not found: %s', resolved)
        raise FileNotFoundError(f"File not found: {resolved}")

    # Step 3: Reject unsupported formats before openpyxl attempts to open them
    if resolved.suffix.lower() not in SUPPORTED_EXTENSIONS:
        logger.error('[_validate_file_path] unsupported extension: %s', resolved.suffix)
        raise ValueError(
            f"Unsupported file type '{resolved.suffix}'. "
            f"Expected one of: {sorted(SUPPORTED_EXTENSIONS)}"
        )

    logger.debug('[_validate_file_path] END — resolved: %s', resolved)
    return resolved


# What: Opens the same workbook in two modes to capture both values and formulas
# Input: file_path (Path) — validated path to the Excel file
# Output: tuple[Workbook, Workbook] — (data_only=True workbook, data_only=False workbook)
def _open_workbooks(file_path: Path) -> tuple:
    logger.debug('[_open_workbooks] START — %s', file_path.name)
    try:
        # data_only=True  → cells return their last computed value
        # data_only=False → cells return their raw formula string
        wb_values   = openpyxl.load_workbook(file_path, data_only=True)
        wb_formulas = openpyxl.load_workbook(file_path, data_only=False)
    except Exception as exc:
        logger.error('[_open_workbooks] failed to open workbook — %s', exc, exc_info=True)
        raise RuntimeError(
            f"Could not open '{file_path.name}': {exc}\n"
            "Tip: password-protected files are not supported."
        ) from exc

    logger.debug('[_open_workbooks] END — sheets: %s', wb_values.sheetnames)
    return wb_values, wb_formulas


# What: Builds the top-level result dictionary with file metadata and empty sheet slots
# Input: file_path (Path) — resolved file path
#        sheet_names (list[str]) — list of sheet names from the workbook
# Output: dict — result skeleton ready to receive per-sheet data
def _build_result_skeleton(file_path: Path, sheet_names: list[str]) -> dict[str, Any]:
    logger.debug('[_build_result_skeleton] START — %d sheets', len(sheet_names))

    skeleton = {
        "filename":        file_path.name,
        "file_path":       str(file_path.resolve()),
        "file_size_bytes": file_path.stat().st_size,
        "sheet_names":     sheet_names,
        "sheet_count":     len(sheet_names),
        "sheets":          {},
        "load_errors":     [],
    }

    logger.debug('[_build_result_skeleton] END')
    return skeleton


# ──────────────────────────────────────────────────────────
# Sheet-level extraction
# ──────────────────────────────────────────────────────────

# What: Extracts all cell data from one sheet by zipping the values and formulas worksheets
# Input: ws_values   — worksheet from data_only=True workbook
#        ws_formulas — worksheet from data_only=False workbook
#        include_empty_cells (bool) — whether to include empty cells in output
# Output: dict — name, dimensions, max_row, max_col, merged_cells,
#                cells, cell_count, non_empty_count, data_type_distribution
def _extract_sheet(
    ws_values,
    ws_formulas,
    include_empty_cells: bool,
) -> dict[str, Any]:
    logger.debug('[_extract_sheet] START — sheet: %s', ws_values.title)

    # Step 1: Pre-build the merge lookup so every cell can check membership in O(1)
    merge_lookup = _build_merge_lookup(ws_values)

    # Step 2: Iterate both worksheets in lockstep to pair values with formula strings
    cells, type_counts = _collect_cells(ws_values, ws_formulas, merge_lookup, include_empty_cells)

    total = sum(type_counts.values())
    sheet = {
        "name":                    ws_values.title,
        "dimensions":              ws_values.dimensions or "N/A",
        "max_row":                 ws_values.max_row or 0,
        "max_col":                 ws_values.max_column or 0,
        "merged_cells":            [str(r) for r in ws_values.merged_cells.ranges],
        "cells":                   cells,
        "cell_count":              total,
        "non_empty_count":         total - type_counts["empty"],
        "data_type_distribution":  type_counts,
    }

    logger.debug('[_extract_sheet] END — %d cells, %d non-empty',
                 total, sheet["non_empty_count"])
    return sheet


# What: Iterates all cell pairs and builds the cell list and type count dict
# Input: ws_values, ws_formulas — paired worksheets
#        merge_lookup (dict) — coordinate → merge range string
#        include_empty_cells (bool) — filter flag
# Output: tuple[list[dict], dict[str, int]] — (cell list, type count dict)
def _collect_cells(
    ws_values,
    ws_formulas,
    merge_lookup: dict[str, str],
    include_empty_cells: bool,
) -> tuple[list[dict[str, Any]], dict[str, int]]:
    logger.debug('[_collect_cells] START')

    type_counts: dict[str, int] = {
        "text": 0, "number": 0, "date": 0,
        "boolean": 0, "formula": 0, "empty": 0,
    }
    cells: list[dict[str, Any]] = []

    # Zip row-by-row so cell positions stay aligned between the two workbooks
    for row_v, row_f in zip(ws_values.iter_rows(), ws_formulas.iter_rows()):
        for cv, cf in zip(row_v, row_f):
            cell_data = _extract_cell(cv, cf, merge_lookup)
            type_counts[cell_data["data_type"]] += 1
            if include_empty_cells or not cell_data["is_empty"]:
                cells.append(cell_data)

    logger.debug('[_collect_cells] END — %d cells collected', len(cells))
    return cells, type_counts


# What: Builds a coordinate → merge range lookup for every cell in any merged region
# Input: ws — openpyxl worksheet object (values workbook)
# Output: dict[str, str] — e.g. {"B1": "A1:E1", "C1": "A1:E1", ...} for all merged coords
def _build_merge_lookup(ws) -> dict[str, str]:
    logger.debug('[_build_merge_lookup] START — %d merge range(s)', len(ws.merged_cells.ranges))

    lookup: dict[str, str] = {}
    for merge_range in ws.merged_cells.ranges:
        range_str = str(merge_range)
        # Register every cell in the merged block, not just the master, so
        # Stage 2 can identify spans and header widths without extra lookups
        for row_i in range(merge_range.min_row, merge_range.max_row + 1):
            for col_i in range(merge_range.min_col, merge_range.max_col + 1):
                coord = f"{get_column_letter(col_i)}{row_i}"
                lookup[coord] = range_str

    logger.debug('[_build_merge_lookup] END — %d coordinate(s) mapped', len(lookup))
    return lookup


# ──────────────────────────────────────────────────────────
# Cell-level extraction
# ──────────────────────────────────────────────────────────

# What: Extracts all data from one cell pair (values workbook + formulas workbook)
# Input: cell_val  — cell from data_only=True workbook (carries computed value + formatting)
#        cell_form — cell from data_only=False workbook (carries raw formula string)
#        merge_lookup (dict[str, str]) — pre-built coordinate → merge range mapping
# Output: dict — coordinate, row, col, value, formula, data_type, is_formula,
#                is_empty, is_merged, is_merged_secondary, merge_range, and formatting fields
def _extract_cell(
    cell_val,
    cell_form,
    merge_lookup: dict[str, str],
) -> dict[str, Any]:
    coord        = cell_val.coordinate
    is_secondary = isinstance(cell_val, MergedCell)

    # Secondary merged cells are openpyxl stubs — no value or formatting attributes
    value       = None if is_secondary else cell_val.value
    formula_raw = None if is_secondary else cell_form.value

    is_formula  = isinstance(formula_raw, str) and formula_raw.startswith("=")
    formula     = formula_raw if is_formula else None
    data_type   = _classify(value, is_formula)
    formatting  = _extract_cell_formatting(cell_val, is_secondary)

    return {
        "coordinate":           coord,
        "row":                  cell_val.row,
        "col":                  cell_val.column,
        "col_letter":           get_column_letter(cell_val.column),
        "value":                _serialize(value),
        "formula":              formula,
        "data_type":            data_type,
        "is_formula":           is_formula,
        "is_empty":             data_type == "empty",
        "is_merged":            coord in merge_lookup,
        "is_merged_secondary":  is_secondary,
        "merge_range":          merge_lookup.get(coord),
        **formatting,
    }


# What: Extracts all formatting attributes from a cell, returning safe defaults for merged secondaries
# Input: cell_val     — openpyxl cell or MergedCell object
#        is_secondary (bool) — True if this is a non-master cell in a merged range
# Output: dict — number_format, font_bold, font_italic, font_size, font_name,
#                fill_color, alignment_horizontal, alignment_vertical
def _extract_cell_formatting(cell_val, is_secondary: bool) -> dict[str, Any]:

    # Merged secondary cells are lightweight stubs with no formatting attributes
    if is_secondary:
        return {
            "number_format":         None,
            "font_bold":             False,
            "font_italic":           False,
            "font_size":             None,
            "font_name":             None,
            "fill_color":            None,
            "alignment_horizontal":  None,
            "alignment_vertical":    None,
        }

    # Extract font properties, falling back to safe defaults if font object is None
    font_bold   = bool(cell_val.font.bold)   if cell_val.font else False
    font_italic = bool(cell_val.font.italic) if cell_val.font else False
    font_size   = cell_val.font.size         if cell_val.font else None
    font_name   = cell_val.font.name         if cell_val.font else None

    # Extract alignment, treating None alignment as unset
    align_h = cell_val.alignment.horizontal if cell_val.alignment else None
    align_v = cell_val.alignment.vertical   if cell_val.alignment else None

    return {
        "number_format":         cell_val.number_format,
        "font_bold":             font_bold,
        "font_italic":           font_italic,
        "font_size":             font_size,
        "font_name":             font_name,
        "fill_color":            _get_fill_color(cell_val),
        "alignment_horizontal":  align_h,
        "alignment_vertical":    align_v,
    }


# ──────────────────────────────────────────────────────────
# Helpers
# ──────────────────────────────────────────────────────────

# What: Determines the semantic data type label for a cell value
# Input: value (Any) — raw cell value from the values workbook
#        is_formula (bool) — True if the cell contains a formula
# Output: str — one of: "formula", "empty", "boolean", "number", "date", "text"
def _classify(value: Any, is_formula: bool) -> str:

    # Formula flag takes priority — even numeric formula results are typed "formula"
    if is_formula:
        return "formula"
    if value is None:
        return "empty"
    # bool must be checked before int because bool is a subclass of int in Python
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, (int, float)):
        return "number"
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        return "date"
    if isinstance(value, str):
        # Whitespace-only strings are treated as empty to avoid false text counts
        return "empty" if value.strip() == "" else "text"
    return "text"


# What: Converts a cell value to a JSON-safe Python type
# Input: value (Any) — raw openpyxl cell value
# Output: Any — same value, with datetime/date/time converted to ISO strings
def _serialize(value: Any) -> Any:

    # datetime must be checked before date because datetime is a subclass of date
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.isoformat()
    if isinstance(value, datetime.time):
        return str(value)
    return value


# What: Extracts the foreground fill colour of a cell as an ARGB hex string
# Input: cell — openpyxl Cell object (not MergedCell)
# Output: str | None — ARGB hex string e.g. "FFFF0000", or None if no fill / theme colour
def _get_fill_color(cell) -> str | None:
    try:
        fill = cell.fill
        if not fill or fill.fill_type in (None, "none"):
            return None
        fg = fill.fgColor
        # Only 'rgb' type yields a usable hex value; theme/indexed colours
        # require workbook theme XML and are not resolved here
        if fg and fg.type == "rgb" and fg.rgb and fg.rgb != "00000000":
            return fg.rgb
        return None
    except Exception as exc:
        logger.warning('[_get_fill_color] could not read fill — %s', exc)
        return None
