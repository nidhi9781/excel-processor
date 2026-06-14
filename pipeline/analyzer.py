"""
Stage 2 — Pandas Analyzer
==========================
Takes Stage 1 cell data and routes to one of three outcomes:

  text_percentage > 80%  →  llm_direct
  text_percentage <= 80% →  heuristics
    validation passed    →  structured output (Pandas only, no LLM)
    validation failed    →  llm_fallback

Structural hints are always computed and passed as LLM context
on both llm_direct and llm_fallback paths.
"""

from __future__ import annotations

import datetime
import logging
import re
from typing import Any

from openpyxl.utils import get_column_letter, column_index_from_string

logger = logging.getLogger(__name__)

TEXT_HEAVY_THRESHOLD: float = 80.0
WIDE_MERGE_RATIO:     float = 0.5
MAX_HEADER_GAP:       int   = 3
MIN_DATA_FILL_RATE:   float = 0.30

DATE_FORMATS: list[str] = [
    "%d-%b-%Y",   # 14-Mar-2026  ← most common in Indian bank exports
    "%d/%m/%Y",   # 14/03/2026
    "%d-%m-%Y",   # 14-03-2026
    "%Y-%m-%d",   # 2026-03-14
    "%d %b %Y",   # 14 Mar 2026
    "%b %d, %Y",  # Mar 14, 2026
    "%d/%m/%y",   # 14/03/26
]


# ──────────────────────────────────────────────────────────
# Public entry point
# ──────────────────────────────────────────────────────────

# What: Stage 2 entry point — analyses one sheet and determines extraction route
# Input: sheet_data (dict) — one sheet's output from Stage 1 load_workbook()
# Output: dict — sheet_name, route, is_text_heavy, raw_text_percentage,
#                effective_text_percentage, raw_distribution, effective_distribution,
#                structural_hints, heuristics (or None), llm_payload (or None)
def analyze_sheet(sheet_data: dict[str, Any]) -> dict[str, Any]:
    logger.info('[analyze_sheet] START — sheet: %s', sheet_data["name"])

    # Step 1: Reclassify text cells that are actually numbers or dates
    #         (bank exports store amounts and dates as formatted text strings)
    raw_dist       = sheet_data["data_type_distribution"]
    effective_dist = _infer_semantic_types(sheet_data["cells"], raw_dist)

    # Step 2: Compute text percentages using non-empty cell count as denominator
    non_empty          = sheet_data["non_empty_count"] or 1
    raw_text_pct       = raw_dist["text"]       / non_empty * 100
    effective_text_pct = effective_dist["text"] / non_empty * 100
    is_text_heavy      = effective_text_pct > TEXT_HEAVY_THRESHOLD

    # Step 3: Build structural helpers used by both routing paths
    cell_map  = _build_cell_map(sheet_data["cells"])
    row_stats = _compute_row_stats(sheet_data, cell_map)
    hints     = _compute_structural_hints(sheet_data, row_stats)

    base = _build_base_result(
        sheet_data, is_text_heavy,
        raw_text_pct, effective_text_pct,
        raw_dist, effective_dist, hints,
    )

    # Step 4: Route — text-heavy sheets bypass heuristics entirely
    if is_text_heavy:
        logger.info('[analyze_sheet] route: llm_direct (%.1f%% effective text)', effective_text_pct)
        return {**base, "route": "llm_direct", "heuristics": None,
                "llm_payload": _build_llm_payload(sheet_data, cell_map, hints)}

    # Step 5: Run heuristics; fall back to LLM if validation does not pass
    heuristics = _apply_heuristics(sheet_data, cell_map, row_stats, hints)
    route      = "heuristics" if heuristics["validation_passed"] else "llm_fallback"
    logger.info('[analyze_sheet] route: %s', route)

    logger.info('[analyze_sheet] END — sheet: %s', sheet_data["name"])
    return {
        **base,
        "route":      route,
        "heuristics": heuristics,
        "llm_payload": None if route == "heuristics"
                       else _build_llm_payload(sheet_data, cell_map, hints),
    }


# What: Assembles the fields common to all three routing outcomes
# Input: sheet_data, is_text_heavy, raw_text_pct, effective_text_pct,
#        raw_dist, effective_dist, hints — all computed by analyze_sheet
# Output: dict — partial result dict without route/heuristics/llm_payload
def _build_base_result(
    sheet_data:      dict[str, Any],
    is_text_heavy:   bool,
    raw_text_pct:    float,
    eff_text_pct:    float,
    raw_dist:        dict[str, int],
    effective_dist:  dict[str, int],
    hints:           dict[str, Any],
) -> dict[str, Any]:
    return {
        "sheet_name":                sheet_data["name"],
        "is_text_heavy":             is_text_heavy,
        "raw_text_percentage":       round(raw_text_pct, 1),
        "effective_text_percentage": round(eff_text_pct, 1),
        "raw_distribution":          raw_dist,
        "effective_distribution":    effective_dist,
        "structural_hints":          hints,
    }


# ──────────────────────────────────────────────────────────
# Semantic type inference
# ──────────────────────────────────────────────────────────

# What: Scans text cells and reclassifies those that are actually numbers or dates
# Input: cells (list[dict]) — cell list from Stage 1
#        raw_dist (dict[str, int]) — original data type counts from Stage 1
# Output: dict[str, int] — updated distribution with reclassified counts
def _infer_semantic_types(
    cells:    list[dict[str, Any]],
    raw_dist: dict[str, int],
) -> dict[str, int]:
    logger.debug('[_infer_semantic_types] START — raw text count: %d', raw_dist.get("text", 0))

    effective = dict(raw_dist)

    for cell in cells:
        # Only inspect non-empty text cells — all other types are already correct
        if cell["data_type"] != "text" or cell["is_empty"]:
            continue

        val = str(cell.get("value") or "").strip()
        if not val:
            continue

        # Number check takes priority over date to avoid "14" matching a date format
        if _looks_like_number(val):
            effective["text"]   -= 1
            effective["number"] += 1
        elif _looks_like_date(val):
            effective["text"] -= 1
            effective["date"] += 1

    reclassified = raw_dist.get("text", 0) - effective.get("text", 0)
    logger.debug('[_infer_semantic_types] END — reclassified %d cell(s)', reclassified)
    return effective


# What: Returns True if the string represents a number after stripping financial formatting
# Input: val (str) — raw cell string value to test
# Output: bool — True if parseable as float after cleaning commas, currency symbols, parens
def _looks_like_number(val: str) -> bool:

    # Remove commas (thousands separator), spaces, and parentheses (negative notation)
    cleaned = val.replace(",", "").replace(" ", "").replace("(", "-").replace(")", "")
    # Remove common currency symbols used in Indian and international bank exports
    cleaned = re.sub(r"[₹$€£¥]", "", cleaned)

    if not cleaned or cleaned == "-":
        return False

    try:
        float(cleaned)
        return True
    except ValueError:
        return False


# What: Returns True if the string matches any date format common in bank exports
# Input: val (str) — raw cell string value to test
# Output: bool — True if parseable as a date using any format in DATE_FORMATS
def _looks_like_date(val: str) -> bool:

    for fmt in DATE_FORMATS:
        try:
            datetime.datetime.strptime(val, fmt)
            return True
        except ValueError:
            continue
    return False


# ──────────────────────────────────────────────────────────
# Cell map helper
# ──────────────────────────────────────────────────────────

# What: Builds an O(1) coordinate lookup from the flat cell list
# Input: cells (list[dict]) — cell list from Stage 1
# Output: dict[tuple[int, int], dict] — (row, col) → cell dict
def _build_cell_map(cells: list[dict[str, Any]]) -> dict[tuple[int, int], dict]:
    logger.debug('[_build_cell_map] START — %d cells', len(cells))
    cell_map = {(c["row"], c["col"]): c for c in cells}
    logger.debug('[_build_cell_map] END — %d entries', len(cell_map))
    return cell_map


# ──────────────────────────────────────────────────────────
# Row statistics
# ──────────────────────────────────────────────────────────

# What: Computes per-row statistics (empty, bold, formula, merge density) for every row
# Input: sheet_data (dict) — Stage 1 sheet output
#        cell_map (dict) — (row, col) → cell dict
# Output: dict[int, dict] — row number → stats dict with non_empty_count, is_wide_merge, etc.
def _compute_row_stats(
    sheet_data: dict[str, Any],
    cell_map:   dict[tuple[int, int], dict],
) -> dict[int, dict[str, Any]]:
    logger.debug('[_compute_row_stats] START — max_row: %d', sheet_data["max_row"])

    max_row = sheet_data["max_row"]
    max_col = sheet_data["max_col"] or 1
    stats:   dict[int, dict[str, Any]] = {}

    for r in range(1, max_row + 1):
        stats[r] = _compute_single_row_stats(r, max_col, cell_map)

    logger.debug('[_compute_row_stats] END — %d rows computed', len(stats))
    return stats


# What: Computes statistics for a single row by inspecting each cell in the row
# Input: row (int) — row number to analyse
#        max_col (int) — rightmost column in the sheet
#        cell_map (dict) — (row, col) → cell dict
# Output: dict — non_empty_count, is_fully_empty, has_formula, has_bold,
#                merge_count, max_merge_span, is_wide_merge, occupied_cols
def _compute_single_row_stats(
    row:      int,
    max_col:  int,
    cell_map: dict[tuple[int, int], dict],
) -> dict[str, Any]:
    non_empty_cells: list[dict] = []
    merge_spans:     list[int]  = []
    has_formula = False
    has_bold    = False

    for c in range(1, max_col + 1):
        cell = cell_map.get((row, c))
        if cell is None or cell["is_merged_secondary"]:
            continue

        if not cell["is_empty"]:
            non_empty_cells.append(cell)
            if cell["is_formula"]:
                has_formula = True
            if cell["font_bold"]:
                has_bold = True

        # Collect merge spans only from master cells to avoid double-counting
        if cell["is_merged"] and cell["merge_range"]:
            merge_spans.append(_get_col_span(cell["merge_range"]))

    max_span  = max(merge_spans, default=0)
    non_empty = len(non_empty_cells)

    return {
        "non_empty_count": non_empty,
        "is_fully_empty":  non_empty == 0,
        "has_formula":     has_formula,
        "has_bold":        has_bold,
        "merge_count":     len(merge_spans),
        "max_merge_span":  max_span,
        "is_wide_merge":   max_span >= max_col * WIDE_MERGE_RATIO,
        "occupied_cols":   {cell["col"] for cell in non_empty_cells},
    }


# What: Returns the number of columns spanned by a merge range string
# Input: merge_range_str (str) — e.g. "B2:I9"
# Output: int — column span count, or 1 if the string cannot be parsed
def _get_col_span(merge_range_str: str) -> int:
    try:
        start, end   = merge_range_str.split(":")
        start_letter = re.match(r"([A-Za-z]+)", start).group(1).upper()
        end_letter   = re.match(r"([A-Za-z]+)", end).group(1).upper()
        return (column_index_from_string(end_letter)
                - column_index_from_string(start_letter) + 1)
    except Exception as exc:
        logger.warning('[_get_col_span] could not parse "%s" — %s', merge_range_str, exc)
        return 1


# ──────────────────────────────────────────────────────────
# Structural hints
# ──────────────────────────────────────────────────────────

# What: Detects structural zones (header block, column headers, data, totals) using row stats
# Input: sheet_data (dict) — Stage 1 sheet output
#        row_stats (dict) — per-row statistics from _compute_row_stats
# Output: dict — empty_rows, formula_rows, bold_rows, wide_merge_rows,
#                likely_header_block_rows, likely_column_header_row,
#                likely_data_start_row, likely_total_rows, section_boundaries
def _compute_structural_hints(
    sheet_data: dict[str, Any],
    row_stats:  dict[int, dict[str, Any]],
) -> dict[str, Any]:
    logger.debug('[_compute_structural_hints] START')

    # Step 1: Classify rows into basic categories for downstream zone detection
    empty_rows      = sorted(r for r, s in row_stats.items() if s["is_fully_empty"])
    formula_rows    = sorted(r for r, s in row_stats.items() if s["has_formula"])
    bold_rows       = sorted(r for r, s in row_stats.items() if s["has_bold"])
    wide_merge_rows = sorted(r for r, s in row_stats.items() if s["is_wide_merge"])

    # Step 2: Identify the header block — contiguous wide-merge rows at the top of the sheet
    header_block_rows = _find_header_block(row_stats, wide_merge_rows)
    header_end        = max(header_block_rows, default=0)

    # Step 3: Locate the table start, column header row, and data start after the header block
    table_start, col_header, data_start = _find_table_boundaries(
        row_stats, header_end, sheet_data["max_row"]
    )

    # Step 4: Formula rows in the bottom third of the sheet are likely totals/summaries
    likely_total_rows = _find_total_rows(formula_rows, sheet_data["max_row"])

    hints = {
        "empty_rows":               empty_rows,
        "formula_rows":             formula_rows,
        "bold_rows":                bold_rows,
        "wide_merge_rows":          wide_merge_rows,
        "section_boundaries":       empty_rows,
        "likely_header_block_rows": sorted(set(header_block_rows)),
        "likely_table_start_row":   table_start,
        "likely_column_header_row": col_header,
        "likely_data_start_row":    data_start,
        "likely_total_rows":        likely_total_rows,
    }

    logger.debug('[_compute_structural_hints] END — header block rows: %s, '
                 'col header: %s, data start: %s',
                 header_block_rows[:5], col_header, data_start)
    return hints


# What: Finds rows belonging to the header/metadata block using wide-merge density
# Input: row_stats (dict) — per-row stats
#        wide_merge_rows (list[int]) — rows containing wide merged cells
# Output: list[int] — non-empty rows up to and including the last contiguous wide-merge row
def _find_header_block(
    row_stats:       dict[int, dict],
    wide_merge_rows: list[int],
) -> list[int]:

    if not wide_merge_rows:
        return []

    # Expand the header boundary row by row; stop when the gap exceeds MAX_HEADER_GAP
    frontier = wide_merge_rows[0]
    for r in wide_merge_rows:
        if r - frontier <= MAX_HEADER_GAP:
            frontier = r
        else:
            break

    # Include all non-empty rows up to the frontier — empty rows inside the header are gaps
    return [r for r in range(1, frontier + 1) if not row_stats[r]["is_fully_empty"]]


# What: Locates the table start row, column header row, and first data row after the header block
# Input: row_stats (dict) — per-row stats
#        header_end (int) — last row of the header block
#        max_row (int) — last row in the sheet
# Output: tuple[int|None, int|None, int|None] — (table_start, col_header_row, data_start_row)
def _find_table_boundaries(
    row_stats:  dict[int, dict],
    header_end: int,
    max_row:    int,
) -> tuple[int | None, int | None, int | None]:

    table_start: int | None = None
    col_header:  int | None = None
    data_start:  int | None = None

    for r in range(header_end + 1, max_row + 1):
        if row_stats[r]["is_fully_empty"]:
            continue
        if table_start is None:
            # First non-empty row after the header block is the likely column header row
            table_start = r
            col_header  = r
        elif data_start is None:
            # Second non-empty row is where actual data begins
            data_start = r
            break

    # If only one non-empty row was found after the header, data starts on the next row
    if col_header is not None and data_start is None:
        next_row   = col_header + 1
        data_start = next_row if next_row <= max_row else None

    return table_start, col_header, data_start


# What: Identifies rows that are likely totals or summaries based on formula concentration
# Input: formula_rows (list[int]) — all rows containing at least one formula
#        max_row (int) — last row in the sheet
# Output: list[int] — formula rows in the bottom third of the sheet
def _find_total_rows(formula_rows: list[int], max_row: int) -> list[int]:

    # Totals and summaries are typically in the final rows of a report
    bottom_cutoff = max_row * 2 // 3
    return [r for r in formula_rows if r >= bottom_cutoff]


# ──────────────────────────────────────────────────────────
# Heuristics path
# ──────────────────────────────────────────────────────────

# What: Applies heuristics to detect tables and validates the result
# Input: sheet_data (dict) — Stage 1 sheet output
#        cell_map (dict) — (row, col) → cell dict
#        row_stats (dict) — per-row statistics
#        hints (dict) — structural hints from _compute_structural_hints
# Output: dict — detected_tables, validation_passed, validation_errors
def _apply_heuristics(
    sheet_data: dict[str, Any],
    cell_map:   dict[tuple[int, int], dict],
    row_stats:  dict[int, dict[str, Any]],
    hints:      dict[str, Any],
) -> dict[str, Any]:
    logger.debug('[_apply_heuristics] START')

    detected = _detect_tables(sheet_data, cell_map, row_stats, hints)
    passed, errors = _validate_tables(detected)

    logger.debug('[_apply_heuristics] END — tables: %d, passed: %s', len(detected), passed)
    return {
        "detected_tables":   detected,
        "validation_passed": passed,
        "validation_errors": errors,
    }


# What: Detects structured table regions using column header and data row heuristics
# Input: sheet_data, cell_map, row_stats, hints — all from upstream pipeline steps
# Output: list[dict] — list of detected tables with column_headers, data_rows, total_rows
def _detect_tables(
    sheet_data: dict[str, Any],
    cell_map:   dict[tuple[int, int], dict],
    row_stats:  dict[int, dict[str, Any]],
    hints:      dict[str, Any],
) -> list[dict[str, Any]]:
    logger.debug('[_detect_tables] START')

    col_header_r  = hints["likely_column_header_row"]
    data_start_r  = hints["likely_data_start_row"]

    # Cannot detect a table without both a header row and a data start row
    if col_header_r is None or data_start_r is None:
        logger.warning('[_detect_tables] insufficient structural signals — no table detected')
        return []

    col_headers = _extract_column_headers(col_header_r, sheet_data["max_col"], cell_map)
    if not col_headers:
        logger.warning('[_detect_tables] no column headers found at row %d', col_header_r)
        return []

    data_rows  = _collect_data_rows(data_start_r, sheet_data, cell_map, row_stats, col_headers, hints)
    total_rows = _collect_total_rows(hints["likely_total_rows"], cell_map, row_stats, col_headers)

    table = {
        "title":          None,
        "header_row":     col_header_r,
        "column_headers": col_headers,
        "data_rows":      data_rows,
        "total_rows":     total_rows,
        "row_count":      len(data_rows),
        "col_count":      len(col_headers),
    }

    logger.debug('[_detect_tables] END — %d data rows, %d total rows',
                 len(data_rows), len(total_rows))
    return [table]


# What: Reads the column header labels from the identified header row
# Input: header_row (int) — row number of the column header row
#        max_col (int) — rightmost column in the sheet
#        cell_map (dict) — (row, col) → cell dict
# Output: dict[int, str] — column number → header label string
def _extract_column_headers(
    header_row: int,
    max_col:    int,
    cell_map:   dict[tuple[int, int], dict],
) -> dict[int, str]:
    col_headers: dict[int, str] = {}
    for col in range(1, max_col + 1):
        cell = cell_map.get((header_row, col))
        if cell and not cell["is_empty"] and not cell["is_merged_secondary"]:
            label = (cell["formula"] if cell["is_formula"]
                     else str(cell["value"] or "")).strip()
            if label:
                col_headers[col] = label
    return col_headers


# What: Collects all data rows between data_start and the end of the sheet
# Input: data_start_r, sheet_data, cell_map, row_stats, col_headers, hints — pipeline context
# Output: list[dict] — each dict has "row" and "cells" (header → value mapping)
def _collect_data_rows(
    data_start_r: int,
    sheet_data:   dict[str, Any],
    cell_map:     dict[tuple[int, int], dict],
    row_stats:    dict[int, dict[str, Any]],
    col_headers:  dict[int, str],
    hints:        dict[str, Any],
) -> list[dict[str, Any]]:
    excluded = set(hints["likely_total_rows"]) | set(hints["likely_header_block_rows"])
    data_rows: list[dict[str, Any]] = []

    for r in range(data_start_r, sheet_data["max_row"] + 1):
        if row_stats[r]["is_fully_empty"] or r in excluded:
            continue
        data_rows.append(_build_row_record(r, col_headers, cell_map))

    return data_rows


# What: Collects total/summary rows identified by formula concentration
# Input: total_row_numbers (list[int]) — row numbers flagged as totals
#        cell_map, row_stats, col_headers — pipeline context
# Output: list[dict] — same structure as data rows
def _collect_total_rows(
    total_row_numbers: list[int],
    cell_map:          dict[tuple[int, int], dict],
    row_stats:         dict[int, dict[str, Any]],
    col_headers:       dict[int, str],
) -> list[dict[str, Any]]:
    total_rows: list[dict[str, Any]] = []
    for r in sorted(total_row_numbers):
        if not row_stats[r]["is_fully_empty"]:
            total_rows.append(_build_row_record(r, col_headers, cell_map))
    return total_rows


# What: Builds a single row record mapping column header labels to cell values
# Input: row (int) — row number
#        col_headers (dict[int, str]) — column number → header label
#        cell_map (dict) — (row, col) → cell dict
# Output: dict — {"row": int, "cells": {header_label: value}}
def _build_row_record(
    row:         int,
    col_headers: dict[int, str],
    cell_map:    dict[tuple[int, int], dict],
) -> dict[str, Any]:
    cells: dict[str, Any] = {}
    for col, header in col_headers.items():
        cell = cell_map.get((row, col))
        if cell and not cell["is_empty"] and not cell["is_merged_secondary"]:
            cells[header] = cell["formula"] if cell["is_formula"] else cell["value"]
        else:
            cells[header] = None
    return {"row": row, "cells": cells}


# ──────────────────────────────────────────────────────────
# Heuristics validation
# ──────────────────────────────────────────────────────────

# What: Validates detected tables against the four flowchart rules
# Input: detected_tables (list[dict]) — output of _detect_tables
# Output: tuple[bool, list[str]] — (passed, list of error messages)
def _validate_tables(
    detected_tables: list[dict[str, Any]],
) -> tuple[bool, list[str]]:
    logger.debug('[_validate_tables] START — %d table(s)', len(detected_tables))
    errors: list[str] = []

    if not detected_tables:
        errors.append("No tables detected — insufficient structural signals.")
        return False, errors

    for i, table in enumerate(detected_tables, 1):
        errors.extend(_validate_single_table(i, table))

    passed = len(errors) == 0
    logger.debug('[_validate_tables] END — passed: %s, errors: %d', passed, len(errors))
    return passed, errors


# What: Runs the four validation checks on a single detected table
# Input: index (int) — table number for error messages
#        table (dict) — detected table dict from _detect_tables
# Output: list[str] — list of validation error strings (empty if all checks pass)
def _validate_single_table(index: int, table: dict[str, Any]) -> list[str]:
    label  = f"Table {index}"
    errors: list[str] = []

    # Check 1: Headers must exist
    if not table["column_headers"]:
        errors.append(f"{label}: no column headers found.")

    # Check 2: Labels must be unique — duplicate headers break downstream key mapping
    headers = list(table["column_headers"].values())
    dupes   = [h for h in set(headers) if headers.count(h) > 1]
    if dupes:
        errors.append(f"{label}: duplicate column headers: {dupes}.")

    # Check 3: At least one data row must exist
    if not table["data_rows"]:
        errors.append(f"{label}: no data rows found.")
    else:
        # Check 4: Rows must not be too sparse — low fill rate indicates wrong table boundary
        fill_rates = [
            sum(1 for v in row["cells"].values() if v is not None)
            / max(len(row["cells"]), 1)
            for row in table["data_rows"]
        ]
        avg_fill = sum(fill_rates) / len(fill_rates)
        if avg_fill < MIN_DATA_FILL_RATE:
            errors.append(
                f"{label}: data rows too sparse "
                f"(avg {avg_fill:.0%} fill — expected >= {MIN_DATA_FILL_RATE:.0%})."
            )

    return errors


# ──────────────────────────────────────────────────────────
# LLM payload
# ──────────────────────────────────────────────────────────

# What: Builds the payload that Stage 3 (LLM) will receive for analysis
# Input: sheet_data (dict) — Stage 1 sheet output
#        cell_map (dict) — (row, col) → cell dict
#        hints (dict) — structural hints from _compute_structural_hints
# Output: dict — text_representation, structural_context, extraction_targets
def _build_llm_payload(
    sheet_data: dict[str, Any],
    cell_map:   dict[tuple[int, int], dict],
    hints:      dict[str, Any],
) -> dict[str, Any]:
    logger.debug('[_build_llm_payload] START')

    payload = {
        "text_representation": _to_text_repr(sheet_data, cell_map),
        "structural_context":  _hints_to_text(hints, sheet_data),
        "extraction_targets":  ["header_block", "transaction_table"],
    }

    logger.debug('[_build_llm_payload] END — text_repr length: %d chars',
                 len(payload["text_representation"]))
    return payload


# What: Renders the sheet as a line-per-row text grid for LLM consumption
# Input: sheet_data (dict) — Stage 1 sheet output
#        cell_map (dict) — (row, col) → cell dict
# Output: str — multi-line string with one row per line in "Row N: ColRef=Value [merged X:Y]" format
def _to_text_repr(
    sheet_data: dict[str, Any],
    cell_map:   dict[tuple[int, int], dict],
) -> str:
    logger.debug('[_to_text_repr] START')

    max_row = sheet_data["max_row"]
    max_col = sheet_data["max_col"] or 1
    lines   = [
        f"Sheet: {sheet_data['name']}",
        f"Dimensions: {sheet_data['dimensions']}",
        f"Merged ranges: {', '.join(sheet_data['merged_cells']) or 'none'}",
        "",
    ]

    for r in range(1, max_row + 1):
        row_parts = _render_row(r, max_col, cell_map)
        lines.append(f"Row {r}: " + (", ".join(row_parts) if row_parts else "[empty]"))

    logger.debug('[_to_text_repr] END — %d lines', len(lines))
    return "\n".join(lines)


# What: Renders all non-empty, non-secondary cells in a single row as "ColRef=Value" strings
# Input: row (int) — row number to render
#        max_col (int) — rightmost column
#        cell_map (dict) — (row, col) → cell dict
# Output: list[str] — list of "ColRef=Value [merged X:Y]" strings for each non-empty cell
def _render_row(
    row:      int,
    max_col:  int,
    cell_map: dict[tuple[int, int], dict],
) -> list[str]:
    parts: list[str]      = []
    seen_merges: set[str] = set()

    for c in range(1, max_col + 1):
        cell = cell_map.get((row, c))
        if cell is None or cell["is_merged_secondary"] or cell["is_empty"]:
            continue

        val = (cell["formula"] if cell["is_formula"]
               else str(cell["value"] or "")).strip()
        ref = f"{get_column_letter(c)}{row}"

        # Add merge annotation only once per range to avoid cluttering the output
        merge_note = ""
        if cell["is_merged"] and cell["merge_range"]:
            rng = cell["merge_range"]
            if rng not in seen_merges:
                merge_note = f" [merged {rng}]"
                seen_merges.add(rng)

        parts.append(f"{ref}={val}{merge_note}")

    return parts


# What: Converts structural hints into natural language for use in the LLM system prompt
# Input: hints (dict) — structural hints from _compute_structural_hints
#        sheet_data (dict) — Stage 1 sheet output (for name and dimensions)
# Output: str — multi-line context block describing the sheet structure and extraction targets
def _hints_to_text(hints: dict[str, Any], sheet_data: dict[str, Any]) -> str:
    parts = [
        f"Sheet name: {sheet_data['name']}",
        f"Dimensions: {sheet_data['dimensions']}",
        "",
        "Structural analysis:",
    ]

    hb = hints["likely_header_block_rows"]
    if hb:
        parts.append(
            f"• Rows {hb[0]}–{hb[-1]} form a metadata header block "
            "(wide merged cells, label-value layout — account/report info)."
        )

    if hints["likely_column_header_row"]:
        parts.append(
            f"• Row {hints['likely_column_header_row']} is likely the "
            "column header row for the main data table."
        )

    if hints["likely_data_start_row"]:
        parts.append(
            f"• Transaction / data rows likely begin at row {hints['likely_data_start_row']}."
        )

    if hints["likely_total_rows"]:
        parts.append(
            f"• Row(s) {hints['likely_total_rows']} contain formula-based totals or summaries."
        )

    if hints["empty_rows"]:
        parts.append(f"• Empty rows (section dividers): {hints['empty_rows']}.")

    parts += [
        "",
        "Extract the following two sections as separate JSON objects:",
        "  1. header_block — all metadata from the top section: report title, account number, "
        "account holder name, currency, date range, and any other key-value pairs present.",
        "  2. transaction_table — the complete data table: column headers, all data rows, "
        "and any totals/summary rows.",
    ]

    return "\n".join(parts)
