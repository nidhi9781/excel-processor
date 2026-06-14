"""
pipeline/validator.py
======================
Two validation modes:

  1. validate_sheet(stage1_sheet_data, written_cells, applied_merges)
     — Used by verify_extraction.py to validate the XLSX it just wrote.
     — Compares Stage 1 source dict against in-memory written_cells tracking.

  2. validate_against_source(json_sheet, fresh_sheet)
     — Used by run_validator.py as a standalone component.
     — Compares Stage 1 JSON-captured data against a fresh re-read of the
       original Excel file to confirm Stage 1 captured everything correctly.

Both modes check: cell values, formula strings, and merge ranges.
Both return the same ValidationResult dict structure.
"""

from __future__ import annotations

import logging
from typing import Any

logger = logging.getLogger(__name__)

NUMERIC_TOLERANCE: float = 1e-9   # tolerance for floating-point value comparison


# ──────────────────────────────────────────────────────────
# Public entry point
# ──────────────────────────────────────────────────────────

# What: Validates one sheet — compares Stage 1 source data against written cells and merges
# Input: stage1_sheet_data (dict) — one sheet's Stage 1 output
#        written_cells (dict)  — {(row, col): value} tracked during sheet population
#        applied_merges (list[str]) — merge range strings successfully applied to the sheet
# Output: dict — sheet_name, passed, source_cell_count, written_cell_count,
#                source_merge_count, written_merge_count, discrepancies list
def validate_sheet(
    stage1_sheet_data: dict[str, Any],
    written_cells:     dict[tuple[int, int], Any],
    applied_merges:    list[str],
) -> dict[str, Any]:
    logger.info('[validate_sheet] START — sheet: %s', stage1_sheet_data["name"])

    # Step 1: Build a lookup of source cells that should appear in the output
    #         (non-empty, non-secondary cells only — secondary cells are intentionally blank)
    source_map = _build_source_map(stage1_sheet_data["cells"])

    # Step 2: Run all three checks and collect discrepancies
    discrepancies: list[dict] = []
    discrepancies.extend(_check_cells(source_map, written_cells))
    discrepancies.extend(_check_merges(stage1_sheet_data["merged_cells"], applied_merges))

    passed = len(discrepancies) == 0

    result = {
        "sheet_name":         stage1_sheet_data["name"],
        "passed":             passed,
        "source_cell_count":  len(source_map),
        "written_cell_count": len([v for v in written_cells.values() if v is not None]),
        "source_merge_count": len(stage1_sheet_data["merged_cells"]),
        "written_merge_count":len(applied_merges),
        "discrepancies":      discrepancies,
    }

    logger.info('[validate_sheet] END — passed: %s, discrepancies: %d', passed, len(discrepancies))
    return result


# ──────────────────────────────────────────────────────────
# Source map builder
# ──────────────────────────────────────────────────────────

# What: Builds a (row, col) → cell dict for all non-empty, non-secondary source cells
# Input: cells (list[dict]) — flat cell list from Stage 1 sheet output
# Output: dict[tuple[int,int], dict] — only cells that should appear in the output
def _build_source_map(cells: list[dict[str, Any]]) -> dict[tuple[int, int], dict]:
    logger.debug('[_build_source_map] START — %d total cells', len(cells))

    source_map = {
        (c["row"], c["col"]): c
        for c in cells
        if not c["is_empty"] and not c["is_merged_secondary"]
    }

    logger.debug('[_build_source_map] END — %d non-empty source cells', len(source_map))
    return source_map


# ──────────────────────────────────────────────────────────
# Standalone validation mode  (run_validator.py)
# ──────────────────────────────────────────────────────────

# What: Standalone validator — compares JSON-captured sheet data against a fresh
#       re-read of the original Excel file to confirm Stage 1 captured everything correctly
# Input: json_sheet (dict) — one sheet's data loaded from the Stage 1 JSON log file
#        fresh_sheet (dict) — same sheet re-extracted live from the original Excel via Stage 1
# Output: dict — sheet_name, passed, json_cell_count, fresh_cell_count,
#                json_merge_count, fresh_merge_count, discrepancies list
def validate_against_source(
    json_sheet:   dict[str, Any],
    fresh_sheet:  dict[str, Any],
) -> dict[str, Any]:
    logger.info('[validate_against_source] START — sheet: %s', json_sheet["name"])

    # Step 1: Build cell lookups for both the JSON-captured data and the fresh extraction
    json_map  = _build_source_map(json_sheet["cells"])
    fresh_map = _build_source_map(fresh_sheet["cells"])

    # Step 2: Compare cells both ways — JSON vs fresh, and fresh vs JSON
    discrepancies: list[dict] = []
    discrepancies.extend(_check_against_fresh(json_map, fresh_map))

    # Step 3: Compare merge ranges
    discrepancies.extend(_check_merges(json_sheet["merged_cells"], fresh_sheet["merged_cells"]))

    passed = len(discrepancies) == 0

    result = {
        "sheet_name":        json_sheet["name"],
        "passed":            passed,
        "json_cell_count":   len(json_map),
        "fresh_cell_count":  len(fresh_map),
        "json_merge_count":  len(json_sheet["merged_cells"]),
        "fresh_merge_count": len(fresh_sheet["merged_cells"]),
        "discrepancies":     discrepancies,
    }

    logger.info('[validate_against_source] END — passed: %s, discrepancies: %d',
                passed, len(discrepancies))
    return result


# What: Compares every JSON-captured cell against its counterpart in the fresh extraction
#       and flags cells that exist in one but not the other
# Input: json_map (dict) — (row, col) → cell dict from Stage 1 JSON
#        fresh_map (dict) — (row, col) → cell dict from fresh Stage 1 re-read
# Output: list[dict] — discrepancy records for mismatches and missing cells
def _check_against_fresh(
    json_map:  dict[tuple[int, int], dict],
    fresh_map: dict[tuple[int, int], dict],
) -> list[dict]:
    logger.debug('[_check_against_fresh] START — json: %d, fresh: %d',
                 len(json_map), len(fresh_map))

    discrepancies: list[dict] = []

    # Check every JSON cell exists in fresh and values match
    for (row, col), json_cell in json_map.items():
        coord       = json_cell["coordinate"]
        fresh_cell  = fresh_map.get((row, col))

        if fresh_cell is None:
            # Cell was captured in JSON but is missing from the fresh extraction
            discrepancies.append(_discrepancy(
                "missing_in_fresh", coord,
                str(json_cell.get("formula") or json_cell.get("value")),
                "(not found in fresh read)",
            ))
            continue

        # Compare formula strings for formula cells
        if json_cell["is_formula"]:
            discrepancies.extend(_check_formula(coord, json_cell.get("formula"),
                                                fresh_cell.get("formula")))
        else:
            # Compare plain values for non-formula cells
            discrepancies.extend(_check_value(coord, json_cell.get("value"),
                                              fresh_cell.get("value")))

    # Check for cells in fresh that were not captured in the JSON at all
    for (row, col), fresh_cell in fresh_map.items():
        if (row, col) not in json_map:
            discrepancies.append(_discrepancy(
                "missing_in_json", fresh_cell["coordinate"],
                "(not captured in JSON)",
                str(fresh_cell.get("formula") or fresh_cell.get("value")),
            ))

    logger.debug('[_check_against_fresh] END — %d discrepancy(ies)', len(discrepancies))
    return discrepancies


# ──────────────────────────────────────────────────────────
# Cell value and formula checks  (shared by both modes)
# ──────────────────────────────────────────────────────────

# What: Checks every source cell against what was written — value and formula string
# Input: source_map (dict) — (row, col) → Stage 1 cell dict
#        written_cells (dict) — (row, col) → value that was written to the worksheet
# Output: list[dict] — discrepancy records for any mismatches or missing cells
def _check_cells(
    source_map:    dict[tuple[int, int], dict],
    written_cells: dict[tuple[int, int], Any],
) -> list[dict]:
    logger.debug('[_check_cells] START — %d source cells', len(source_map))

    discrepancies: list[dict] = []

    for (row, col), source_cell in source_map.items():
        coord = source_cell["coordinate"]

        # Check 1: Cell must exist in the written output
        if (row, col) not in written_cells or written_cells[(row, col)] is None:
            discrepancies.append(_discrepancy(
                dtype="missing_in_output",
                coordinate=coord,
                expected=str(source_cell.get("formula") or source_cell.get("value")),
                actual="(not written)",
            ))
            continue

        written_val = written_cells[(row, col)]

        # Check 2: Formula cells — compare formula strings exactly
        if source_cell["is_formula"]:
            discrepancies.extend(
                _check_formula(coord, source_cell["formula"], written_val)
            )
        else:
            # Check 3: Value cells — compare with numeric tolerance
            discrepancies.extend(
                _check_value(coord, source_cell["value"], written_val)
            )

    logger.debug('[_check_cells] END — %d discrepancy(ies)', len(discrepancies))
    return discrepancies


# What: Compares a formula string from source against what was written to the cell
# Input: coordinate (str) — e.g. "B13", source_formula (str) — e.g. "=SUM(A1:A5)",
#        written_val (any) — value that was written to the output cell
# Output: list[dict] — zero or one discrepancy record
def _check_formula(
    coordinate:     str,
    source_formula: str | None,
    written_val:    Any,
) -> list[dict]:

    # Normalise both sides to stripped strings for comparison
    expected = (source_formula or "").strip()
    actual   = (str(written_val) if written_val is not None else "").strip()

    if expected != actual:
        return [_discrepancy("formula_mismatch", coordinate, expected, actual)]
    return []


# What: Compares a plain cell value from source against what was written
# Input: coordinate (str), source_value (any), written_val (any)
# Output: list[dict] — zero or one discrepancy record
def _check_value(
    coordinate:   str,
    source_value: Any,
    written_val:  Any,
) -> list[dict]:

    if not _are_equal(source_value, written_val):
        return [_discrepancy(
            "value_mismatch", coordinate,
            str(source_value), str(written_val),
        )]
    return []


# ──────────────────────────────────────────────────────────
# Merge range check
# ──────────────────────────────────────────────────────────

# What: Checks that every source merge range was applied and no extra ranges were added
# Input: source_merges (list[str]) — merge ranges from Stage 1 (e.g. ["A1:E1", "B2:I2"])
#        applied_merges (list[str]) — ranges actually applied to the output worksheet
# Output: list[dict] — discrepancy records for missing or extra merge ranges
def _check_merges(
    source_merges:  list[str],
    applied_merges: list[str],
) -> list[dict]:
    logger.debug('[_check_merges] START — source: %d, applied: %d',
                 len(source_merges), len(applied_merges))

    source_set  = set(source_merges)
    applied_set = set(applied_merges)
    discrepancies: list[dict] = []

    # Flag source merges that were not applied to the output
    for rng in source_set - applied_set:
        discrepancies.append(_discrepancy(
            dtype="merge_missing", coordinate="", expected=rng, actual="(not applied)"
        ))

    # Flag extra merges in the output that were not in the source
    for rng in applied_set - source_set:
        discrepancies.append(_discrepancy(
            dtype="merge_extra", coordinate="", expected="(none)", actual=rng
        ))

    logger.debug('[_check_merges] END — %d discrepancy(ies)', len(discrepancies))
    return discrepancies


# ──────────────────────────────────────────────────────────
# Helpers
# ──────────────────────────────────────────────────────────

# What: Returns True if two values are considered equal — handles numeric tolerance and None
# Input: a (any) — first value, b (any) — second value
# Output: bool — True if values are equal within tolerance
def _are_equal(a: Any, b: Any) -> bool:

    # Both None → equal
    if a is None and b is None:
        return True

    # One None → not equal
    if a is None or b is None:
        return False

    # Try numeric comparison first (handles int vs float and float precision)
    try:
        return abs(float(str(a)) - float(str(b))) <= NUMERIC_TOLERANCE
    except (ValueError, TypeError):
        pass

    # Fall back to string comparison with whitespace normalisation
    return str(a).strip() == str(b).strip()


# What: Builds a standardised discrepancy record dict
# Input: dtype (str) — discrepancy type label
#        coordinate (str) — Excel coordinate e.g. "B13" (empty for merge discrepancies)
#        expected (str) — what Stage 1 source had
#        actual (str) — what the output contained
# Output: dict — {type, coordinate, expected, actual}
def _discrepancy(dtype: str, coordinate: str, expected: str, actual: str) -> dict:
    return {
        "type":       dtype,
        "coordinate": coordinate,
        "expected":   expected,
        "actual":     actual,
    }