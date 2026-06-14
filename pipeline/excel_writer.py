"""
pipeline/excel_writer.py
=========================
Reusable XLSX generation + validation used by any script that needs to
write a verified Excel output from Stage 1 data.

Public functions:
  write_verified_xlsx(stage1_result, out_path)       → list[ValidationResult]
  save_stage1_json(stage1_result, file_path, out_dir) → Path
  save_validation_log(results, file_path, out_dir)    → Path
"""

from __future__ import annotations

import json
import logging
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils  import get_column_letter

from pipeline.validator import validate_sheet
from utils.file_utils   import build_output_path

logger = logging.getLogger(__name__)

FONT_NAME:         str = "Arial"
FONT_SIZE:         int = 10
MIN_COL_WIDTH:     int = 8
MAX_COL_WIDTH:     int = 40
JSON_SUFFIX:       str = "_stage1_log"
VALIDATION_SUFFIX: str = "_validation_log"


# ──────────────────────────────────────────────────────────
# Public — XLSX writer
# ──────────────────────────────────────────────────────────

# What: Creates a verified XLSX from Stage 1 data — writes each sheet, validates it,
#       discards failures, and saves only passing sheets to disk
# Input: stage1_result (dict) — complete Stage 1 output from load_workbook()
#        out_path (Path) — destination path for the output XLSX file
# Output: list[dict] — one ValidationResult dict per sheet (pass or fail)
def write_verified_xlsx(stage1_result: dict[str, Any], out_path: Path) -> list[dict]:
    logger.info('[write_verified_xlsx] START — %d sheet(s)', stage1_result["sheet_count"])

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    results: list[dict] = []

    for sheet_name, sheet_data in stage1_result["sheets"].items():
        result = _write_and_validate_sheet(wb, sheet_name, sheet_data)
        results.append(result)

        if not result["passed"]:
            if sheet_name in wb.sheetnames:
                del wb[sheet_name]
            logger.warning('[write_verified_xlsx] sheet "%s" discarded — %d discrepancy(ies)',
                           sheet_name, len(result["discrepancies"]))

    wb.save(out_path)
    logger.info('[write_verified_xlsx] END — saved to %s', out_path)
    return results


# ──────────────────────────────────────────────────────────
# Public — JSON savers
# ──────────────────────────────────────────────────────────

# What: Serialises the full Stage 1 output to a JSON audit log before XLSX generation
# Input: stage1_result (dict), file_path (Path) — source file for naming,
#        output_dir (Path) — where to write the JSON
# Output: Path — path to the written JSON file
def save_stage1_json(
    stage1_result: dict[str, Any],
    file_path:     Path,
    output_dir:    Path,
) -> Path:
    logger.info('[save_stage1_json] START')
    json_path = build_output_path(file_path, output_dir, JSON_SUFFIX, ".json")
    json_path.write_text(
        json.dumps(stage1_result, indent=2, default=str), encoding="utf-8"
    )
    logger.info('[save_stage1_json] END — %s', json_path.name)
    return json_path


# What: Writes all sheet validation results to a structured JSON log
# Input: results (list[dict]) — ValidationResult per sheet
#        file_path (Path) — source file for naming, output_dir (Path)
# Output: Path — path to the written validation log
def save_validation_log(
    results:    list[dict],
    file_path:  Path,
    output_dir: Path,
) -> Path:
    logger.info('[save_validation_log] START')

    passed  = [r["sheet_name"] for r in results if r["passed"]]
    failed  = [r for r in results if not r["passed"]]

    log = {
        "file":             file_path.name,
        "timestamp":        datetime.now().isoformat(timespec="seconds"),
        "sheets_processed": len(results),
        "sheets_passed":    len(passed),
        "sheets_discarded": len(failed),
        "passed_sheets":    passed,
        "discarded_sheets": failed,
    }

    log_path = build_output_path(file_path, output_dir, VALIDATION_SUFFIX, ".json")
    log_path.write_text(json.dumps(log, indent=2, default=str), encoding="utf-8")
    logger.info('[save_validation_log] END — %s', log_path.name)
    return log_path


# ──────────────────────────────────────────────────────────
# Internal — sheet writer + validator
# ──────────────────────────────────────────────────────────

# What: Writes one sheet to the workbook, runs validation, returns the result
# Input: wb — openpyxl Workbook, sheet_name (str), sheet_data (dict) — Stage 1 sheet
# Output: dict — ValidationResult from pipeline/validator.py
def _write_and_validate_sheet(wb, sheet_name: str, sheet_data: dict) -> dict:
    logger.debug('[_write_and_validate_sheet] START — %s', sheet_name)

    ws             = wb.create_sheet(title=sheet_name)
    written_cells  = _populate_sheet(ws, sheet_data)
    applied_merges = _apply_merges(ws, sheet_data)
    _auto_fit_columns(ws, sheet_data)

    result = validate_sheet(sheet_data, written_cells, applied_merges)
    logger.debug('[_write_and_validate_sheet] END — passed: %s', result["passed"])
    return result


# What: Writes all non-secondary cells to the worksheet; tracks written values for validation
# Input: ws — openpyxl Worksheet, sheet_data (dict) — Stage 1 sheet output
# Output: dict[tuple[int,int], any] — {(row, col): written_value}
def _populate_sheet(ws, sheet_data: dict) -> dict[tuple[int, int], Any]:
    logger.debug('[_populate_sheet] START')
    written: dict[tuple[int, int], Any] = {}

    for cell in sheet_data["cells"]:
        if cell["is_merged_secondary"]:
            continue
        value = _cell_value(cell)
        ws.cell(row=cell["row"], column=cell["col"]).value = value
        _apply_formatting(ws.cell(row=cell["row"], column=cell["col"]), cell)
        if value is not None:
            written[(cell["row"], cell["col"])] = value

    logger.debug('[_populate_sheet] END — %d cell(s) written', len(written))
    return written


# What: Returns the value to write — formula string for formula cells, value otherwise
# Input: cell (dict) — Stage 1 cell dict
# Output: any — formula string, computed value, or None
def _cell_value(cell: dict) -> Any:
    if cell["is_formula"] and cell["formula"]:
        return cell["formula"]
    return cell["value"]


# What: Applies all merge ranges to the worksheet; returns list of successfully applied ranges
# Input: ws — openpyxl Worksheet, sheet_data (dict)
# Output: list[str] — merge range strings that were successfully applied
def _apply_merges(ws, sheet_data: dict) -> list[str]:
    logger.debug('[_apply_merges] START — %d merge(s)', len(sheet_data["merged_cells"]))
    applied: list[str] = []
    for merge_range in sheet_data["merged_cells"]:
        try:
            ws.merge_cells(merge_range)
            applied.append(merge_range)
        except Exception as exc:
            logger.warning('[_apply_merges] could not apply "%s" — %s', merge_range, exc)
    logger.debug('[_apply_merges] END — %d applied', len(applied))
    return applied


# What: Applies font, fill, and alignment from Stage 1 metadata to one output cell
# Input: ws_cell — openpyxl Cell, source_cell (dict) — Stage 1 formatting fields
# Output: None — modifies ws_cell in place
def _apply_formatting(ws_cell, source_cell: dict) -> None:
    is_bold = source_cell.get("font_bold", False)
    ws_cell.font = Font(name=FONT_NAME, size=FONT_SIZE, bold=is_bold)
    fill_color = source_cell.get("fill_color")
    if fill_color:
        ws_cell.fill = PatternFill(fill_type="solid", start_color=fill_color)
    align_h = source_cell.get("alignment_horizontal") or "left"
    align_v = source_cell.get("alignment_vertical")   or "center"
    ws_cell.alignment = Alignment(horizontal=align_h, vertical=align_v)


# What: Sets each column's width to fit its longest value, capped at MAX_COL_WIDTH
# Input: ws — openpyxl Worksheet, sheet_data (dict) — Stage 1 sheet data
# Output: None — modifies column dimensions in place
def _auto_fit_columns(ws, sheet_data: dict) -> None:
    col_lengths: dict[int, int] = {}
    for cell in sheet_data["cells"]:
        if cell["is_merged_secondary"] or cell["value"] is None:
            continue
        length = len(str(cell.get("formula") or cell.get("value") or ""))
        col_lengths[cell["col"]] = max(col_lengths.get(cell["col"], MIN_COL_WIDTH), length)
    for col_num, length in col_lengths.items():
        ws.column_dimensions[get_column_letter(col_num)].width = min(length + 2, MAX_COL_WIDTH)