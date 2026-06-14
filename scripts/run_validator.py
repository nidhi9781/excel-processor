"""
scripts/run_validator.py
=========================
Standalone validator. Reads a Stage 1 JSON log and the original Excel file,
then compares them cell-by-cell to confirm Stage 1 captured the data correctly.

Checks per sheet:
  - Cell values      — JSON-captured value must match fresh Excel read
  - Formula strings  — JSON-captured formula must match fresh Excel read
  - Merge ranges     — JSON-captured merges must match fresh Excel read

Sheets that fail are flagged. A validation report JSON is written to the
same folder as the JSON log.

Usage:
    python scripts/run_validator.py <json_file> <excel_file>

Examples:
    python scripts/run_validator.py output/myfile_stage1_log.json input/myfile.xlsx
"""

from __future__ import annotations

import json
import logging
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from pipeline.loader    import load_workbook
from pipeline.validator import validate_against_source
from utils.file_utils   import ensure_output_folder

logging.basicConfig(level=logging.WARNING)
logger = logging.getLogger(__name__)

REPORT_SUFFIX: str = "_validation_report"


# ──────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────

# What: CLI entry point — loads JSON + Excel, runs validation, writes report
# Input: sys.argv[1] — path to Stage 1 JSON log file
#        sys.argv[2] — path to original Excel file
# Output: None — prints results to stdout; writes validation report JSON
def main() -> None:
    logger.info('[main] START')

    # Step 1: Validate that both arguments were provided
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    json_path, excel_path = _resolve_args()

    # Step 2: Load Stage 1 JSON (previously captured data)
    json_data = _load_json(json_path)

    # Step 3: Re-read original Excel via Stage 1 (fresh ground truth)
    fresh_data = _run_stage1(excel_path)

    # Step 4: Validate sheet by sheet
    results = _validate_all_sheets(json_data, fresh_data)

    # Step 5: Write validation report and print summary
    _save_report(results, json_path, excel_path)
    _print_summary(results)

    logger.info('[main] END')


# What: Parses and validates the two required path arguments from CLI
# Input: sys.argv — json file path as first arg, excel file path as second
# Output: tuple[Path, Path] — (json_path, excel_path), both confirmed to exist
def _resolve_args() -> tuple[Path, Path]:
    logger.debug('[_resolve_args] START')

    json_path  = Path(sys.argv[1])
    excel_path = Path(sys.argv[2])

    # Guard: both files must exist before we attempt to load either
    if not json_path.exists():
        print(f"\nERROR: JSON file not found — {json_path}")
        sys.exit(1)
    if not excel_path.exists():
        print(f"\nERROR: Excel file not found — {excel_path}")
        sys.exit(1)

    print(f"\nJSON log   : {json_path.resolve()}")
    print(f"Excel file : {excel_path.resolve()}")

    logger.debug('[_resolve_args] END')
    return json_path, excel_path


# ──────────────────────────────────────────────────────────
# Data loaders
# ──────────────────────────────────────────────────────────

# What: Loads and parses the Stage 1 JSON log file from disk
# Input: json_path (Path) — path to the Stage 1 JSON log file
# Output: dict — parsed Stage 1 result (same structure as load_workbook output)
def _load_json(json_path: Path) -> dict:
    logger.debug('[_load_json] START — %s', json_path.name)
    print(f"\nLoading JSON log ...")
    try:
        data = json.loads(json_path.read_text(encoding="utf-8"))
        sheet_names = list(data.get("sheets", {}).keys())
        print(f"  {len(sheet_names)} sheet(s) in JSON: {', '.join(sheet_names)}")
        logger.debug('[_load_json] END')
        return data
    except Exception as exc:
        logger.error('[_load_json] failed — %s', exc, exc_info=True)
        print(f"\nERROR reading JSON: {exc}")
        sys.exit(1)


# What: Re-reads the original Excel file via Stage 1 to get fresh ground truth data
# Input: excel_path (Path) — path to the original Excel file
# Output: dict — fresh Stage 1 result from load_workbook()
def _run_stage1(excel_path: Path) -> dict:
    logger.debug('[_run_stage1] START — %s', excel_path.name)
    print(f"Re-reading Excel via Stage 1 ...")
    try:
        result = load_workbook(excel_path, include_empty_cells=False)
        print(f"  {result['sheet_count']} sheet(s) in Excel: {', '.join(result['sheet_names'])}")
        logger.debug('[_run_stage1] END')
        return result
    except Exception as exc:
        logger.error('[_run_stage1] failed — %s', exc, exc_info=True)
        print(f"\nERROR reading Excel: {exc}")
        sys.exit(1)


# ──────────────────────────────────────────────────────────
# Validation orchestration
# ──────────────────────────────────────────────────────────

# What: Runs validate_against_source for every sheet found in the JSON log
# Input: json_data (dict) — Stage 1 JSON log loaded from disk
#        fresh_data (dict) — fresh Stage 1 extraction from original Excel
# Output: list[dict] — one ValidationResult per sheet
def _validate_all_sheets(json_data: dict, fresh_data: dict) -> list[dict]:
    logger.info('[_validate_all_sheets] START')

    print(f"\n{'═' * 62}")
    print(f"  Running validation ...")
    print(f"{'═' * 62}")

    results: list[dict] = []
    json_sheets  = json_data.get("sheets", {})
    fresh_sheets = fresh_data.get("sheets", {})

    for sheet_name, json_sheet in json_sheets.items():
        print(f"\n  Sheet: '{sheet_name}'")

        # Warn if the sheet exists in JSON but is missing from the fresh read
        if sheet_name not in fresh_sheets:
            results.append(_missing_sheet_result(sheet_name))
            print(f"    ✗ MISSING in fresh Excel read — cannot validate")
            continue

        result = validate_against_source(json_sheet, fresh_sheets[sheet_name])
        results.append(result)
        _print_sheet_result(result)

    logger.info('[_validate_all_sheets] END — %d sheet(s)', len(results))
    return results


# What: Builds a failed validation result for a sheet present in JSON but absent in Excel
# Input: sheet_name (str) — name of the sheet that could not be found in the fresh read
# Output: dict — ValidationResult dict with a single "sheet_not_found" discrepancy
def _missing_sheet_result(sheet_name: str) -> dict:
    return {
        "sheet_name":       sheet_name,
        "passed":           False,
        "json_cell_count":  0,
        "fresh_cell_count": 0,
        "json_merge_count": 0,
        "fresh_merge_count":0,
        "discrepancies": [{
            "type":       "sheet_not_found",
            "coordinate": "",
            "expected":   sheet_name,
            "actual":     "(sheet missing from Excel)",
        }],
    }


# ──────────────────────────────────────────────────────────
# Display helpers
# ──────────────────────────────────────────────────────────

# What: Prints per-sheet validation result including any discrepancy details
# Input: result (dict) — ValidationResult from validate_against_source()
# Output: None — prints to stdout
def _print_sheet_result(result: dict) -> None:
    status = "✓ PASSED" if result["passed"] else "✗ FAILED"
    print(f"    {status}")
    print(f"    JSON cells  : {result['json_cell_count']}  |  Fresh cells : {result['fresh_cell_count']}")
    print(f"    JSON merges : {result['json_merge_count']}  |  Fresh merges: {result['fresh_merge_count']}")

    for d in result["discrepancies"]:
        loc = f" @ {d['coordinate']}" if d.get("coordinate") else ""
        print(f"\n    ⚠  {d['type']}{loc}")
        print(f"       JSON     : {d['expected']}")
        print(f"       Fresh    : {d['actual']}")


# What: Prints a final summary of passed and failed sheets
# Input: results (list[dict]) — validation results for all sheets
# Output: None — prints to stdout
def _print_summary(results: list[dict]) -> None:
    passed   = [r["sheet_name"] for r in results if r["passed"]]
    failed   = [r["sheet_name"] for r in results if not r["passed"]]
    total_d  = sum(len(r["discrepancies"]) for r in results)

    print(f"\n{'═' * 62}")
    print(f"  Sheets passed  : {len(passed)}  — {passed}")
    print(f"  Sheets failed  : {len(failed)}  — {failed}")
    print(f"  Discrepancies  : {total_d} total")
    print(f"{'═' * 62}\n")


# ──────────────────────────────────────────────────────────
# Report writer
# ──────────────────────────────────────────────────────────

# What: Writes a structured validation report JSON alongside the Stage 1 JSON log
# Input: results (list[dict]) — all sheet validation results
#        json_path (Path) — Stage 1 JSON log path (used to derive the report filename)
#        excel_path (Path) — original Excel file path (recorded in the report)
# Output: None — writes JSON report to disk and prints the path
def _save_report(
    results:    list[dict],
    json_path:  Path,
    excel_path: Path,
) -> None:
    logger.info('[_save_report] START')

    passed  = [r["sheet_name"] for r in results if r["passed"]]
    failed  = [r for r in results if not r["passed"]]

    report = {
        "json_log":          json_path.name,
        "excel_file":        excel_path.name,
        "timestamp":         datetime.now().isoformat(timespec="seconds"),
        "sheets_validated":  len(results),
        "sheets_passed":     len(passed),
        "sheets_failed":     len(failed),
        "passed_sheets":     passed,
        "failed_sheets":     failed,
    }

    # Write report next to the JSON log file for easy correlation
    report_path = json_path.with_name(
        json_path.stem.replace("_stage1_log", "") + REPORT_SUFFIX + ".json"
    )
    report_path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    print(f"Validation report → {report_path}")
    logger.info('[_save_report] END — %s', report_path)


if __name__ == "__main__":
    main()