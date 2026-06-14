"""
scripts/verify_extraction.py
=============================
CLI wrapper — runs Stage 1 on an Excel file, saves the JSON audit log,
generates a verified XLSX (merges + formulas + formatting), runs validation,
and saves a validation report.

Core XLSX generation and validation logic lives in pipeline/excel_writer.py
so classify_excel.py can reuse the same pipeline.

Usage:
    python scripts/verify_extraction.py your_file.xlsx
    python scripts/verify_extraction.py your_file.xlsx --output-dir output
"""

from __future__ import annotations

import logging
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from pipeline.loader       import load_workbook
from pipeline.excel_writer import write_verified_xlsx, save_stage1_json, save_validation_log
from utils.file_utils      import ensure_output_folder, build_output_path, DEFAULT_OUTPUT_DIR

logging.basicConfig(level=logging.WARNING)
logger = logging.getLogger(__name__)

VERIFY_SUFFIX: str = "_stage1_verify"


# ──────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────

# What: CLI entry point — loads file, writes JSON log, generates validated XLSX, saves report
# Input: sys.argv — Excel file path as first arg; optional --output-dir flag
# Output: None — prints progress; writes XLSX, Stage 1 JSON, and validation log
def main() -> None:
    logger.info('[main] START')

    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    file_path, output_dir = _resolve_args()
    ensure_output_folder(output_dir)

    # Step 1: Stage 1 — load all cell data
    stage1_result = _run_stage1(file_path)

    # Step 2: Save Stage 1 raw output as JSON audit log before writing anything else
    json_path = save_stage1_json(stage1_result, file_path, output_dir)
    print(f"\n  Stage 1 JSON log  → {json_path.name}")

    # Step 3: Write verified XLSX with validation per sheet
    out_path = build_output_path(file_path, output_dir, VERIFY_SUFFIX, ".xlsx")
    results  = write_verified_xlsx(stage1_result, out_path)

    # Step 4: Save validation log
    log_path = save_validation_log(results, file_path, output_dir)
    print(f"  Validation log    → {log_path.name}")

    _print_final_summary(results, out_path)
    logger.info('[main] END')


# ──────────────────────────────────────────────────────────
# Argument parsing
# ──────────────────────────────────────────────────────────

# What: Parses the source file path and optional --output-dir from CLI args
# Input: sys.argv — first arg is the Excel file; optional --output-dir flag
# Output: tuple[Path, Path] — (file_path, output_dir)
def _resolve_args() -> tuple[Path, Path]:
    file_path = Path(sys.argv[1])
    if not file_path.exists():
        print(f"\nERROR: File not found — {file_path}")
        sys.exit(1)
    args       = sys.argv[2:]
    output_dir = Path(_get_arg(args, "--output-dir", DEFAULT_OUTPUT_DIR))
    print(f"\nInput  file   : {file_path.resolve()}")
    print(f"Output folder : {output_dir.resolve()}")
    return file_path, output_dir


# What: Returns the value after a named flag in an args list, or a default
# Input: args (list[str]), flag (str), default (str)
# Output: str
def _get_arg(args: list[str], flag: str, default: str) -> str:
    if flag in args:
        idx = args.index(flag)
        return args[idx + 1] if idx + 1 < len(args) else default
    return default


# ──────────────────────────────────────────────────────────
# Stage 1 runner
# ──────────────────────────────────────────────────────────

# What: Runs Stage 1 loader and exits with a clear error if it raises
# Input: file_path (Path) — source Excel file
# Output: dict — complete Stage 1 result from load_workbook()
def _run_stage1(file_path: Path) -> dict:
    logger.debug('[_run_stage1] START — %s', file_path.name)
    print(f"\nStage 1 — loading '{file_path.name}' ...")
    try:
        result = load_workbook(file_path, include_empty_cells=True)
        print(f"  {result['sheet_count']} sheet(s): {', '.join(result['sheet_names'])}")
        logger.debug('[_run_stage1] END')
        return result
    except Exception as exc:
        logger.error('[_run_stage1] failed — %s', exc, exc_info=True)
        print(f"\nERROR: {exc}")
        sys.exit(1)


# ──────────────────────────────────────────────────────────
# Summary display
# ──────────────────────────────────────────────────────────

# What: Prints the final sheet pass/fail summary and XLSX path
# Input: results (list[dict]) — validation results, out_path (Path) — XLSX location
# Output: None — prints to stdout
def _print_final_summary(results: list[dict], out_path: Path) -> None:
    passed    = [r["sheet_name"] for r in results if r["passed"]]
    discarded = [r["sheet_name"] for r in results if not r["passed"]]

    print(f"\n{'═' * 62}")
    print(f"  Sheets passed    : {len(passed)}  — {passed}")
    print(f"  Sheets discarded : {len(discarded)}  — {discarded}")
    if passed:
        print(f"\n✓ XLSX saved → {out_path}")
    else:
        print(f"\n⚠  All sheets failed — XLSX contains no valid data")
    print(f"{'═' * 62}\n")


if __name__ == "__main__":
    main()