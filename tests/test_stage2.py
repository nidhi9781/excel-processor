"""
Stage 2 Test Runner
===================
CLI tool that runs Stage 1 (load) then Stage 2 (analyse) on an Excel file
and prints the routing decision, structural hints, and — for LLM paths —
the full text representation that will be sent to Claude.

Usage:
    python test_stage2.py your_file.xlsx
"""

from __future__ import annotations

import logging
import sys
from pathlib import Path

from loader   import load_workbook
from analyzer import analyze_sheet

logging.basicConfig(level=logging.WARNING)
logger = logging.getLogger(__name__)

SEP_HEAVY: str = "═" * 70
SEP_LIGHT: str = "─" * 70


# ──────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────

# What: CLI entry point — loads the file, runs Stage 2 on each sheet, prints results
# Input: sys.argv — expects the Excel file path as the first argument
# Output: None — prints analysis to stdout; exits with code 1 on error
def main() -> None:
    logger.info('[main] START')

    # Step 1: Validate that a file path was provided
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    file_path = Path(sys.argv[1])

    # Step 2: Run Stage 1 to load all cell data
    stage1 = _run_stage1(file_path)

    # Step 3: Run Stage 2 on each sheet and print the full analysis
    print(f"  Loaded {stage1['sheet_count']} sheet(s): {', '.join(stage1['sheet_names'])}\n")
    for sheet_name, sheet_data in stage1["sheets"].items():
        print(f"Stage 2 — analysing '{sheet_name}' ...")
        analysis = analyze_sheet(sheet_data)
        _print_analysis(analysis)

    logger.info('[main] END')


# What: Runs Stage 1 loader and exits with a clear message if it raises
# Input: file_path (Path) — path to the Excel file
# Output: dict — Stage 1 result from load_workbook()
def _run_stage1(file_path: Path) -> dict:
    logger.debug('[_run_stage1] START — %s', file_path)
    print(f"\nStage 1 — loading '{file_path.name}' ...")
    try:
        result = load_workbook(file_path)
        if result["load_errors"]:
            logger.warning('[_run_stage1] %d load error(s)', len(result["load_errors"]))
            print(f"  ⚠  Load errors: {result['load_errors']}")
        logger.debug('[_run_stage1] END — %d sheet(s)', result["sheet_count"])
        return result
    except Exception as exc:
        logger.error('[_run_stage1] failed — %s', exc, exc_info=True)
        print(f"ERROR: {exc}")
        sys.exit(1)


# ──────────────────────────────────────────────────────────
# Analysis display — orchestrator
# ──────────────────────────────────────────────────────────

# What: Orchestrates printing all sections of a Stage 2 analysis result
# Input: a (dict) — Stage 2 output from analyze_sheet()
# Output: None — prints to stdout
def _print_analysis(a: dict) -> None:
    logger.debug('[_print_analysis] START — sheet: %s', a["sheet_name"])

    _print_analysis_header(a)
    _print_type_distribution(a)
    _print_structural_hints(a["structural_hints"])

    if a["heuristics"] is not None:
        _print_heuristics(a["heuristics"])

    if a["llm_payload"] is not None:
        _print_llm_payload(a["llm_payload"])

    print()
    logger.debug('[_print_analysis] END')


# ──────────────────────────────────────────────────────────
# Analysis display — individual sections
# ──────────────────────────────────────────────────────────

# What: Prints the sheet name, routing decision, and text percentage banner
# Input: a (dict) — Stage 2 analysis result
# Output: None — prints to stdout
def _print_analysis_header(a: dict) -> None:
    route_labels = {
        "heuristics":   "HEURISTICS  (Pandas only — no LLM needed)",
        "llm_direct":   "LLM DIRECT  (text-heavy sheet → skip heuristics)",
        "llm_fallback": "LLM FALLBACK  (heuristics ran but validation failed)",
    }
    route_label = route_labels.get(a["route"], a["route"].upper())

    print(SEP_HEAVY)
    print(f"  Sheet              : {a['sheet_name']}")
    print(f"  Route              : {route_label}")
    print(f"  Raw text %         : {a['raw_text_percentage']}%  "
          f"(as Excel stores it — numbers/dates may be strings)")
    print(f"  Effective text %   : {a['effective_text_percentage']}%  "
          f"(after reclassifying numeric/date strings)")
    print(f"  Threshold          : 80.0%")
    print(SEP_HEAVY)


# What: Prints a comparison of raw vs effective data type distribution
# Input: a (dict) — Stage 2 analysis result
# Output: None — prints to stdout
def _print_type_distribution(a: dict) -> None:
    print(f"\n  Type distribution:")
    raw = a["raw_distribution"]
    eff = a["effective_distribution"]
    total = sum(eff.values()) or 1

    for dtype in ("text", "number", "date", "boolean", "formula", "empty"):
        r   = raw.get(dtype, 0)
        e   = eff.get(dtype, 0)
        pct = e / total * 100
        bar = "█" * int(pct / 4)
        # Flag reclassified counts so the user can see what changed
        diff = f"  → reclassified to {e}" if e != r else ""
        print(f"    {dtype:<10} raw={r:<5} effective={e:<5} ({pct:>5.1f}%)  {bar}{diff}")


# What: Prints the structural hints section showing detected zones
# Input: hints (dict) — structural_hints from Stage 2 analysis result
# Output: None — prints to stdout
def _print_structural_hints(hints: dict) -> None:
    print(f"\n  Structural hints:")
    print(f"    Wide-merge rows      : {hints['wide_merge_rows']}")
    print(f"    Header block rows    : {hints['likely_header_block_rows']}")
    print(f"    Column header row    : {hints['likely_column_header_row']}")
    print(f"    Data start row       : {hints['likely_data_start_row']}")
    print(f"    Total / formula rows : {hints['likely_total_rows']}")
    print(f"    Empty rows           : {hints['empty_rows']}")
    print(f"    Bold rows            : {hints['bold_rows']}")
    print(f"    Formula rows         : {hints['formula_rows']}")


# What: Prints the heuristics result section — validation status, errors, and detected table details
# Input: heuristics (dict) — heuristics result from Stage 2 analysis
# Output: None — prints to stdout
def _print_heuristics(heuristics: dict) -> None:
    print(f"\n  Heuristics result:")
    status = "✓ PASSED" if heuristics["validation_passed"] else "✗ FAILED"
    print(f"    Validation  : {status}")

    for err in heuristics["validation_errors"]:
        print(f"    Error       : {err}")

    for i, table in enumerate(heuristics["detected_tables"], 1):
        _print_detected_table(i, table)


# What: Prints summary and first-row detail for one detected table
# Input: index (int) — table number for display label
#        table (dict) — detected table dict from heuristics result
# Output: None — prints to stdout
def _print_detected_table(index: int, table: dict) -> None:
    print(f"\n    Detected table {index}:")
    print(f"      Header row     : {table['header_row']}")
    print(f"      Columns ({table['col_count']})  : {list(table['column_headers'].values())}")
    print(f"      Data rows      : {table['row_count']}")
    print(f"      Total rows     : {len(table['total_rows'])}")

    # Show the first data row as a quick sanity check
    if table["data_rows"]:
        first = table["data_rows"][0]
        print(f"      First data row : row {first['row']}")
        for col, val in first["cells"].items():
            print(f"        {col:<20} = {val}")


# What: Prints the LLM payload — extraction targets, structural context, and text representation
# Input: payload (dict) — llm_payload from Stage 2 analysis result
# Output: None — prints to stdout
def _print_llm_payload(payload: dict) -> None:
    print(f"\n  LLM payload:")
    print(f"    Extraction targets : {payload['extraction_targets']}")

    print(f"\n  Structural context (sent to LLM as system prompt context):")
    print(SEP_LIGHT)
    for line in payload["structural_context"].split("\n"):
        print(f"  {line}")
    print(SEP_LIGHT)

    print(f"\n  Text representation (sent to LLM as sheet content):")
    print(SEP_LIGHT)
    for line in payload["text_representation"].split("\n"):
        print(f"  {line}")
    print(SEP_LIGHT)


if __name__ == "__main__":
    main()
