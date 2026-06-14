"""
scripts/classify_excel.py
==========================
Classifies an uploaded Excel file BEFORE Stage 1 runs, then routes it to
the appropriate parser based on the detected document type.

Supported types:
  bank_statement  →  existing Stage 1 + Stage 2 pipeline
  stock           →  stock parser  (parser stub — extend in pipeline/parsers/stock.py)
  invoice         →  invoice parser (parser stub — extend in pipeline/parsers/invoice.py)
  unknown         →  no parser invoked; classification report saved only

Usage:
    python scripts/classify_excel.py your_file.xlsx
    python scripts/classify_excel.py your_file.xlsx --output-dir output
    python scripts/classify_excel.py your_file.xlsx --dry-run
"""

from __future__ import annotations

import json
import logging
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from pipeline.classifier  import classify_excel
from pipeline.loader      import load_workbook
from pipeline.analyzer    import analyze_sheet
from pipeline.excel_writer import (
    write_verified_xlsx,
    save_stage1_json,
    save_validation_log,
)
from utils.file_utils    import ensure_output_folder, build_output_path, DEFAULT_OUTPUT_DIR

logging.basicConfig(level=logging.WARNING)
logger = logging.getLogger(__name__)

CLASSIFICATION_SUFFIX: str = "_classification"


# ──────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────

# What: CLI entry point — classifies file, prints result, routes to parser if confident
# Input: sys.argv — Excel file path as first arg; optional --output-dir and --dry-run flags
# Output: None — prints classification + parser output to stdout; writes classification JSON
def main() -> None:
    logger.info('[main] START')

    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    file_path, output_dir, dry_run = _resolve_args()
    ensure_output_folder(output_dir)

    # Step 1: Classify the file BEFORE Stage 1 — lightweight peek only
    print(f"\nClassifying '{file_path.name}' ...")
    result = classify_excel(file_path)
    _print_classification(result)

    # Step 2: Save classification report
    _save_classification(result, file_path, output_dir)

    # Step 3: Route to parser (unless --dry-run)
    if dry_run:
        print(f"\n  --dry-run: skipping parser. Would route to: {result['parser_key']}")
    else:
        _route_to_parser(result, file_path, output_dir)

    logger.info('[main] END')


# What: Parses required and optional CLI arguments
# Input: sys.argv — file path, optional --output-dir and --dry-run flags
# Output: tuple[Path, Path, bool] — (file_path, output_dir, dry_run)
def _resolve_args() -> tuple[Path, Path, bool]:
    file_path = Path(sys.argv[1])
    if not file_path.exists():
        print(f"\nERROR: File not found — {file_path}")
        sys.exit(1)
    args       = sys.argv[2:]
    output_dir = Path(_get_arg(args, "--output-dir", DEFAULT_OUTPUT_DIR))
    dry_run    = "--dry-run" in args
    print(f"\nInput  file   : {file_path.resolve()}")
    print(f"Output folder : {output_dir.resolve()}")
    return file_path, output_dir, dry_run


# What: Returns the value after a named flag in an args list, or a default
# Input: args (list[str]), flag (str), default (str)
# Output: str
def _get_arg(args: list[str], flag: str, default: str) -> str:
    if flag in args:
        idx = args.index(flag)
        return args[idx + 1] if idx + 1 < len(args) else default
    return default


# ──────────────────────────────────────────────────────────
# Classification display and save
# ──────────────────────────────────────────────────────────

# What: Prints a formatted classification result to stdout
# Input: result (dict) — ClassificationResult from classify_excel()
# Output: None — prints to stdout
def _print_classification(result: dict) -> None:
    conf_symbol = {"high": "●●●", "medium": "●●○", "low": "●○○", "unknown": "○○○"}
    print(f"\n{'═' * 62}")
    print(f"  Document type : {result['display_name']}")
    print(f"  Confidence    : {result['confidence'].upper()}  {conf_symbol.get(result['confidence'], '')}")
    print(f"  Score         : {result['score']} pts")
    print(f"  Parser        : {result['parser_key']}")
    print(f"\n  Evidence:")
    for e in result["evidence"]:
        print(f"    • {e}")
    if not result["evidence"]:
        print(f"    (no matching signals found)")
    print(f"\n  All scores:")
    for s in result["all_scores"]:
        bar = "█" * min(s["score"] // 5, 20)
        print(f"    {s['display_name']:<20} {s['score']:>4} pts  {bar}")
    print(f"{'═' * 62}")


# What: Saves the classification result as a JSON file in the output folder
# Input: result (dict), file_path (Path), output_dir (Path)
# Output: None — writes JSON and prints path
def _save_classification(result: dict, file_path: Path, output_dir: Path) -> None:
    logger.debug('[_save_classification] START')

    log = {
        "file":          result["file"],
        "timestamp":     datetime.now().isoformat(timespec="seconds"),
        "document_type": result["document_type"],
        "display_name":  result["display_name"],
        "confidence":    result["confidence"],
        "score":         result["score"],
        "parser_key":    result["parser_key"],
        "evidence":      result["evidence"],
        "all_scores":    result["all_scores"],
    }

    out = build_output_path(file_path, output_dir, CLASSIFICATION_SUFFIX, ".json")
    out.write_text(json.dumps(log, indent=2, default=str), encoding="utf-8")
    print(f"\n  Classification saved → {out.name}")
    logger.debug('[_save_classification] END')


# ──────────────────────────────────────────────────────────
# Parser router
# ──────────────────────────────────────────────────────────

# What: Routes the file to the correct parser based on the classification result
# Input: result (dict) — ClassificationResult
#        file_path (Path) — source Excel file
#        output_dir (Path) — where parser output should go
# Output: None — invokes the correct parser or prints a skip message
def _route_to_parser(result: dict, file_path: Path, output_dir: Path) -> None:
    parser_key = result["parser_key"]
    confidence = result["confidence"]

    print(f"\n  Routing to parser ...")

    # Do not invoke any parser if confidence is too low
    if confidence == "unknown":
        print(f"  ⚠  Confidence too low — cannot determine document type.")
        print(f"     No parser invoked. Review the classification JSON manually.")
        return

    # Route to the appropriate parser
    PARSER_REGISTRY = {
        "bank_statement": _parse_bank_statement,
        "stock":          _parse_stock,
        "invoice":        _parse_invoice,
    }

    parser_fn = PARSER_REGISTRY.get(parser_key)
    if parser_fn is None:
        print(f"  ⚠  No parser registered for type '{parser_key}'.")
        return

    parser_fn(file_path, output_dir)


# What: Invokes the full bank statement pipeline — Stage 1 JSON, validated XLSX, validation log
# Input: file_path (Path), output_dir (Path)
# Output: None — writes three output files and prints a summary
def _parse_bank_statement(file_path: Path, output_dir: Path) -> None:
    logger.info('[_parse_bank_statement] START')
    print(f"\n  Running bank statement parser ...")

    # Step 1: Stage 1 — load all cell data
    stage1_result = load_workbook(file_path, include_empty_cells=True)
    print(f"  Stage 1 complete — {stage1_result['sheet_count']} sheet(s) loaded")

    # Step 2: Save Stage 1 raw output as JSON audit log
    json_path = save_stage1_json(stage1_result, file_path, output_dir)
    print(f"  Stage 1 JSON log  → {json_path.name}")

    # Step 3: Write verified XLSX — merges, formulas, formatting + per-sheet validation
    out_path = build_output_path(file_path, output_dir, "_stage1_verify", ".xlsx")
    results  = write_verified_xlsx(stage1_result, out_path)

    passed   = [r["sheet_name"] for r in results if r["passed"]]
    discarded= [r["sheet_name"] for r in results if not r["passed"]]
    print(f"  XLSX saved        → {out_path.name}")
    print(f"  Sheets passed     : {passed}")
    if discarded:
        print(f"  Sheets discarded  : {discarded}")

    # Step 4: Save validation log
    log_path = save_validation_log(results, file_path, output_dir)
    print(f"  Validation log    → {log_path.name}")

    logger.info('[_parse_bank_statement] END')


# What: Stub for the stock parser — to be implemented in pipeline/parsers/stock.py
# Input: file_path (Path), output_dir (Path)
# Output: None — prints stub message
def _parse_stock(file_path: Path, output_dir: Path) -> None:
    logger.info('[_parse_stock] START — stub')
    print(f"\n  Stock parser not yet implemented.")
    print(f"  → Create pipeline/parsers/stock.py and wire it here.")
    logger.info('[_parse_stock] END')


# What: Stub for the invoice parser — to be implemented in pipeline/parsers/invoice.py
# Input: file_path (Path), output_dir (Path)
# Output: None — prints stub message
def _parse_invoice(file_path: Path, output_dir: Path) -> None:
    logger.info('[_parse_invoice] START — stub')
    print(f"\n  Invoice parser not yet implemented.")
    print(f"  → Create pipeline/parsers/invoice.py and wire it here.")
    logger.info('[_parse_invoice] END')


if __name__ == "__main__":
    main()