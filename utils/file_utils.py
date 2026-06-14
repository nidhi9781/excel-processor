"""
utils/file_utils.py
====================
Shared file system utilities for the excel-parser pipeline.
Handles input folder scanning, output folder creation, and output path building.
"""

from __future__ import annotations

import logging
from pathlib import Path

logger = logging.getLogger(__name__)

SUPPORTED_EXTENSIONS: frozenset[str] = frozenset({".xlsx", ".xlsm", ".xltx", ".xltm"})
DEFAULT_INPUT_DIR:    str             = "input"
DEFAULT_OUTPUT_DIR:   str             = "output"


# What: Scans a folder and returns all supported Excel files found inside it
# Input: input_dir (Path) — folder to scan
# Output: list[Path] — sorted list of Excel file paths; raises if folder does not exist
def scan_input_folder(input_dir: Path) -> list[Path]:
    logger.info('[scan_input_folder] START — dir: %s', input_dir)

    # Step 1: Guard against missing or non-directory paths before scanning
    if not input_dir.exists():
        logger.error('[scan_input_folder] folder not found: %s', input_dir)
        raise FileNotFoundError(f"Input folder not found: {input_dir}")

    if not input_dir.is_dir():
        logger.error('[scan_input_folder] not a directory: %s', input_dir)
        raise NotADirectoryError(f"Input path is not a folder: {input_dir}")

    # Step 2: Collect all files whose extension matches a supported Excel format
    files = sorted([
        f for f in input_dir.iterdir()
        if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS
    ])

    logger.info('[scan_input_folder] END — %d file(s) found', len(files))
    return files


# What: Creates the output folder (and any parents) if it does not already exist
# Input: output_dir (Path) — folder path to create
# Output: Path — the same output_dir, now guaranteed to exist on disk
def ensure_output_folder(output_dir: Path) -> Path:
    logger.debug('[ensure_output_folder] START — dir: %s', output_dir)

    # exist_ok=True means no error if the folder already exists
    output_dir.mkdir(parents=True, exist_ok=True)

    logger.debug('[ensure_output_folder] END')
    return output_dir


# What: Builds a full output file path inside output_dir using source filename + suffix
# Input: source_path (Path) — original input Excel file
#        output_dir  (Path) — folder where the output will be written
#        suffix      (str)  — appended to the file stem (e.g. "_table", "_export")
#        extension   (str)  — output extension including dot (e.g. ".csv", ".xlsx")
# Output: Path — complete output file path, e.g. output/MyFile_table.csv
def build_output_path(
    source_path: Path,
    output_dir:  Path,
    suffix:      str,
    extension:   str,
) -> Path:
    logger.debug('[build_output_path] START — source: %s, suffix: %s', source_path.name, suffix)

    # Combine output folder + original stem + suffix + new extension
    output_path = output_dir / f"{source_path.stem}{suffix}{extension}"

    logger.debug('[build_output_path] END — output: %s', output_path)
    return output_path
