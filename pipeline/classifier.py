"""
pipeline/classifier.py
=======================
Classifies an Excel file BEFORE Stage 1 runs. Does a lightweight peek
(sheet names + first N rows only) then scores each registered rule.

Sits at the very start of the pipeline:
  classify_excel() → ClassificationResult → route to correct parser

Scoring:
  Sheet name keyword match   : 30 pts each
  Column header pattern match: 25 pts per full pattern
  Text keyword match         :  5 pts each (capped per rule)

Confidence:
  HIGH    score >= 60 pts
  MEDIUM  score >= 30 pts
  LOW     score >= 10 pts
  UNKNOWN score <  10 pts  →  no parser invoked
"""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

import openpyxl

from pipeline.rules import REGISTERED_RULES
from pipeline.rules.base import DocumentTypeRule

logger = logging.getLogger(__name__)

PEEK_MAX_ROWS:             int   = 30    # rows read per sheet during lightweight peek
SHEET_NAME_SCORE:          int   = 30    # points for a sheet name keyword match
COLUMN_PATTERN_SCORE:      int   = 25    # points for a full column pattern match
TEXT_KEYWORD_SCORE:        int   = 5     # points per text keyword match
CONFIDENCE_HIGH:           int   = 60    # score threshold for HIGH confidence
CONFIDENCE_MEDIUM:         int   = 30    # score threshold for MEDIUM confidence
CONFIDENCE_LOW:            int   = 10    # score threshold for LOW confidence
DOCUMENT_TYPE_UNKNOWN:     str   = "unknown"


# ──────────────────────────────────────────────────────────
# Public entry point
# ──────────────────────────────────────────────────────────

# What: Classifies an Excel file by peeking at its content and scoring against all rules
# Input: file_path (str | Path) — path to the Excel file to classify
# Output: dict — document_type, display_name, confidence, score, evidence, parser_key
def classify_excel(file_path: str | Path) -> dict[str, Any]:
    logger.info('[classify_excel] START — %s', file_path)

    file_path = Path(file_path)

    # Step 1: Lightweight peek — read only sheet names and first N rows
    peek = _peek_excel(file_path)

    # Step 2: Score every registered rule against the peek data
    scored = [_score_rule(rule, peek) for rule in REGISTERED_RULES]
    scored.sort(key=lambda x: x["score"], reverse=True)

    # Step 3: Build classification result from the best-scoring rule
    result = _build_result(scored, file_path)

    logger.info('[classify_excel] END — type: %s, confidence: %s, score: %d',
                result["document_type"], result["confidence"], result["score"])
    return result


# ──────────────────────────────────────────────────────────
# Lightweight peek
# ──────────────────────────────────────────────────────────

# What: Opens the Excel file in read-only mode and extracts sheet names
#       plus the first PEEK_MAX_ROWS rows of each sheet as lowercase text
# Input: file_path (Path) — path to the Excel file
# Output: dict — sheet_names (list), rows_text (list of str), candidate_header_rows (list)
def _peek_excel(file_path: Path) -> dict[str, Any]:
    logger.debug('[_peek_excel] START — %s', file_path.name)

    # read_only=True makes the peek fast even on large files
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)

    sheet_names_lower = [name.lower() for name in wb.sheetnames]
    all_text:         list[str]       = []
    header_candidates: list[list[str]] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        sheet_text, headers = _peek_sheet(ws)
        all_text.extend(sheet_text)
        header_candidates.extend(headers)

    wb.close()

    peek = {
        "sheet_names_lower":  sheet_names_lower,
        "all_text":           all_text,
        "header_candidates":  header_candidates,
    }

    logger.debug('[_peek_excel] END — %d sheets, %d text tokens, %d header rows',
                 len(sheet_names_lower), len(all_text), len(header_candidates))
    return peek


# What: Reads the first PEEK_MAX_ROWS rows of one sheet and extracts text tokens
#       and candidate column header rows
# Input: ws — openpyxl worksheet (read_only mode)
# Output: tuple[list[str], list[list[str]]] — (all_text_tokens, candidate_header_rows)
def _peek_sheet(ws) -> tuple[list[str], list[list[str]]]:
    logger.debug('[_peek_sheet] START')

    all_text:    list[str]       = []
    header_rows: list[list[str]] = []
    row_count    = 0

    for row in ws.iter_rows(max_row=PEEK_MAX_ROWS, values_only=True):
        row_count += 1
        row_tokens = [str(v).strip().lower() for v in row if v is not None and str(v).strip()]
        if not row_tokens:
            continue

        all_text.extend(row_tokens)

        # A row where most values are short strings is a good header candidate
        if _looks_like_header_row(row_tokens):
            header_rows.append(row_tokens)

    logger.debug('[_peek_sheet] END — %d rows read', row_count)
    return all_text, header_rows


# What: Returns True if a row looks like a column header row based on token characteristics
# Input: tokens (list[str]) — lowercase text values in one row
# Output: bool — True if row looks like a header (short strings, no purely numeric values)
def _looks_like_header_row(tokens: list[str]) -> bool:

    if len(tokens) < 2:
        return False

    # Count how many tokens look like labels (non-numeric, short-ish)
    label_count = sum(
        1 for t in tokens
        if not _is_numeric(t) and len(t) <= 40
    )

    # A row where most tokens are labels is a candidate header row
    return label_count / len(tokens) >= 0.6


# What: Returns True if a string represents a numeric value
# Input: text (str) — text to test
# Output: bool
def _is_numeric(text: str) -> bool:
    try:
        float(text.replace(",", ""))
        return True
    except ValueError:
        return False


# ──────────────────────────────────────────────────────────
# Rule scoring
# ──────────────────────────────────────────────────────────

# What: Scores one DocumentTypeRule against the peek data and returns score + evidence
# Input: rule (DocumentTypeRule) — rule definition to evaluate
#        peek (dict) — output from _peek_excel
# Output: dict — document_type, display_name, score, evidence list
def _score_rule(rule: DocumentTypeRule, peek: dict[str, Any]) -> dict[str, Any]:
    logger.debug('[_score_rule] START — %s', rule.document_type)

    score    = 0
    evidence: list[str] = []

    # Signal 1: Sheet name keywords (strongest signal)
    score, evidence = _score_sheet_names(rule, peek["sheet_names_lower"], score, evidence)

    # Signal 2: Column header patterns
    score, evidence = _score_column_patterns(rule, peek["header_candidates"], score, evidence)

    # Signal 3: Text keywords (weakest signal, capped)
    score, evidence = _score_text_keywords(rule, peek["all_text"], score, evidence)

    logger.debug('[_score_rule] END — %s → %d pts', rule.document_type, score)
    return {
        "document_type": rule.document_type,
        "display_name":  rule.display_name,
        "score":         score,
        "evidence":      evidence,
    }


# What: Adds points for every sheet name keyword that appears in any sheet name
# Input: rule, sheet_names_lower (list[str]), score (int), evidence (list[str])
# Output: tuple[int, list[str]] — updated (score, evidence)
def _score_sheet_names(
    rule:               DocumentTypeRule,
    sheet_names_lower:  list[str],
    score:              int,
    evidence:           list[str],
) -> tuple[int, list[str]]:

    for keyword in rule.sheet_name_keywords:
        kw_lower = keyword.lower()
        for sheet_name in sheet_names_lower:
            if kw_lower in sheet_name:
                score += SHEET_NAME_SCORE
                evidence.append(f"Sheet name '{sheet_name}' matches keyword '{keyword}'")
                break   # count each keyword once even if it appears in multiple sheets

    return score, evidence


# What: Adds points for every column pattern where all keywords appear in one candidate row
# Input: rule, header_candidates (list[list[str]]), score, evidence
# Output: tuple[int, list[str]] — updated (score, evidence)
def _score_column_patterns(
    rule:              DocumentTypeRule,
    header_candidates: list[list[str]],
    score:             int,
    evidence:          list[str],
) -> tuple[int, list[str]]:

    for pattern in rule.column_header_patterns:
        pattern_lower = [p.lower() for p in pattern]

        for candidate_row in header_candidates:
            # Check if ALL keywords in the pattern appear in this candidate row
            if all(any(pk in cell for cell in candidate_row) for pk in pattern_lower):
                score += COLUMN_PATTERN_SCORE
                evidence.append(f"Column pattern matched: {pattern}")
                break   # count each pattern once

    return score, evidence


# What: Adds points for each text keyword found in the peek text, capped at rule.max_text_score
# Input: rule, all_text (list[str]), score, evidence
# Output: tuple[int, list[str]] — updated (score, evidence)
def _score_text_keywords(
    rule:      DocumentTypeRule,
    all_text:  list[str],
    score:     int,
    evidence:  list[str],
) -> tuple[int, list[str]]:

    text_blob      = " ".join(all_text)   # join once for fast substring search
    text_points    = 0
    matched_keywords: list[str] = []

    for keyword in rule.text_keywords:
        if keyword.lower() in text_blob:
            text_points     += TEXT_KEYWORD_SCORE
            matched_keywords.append(keyword)
            if text_points >= rule.max_text_score:
                break   # cap reached — stop scoring text keywords

    if matched_keywords:
        score += text_points
        evidence.append(f"Text keywords found: {matched_keywords}")

    return score, evidence


# ──────────────────────────────────────────────────────────
# Result builder
# ──────────────────────────────────────────────────────────

# What: Converts the sorted scored list into a final ClassificationResult dict
# Input: scored (list[dict]) — rules sorted by score descending
#        file_path (Path) — source file (recorded in result)
# Output: dict — document_type, display_name, confidence, score, evidence, parser_key
def _build_result(
    scored:    list[dict[str, Any]],
    file_path: Path,
) -> dict[str, Any]:
    logger.debug('[_build_result] START')

    best       = scored[0] if scored else {}
    best_score = best.get("score", 0)
    confidence = _score_to_confidence(best_score)
    doc_type   = best.get("document_type", DOCUMENT_TYPE_UNKNOWN) if best_score >= CONFIDENCE_LOW else DOCUMENT_TYPE_UNKNOWN

    result = {
        "file":          file_path.name,
        "document_type": doc_type,
        "display_name":  best.get("display_name", "Unknown") if doc_type != DOCUMENT_TYPE_UNKNOWN else "Unknown",
        "confidence":    confidence,
        "score":         best_score,
        "evidence":      best.get("evidence", []),
        "parser_key":    doc_type,                # use this to look up the correct parser
        "all_scores":    scored,                  # full breakdown for debugging
    }

    logger.debug('[_build_result] END — %s / %s / %d pts', doc_type, confidence, best_score)
    return result


# What: Maps a numeric score to a confidence label
# Input: score (int) — total points scored by the best-matching rule
# Output: str — "high", "medium", "low", or "unknown"
def _score_to_confidence(score: int) -> str:
    if score >= CONFIDENCE_HIGH:
        return "high"
    if score >= CONFIDENCE_MEDIUM:
        return "medium"
    if score >= CONFIDENCE_LOW:
        return "low"
    return "unknown"