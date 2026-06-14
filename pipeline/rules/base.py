"""
pipeline/rules/base.py
=======================
Defines the DocumentTypeRule dataclass that every document type rule must follow.
Adding a new document type = create a new .py file in pipeline/rules/ with one
DocumentTypeRule instance and register it in pipeline/rules/__init__.py.
"""

from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class DocumentTypeRule:
    """
    Holds all rule signals for one document type.

    Scoring weights (points per match):
      - sheet_name_keywords:      30 pts each  (strongest signal)
      - column_header_patterns:   25 pts each  (strong structural signal)
      - text_keywords:             5 pts each  (supporting evidence, capped)
    """

    # What the parser registry uses to look up the right parser
    document_type: str

    # Human-readable label shown in output and logs
    display_name: str

    # Sheet name substrings (case-insensitive). A match on any sheet scores highly.
    sheet_name_keywords: list[str] = field(default_factory=list)

    # Each inner list is one complete column header pattern.
    # ALL keywords in a pattern must appear in the same candidate row to score.
    column_header_patterns: list[list[str]] = field(default_factory=list)

    # Individual cell text keywords. Matched anywhere in the first PEEK_MAX_ROWS rows.
    text_keywords: list[str] = field(default_factory=list)

    # Maximum points from text keyword matching (prevents keyword-stuffed sheets
    # from dominating the score).
    max_text_score: int = 50