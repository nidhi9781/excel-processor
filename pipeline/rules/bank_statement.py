"""
pipeline/rules/bank_statement.py
==================================
Rule signals for detecting bank statement Excel files.
Covers Indian and general banking formats (HDFC, ICICI, SBI, etc.)
"""

from pipeline.rules.base import DocumentTypeRule

BANK_STATEMENT_RULE = DocumentTypeRule(
    document_type="bank_statement",
    display_name="Bank Statement",

    sheet_name_keywords=[
        "statement", "transaction", "account", "ledger", "passbook",
        "account statement", "bank statement",
    ],

    column_header_patterns=[
        # Standard transaction table layouts
        ["date", "description", "debit", "credit", "balance"],
        ["date", "narration", "debit", "credit", "balance"],
        ["date", "particulars", "debit", "credit", "balance"],
        ["transaction date", "description", "withdrawal", "deposit", "balance"],
        ["value date", "debit amount", "credit amount", "balance"],
        ["date", "cheque", "debit", "credit", "balance"],
        # Minimal layouts
        ["debit", "credit", "balance"],
        ["withdrawal", "deposit", "balance"],
    ],

    text_keywords=[
        # Account metadata
        "account number", "account no", "ifsc", "micr",
        "account holder", "branch", "bank statement",
        # Transaction types
        "neft", "rtgs", "imps", "upi", "atm", "ecs",
        "cheque", "dd", "clearing",
        # Balance terms
        "closing balance", "opening balance", "available balance",
        "withdrawal", "deposit",
        # Statement period
        "statement period", "from date", "to date",
        "transaction id", "ref no", "ref number",
    ],
)