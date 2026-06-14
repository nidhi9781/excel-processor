"""
pipeline/rules/__init__.py
===========================
Central registry of all document type rules.

To add a new document type:
  1. Create pipeline/rules/your_type.py with a DocumentTypeRule instance
  2. Import it below and add it to REGISTERED_RULES
  3. Create pipeline/parsers/your_type.py with the parser logic
"""

from pipeline.rules.bank_statement import BANK_STATEMENT_RULE
from pipeline.rules.stock          import STOCK_RULE
from pipeline.rules.invoice        import INVOICE_RULE

# All registered rules — evaluated in order; first match with highest score wins
REGISTERED_RULES = [
    BANK_STATEMENT_RULE,
    STOCK_RULE,
    INVOICE_RULE,
]

__all__ = ["REGISTERED_RULES"]