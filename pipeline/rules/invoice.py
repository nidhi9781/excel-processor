"""
pipeline/rules/invoice.py
==========================
Rule signals for detecting invoice and billing Excel files.
Covers GST invoices, purchase orders, sales invoices, and billing formats.
"""

from pipeline.rules.base import DocumentTypeRule

INVOICE_RULE = DocumentTypeRule(
    document_type="invoice",
    display_name="Invoice / Bill",

    sheet_name_keywords=[
        "invoice", "bill", "purchase", "sales", "billing",
        "tax invoice", "proforma", "receipt", "order",
    ],

    column_header_patterns=[
        # Standard item table layouts
        ["item", "description", "quantity", "rate", "amount"],
        ["description", "qty", "unit price", "total"],
        ["sl no", "description", "quantity", "rate", "amount"],
        ["item description", "hsn", "quantity", "rate", "cgst", "sgst", "amount"],
        # GST-specific layouts
        ["hsn", "description", "qty", "rate", "cgst", "sgst", "igst", "total"],
        ["product", "quantity", "price", "discount", "total"],
        # Minimal layouts
        ["description", "amount"],
        ["item", "qty", "total"],
    ],

    text_keywords=[
        # Invoice identifiers
        "invoice no", "invoice number", "invoice date", "bill no",
        "purchase order", "po number",
        # GST terms
        "gstin", "gst number", "gst no", "cgst", "sgst", "igst",
        "hsn", "sac", "tax invoice",
        # Party details
        "bill to", "ship to", "sold to", "vendor", "supplier",
        "customer", "buyer",
        # Payment terms
        "due date", "payment terms", "total amount", "grand total",
        "subtotal", "discount", "net amount",
        # Additional billing terms
        "e-invoice", "irn", "ack number", "eway bill",
    ],
)