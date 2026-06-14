"""
pipeline/rules/stock.py
========================
Rule signals for detecting stock portfolio and trading statement Excel files.
Covers NSE/BSE formats, broker statements (Zerodha, Groww, Upstox, etc.)
"""

from pipeline.rules.base import DocumentTypeRule

STOCK_RULE = DocumentTypeRule(
    document_type="stock",
    display_name="Stock / Portfolio",

    sheet_name_keywords=[
        "portfolio", "holdings", "stocks", "equity", "trading",
        "positions", "p&l", "profit loss", "capital gains",
    ],

    column_header_patterns=[
        # Holdings layouts
        ["scrip", "quantity", "buy price", "current price"],
        ["symbol", "qty", "avg price", "ltp", "p&l"],
        ["isin", "shares", "market value"],
        ["stock", "quantity", "cost", "current value"],
        # Transaction layouts
        ["trade date", "symbol", "buy", "sell", "quantity"],
        ["date", "scrip", "buy qty", "sell qty", "net qty"],
        ["isin", "scrip name", "quantity", "market price", "market value"],
        # P&L layouts
        ["stock", "buy value", "sell value", "profit", "loss"],
        ["scrip", "realized", "unrealized", "p&l"],
    ],

    text_keywords=[
        # Exchange / identifiers
        "isin", "nse", "bse", "scrip", "equity",
        # Trading terms
        "ltp", "p&l", "profit", "loss", "dividend",
        "market value", "portfolio value", "holding",
        "buy price", "sell price", "avg cost",
        # Broker / statement terms
        "demat", "client id", "dp id",
        "capital gains", "short term", "long term", "stcg", "ltcg",
        # Financial instruments
        "mutual fund", "etf", "bond", "nifty", "sensex",
    ],
)