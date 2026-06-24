"""Page constants, bounding boxes, table settings, and compiled regexes
for the PDF Solutions 10-K Annual Report extractor.

All constants are module-level — no code runs at import time other than
these definitions.
"""

from __future__ import annotations

import re
from typing import Any

# ---------------------------------------------------------------------------
# 1-indexed page numbers for each statement / section
# ---------------------------------------------------------------------------
PAGE_COVER = 5
PAGE_KEY_METRICS_START = 3
PAGE_KEY_METRICS_END = 4
PAGE_BALANCE_SHEET = 56
PAGE_INCOME_STATEMENT = 57
PAGE_EQUITY = 58
PAGE_CASH_FLOWS_START = 59
PAGE_CASH_FLOWS_END = 60
PAGE_REVENUE_DETAIL = 45
PAGE_OPEX_START = 47
PAGE_OPEX_END = 47
PAGE_DEBT = 75
PAGE_INTANGIBLES = 73
PAGE_GOODWILL = 73
PAGE_REVENUE_GEOGRAPHY = 84
PAGE_CUSTOMER_CONCENTRATION = 84
PAGE_ACQUISITION = 86
PAGE_STOCK_COMP_START = 78
PAGE_STOCK_COMP_END = 78
PAGE_TAX_START = 80
PAGE_TAX_END = 83

# ---------------------------------------------------------------------------
# Bounding boxes  (x0, top, x1, bottom) — page-relative, in PDF points
# pdfplumber default: origin at top-left, y increases downward
# These are approximate crops used to isolate specific tables on pages that
# contain more than one table (e.g. page 80 has both geography and customer).
# ---------------------------------------------------------------------------
BBOX_REVENUE_GEOGRAPHY: tuple[float, float, float, float] = (0, 0, 612, 400)
BBOX_CUSTOMER_CONCENTRATION: tuple[float, float, float, float] = (0, 400, 612, 792)

# ---------------------------------------------------------------------------
# pdfplumber table settings
# ---------------------------------------------------------------------------
TABLE_SETTINGS_LINES: dict[str, Any] = {
    "vertical_strategy": "lines",
    "horizontal_strategy": "lines",
    "snap_tolerance": 3,
    "join_tolerance": 3,
    "edge_min_length": 3,
    "min_words_vertical": 3,
    "min_words_horizontal": 1,
    "intersection_tolerance": 3,
    "text_tolerance": 3,
    "text_x_tolerance": 3,
    "text_y_tolerance": 3,
}

TABLE_SETTINGS_TEXT: dict[str, Any] = {
    "vertical_strategy": "text",
    "horizontal_strategy": "text",
    "snap_tolerance": 3,
    "join_tolerance": 3,
    "edge_min_length": 3,
    "min_words_vertical": 3,
    "min_words_horizontal": 1,
    "intersection_tolerance": 3,
    "text_tolerance": 3,
    "text_x_tolerance": 3,
    "text_y_tolerance": 3,
}

# ---------------------------------------------------------------------------
# Compiled regexes
# ---------------------------------------------------------------------------

# Numeric token: parenthesised negative, comma-thousands, plain integer, or bare dash/em-dash
RE_NUMBER: re.Pattern[str] = re.compile(
    r"\(\s*[\d,]+(?:\.\d+)?\s*\)"   # (1,234) or (1,234.56)
    r"|\d{1,3}(?:,\d{3})*(?:\.\d+)?"  # 1,234 or 1,234.56
    r"|\d+(?:\.\d+)?"                  # plain integer or decimal
    r"|—|\$—"                          # em-dash variants = zero
)

# Parenthesised number (negative)
RE_PAREN_NUM: re.Pattern[str] = re.compile(r"^\(\s*([\d,]+(?:\.\d+)?)\s*\)$")

# Em-dash variants that represent zero
RE_EMDASH: re.Pattern[str] = re.compile(r"^[\$\s]*—\s*$")

# Dollar/comma/percent/whitespace strip
RE_STRIP_CHARS: re.Pattern[str] = re.compile(r"[$,%\s]")

# Percentage value (e.g. "72%" or "72.4%")
RE_PCT: re.Pattern[str] = re.compile(r"^([\d.]+)\s*%$")

# Less-than-10-percent marker
RE_STAR_PCT: re.Pattern[str] = re.compile(r"^\*\s*%?$")

# Key metric bullet patterns (page 3-4)
RE_REVENUE: re.Pattern[str] = re.compile(
    r"[Rr]evenue[^\$]*\$\s*([\d,]+(?:\.\d+)?)\s*(?:million|billion|thousand)?",
    re.IGNORECASE,
)
RE_NET_INCOME: re.Pattern[str] = re.compile(
    r"[Nn]et\s+(?:income|loss)[^\$]*\$\s*([\d,]+(?:\.\d+)?)\s*(?:million|billion|thousand)?",
    re.IGNORECASE,
)

# Filing metadata patterns (cover page)
RE_TICKER: re.Pattern[str] = re.compile(r"(?:Nasdaq|NYSE)[:\s]+([A-Z]+)", re.IGNORECASE)
RE_FISCAL_YEAR: re.Pattern[str] = re.compile(
    r"(?:fiscal year|year ended)[^\d]*(December\s+31,?\s+\d{4})", re.IGNORECASE
)
RE_COMPANY_NAME: re.Pattern[str] = re.compile(
    r"^(PDF Solutions,?\s+Inc\.?)", re.IGNORECASE | re.MULTILINE
)
RE_FORM_TYPE: re.Pattern[str] = re.compile(r"\b(Form\s+10-K)\b", re.IGNORECASE)

# Rows to skip by label fragment
SKIP_LABEL_FRAGMENTS: tuple[str, ...] = (
    "See accompanying notes",
    "See Accompanying Notes",
    "Continued on next page",
    "CONTINUED",
    "(in thousands",
    "Year Ended",
    "Three Months",
    "Six Months",
    "Nine Months",
)

# Section headers that have no numeric data — used to track current section
SECTION_HEADER_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"^REVENUES?$", re.IGNORECASE),
    re.compile(r"^OPERATING EXPENSES?$", re.IGNORECASE),
    re.compile(r"^ASSETS$", re.IGNORECASE),
    re.compile(r"^LIABILITIES", re.IGNORECASE),
    re.compile(r"^STOCKHOLDERS", re.IGNORECASE),
    re.compile(r"^CASH FLOWS? FROM", re.IGNORECASE),
)

# EPS / share-count row label patterns — used to tag unit correctly
RE_EPS_ROW: re.Pattern[str] = re.compile(
    r"(?:net income|net loss|earnings?|loss) per (?:common )?share", re.IGNORECASE
)
RE_SHARES_ROW: re.Pattern[str] = re.compile(
    r"weighted.?average.*shares", re.IGNORECASE
)
