"""Bounding boxes, table settings, and compiled regexes for proxy_statement_pdfs."""

from __future__ import annotations

import re
from typing import Any

# Bounding boxes (x0, top, x1, bottom) — approximate, tuned for standard proxy layout
PAGE_HEADER_BBOX: tuple[float, float, float, float] = (0, 0, 620, 120)

# Default table extraction settings
TABLE_SETTINGS: dict[str, Any] = {
    "vertical_strategy": "lines",
    "horizontal_strategy": "lines",
    "snap_tolerance": 3,
    "join_tolerance": 3,
    "edge_min_length": 3,
    "min_words_vertical": 1,
    "min_words_horizontal": 1,
}

# Fallback settings for text-based tables without ruled lines
TABLE_SETTINGS_TEXT: dict[str, Any] = {
    "vertical_strategy": "text",
    "horizontal_strategy": "text",
    "snap_tolerance": 5,
    "join_tolerance": 5,
    "edge_min_length": 3,
    "min_words_vertical": 1,
    "min_words_horizontal": 1,
}

# Regexes
RE_MEETING_DATE = re.compile(
    r"(?:Annual Meeting|meeting)\s+(?:of\s+)?(?:Stockholders\s+)?(?:will be held\s+)?(?:on\s+)?([A-Z][a-z]+\s+\d{1,2},\s+\d{4})",
    re.IGNORECASE,
)
RE_RECORD_DATE = re.compile(
    r"record date[^:]*:\s*([A-Z][a-z]+\s+\d{1,2},\s+\d{4})",
    re.IGNORECASE,
)
RE_MEETING_TIME = re.compile(
    r"(\d{1,2}:\d{2}\s*[APap]\.?[Mm]\.?)",
)
RE_SHARES_OUTSTANDING = re.compile(
    r"([\d,]+)\s+shares?\s+(?:of\s+)?(?:common\s+stock\s+)?(?:were\s+)?outstanding",
    re.IGNORECASE,
)
RE_PAR_VALUE = re.compile(
    r"par value[^$]*\$([\d.]+)",
    re.IGNORECASE,
)
RE_STOCK_PRICE = re.compile(
    r"closing (?:sale )?price[^$]*\$([\d.,]+)",
    re.IGNORECASE,
)
RE_FISCAL_YEAR_END = re.compile(
    r"fiscal year(?:\s+end(?:ing|ed)?)?[^:]*:\s*([A-Z][a-z]+ \d{1,2}(?:,\s*\d{4})?)",
    re.IGNORECASE,
)
RE_DATE_MDY = re.compile(
    r"([A-Z][a-z]+ \d{1,2},?\s+\d{4})"
)
RE_DOLLAR_AMOUNT = re.compile(r"^\$?([\d,]+(?:\.\d+)?)$")
RE_PAREN_AMOUNT = re.compile(r"^\(?([\d,]+(?:\.\d+)?)\)?$")
RE_PCT = re.compile(r"^([\d.]+)\s*%?$")

# Dash characters that represent zero / missing values
DASH_CHARS = ("—", "–", "-", "−")

# Page-discovery strings — each must be unique to the target page's first 5 lines
# or unique enough to not match the Table of Contents or body references elsewhere.
TITLE_AUDIT_FEES = "Audit fees"           # page 27 body (full-text search)
TITLE_PROPOSALS = "items of business"     # page 2 notice body (full-text search)
TITLE_DIRECTORS = "Name Class"             # column header row on director roster page (page 6)
TITLE_SECURITY_OWNERSHIP = "Beneficial Owner"  # column header on ownership table
TITLE_NEO_COMP = "compensation paid to and earned by our Named Executive Officers"  # page 63
TITLE_NEO_BONUS = "2025 Target Bonus"     # page 57 section heading
TITLE_PPCP = "PPCP"                       # page 58
TITLE_DIRECTOR_COMP = "Director Compensation Table"  # page 76
TITLE_PAY_VS_PERF = "Pay Versus Performance Disclosure"  # exact page 71 title
