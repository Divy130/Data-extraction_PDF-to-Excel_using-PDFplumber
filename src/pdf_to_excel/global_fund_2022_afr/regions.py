"""Page and regex constants for the Global Fund 2022 AFR extractor."""

from __future__ import annotations

import re

# 1-indexed page numbers of each statement
PAGE_INCOME = 37
PAGE_FINANCIAL_POSITION = 38
PAGE_CASH_FLOWS = 39
PAGE_CHANGES_IN_FUNDS = 40

# A numeric token: optional parens for negative, comma-thousands, or bare hyphen for zero.
# Also tolerates leading Unicode minus sign that the PDF uses in places.
RE_NUMBER = re.compile(r"\(\s*\d{1,3}(?:,\d{3})*\s*\)|-?\d{1,3}(?:,\d{3})*|-(?=\s|$)")

# Note reference like "4.1" or "6.2" sitting between label and numbers — strip it.
RE_NOTE_REF = re.compile(r"\b\d{1,2}\.\d{1,2}\b")

# Unicode minus → ASCII hyphen-minus
UNICODE_MINUS = "−"
