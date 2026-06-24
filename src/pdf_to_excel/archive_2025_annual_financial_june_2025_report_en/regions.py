"""Page-discovery and regex constants for the Global Fund 2025 AFR extractor."""

from __future__ import annotations

import re
from typing import Any

# ---------------------------------------------------------------------------
# Page-title candidates — extractor scans all pages and matches these strings
# ---------------------------------------------------------------------------

TITLE_CANDIDATES_INCOME: tuple[str, ...] = (
    "Condensed Interim statement of income",
    "Condensed interim statement of income",
    "Statement of Comprehensive Income",
    "Statement of Income",
)

TITLE_CANDIDATES_POSITION: tuple[str, ...] = (
    "Condensed interim statement of financial position",
    "Condensed Interim statement of financial position",
    "Statement of Financial Position",
)

# Cash flows page 18 has a fully CID-encoded title — detect by data content instead.
TITLE_CANDIDATES_CASH_FLOWS: tuple[str, ...] = (
    "Condensed Interim statement of cash flow",
    "Condensed interim statement of cash flow",
    "Statement of Cash Flows",
    "Cash received from donors",  # content fallback for CID-encoded title
)

TITLE_CANDIDATES_CHANGES: tuple[str, ...] = (
    "Condensed interim statement of changes in funds",
    "Condensed Interim statement of changes in funds",
    "Statement of Changes in Funds",
    "Statement of Changes in Net Assets",
    "Statement of Changes",
)

# ---------------------------------------------------------------------------
# Table settings (kept for completeness; extractor uses extract_text instead)
# ---------------------------------------------------------------------------

TABLE_SETTINGS: dict[str, Any] = {
    "vertical_strategy": "text",
    "horizontal_strategy": "text",
}

# ---------------------------------------------------------------------------
# Numeric token: parenthesised negative, comma-thousands, or bare hyphen=zero.
# Tolerates Unicode minus (U+2212) after normalisation.
# ---------------------------------------------------------------------------

RE_NUMBER = re.compile(
    r"\(\s*\d{1,3}(?:,\d{3})*\s*\)"  # (1,234)  → negative
    r"|-?\d{1,3}(?:,\d{3})+"          # 1,234 or -1,234
    r"|-?\d{1,4}"                      # plain integer ≤ 9999 (no comma)
    r"|-(?=\s|$)"                      # bare hyphen → zero
)

# Note reference like "4.1" or "6.2" between label and numbers — strip it.
RE_NOTE_REF = re.compile(r"\b\d{1,2}\.\d{1,2}\b")

# Year labels embedded in column-header lines, e.g. "2024" or "2023".
RE_YEAR = re.compile(r"\b(20\d{2})\b")

# Unicode minus sign (U+2212) as it appears in some PDF text streams.
UNICODE_MINUS = "−"

# ---------------------------------------------------------------------------
# Lines to skip unconditionally
# ---------------------------------------------------------------------------

SKIP_PREFIXES: tuple[str, ...] = (
    "Annual Financial Report",
    "Condensed Interim statement",
    "Condensed interim statement",
    "Statement of",
    "for the year",
    "for the period",
    "For the",
    "At 31 December",
    "As at",
    "USD millions",
    "In millions",
    "All amounts in",
    "Notes",
    "ASSETS",
    "LIABILITIES",
    "NET ASSETS",
    "Page ",
    "2025 INTERIM",
    "*Certain",
    "The Global Fund",
)

# Lines containing this substring are garbled font-encoding artefacts — discard.
CID_MARKER = "(cid:"

# Column-header words that appear in the Changes in Funds header row — skip them.
CHANGES_HEADER_WORDS: tuple[str, ...] = (
    "Foundation",
    "Temporarily",
    "Unrestricted",
    "restricted",
    "Remeasurement",
    "capital4",
    "funds* defined",
    "funds*",
    "liability",
    "ement of",
    "defined",
)
