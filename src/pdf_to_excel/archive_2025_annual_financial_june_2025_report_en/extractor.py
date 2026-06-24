"""Extractor for the Global Fund 2025 Annual Financial Report.

Pages are discovered dynamically by scanning all pages for title strings —
no page numbers are hardcoded.
"""

from __future__ import annotations

import logging
from decimal import Decimal
from pathlib import Path
from typing import Any

import pdfplumber

from pdf_to_excel.base import ExtractedData, Extractor

from . import regions
from .models import ChangesInFundsRow, TwoYearRow

log = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Number parsing helpers
# ---------------------------------------------------------------------------

def _parse_number(tok: str) -> Decimal:
    """Convert a single matched numeric token to a signed Decimal."""
    tok = tok.strip()
    if tok == "-":
        return Decimal(0)
    neg = tok.startswith("(") and tok.endswith(")")
    if neg:
        tok = tok[1:-1].strip()
    n = Decimal(tok.replace(",", ""))
    return -n if neg else n


def _split_label_and_numbers(
    line: str, expected_cols: int
) -> tuple[str, list[Decimal | None]]:
    """Pull up to `expected_cols` numeric tokens from the right side of a line.

    Returns (label, [v1, v2, ...]) with None padding when fewer tokens found.
    """
    cleaned = line.replace(regions.UNICODE_MINUS, "-").rstrip()
    matches = list(regions.RE_NUMBER.finditer(cleaned))
    if not matches:
        return cleaned.strip(), [None] * expected_cols

    nums: list[Decimal] = []
    cut = len(cleaned)
    for m in reversed(matches):
        if len(nums) >= expected_cols:
            break
        # Only accept tokens that are contiguous with what we've already
        # consumed (nothing but whitespace between this token and cut).
        gap = cleaned[m.end() : cut]
        if gap.strip() != "":
            break
        nums.insert(0, _parse_number(m.group()))
        cut = m.start()

    label = cleaned[:cut]
    label = regions.RE_NOTE_REF.sub("", label).strip()
    while len(nums) < expected_cols:
        nums.append(None)
    return label, list(nums[:expected_cols])


def _is_skip(line: str) -> bool:
    s = line.strip()
    if not s:
        return True
    if regions.CID_MARKER in s:
        return True
    return any(s.startswith(p) for p in regions.SKIP_PREFIXES)


# ---------------------------------------------------------------------------
# Per-statement parsers
# ---------------------------------------------------------------------------

def _parse_two_year_page(text: str) -> list[TwoYearRow]:
    rows: list[TwoYearRow] = []
    for raw in text.splitlines():
        if _is_skip(raw):
            continue
        label, nums = _split_label_and_numbers(raw, expected_cols=2)
        if not label:
            continue
        rows.append(TwoYearRow(label=label, value_current=nums[0], value_prior=nums[1]))
    return rows


def _parse_changes_in_funds(text: str) -> list[ChangesInFundsRow]:
    rows: list[ChangesInFundsRow] = []
    for raw in text.splitlines():
        if _is_skip(raw):
            continue
        label, nums = _split_label_and_numbers(raw, expected_cols=5)
        if not label:
            continue
        if any(label.startswith(h) for h in regions.CHANGES_HEADER_WORDS):
            log.debug("Skipping Changes-in-Funds header row: %r", label)
            continue
        rows.append(
            ChangesInFundsRow(
                label=label,
                foundation_capital=nums[0],
                temporarily_restricted_funds=nums[1],
                unrestricted_funds=nums[2],
                remeasurement_db_liability=nums[3],
                total=nums[4],
            )
        )
    return rows


def _extract_year_labels(text: str) -> list[str]:
    """Return up to 2 four-digit year strings found in the first 10 lines."""
    years: list[str] = []
    seen: set[str] = set()
    for line in text.splitlines()[:10]:
        for m in regions.RE_YEAR.finditer(line):
            y = m.group(1)
            if y not in seen:
                seen.add(y)
                years.append(y)
            if len(years) == 2:
                return years
    return years


# ---------------------------------------------------------------------------
# Extractor class
# ---------------------------------------------------------------------------

class Archive2025AnnualFinancialJune2025ReportEnExtractor(Extractor):
    """Extracts the four core financial statements from the 2025 Global Fund AFR.

    Pages are located dynamically; no page numbers are hardcoded.
    Year labels discovered from column headers are stored in the returned
    ExtractedData under the key ``"_meta"`` as a list of
    ``{"sheet": ..., "year_current": ..., "year_prior": ...}`` dicts so the
    Excel writer can render dynamic column headers.
    """

    source_id = "archive_2025_annual_financial_june_2025_report_en"

    def extract(self, pdf_path: Path) -> ExtractedData:
        log.info("Opening %s", pdf_path)
        with pdfplumber.open(pdf_path) as pdf:
            page_texts = self._scan_pages(pdf)

        income_text = page_texts.get("income", "")
        position_text = page_texts.get("position", "")
        cash_flows_text = page_texts.get("cash_flows", "")
        changes_text = page_texts.get("changes", "")

        if not income_text:
            log.warning("Could not locate Statement of Comprehensive Income page")
        if not position_text:
            log.warning("Could not locate Statement of Financial Position page")
        if not cash_flows_text:
            log.warning("Could not locate Statement of Cash Flows page")
        if not changes_text:
            log.warning("Could not locate Statement of Changes in Funds page")

        # Discover year labels from the income statement (most reliable).
        year_labels = _extract_year_labels(income_text) if income_text else []
        year_current = year_labels[0] if len(year_labels) > 0 else "2025"
        year_prior = year_labels[1] if len(year_labels) > 1 else "2024"

        meta: list[dict[str, Any]] = [
            {
                "sheet": "Income",
                "year_current": year_current,
                "year_prior": year_prior,
            },
            {
                "sheet": "Financial Position",
                "year_current": year_current,
                "year_prior": year_prior,
            },
            {
                "sheet": "Cash Flows",
                "year_current": year_current,
                "year_prior": year_prior,
            },
        ]

        return ExtractedData(
            source_id=self.source_id,
            sheets={
                "_meta": meta,  # type: ignore[dict-item]
                "Income": _parse_two_year_page(income_text),
                "Financial Position": _parse_two_year_page(position_text),
                "Cash Flows": _parse_two_year_page(cash_flows_text),
                "Changes in Funds": _parse_changes_in_funds(changes_text),
            },
        )

    # ------------------------------------------------------------------
    # Private helpers
    # ------------------------------------------------------------------

    def _scan_pages(self, pdf: pdfplumber.PDF) -> dict[str, str]:
        """Scan every page and return a mapping of statement key → full text.

        Keys: ``"income"``, ``"position"``, ``"cash_flows"``, ``"changes"``.
        A key is absent if no matching page was found.
        """
        result: dict[str, str] = {}
        for page in pdf.pages:
            try:
                text = page.extract_text() or ""
            except Exception as exc:  # pdfplumber may raise on corrupt pages
                log.warning("Failed to extract text from page %s: %s", page.page_number, exc, exc_info=True)
                continue

            if "income" not in result and self._matches_any(text, regions.TITLE_CANDIDATES_INCOME):
                log.debug("Found income statement on page %s", page.page_number)
                result["income"] = text
                continue

            if "position" not in result and self._matches_any(text, regions.TITLE_CANDIDATES_POSITION):
                log.debug("Found financial position on page %s", page.page_number)
                result["position"] = text
                continue

            if "cash_flows" not in result and self._matches_any(text, regions.TITLE_CANDIDATES_CASH_FLOWS):
                log.debug("Found cash flows on page %s", page.page_number)
                result["cash_flows"] = text
                continue

            if "changes" not in result and self._matches_any(text, regions.TITLE_CANDIDATES_CHANGES):
                log.debug("Found changes in funds on page %s", page.page_number)
                result["changes"] = text
                continue

        return result

    @staticmethod
    def _matches_any(text: str, candidates: tuple[str, ...]) -> bool:
        """Return True if any candidate string appears in the first 5 lines of the page.

        Checking only the top of the page prevents false-positive matches on the
        Table of Contents, which lists statement titles as hyperlink entries.
        The content-based cash-flows fallback ("Cash received from donors") is
        intentionally broad — it only appears on the cash flow page itself, not
        in the TOC, so it is safe to check against the full page text.
        """
        # The actual statement page has its title as the very first line.
        # Checking only line 1 prevents false-positive matches on the Table of
        # Contents, which lists every statement title within its first few lines.
        first_line = text.splitlines()[0] if text else ""
        content_fallbacks = {"Cash received from donors"}
        for candidate in candidates:
            if candidate in content_fallbacks:
                if candidate in text:
                    return True
            else:
                if candidate in first_line:
                    return True
        return False
