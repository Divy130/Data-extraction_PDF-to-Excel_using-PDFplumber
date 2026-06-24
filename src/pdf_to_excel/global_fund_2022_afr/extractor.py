"""Extractor for the Global Fund 2022 Annual Financial Report."""

from __future__ import annotations

import logging
from pathlib import Path

import pdfplumber

from pdf_to_excel.base import ExtractedData, Extractor

from . import regions
from .models import ChangesInFundsRow, TwoYearRow

log = logging.getLogger(__name__)

_SKIP_PREFIXES = (
    "Annual Financial Report",
    "Statement of",
    "for the year ended",
    "At 31 December",
    "USD millions",
    "All amounts in",
)


def _parse_number(tok: str) -> int:
    tok = tok.strip()
    if tok == "-":
        return 0
    neg = tok.startswith("(") and tok.endswith(")")
    if neg:
        tok = tok[1:-1].strip()
    n = int(tok.replace(",", ""))
    return -n if neg else n


def _split_label_and_numbers(line: str, expected_cols: int) -> tuple[str, list[int | None]]:
    """Pull up to `expected_cols` numeric tokens off the right side of a line."""
    cleaned = line.replace(regions.UNICODE_MINUS, "-").rstrip()
    matches = list(regions.RE_NUMBER.finditer(cleaned))
    if not matches:
        return cleaned.strip(), [None] * expected_cols

    nums: list[int] = []
    cut = len(cleaned)
    for m in reversed(matches):
        if len(nums) >= expected_cols:
            break
        if m.end() != cut and cleaned[m.end() : cut].strip() != "":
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
    return any(s.startswith(p) for p in _SKIP_PREFIXES)


def _parse_two_year_page(text: str) -> list[TwoYearRow]:
    rows: list[TwoYearRow] = []
    for raw in text.splitlines():
        if _is_skip(raw):
            continue
        label, nums = _split_label_and_numbers(raw, expected_cols=2)
        if not label:
            continue
        rows.append(TwoYearRow(label=label, value_2022=nums[0], value_2021=nums[1]))
    return rows


def _parse_changes_in_funds(text: str) -> list[ChangesInFundsRow]:
    rows: list[ChangesInFundsRow] = []
    for raw in text.splitlines():
        if _is_skip(raw):
            continue
        label, nums = _split_label_and_numbers(raw, expected_cols=5)
        if not label or any(label.startswith(h) for h in ("Foundation", "Temporarily", "Unrestricted", "restricted", "USD millions")):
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


class GlobalFund2022AfrExtractor(Extractor):
    """Extracts the four core financial statements (pages 37–40)."""

    source_id = "global_fund_2022_afr"

    def extract(self, pdf_path: Path) -> ExtractedData:
        log.info("Opening %s", pdf_path)
        with pdfplumber.open(pdf_path) as pdf:
            income = self._page_text(pdf, regions.PAGE_INCOME)
            position = self._page_text(pdf, regions.PAGE_FINANCIAL_POSITION)
            cash_flows = self._page_text(pdf, regions.PAGE_CASH_FLOWS)
            changes = self._page_text(pdf, regions.PAGE_CHANGES_IN_FUNDS)

        return ExtractedData(
            source_id=self.source_id,
            sheets={
                "Income": _parse_two_year_page(income),
                "Financial Position": _parse_two_year_page(position),
                "Cash Flows": _parse_two_year_page(cash_flows),
                "Changes in Funds": _parse_changes_in_funds(changes),
            },
        )

    @staticmethod
    def _page_text(pdf: pdfplumber.PDF, page_number: int) -> str:
        return pdf.pages[page_number - 1].extract_text() or ""
