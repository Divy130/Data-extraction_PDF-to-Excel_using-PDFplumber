"""Extractor for the PDF Solutions, Inc. Form 10-K Annual Report (FY 2025)."""

from __future__ import annotations

import logging
from decimal import Decimal, InvalidOperation
from pathlib import Path
import pdfplumber

from pdf_to_excel.base import ExtractedData, Extractor

from . import regions
from .models import (
    AcquisitionRow,
    AmortScheduleRow,
    BalanceSheetRow,
    CashFlowRow,
    ContractualObligationRow,
    CustomerConcentrationRow,
    DebtRow,
    EquityRow,
    FilingMetadata,
    GeographyRow,
    GoodwillRow,
    IncomeRow,
    IntangibleRow,
    KeyMetricRow,
    OpExRow,
    RevenueDetailRow,
    StockCompRow,
    TaxRow,
)

log = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Low-level number helpers
# ---------------------------------------------------------------------------

def _to_decimal(raw: str | None) -> Decimal | None:
    """Convert a raw cell string to Decimal, applying sign/dash rules.

    Returns None for empty, N/A, or *% values.
    Returns Decimal("0") for em-dash variants.
    Negates parenthesised values.
    """
    if raw is None:
        return None
    s = raw.strip()
    if not s or s.upper() in ("N/A", "NA", ""):
        return None
    if regions.RE_STAR_PCT.match(s):
        return None
    if regions.RE_EMDASH.match(s):
        return Decimal("0")
    paren = regions.RE_PAREN_NUM.match(s)
    if paren:
        try:
            return -Decimal(paren.group(1).replace(",", ""))
        except InvalidOperation:
            log.warning("Could not parse parenthesised number: %r", s)
            return None
    # Strip $, commas, %, spaces — but keep leading minus and decimal point
    cleaned = s.replace("$", "").replace(",", "").replace("%", "").strip()
    if not cleaned or cleaned == "-":
        return Decimal("0") if cleaned == "-" else None
    try:
        return Decimal(cleaned)
    except InvalidOperation:
        log.warning("Could not parse number: %r (cleaned: %r)", s, cleaned)
        return None


def _to_int(raw: str | None) -> int | None:
    """Convert raw string to int, returning None on failure."""
    d = _to_decimal(raw)
    if d is None:
        return None
    try:
        return int(d)
    except (ValueError, ArithmeticError):
        log.warning("Could not convert %r to int", raw)
        return None


def _is_skip_row(cells: list[str | None]) -> bool:
    """Return True if a table row should be skipped entirely."""
    if not cells:
        return True
    label = (cells[0] or "").strip()
    if not label:
        return True
    for frag in regions.SKIP_LABEL_FRAGMENTS:
        if frag.lower() in label.lower():
            return True
    # All numeric cells are empty → section header or spacer
    numeric = [c for c in cells[1:] if c is not None and c.strip()]
    if not numeric:
        return False  # may be a section header — let caller decide
    return False


def _all_numeric_empty(cells: list[str | None]) -> bool:
    """Return True when every cell after the label is blank/None."""
    return all(
        (c is None or c.strip() == "") for c in cells[1:]
    )


# ---------------------------------------------------------------------------
# Filing metadata (page 5)
# ---------------------------------------------------------------------------

def _parse_filing_metadata(text: str) -> list[FilingMetadata]:
    rows: list[FilingMetadata] = []

    def _add(field: str, pattern: re.Pattern[str]) -> None:  # type: ignore[name-defined]
        import re as _re
        m = pattern.search(text)
        if m:
            rows.append(FilingMetadata(field=field, value=m.group(1).strip()))

    import re as _re
    _add("company_name", regions.RE_COMPANY_NAME)
    _add("ticker", regions.RE_TICKER)
    _add("fiscal_year_end", regions.RE_FISCAL_YEAR)
    _add("form_type", regions.RE_FORM_TYPE)
    return rows


# ---------------------------------------------------------------------------
# Key metrics (pages 3–4) — bullet-point text
# ---------------------------------------------------------------------------

def _parse_key_metrics(text: str) -> list[KeyMetricRow]:
    rows: list[KeyMetricRow] = []
    period = "FY2025"

    for line in text.splitlines():
        s = line.strip()
        if not s:
            continue
        m_rev = regions.RE_REVENUE.search(s)
        if m_rev:
            val = _to_decimal(m_rev.group(1))
            rows.append(KeyMetricRow(period=period, metric_name="Revenue", value=val, unit="thousands_usd"))
            continue
        m_ni = regions.RE_NET_INCOME.search(s)
        if m_ni:
            val = _to_decimal(m_ni.group(1))
            rows.append(KeyMetricRow(period=period, metric_name="Net Income / Loss", value=val, unit="thousands_usd"))
    return rows


# ---------------------------------------------------------------------------
# Text-based line parser — replaces extract_tables() for this PDF
# ---------------------------------------------------------------------------
# This PDF has no ruling lines, so extract_tables() always returns 0 tables.
# extract_text() produces clean columnar output; we parse it with a right-
# anchored numeric token algorithm identical to the Global Fund extractors.

import re as _re

_RE_NUM_TOKEN: _re.Pattern[str] = _re.compile(
    r"\(\s*[\d,]+(?:\.\d+)?\s*\)"   # (1,234) or (0.02 )
    r"|\d{1,3}(?:,\d{3})+(?:\.\d+)?"  # 1,234 or 1,234.56
    r"|\d+\.\d+"                       # plain decimal
    r"|\d{1,4}(?!\d)"                  # plain small int  ≤ 9999
    r"|—"                              # em-dash = zero
)


def _text_to_rows(text: str, num_cols: int) -> list[list[str | None]]:
    """Convert plain-text page output into [label, col1, col2, ...] rows.

    Strips leading '$' signs, pulls the rightmost `num_cols` numeric tokens
    off each line, returns the rest as the label.
    """
    rows: list[list[str | None]] = []
    for raw in text.splitlines():
        # Remove dollar signs that prefix numbers
        line = raw.replace("$", "").strip()
        if not line:
            continue
        matches = list(_RE_NUM_TOKEN.finditer(line))
        if not matches:
            rows.append([line] + [None] * num_cols)
            continue

        nums: list[str] = []
        cut = len(line)
        for m in reversed(matches):
            if len(nums) >= num_cols:
                break
            gap = line[m.end():cut]
            if gap.strip():
                break
            nums.insert(0, m.group())
            cut = m.start()

        label = line[:cut].strip()
        while len(nums) < num_cols:
            nums.append(None)  # type: ignore[arg-type]
        rows.append([label] + nums[:num_cols])
    return rows


def _rows_to_tables(rows: list[list[str | None]]) -> list[list[list[str | None]]]:
    """Wrap a flat row list into the tables-of-tables format the parsers expect."""
    return [rows]


def _page_tables(page: pdfplumber.page.Page, num_cols: int) -> list[list[list[str | None]]]:
    text = page.extract_text() or ""
    return _rows_to_tables(_text_to_rows(text, num_cols))


def _flatten_tables(tables: list[list[list[str | None]]]) -> list[list[str | None]]:
    out: list[list[str | None]] = []
    for tbl in tables:
        out.extend(tbl)
    return out


def _clean_cell(c: str | None) -> str | None:
    if c is None:
        return None
    cleaned = c.replace("\n", " ").strip()
    return cleaned if cleaned else None


def _clean_row(row: list[str | None]) -> list[str | None]:
    return [_clean_cell(c) for c in row]


# ---------------------------------------------------------------------------
# Income Statement (page 53)
# ---------------------------------------------------------------------------

def _parse_income_statement(
    tables: list[list[list[str | None]]]
) -> list[IncomeRow]:
    rows: list[IncomeRow] = []
    section = "Revenue"
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            # Check for skip fragments
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            # Section header detection
            for pat in regions.SECTION_HEADER_PATTERNS:
                if pat.match(label.strip()):
                    section = label.strip()
                    break
            if _all_numeric_empty(row):
                # Could be section header — update section and continue
                section = label.strip() if label.strip() else section
                continue
            # Determine unit
            unit = "thousands_usd"
            if regions.RE_EPS_ROW.search(label):
                unit = "per_share"
            elif regions.RE_SHARES_ROW.search(label):
                unit = "shares_thousands"
            fy2025 = _to_decimal(row[1] if len(row) > 1 else None)
            fy2024 = _to_decimal(row[2] if len(row) > 2 else None)
            fy2023 = _to_decimal(row[3] if len(row) > 3 else None)
            rows.append(IncomeRow(
                section=section,
                label=label.strip(),
                fy2025=fy2025,
                fy2024=fy2024,
                fy2023=fy2023,
                unit=unit,
            ))
    return rows


# ---------------------------------------------------------------------------
# Balance Sheet (page 52)
# ---------------------------------------------------------------------------

def _parse_balance_sheet(
    tables: list[list[list[str | None]]]
) -> list[BalanceSheetRow]:
    rows: list[BalanceSheetRow] = []
    section = "Assets"
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            for pat in regions.SECTION_HEADER_PATTERNS:
                if pat.match(label.strip()):
                    section = label.strip()
                    break
            if _all_numeric_empty(row):
                section = label.strip() if label.strip() else section
                continue
            fy2025 = _to_decimal(row[1] if len(row) > 1 else None)
            fy2024 = _to_decimal(row[2] if len(row) > 2 else None)
            rows.append(BalanceSheetRow(
                section=section,
                label=label.strip(),
                fy2025=fy2025,
                fy2024=fy2024,
            ))
    return rows


# ---------------------------------------------------------------------------
# Cash Flows (pages 55–56)
# ---------------------------------------------------------------------------

def _parse_cash_flows(
    tables_p1: list[list[list[str | None]]],
    tables_p2: list[list[list[str | None]]],
) -> list[CashFlowRow]:
    rows: list[CashFlowRow] = []
    section = "Operating Activities"
    all_rows = _flatten_tables(tables_p1) + _flatten_tables(tables_p2)
    for raw_row in all_rows:
        row = _clean_row(raw_row)
        if not row:
            continue
        label = row[0] or ""
        if not label.strip():
            continue
        skip = False
        for frag in regions.SKIP_LABEL_FRAGMENTS:
            if frag.lower() in label.lower():
                skip = True
                break
        if skip:
            continue
        for pat in regions.SECTION_HEADER_PATTERNS:
            if pat.match(label.strip()):
                section = label.strip()
                break
        if _all_numeric_empty(row):
            section = label.strip() if label.strip() else section
            continue
        fy2025 = _to_decimal(row[1] if len(row) > 1 else None)
        fy2024 = _to_decimal(row[2] if len(row) > 2 else None)
        fy2023 = _to_decimal(row[3] if len(row) > 3 else None)
        rows.append(CashFlowRow(
            section=section,
            label=label.strip(),
            fy2025=fy2025,
            fy2024=fy2024,
            fy2023=fy2023,
        ))
    return rows


# ---------------------------------------------------------------------------
# Stockholders' Equity (page 54)
# ---------------------------------------------------------------------------

def _parse_equity(
    tables: list[list[list[str | None]]]
) -> list[EquityRow]:
    rows: list[EquityRow] = []
    period = ""
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row or not any(c for c in row if c):
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            # Period lines like "Balance at December 31, 2022"
            if "balance at" in label.lower() or "balance," in label.lower():
                period = label.strip()
            if _all_numeric_empty(row):
                continue
            # Columns: label, common_shares, common_amount, apic,
            #          treasury_shares, treasury_amount, accumulated_deficit, aoci, total
            def _c(idx: int) -> Decimal | None:
                return _to_decimal(row[idx] if len(row) > idx else None)

            rows.append(EquityRow(
                period=period,
                transaction=label.strip(),
                common_shares=_c(1),
                common_amount=_c(2),
                apic=_c(3),
                treasury_shares=_c(4),
                treasury_amount=_c(5),
                accumulated_deficit=_c(6),
                aoci=_c(7),
                total_equity=_c(8),
            ))
    return rows


# ---------------------------------------------------------------------------
# Revenue Detail (page 41)
# ---------------------------------------------------------------------------

def _parse_revenue_detail(
    tables: list[list[list[str | None]]]
) -> list[RevenueDetailRow]:
    rows: list[RevenueDetailRow] = []
    periods = ["FY2025", "FY2024", "FY2023"]
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            # Expect alternating amount / pct pairs per period
            # Columns: label, amt25, pct25, amt24, pct24, amt23, pct23
            col_pairs = [(1, 2), (3, 4), (5, 6)]
            for i, (amt_idx, pct_idx) in enumerate(col_pairs):
                period = periods[i] if i < len(periods) else ""
                amt = _to_decimal(row[amt_idx] if len(row) > amt_idx else None)
                pct = _to_decimal(row[pct_idx] if len(row) > pct_idx else None)
                if amt is not None or pct is not None:
                    rows.append(RevenueDetailRow(
                        period=period,
                        category=label.strip(),
                        amount=amt,
                        pct_of_total=pct,
                    ))
    return rows


# ---------------------------------------------------------------------------
# Revenue by Geography (page 80, cropped)
# ---------------------------------------------------------------------------

def _parse_revenue_geography(
    tables: list[list[list[str | None]]]
) -> list[GeographyRow]:
    rows: list[GeographyRow] = []
    periods = ["FY2025", "FY2024", "FY2023"]
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            col_pairs = [(1, 2), (3, 4), (5, 6)]
            for i, (rev_idx, pct_idx) in enumerate(col_pairs):
                period = periods[i] if i < len(periods) else ""
                rev = _to_decimal(row[rev_idx] if len(row) > rev_idx else None)
                pct = _to_decimal(row[pct_idx] if len(row) > pct_idx else None)
                if rev is not None or pct is not None:
                    rows.append(GeographyRow(
                        period=period,
                        region=label.strip(),
                        revenue=rev,
                        pct_of_total=pct,
                    ))
    return rows


# ---------------------------------------------------------------------------
# Operating Expenses (pages 42–43)
# ---------------------------------------------------------------------------

def _parse_opex(
    tables: list[list[list[str | None]]]
) -> list[OpExRow]:
    rows: list[OpExRow] = []
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            rows.append(OpExRow(
                label=label.strip(),
                fy2025=_to_decimal(row[1] if len(row) > 1 else None),
                fy2024=_to_decimal(row[2] if len(row) > 2 else None),
                fy2023=_to_decimal(row[3] if len(row) > 3 else None),
            ))
    return rows


# ---------------------------------------------------------------------------
# Intangible Assets & Future Amortization Schedule (page 68)
# ---------------------------------------------------------------------------

def _parse_intangibles(
    tables: list[list[list[str | None]]]
) -> list[IntangibleRow]:
    rows: list[IntangibleRow] = []
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            # Columns: category, amort_yrs, gross25, accum25, net25, gross24, accum24, net24
            rows.append(IntangibleRow(
                category=label.strip(),
                amort_period_yrs=_to_int(row[1] if len(row) > 1 else None),
                gross_2025=_to_decimal(row[2] if len(row) > 2 else None),
                accum_amort_2025=_to_decimal(row[3] if len(row) > 3 else None),
                net_2025=_to_decimal(row[4] if len(row) > 4 else None),
                gross_2024=_to_decimal(row[5] if len(row) > 5 else None),
                accum_amort_2024=_to_decimal(row[6] if len(row) > 6 else None),
                net_2024=_to_decimal(row[7] if len(row) > 7 else None),
            ))
    return rows


def _parse_amort_schedule(
    tables: list[list[list[str | None]]]
) -> list[AmortScheduleRow]:
    rows: list[AmortScheduleRow] = []
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            amt = _to_decimal(row[1] if len(row) > 1 else None)
            rows.append(AmortScheduleRow(year_ending=label.strip(), amount=amt))
    return rows


# ---------------------------------------------------------------------------
# Debt Schedule (page 47)
# ---------------------------------------------------------------------------

def _parse_debt(
    tables: list[list[list[str | None]]]
) -> list[DebtRow]:
    rows: list[DebtRow] = []
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            def _c(idx: int) -> Decimal | None:
                return _to_decimal(row[idx] if len(row) > idx else None)
            rows.append(DebtRow(
                debt_type=label.strip(),
                fy2026=_c(1),
                fy2027=_c(2),
                fy2028=_c(3),
                fy2029=_c(4),
                fy2030=_c(5),
                total=_c(6),
            ))
    return rows


# ---------------------------------------------------------------------------
# Contractual Obligations (page 47)
# ---------------------------------------------------------------------------

def _parse_contractual_obligations(
    tables: list[list[list[str | None]]]
) -> list[ContractualObligationRow]:
    rows: list[ContractualObligationRow] = []
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            def _c(idx: int) -> Decimal | None:
                return _to_decimal(row[idx] if len(row) > idx else None)
            rows.append(ContractualObligationRow(
                obligation_type=label.strip(),
                fy2026=_c(1),
                fy2027=_c(2),
                fy2028=_c(3),
                fy2029=_c(4),
                fy2030=_c(5),
                thereafter=_c(6),
                total=_c(7),
            ))
    return rows


# ---------------------------------------------------------------------------
# Customer Concentration (page 80, cropped)
# ---------------------------------------------------------------------------

def _parse_customer_concentration(
    tables: list[list[list[str | None]]]
) -> list[CustomerConcentrationRow]:
    rows: list[CustomerConcentrationRow] = []
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            # customer_id | metric | fy2025_pct | fy2024_pct | fy2023_pct
            # The table may arrange as: customer | fy2025 | fy2024 | fy2023
            # with a separate metric column or merged label
            rows.append(CustomerConcentrationRow(
                customer_id=label.strip(),
                metric="revenue_pct",
                fy2025_pct=_to_decimal(row[1] if len(row) > 1 else None),
                fy2024_pct=_to_decimal(row[2] if len(row) > 2 else None),
                fy2023_pct=_to_decimal(row[3] if len(row) > 3 else None),
            ))
    return rows


# ---------------------------------------------------------------------------
# Acquisition / PPA (page 82)
# ---------------------------------------------------------------------------

def _parse_acquisition(
    tables: list[list[list[str | None]]]
) -> list[AcquisitionRow]:
    rows: list[AcquisitionRow] = []
    acquiree = "Unknown"
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                # Possibly acquiree name header
                acquiree = label.strip()
                continue
            rows.append(AcquisitionRow(
                acquiree=acquiree,
                asset_label=label.strip(),
                amount=_to_decimal(row[1] if len(row) > 1 else None),
                amort_period_yrs=_to_int(row[2] if len(row) > 2 else None),
            ))
    return rows


# ---------------------------------------------------------------------------
# Stock Compensation (pages 73–74)
# ---------------------------------------------------------------------------

def _parse_stock_comp(
    tables: list[list[list[str | None]]]
) -> list[StockCompRow]:
    rows: list[StockCompRow] = []
    periods = ["FY2025", "FY2024", "FY2023"]
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            for i, period in enumerate(periods, start=1):
                amt = _to_decimal(row[i] if len(row) > i else None)
                if amt is not None:
                    rows.append(StockCompRow(
                        period=period,
                        cost_category=label.strip(),
                        amount=amt,
                    ))
    return rows


# ---------------------------------------------------------------------------
# Income Taxes (pages 75–77)
# ---------------------------------------------------------------------------

def _parse_taxes(
    tables: list[list[list[str | None]]]
) -> list[TaxRow]:
    rows: list[TaxRow] = []
    periods = ["FY2025", "FY2024", "FY2023"]
    component = "Provision"
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                component = label.strip()
                continue
            for i, period in enumerate(periods, start=1):
                amt = _to_decimal(row[i] if len(row) > i else None)
                if amt is not None:
                    rows.append(TaxRow(
                        period=period,
                        component=component,
                        tax_type=label.strip(),
                        amount=amt,
                    ))
    return rows


# ---------------------------------------------------------------------------
# Goodwill (page 68)
# ---------------------------------------------------------------------------

def _parse_goodwill(
    tables: list[list[list[str | None]]]
) -> list[GoodwillRow]:
    rows: list[GoodwillRow] = []
    for tbl in tables:
        for raw_row in tbl:
            row = _clean_row(raw_row)
            if not row:
                continue
            label = row[0] or ""
            if not label.strip():
                continue
            skip = False
            for frag in regions.SKIP_LABEL_FRAGMENTS:
                if frag.lower() in label.lower():
                    skip = True
                    break
            if skip:
                continue
            if _all_numeric_empty(row):
                continue
            def _c(idx: int) -> Decimal | None:
                return _to_decimal(row[idx] if len(row) > idx else None)
            rows.append(GoodwillRow(
                period=label.strip(),
                begin_balance=_c(1),
                additions=_c(2),
                measurement_adj=_c(3),
                fx_adj=_c(4),
                end_balance=_c(5),
            ))
    return rows


# ---------------------------------------------------------------------------
# Main extractor class
# ---------------------------------------------------------------------------

class FinalAnnualReportExtractor(Extractor):
    """Extracts financial statements from PDF Solutions, Inc. FY2025 10-K."""

    source_id = "my_test_report"

    def extract(self, pdf_path: Path) -> ExtractedData:
        log.info("Opening %s", pdf_path)
        with pdfplumber.open(pdf_path) as pdf:
            metadata = self._parse_filing_metadata(pdf)
            key_metrics = self._parse_key_metrics(pdf)
            income = self._parse_income_statement(pdf)
            balance_sheet = self._parse_balance_sheet(pdf)
            cash_flows = self._parse_cash_flows(pdf)
            equity = self._parse_equity(pdf)
            revenue_detail = self._parse_revenue_detail(pdf)
            revenue_geo = self._parse_revenue_geography(pdf)
            opex = self._parse_opex(pdf)
            intangibles, amort_schedule = self._parse_intangibles_and_amort(pdf)
            goodwill = self._parse_goodwill(pdf)
            debt = self._parse_debt(pdf)
            contractual = self._parse_contractual_obligations(pdf)
            customer_conc = self._parse_customer_concentration(pdf)
            acquisition = self._parse_acquisition(pdf)
            stock_comp = self._parse_stock_comp(pdf)
            taxes = self._parse_taxes(pdf)

        return ExtractedData(
            source_id=self.source_id,
            sheets={
                "FilingMetadata": metadata,
                "KeyMetrics": key_metrics,
                "IncomeStatement": income,
                "BalanceSheet": balance_sheet,
                "CashFlows": cash_flows,
                "StockholdersEquity": equity,
                "RevenueDetail": revenue_detail,
                "RevenueByGeography": revenue_geo,
                "OperatingExpenses": opex,
                "IntangibleAssets": intangibles,
                "FutureAmortization": amort_schedule,
                "Goodwill": goodwill,
                "DebtSchedule": debt,
                "ContractualObligations": contractual,
                "CustomerConcentration": customer_conc,
                "AcquisitionPPA": acquisition,
                "StockCompensation": stock_comp,
                "IncomeTaxes": taxes,
            },
        )

    # ------------------------------------------------------------------
    # Private parse helpers — each wraps one region of the document
    # ------------------------------------------------------------------

    def _parse_filing_metadata(self, pdf: pdfplumber.PDF) -> list[FilingMetadata]:
        page = pdf.pages[regions.PAGE_COVER - 1]
        text = page.extract_text() or ""
        result = _parse_filing_metadata(text)
        if not result:
            log.warning("No filing metadata found on page %d", regions.PAGE_COVER)
        return result

    def _parse_key_metrics(self, pdf: pdfplumber.PDF) -> list[KeyMetricRow]:
        rows: list[KeyMetricRow] = []
        for pg_num in range(regions.PAGE_KEY_METRICS_START, regions.PAGE_KEY_METRICS_END + 1):
            page = pdf.pages[pg_num - 1]
            text = page.extract_text() or ""
            rows.extend(_parse_key_metrics(text))
        return rows

    def _parse_income_statement(self, pdf: pdfplumber.PDF) -> list[IncomeRow]:
        page = pdf.pages[regions.PAGE_INCOME_STATEMENT - 1]
        rows = _parse_income_statement(_page_tables(page, 3))
        if not rows:
            log.warning("No income statement rows extracted from page %d", regions.PAGE_INCOME_STATEMENT)
        return rows

    def _parse_balance_sheet(self, pdf: pdfplumber.PDF) -> list[BalanceSheetRow]:
        page = pdf.pages[regions.PAGE_BALANCE_SHEET - 1]
        rows = _parse_balance_sheet(_page_tables(page, 2))
        if not rows:
            log.warning("No balance sheet rows extracted from page %d", regions.PAGE_BALANCE_SHEET)
        return rows

    def _parse_cash_flows(self, pdf: pdfplumber.PDF) -> list[CashFlowRow]:
        tables1 = _page_tables(pdf.pages[regions.PAGE_CASH_FLOWS_START - 1], 3)
        tables2 = _page_tables(pdf.pages[regions.PAGE_CASH_FLOWS_END - 1], 3)
        rows = _parse_cash_flows(tables1, tables2)
        if not rows:
            log.warning("No cash flow rows extracted from pages %d-%d",
                        regions.PAGE_CASH_FLOWS_START, regions.PAGE_CASH_FLOWS_END)
        return rows

    def _parse_equity(self, pdf: pdfplumber.PDF) -> list[EquityRow]:
        rows = _parse_equity(_page_tables(pdf.pages[regions.PAGE_EQUITY - 1], 9))
        if not rows:
            log.warning("No equity rows extracted from page %d", regions.PAGE_EQUITY)
        return rows

    def _parse_revenue_detail(self, pdf: pdfplumber.PDF) -> list[RevenueDetailRow]:
        rows = _parse_revenue_detail(_page_tables(pdf.pages[regions.PAGE_REVENUE_DETAIL - 1], 3))
        if not rows:
            log.warning("No revenue detail rows extracted from page %d", regions.PAGE_REVENUE_DETAIL)
        return rows

    def _parse_revenue_geography(self, pdf: pdfplumber.PDF) -> list[GeographyRow]:
        rows = _parse_revenue_geography(_page_tables(pdf.pages[regions.PAGE_REVENUE_GEOGRAPHY - 1], 3))
        if not rows:
            log.warning("No geography rows extracted from page %d", regions.PAGE_REVENUE_GEOGRAPHY)
        return rows

    def _parse_opex(self, pdf: pdfplumber.PDF) -> list[OpExRow]:
        all_tables: list[list[list[str | None]]] = []
        for pg_num in range(regions.PAGE_OPEX_START, regions.PAGE_OPEX_END + 1):
            all_tables.extend(_page_tables(pdf.pages[pg_num - 1], 3))
        rows = _parse_opex(all_tables)
        if not rows:
            log.warning("No opex rows extracted from pages %d-%d",
                        regions.PAGE_OPEX_START, regions.PAGE_OPEX_END)
        return rows

    def _parse_intangibles_and_amort(
        self, pdf: pdfplumber.PDF
    ) -> tuple[list[IntangibleRow], list[AmortScheduleRow]]:
        tables = _page_tables(pdf.pages[regions.PAGE_INTANGIBLES - 1], 7)
        return _parse_intangibles(tables), _parse_amort_schedule(
            _page_tables(pdf.pages[regions.PAGE_INTANGIBLES - 1], 1)
        )

    def _parse_goodwill(self, pdf: pdfplumber.PDF) -> list[GoodwillRow]:
        return _parse_goodwill(_page_tables(pdf.pages[regions.PAGE_GOODWILL - 1], 5))

    def _parse_debt(self, pdf: pdfplumber.PDF) -> list[DebtRow]:
        return _parse_debt(_page_tables(pdf.pages[regions.PAGE_DEBT - 1], 6))

    def _parse_contractual_obligations(self, pdf: pdfplumber.PDF) -> list[ContractualObligationRow]:
        return _parse_contractual_obligations(_page_tables(pdf.pages[regions.PAGE_DEBT - 1], 7))

    def _parse_customer_concentration(self, pdf: pdfplumber.PDF) -> list[CustomerConcentrationRow]:
        return _parse_customer_concentration(
            _page_tables(pdf.pages[regions.PAGE_CUSTOMER_CONCENTRATION - 1], 3)
        )

    def _parse_acquisition(self, pdf: pdfplumber.PDF) -> list[AcquisitionRow]:
        return _parse_acquisition(_page_tables(pdf.pages[regions.PAGE_ACQUISITION - 1], 2))

    def _parse_stock_comp(self, pdf: pdfplumber.PDF) -> list[StockCompRow]:
        all_tables: list[list[list[str | None]]] = []
        for pg_num in range(regions.PAGE_STOCK_COMP_START, regions.PAGE_STOCK_COMP_END + 1):
            all_tables.extend(_page_tables(pdf.pages[pg_num - 1], 3))
        return _parse_stock_comp(all_tables)

    def _parse_taxes(self, pdf: pdfplumber.PDF) -> list[TaxRow]:
        all_tables: list[list[list[str | None]]] = []
        for pg_num in range(regions.PAGE_TAX_START, regions.PAGE_TAX_END + 1):
            all_tables.extend(_page_tables(pdf.pages[pg_num - 1], 3))
        return _parse_taxes(all_tables)
