"""Extractor for proxy_statement_pdfs source."""

from __future__ import annotations

import datetime
import logging
import re
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import pdfplumber

from pdf_to_excel.base import ExtractedData, Extractor

from . import regions
from .models import (
    AuditFee,
    Director,
    DirectorComp,
    MeetingInfo,
    NEOBonusTarget,
    NEOCompSummary,
    PayVsPerformance,
    PPCPPayout,
    Proposal,
    SecurityOwnership,
)

log = logging.getLogger(__name__)

_MONTH_ABBR = {
    "january": 1, "february": 2, "march": 3, "april": 4,
    "may": 5, "june": 6, "july": 7, "august": 8,
    "september": 9, "october": 10, "november": 11, "december": 12,
    "jan": 1, "feb": 2, "mar": 3, "apr": 4,
    "jun": 6, "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


# ---------------------------------------------------------------------------
# Utility helpers
# ---------------------------------------------------------------------------

def _parse_date(text: str) -> datetime.date | None:
    """Parse 'Month D, YYYY' or 'Month D YYYY' into a date."""
    text = text.strip().rstrip(".")
    m = re.match(r"([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})", text)
    if not m:
        return None
    month_name, day, year = m.group(1).lower(), int(m.group(2)), int(m.group(3))
    month = _MONTH_ABBR.get(month_name)
    if month is None:
        return None
    try:
        return datetime.date(year, month, day)
    except ValueError:
        return None


def _to_decimal(raw: str) -> Decimal:
    """Convert a raw cell string to Decimal. Em-dashes and en-dashes become 0."""
    s = raw.strip() if raw else ""
    if not s or s in regions.DASH_CHARS or s == "—" or s == "–":
        return Decimal("0")
    # parenthesis notation for negatives: (1,234) → -1234
    negative = s.startswith("(") and s.endswith(")")
    if negative:
        s = s[1:-1]
    s = s.replace("$", "").replace(",", "").replace("%", "").strip()
    try:
        value = Decimal(s)
        return -value if negative else value
    except InvalidOperation:
        log.warning("Cannot parse Decimal from %r", raw)
        return Decimal("0")


def _to_int_safe(raw: str) -> int | None:
    if not raw:
        return None
    s = raw.strip().replace(",", "")
    try:
        return int(s)
    except ValueError:
        return None


def _find_page_index(pdf: pdfplumber.PDF, title: str) -> int | None:
    """Return 0-based index of the first page whose text contains `title`.

    Skips pages that contain 'Table of Contents' to avoid matching section
    titles listed in the TOC before finding the actual content page.
    """
    for i, page in enumerate(pdf.pages):
        text = page.extract_text() or ""
        if "Table of Contents" in text:
            continue
        if title in text:
            return i
    return None


def _extract_tables_from_page(
    page: Any,
    settings: dict[str, Any] | None = None,
) -> list[list[list[str | None]]]:
    kwargs = settings if settings is not None else regions.TABLE_SETTINGS
    try:
        tables = page.extract_tables(kwargs)
        return tables or []
    except Exception as exc:
        log.warning("extract_tables failed on page %s: %s", page.page_number, exc, exc_info=True)
        return []


def _cell(row: list[str | None], idx: int) -> str:
    if idx < len(row) and row[idx] is not None:
        return str(row[idx]).strip()
    return ""


# ---------------------------------------------------------------------------
# Section parsers
# ---------------------------------------------------------------------------

def _parse_meeting_info(page: Any) -> list[MeetingInfo]:
    text = page.extract_text() or ""
    lines = text.splitlines()

    company_name = ""
    meeting_date: datetime.date | None = None
    meeting_time = ""
    meeting_address = ""
    record_date: datetime.date | None = None
    shares_outstanding = 0
    par_value_per_share = Decimal("0")
    stock_price_record_date = Decimal("0")
    fiscal_year_end = ""

    for line in lines:
        # Company name — usually the first non-empty line or contains "Inc." / "Corp."
        if not company_name and re.search(r"\b(Inc\.|Corp\.|Corporation|Company|Ltd\.)\b", line):
            company_name = line.strip()

        m = regions.RE_MEETING_DATE.search(line)
        if m and meeting_date is None:
            meeting_date = _parse_date(m.group(1))

        m = regions.RE_MEETING_TIME.search(line)
        if m and not meeting_time:
            meeting_time = m.group(1).strip()

        m = regions.RE_RECORD_DATE.search(line)
        if m and record_date is None:
            record_date = _parse_date(m.group(1))

        m = regions.RE_SHARES_OUTSTANDING.search(line)
        if m and not shares_outstanding:
            val = _to_int_safe(m.group(1))
            if val is not None:
                shares_outstanding = val

        m = regions.RE_PAR_VALUE.search(line)
        if m and par_value_per_share == Decimal("0"):
            par_value_per_share = _to_decimal(m.group(1))

        m = regions.RE_STOCK_PRICE.search(line)
        if m and stock_price_record_date == Decimal("0"):
            stock_price_record_date = _to_decimal(m.group(1))

        m = regions.RE_FISCAL_YEAR_END.search(line)
        if m and not fiscal_year_end:
            fiscal_year_end = m.group(1).strip()

    # Address heuristic: look for a line with a street number pattern
    for line in lines:
        if re.search(r"\d+\s+\w+\s+(Street|Ave|Blvd|Drive|Road|Way|Place|St\.|Rd\.|Dr\.)", line, re.IGNORECASE):
            meeting_address = line.strip()
            break

    # Fall back to page 1 for company name if not found
    if not company_name and lines:
        for line in lines[:5]:
            if line.strip():
                company_name = line.strip()
                break

    if meeting_date is None:
        log.warning("Could not parse meeting_date from page ii text")
        meeting_date = datetime.date(1900, 1, 1)
    if record_date is None:
        log.warning("Could not parse record_date from page ii text")
        record_date = datetime.date(1900, 1, 1)

    return [
        MeetingInfo(
            company_name=company_name,
            meeting_date=meeting_date,
            meeting_time=meeting_time,
            meeting_address=meeting_address,
            record_date=record_date,
            shares_outstanding=shares_outstanding,
            par_value_per_share=par_value_per_share,
            stock_price_record_date=stock_price_record_date,
            fiscal_year_end=fiscal_year_end,
        )
    ]


def _parse_proposals(page: Any) -> list[Proposal]:
    """Parse proposals from page text using regex — the table has no clean column structure."""
    text = page.extract_text() or ""
    rows: list[Proposal] = []
    # Match lines starting with a digit followed by a period: "1. The election of..."
    # Capture everything until the next proposal number or end of proposals block.
    # Board recommendation (FOR) and page ref are on the same logical block.
    blocks = re.split(r"\n(?=\d+\.\s)", text)
    for block in blocks:
        m = re.match(r"(\d+)\.\s+(.*)", block, re.DOTALL)
        if not m:
            continue
        number = int(m.group(1))
        body = m.group(2).replace("\n", " ").strip()
        # Extract page ref — trailing standalone integer
        page_ref = 0
        page_ref_m = re.search(r"\b(\d{1,3})\s*$", body)
        if page_ref_m:
            page_ref = int(page_ref_m.group(1))
            body = body[: page_ref_m.start()].strip()
        # Extract board recommendation
        rec_m = re.search(r"\bFOR\b[^.]*", body, re.IGNORECASE)
        recommendation = rec_m.group(0).strip() if rec_m else "FOR"
        # Description: everything before the recommendation text
        description = body
        rows.append(
            Proposal(
                proposal_number=number,
                proposal_description=description,
                board_recommendation=recommendation,
                proxy_page_ref=page_ref,
            )
        )
    return rows


_RE_DIRECTOR_ROW = re.compile(
    r"^(.+?)\s+(I{1,3}|IV)\s+(\d{4})\s+(\d{2,3})\s+(.+?)\s+(\d{4})\s*$"
)

def _parse_directors(page: Any) -> list[Director]:
    """Parse director roster from text — table cells have empty interleaved columns."""
    text = page.extract_text() or ""
    directors: list[Director] = []
    is_nominee = False
    pending_line = ""

    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        if "Nominees:" in line:
            is_nominee = True
            continue
        if "Continuing Directors:" in line:
            is_nominee = False
            continue
        # Skip header / boilerplate
        if line.startswith("Name") or line.startswith("Election") or line.startswith("THE BOARD"):
            continue

        # Try to match a full director row
        combined = (pending_line + " " + line).strip() if pending_line else line
        m = _RE_DIRECTOR_ROW.match(combined)
        if m:
            name = m.group(1).strip().rstrip(",")
            directors.append(
                Director(
                    director_name=name,
                    director_class=m.group(2),
                    election_year=int(m.group(3)),
                    age=int(m.group(4)),
                    position=m.group(5).strip(),
                    director_since=int(m.group(6)),
                    is_nominee=is_nominee,
                )
            )
            pending_line = ""
        else:
            # Line might be the first part of a multi-line row; carry it forward
            if re.search(r"\b(I{1,3}|IV)\b.*\b\d{4}\b", combined):
                pending_line = combined
            else:
                pending_line = ""
    return directors


def _parse_audit_fees(page: Any) -> list[AuditFee]:
    """Parse audit fees from text — pdfplumber tables miss rows that are zero/em-dash."""
    text = page.extract_text() or ""
    fees: list[AuditFee] = []
    fee_section = False
    for raw in text.splitlines():
        line = raw.strip()
        if "Audit fees" in line and not fee_section:
            fee_section = True
        if not fee_section:
            continue
        # Stop after the Total Fees row
        if line.startswith("(1)") or line.startswith("Includes fees"):
            break
        # Skip pure header/blank lines
        if not line or line.lower().startswith("fee type") or line.lower() == "fees":
            continue
        # Each fee row: "Category ... amt1 ... amt2" or "Category ... — ... —"
        # Strip $ signs and split into tokens
        cleaned = line.replace("$", "").strip()
        tokens = cleaned.split()
        if not tokens:
            continue
        # Find where category label ends and numbers begin
        num_tokens: list[str] = []
        label_parts: list[str] = []
        for tok in tokens:
            tok_clean = tok.replace(",", "").replace("(", "").replace(")", "")
            if re.match(r"^[\d.]+$", tok_clean) or tok in ("—", "–", "�", "−"):
                num_tokens.append(tok)
            else:
                if not num_tokens:
                    label_parts.append(tok)
        category = " ".join(label_parts).rstrip("(1234567890)")
        if not category:
            continue
        amt_2025 = _to_decimal(num_tokens[0]) if len(num_tokens) > 0 else Decimal("0")
        amt_2024 = _to_decimal(num_tokens[1]) if len(num_tokens) > 1 else Decimal("0")
        fees.append(
            AuditFee(
                fee_category=category.strip(),
                fee_amount_2025=amt_2025,
                fee_amount_2024=amt_2024,
            )
        )
        if "Total Fees" in line:
            break
    return fees


def _parse_security_ownership(pages: list[Any]) -> list[SecurityOwnership]:
    records: list[SecurityOwnership] = []
    current_category = ""
    for page in pages:
        tables = _extract_tables_from_page(page)
        if not tables:
            tables = _extract_tables_from_page(page, regions.TABLE_SETTINGS_TEXT)
        for table in tables:
            for row in table:
                if not row:
                    continue
                name = _cell(row, 0)
                if not name:
                    continue
                shares_raw = _cell(row, 1) if len(row) > 1 else ""
                pct_raw = _cell(row, 2) if len(row) > 2 else ""

                # Detect section header rows: name present but shares blank
                if not shares_raw or shares_raw in regions.DASH_CHARS:
                    # Check if it looks like a category header
                    if not any(c.isdigit() for c in name):
                        current_category = name
                        continue

                pct: Decimal | None = None
                if pct_raw and pct_raw != "*" and pct_raw not in regions.DASH_CHARS:
                    pct_clean = pct_raw.replace("%", "").strip()
                    try:
                        pct = Decimal(pct_clean)
                    except InvalidOperation:
                        pct = None
                # asterisk means less than 1%, represent as None
                # already None if pct_raw == "*"

                shares = _to_int_safe(shares_raw.replace(",", "")) or 0
                records.append(
                    SecurityOwnership(
                        owner_name=name,
                        owner_category=current_category,
                        shares_beneficially_owned=shares,
                        percent_of_class=pct,
                    )
                )
    return records


_NEO_TITLE_KEYWORDS = {
    "Chief", "Officer", "Vice", "President", "Executive", "Director",
    "Solutions", "Technology", "Financial", "Products", "General", "Senior",
    "Corporate", "Operations", "Strategy", "Services", "Counsel",
}


def _parse_neo_comp(page: Any) -> list[NEOCompSummary]:
    """Parse Summary Compensation Table using text — right-anchor numeric extraction per line."""
    text = page.extract_text() or ""
    records: list[NEOCompSummary] = []
    current_name = ""

    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        # Data rows contain a 4-digit year (2020–2029) surrounded by spaces
        year_m = re.search(r"\b(202\d)\b", line)
        if not year_m:
            continue
        year = int(year_m.group(1))
        # Ignore rows outside the 3-year comp window (2022-2025); years like 2026
        # appear in footer/boilerplate text on the same page
        if not (2022 <= year <= 2025):
            continue
        # Name is everything before the year (may be blank for continuation rows)
        name_part = line[: year_m.start()].strip()
        # Only treat name_part as a real NEO name if it looks like "First [M.] Last"
        # and does not contain job-title keywords
        if name_part:
            words = name_part.split()
            if (
                len(words) >= 2
                and words[-1][0].isupper()
                and "," not in words[-1]
                and not any(w in _NEO_TITLE_KEYWORDS for w in words)
            ):
                current_name = name_part
        if not current_name:
            continue
        # After the year, pull all numeric/dash tokens (right side of row)
        after_year = line[year_m.end():].strip()
        # Replace replacement chars (em-dash rendered as �) with 0
        after_year = after_year.replace("�", "0")
        tokens = [t for t in after_year.split() if t]
        # Expected: salary, bonus, stock, options, non_eq, other, total = 7 values
        def _n(idx: int) -> Decimal:
            return _to_decimal(tokens[idx]) if idx < len(tokens) else Decimal("0")

        records.append(
            NEOCompSummary(
                neo_name=current_name,
                neo_title="",
                year=year,
                salary=_n(0),
                bonus=_n(1),
                stock_awards=_n(2),
                option_awards=_n(3),
                non_equity_incentive=_n(4),
                all_other_comp=_n(5),
                total_comp=_n(6),
            )
        )
    # Deduplicate by (name, year) keeping first occurrence
    seen: set[tuple[str, int]] = set()
    deduped: list[NEOCompSummary] = []
    for r in records:
        key = (r.neo_name, r.year)
        if key not in seen:
            seen.add(key)
            deduped.append(r)
    return deduped


def _parse_neo_bonus_targets(page: Any) -> list[NEOBonusTarget]:
    """Parse bonus targets from text — rows format: 'Name  60 %  $ 270,000'."""
    text = page.extract_text() or ""
    records: list[NEOBonusTarget] = []
    # Match: "First Last  60 %  $ 270,000" — percentage is 2-3 digits (50, 60, 70...)
    pattern = re.compile(
        r"^([A-Z][A-Za-z .]+?)\s+(\d{2,3})\s*%\s*\$\s*([\d,]+)",
        re.MULTILINE,
    )
    for m in pattern.finditer(text):
        records.append(
            NEOBonusTarget(
                neo_name=m.group(1).strip(),
                target_pct_of_salary=_to_decimal(m.group(2)),
                target_dollar=_to_decimal(m.group(3)),
            )
        )
    return records


def _parse_ppcp_payouts(page: Any) -> list[PPCPPayout]:
    records: list[PPCPPayout] = []
    tables = _extract_tables_from_page(page)
    if not tables:
        tables = _extract_tables_from_page(page, regions.TABLE_SETTINGS_TEXT)

    for table in tables:
        for row in table:
            if not row:
                continue
            name = _cell(row, 0)
            if not name or name.lower() in ("name", "executive", "neo", ""):
                continue
            # Skip header-like rows that have no numeric content
            if len(row) < 4:
                continue

            def _get(idx: int) -> Decimal:
                return _to_decimal(_cell(row, idx) if len(row) > idx else "")

            records.append(
                PPCPPayout(
                    neo_name=name,
                    target_incentive=_get(1),
                    ppcp_goal_achievement_pct=_get(2),
                    corporate_bonus_funding_pct=_get(3),
                    ppcp_component=_get(4),
                    discretionary_component=_get(5),
                    total_bonus_dollar=_get(6),
                    total_bonus_pct_of_target=_get(7),
                )
            )
    return records


def _parse_director_comp(page: Any) -> list[DirectorComp]:
    """Parse director comp from text — format: 'Name  fees  stock  options  other  total'."""
    text = page.extract_text() or ""
    records: list[DirectorComp] = []
    in_table = False
    for raw in text.splitlines():
        line = raw.strip()
        if "Director Compensation Table" in line:
            in_table = True
            continue
        if not in_table:
            continue
        if not line or line.startswith("(") or line.lower().startswith("name") or line.lower().startswith("fees"):
            continue
        # Stop at footnotes
        if re.match(r"^\(\d+\)", line):
            break
        # Right-anchored: pull last 5 numeric tokens as the 5 columns
        cleaned = line.replace("$", "").replace(",", "")
        tokens = cleaned.split()
        nums: list[str] = []
        label_tokens: list[str] = []
        for tok in reversed(tokens):
            if len(nums) < 5 and (re.match(r"^[\d.]+$", tok) or tok in ("—", "–", "�", "−")):
                nums.insert(0, tok)
            else:
                label_tokens.insert(0, tok)
        name = " ".join(label_tokens).strip()
        if not name or len(nums) < 3:
            continue
        while len(nums) < 5:
            nums.insert(0, "0")
        records.append(
            DirectorComp(
                director_name=name,
                fees_earned_cash=_to_decimal(nums[0]),
                stock_awards=_to_decimal(nums[1]),
                option_awards=_to_decimal(nums[2]),
                other_comp=_to_decimal(nums[3]),
                total_comp=_to_decimal(nums[4]),
            )
        )
    return records


def _parse_pay_vs_performance(page: Any) -> list[PayVsPerformance]:
    """Parse Pay vs Performance table from text — dollar signs are split into separate cells."""
    text = page.extract_text() or ""
    records: list[PayVsPerformance] = []

    for raw in text.splitlines():
        line = raw.strip()
        # Data rows start with a 4-digit year
        if not re.match(r"^\d{4}\b", line):
            continue
        # Strip all $ signs and normalise parenthesis negatives
        line = line.replace("$", "").replace("  ", " ")
        tokens = line.split()
        if not tokens:
            continue
        year_val = _to_int_safe(tokens[0])
        if year_val is None or year_val < 2000:
            continue
        # Collect numeric tokens (skip bare whitespace tokens)
        nums: list[str] = []
        i = 1
        while i < len(tokens):
            tok = tokens[i]
            # Handle split parenthesis negatives: "(0.6" followed by ")"
            if tok.startswith("(") and not tok.endswith(")") and i + 1 < len(tokens):
                tok = tok + tokens[i + 1]
                i += 2
            else:
                i += 1
            nums.append(tok)

        def _n(idx: int) -> Decimal:
            return _to_decimal(nums[idx]) if idx < len(nums) else Decimal("0")

        # Deduplicate — keep first occurrence of each year
        if any(r.year == year_val for r in records):
            continue
        records.append(
            PayVsPerformance(
                year=year_val,
                peo_sct_total=_n(0),
                peo_cap=_n(1),
                avg_non_peo_sct_total=_n(2),
                avg_non_peo_cap=_n(3),
                total_tsr=_n(4),
                peer_group_tsr=_n(5),
                net_income_loss_millions=_n(6),
                gaap_revenue_growth_millions=_n(7),
            )
        )
    return records


# ---------------------------------------------------------------------------
# Main extractor class
# ---------------------------------------------------------------------------

class ProxyStatementPdfsExtractor(Extractor):
    """Extracts 10 structured sheets from a proxy statement PDF."""

    source_id = "pdf_solutions_typeset_proxy_v2_host"

    def extract(self, pdf_path: Path) -> ExtractedData:
        log.info("Opening %s", pdf_path)
        with pdfplumber.open(pdf_path) as pdf:
            meeting_info = self._parse_meeting_info(pdf)
            proposals = self._parse_proposals(pdf)
            directors = self._parse_directors(pdf)
            audit_fees = self._parse_audit_fees(pdf)
            security_ownership = self._parse_security_ownership(pdf)
            neo_comp = self._parse_neo_comp(pdf)
            neo_bonus = self._parse_neo_bonus_targets(pdf)
            ppcp = self._parse_ppcp_payouts(pdf)
            director_comp = self._parse_director_comp(pdf)
            pay_vs_perf = self._parse_pay_vs_performance(pdf)

        return ExtractedData(
            source_id=self.source_id,
            sheets={
                "MeetingInfo": meeting_info,
                "Proposals": proposals,
                "Directors": directors,
                "AuditFees": audit_fees,
                "SecurityOwnership": security_ownership,
                "NEOCompSummary": neo_comp,
                "NEOBonusTargets": neo_bonus,
                "PPCPPayouts": ppcp,
                "DirectorComp": director_comp,
                "PayVsPerformance": pay_vs_perf,
            },
        )

    # ------------------------------------------------------------------
    # Private per-section methods
    # ------------------------------------------------------------------

    def _parse_meeting_info(self, pdf: pdfplumber.PDF) -> list[MeetingInfo]:
        # Page ii = PDF page index 1 (0-based)
        if len(pdf.pages) < 2:
            log.warning("PDF has fewer than 2 pages; skipping MeetingInfo")
            return []
        try:
            return _parse_meeting_info(pdf.pages[1])
        except Exception as exc:
            log.warning("_parse_meeting_info failed: %s", exc, exc_info=True)
            return []

    def _parse_proposals(self, pdf: pdfplumber.PDF) -> list[Proposal]:
        idx = _find_page_index(pdf, regions.TITLE_PROPOSALS)
        if idx is None:
            idx = 1  # fallback: page ii
        try:
            return _parse_proposals(pdf.pages[idx])
        except Exception as exc:
            log.warning("_parse_proposals failed: %s", exc, exc_info=True)
            return []

    def _parse_directors(self, pdf: pdfplumber.PDF) -> list[Director]:
        # Directors roster: scan for page containing "Board of Directors"
        idx = _find_page_index(pdf, regions.TITLE_DIRECTORS)
        if idx is None:
            # fallback to PDF page 3 (index 2)
            idx = 2
            log.warning("Could not find Directors page by title; falling back to index 2")
        if idx >= len(pdf.pages):
            return []
        try:
            return _parse_directors(pdf.pages[idx])
        except Exception as exc:
            log.warning("_parse_directors failed: %s", exc, exc_info=True)
            return []

    def _parse_audit_fees(self, pdf: pdfplumber.PDF) -> list[AuditFee]:
        idx = _find_page_index(pdf, regions.TITLE_AUDIT_FEES)
        if idx is None:
            log.warning("Could not find AuditFees page")
            return []
        try:
            return _parse_audit_fees(pdf.pages[idx])
        except Exception as exc:
            log.warning("_parse_audit_fees failed: %s", exc, exc_info=True)
            return []

    def _parse_security_ownership(self, pdf: pdfplumber.PDF) -> list[SecurityOwnership]:
        idx = _find_page_index(pdf, regions.TITLE_SECURITY_OWNERSHIP)
        if idx is None:
            log.warning("Could not find SecurityOwnership page")
            return []
        # Collect up to 2 pages (ownership tables can span pages 46–47)
        pages = pdf.pages[idx: idx + 2]
        try:
            return _parse_security_ownership(pages)
        except Exception as exc:
            log.warning("_parse_security_ownership failed: %s", exc, exc_info=True)
            return []

    def _parse_neo_comp(self, pdf: pdfplumber.PDF) -> list[NEOCompSummary]:
        idx = _find_page_index(pdf, regions.TITLE_NEO_COMP)
        if idx is None:
            log.warning("Could not find NEOCompSummary page")
            return []
        try:
            return _parse_neo_comp(pdf.pages[idx])
        except Exception as exc:
            log.warning("_parse_neo_comp failed: %s", exc, exc_info=True)
            return []

    def _parse_neo_bonus_targets(self, pdf: pdfplumber.PDF) -> list[NEOBonusTarget]:
        idx = _find_page_index(pdf, regions.TITLE_NEO_BONUS)
        if idx is None:
            log.warning("Could not find NEOBonusTargets page")
            return []
        try:
            return _parse_neo_bonus_targets(pdf.pages[idx])
        except Exception as exc:
            log.warning("_parse_neo_bonus_targets failed: %s", exc, exc_info=True)
            return []

    def _parse_ppcp_payouts(self, pdf: pdfplumber.PDF) -> list[PPCPPayout]:
        idx = _find_page_index(pdf, regions.TITLE_PPCP)
        if idx is None:
            log.warning("Could not find PPCPPayouts page")
            return []
        try:
            return _parse_ppcp_payouts(pdf.pages[idx])
        except Exception as exc:
            log.warning("_parse_ppcp_payouts failed: %s", exc, exc_info=True)
            return []

    def _parse_director_comp(self, pdf: pdfplumber.PDF) -> list[DirectorComp]:
        idx = _find_page_index(pdf, regions.TITLE_DIRECTOR_COMP)
        if idx is None:
            log.warning("Could not find DirectorComp page")
            return []
        try:
            return _parse_director_comp(pdf.pages[idx])
        except Exception as exc:
            log.warning("_parse_director_comp failed: %s", exc, exc_info=True)
            return []

    def _parse_pay_vs_performance(self, pdf: pdfplumber.PDF) -> list[PayVsPerformance]:
        idx = _find_page_index(pdf, regions.TITLE_PAY_VS_PERF)
        if idx is None:
            log.warning("Could not find PayVsPerformance page")
            return []
        try:
            return _parse_pay_vs_performance(pdf.pages[idx])
        except Exception as exc:
            log.warning("_parse_pay_vs_performance failed: %s", exc, exc_info=True)
            return []
