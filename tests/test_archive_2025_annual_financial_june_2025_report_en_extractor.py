"""Tests for Archive2025AnnualFinancialJune2025ReportEnExtractor.

Structure and type checks only — no golden values, since exact PDF content
has not been verified at test-generation time.
"""
from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from pdf_to_excel.archive_2025_annual_financial_june_2025_report_en import (
    Archive2025AnnualFinancialJune2025ReportEnExtractor,
)
from pdf_to_excel.archive_2025_annual_financial_june_2025_report_en.excel_writer import (
    Archive2025AnnualFinancialJune2025ReportEnExcelWriter,
)
from pdf_to_excel.archive_2025_annual_financial_june_2025_report_en.models import (
    ChangesInFundsRow,
    TwoYearRow,
)

FIXTURE = Path(__file__).parent / "fixtures" / "archive_2025_annual_financial_june_2025_report_en.pdf"

EXPECTED_SHEET_NAMES = {"Income", "Financial Position", "Cash Flows", "Changes in Funds"}


@pytest.fixture(scope="module")
def extracted():
    return Archive2025AnnualFinancialJune2025ReportEnExtractor().extract(FIXTURE)


# ---------------------------------------------------------------------------
# TestSourceId
# ---------------------------------------------------------------------------

class TestSourceId:
    def test_source_id(self, extracted):
        assert extracted.source_id == "archive_2025_annual_financial_june_2025_report_en"


# ---------------------------------------------------------------------------
# TestSheetPresence
# ---------------------------------------------------------------------------

class TestSheetPresence:
    def test_all_four_statement_sheets_exist(self, extracted):
        for key in EXPECTED_SHEET_NAMES:
            assert key in extracted.sheets, f"Missing sheet: {key}"

    def test_income_sheet_non_empty(self, extracted):
        assert len(extracted.sheets["Income"]) > 0

    def test_financial_position_sheet_non_empty(self, extracted):
        assert len(extracted.sheets["Financial Position"]) > 0

    def test_cash_flows_sheet_non_empty(self, extracted):
        assert len(extracted.sheets["Cash Flows"]) > 0

    def test_changes_in_funds_sheet_non_empty(self, extracted):
        assert len(extracted.sheets["Changes in Funds"]) > 0


# ---------------------------------------------------------------------------
# TestTwoYearRows
# ---------------------------------------------------------------------------

class TestTwoYearRows:
    """Tests that apply to Income, Financial Position, and Cash Flows sheets."""

    @pytest.mark.parametrize("sheet_name", ["Income", "Financial Position", "Cash Flows"])
    def test_all_rows_are_two_year_row_instances(self, extracted, sheet_name):
        for row in extracted.sheets[sheet_name]:
            assert isinstance(row, TwoYearRow), f"Unexpected type {type(row)} in {sheet_name}"

    @pytest.mark.parametrize("sheet_name", ["Income", "Financial Position", "Cash Flows"])
    def test_every_two_year_row_has_non_empty_label(self, extracted, sheet_name):
        for row in extracted.sheets[sheet_name]:
            assert row.label and row.label.strip(), (
                f"Empty label found in sheet '{sheet_name}': {row!r}"
            )

    @pytest.mark.parametrize("sheet_name", ["Income", "Financial Position", "Cash Flows"])
    def test_numeric_fields_are_int_or_none(self, extracted, sheet_name):
        for row in extracted.sheets[sheet_name]:
            for field_name in ("value_current", "value_prior"):
                v = getattr(row, field_name)
                assert v is None or isinstance(v, Decimal), (
                    f"Field '{field_name}' in sheet '{sheet_name}' is {type(v)}, expected Decimal or None. "
                    f"Row: {row!r}"
                )
            # Explicitly reject float and str
            for field_name in ("value_current", "value_prior"):
                v = getattr(row, field_name)
                assert not isinstance(v, float), (
                    f"Field '{field_name}' must not be float in sheet '{sheet_name}'"
                )
                assert not isinstance(v, str), (
                    f"Field '{field_name}' must not be str in sheet '{sheet_name}'"
                )


# ---------------------------------------------------------------------------
# TestChangesInFundsRows
# ---------------------------------------------------------------------------

class TestChangesInFundsRows:
    def test_all_rows_are_changes_in_funds_row_instances(self, extracted):
        for row in extracted.sheets["Changes in Funds"]:
            assert isinstance(row, ChangesInFundsRow), f"Unexpected type: {type(row)}"

    def test_every_row_has_non_empty_label(self, extracted):
        for row in extracted.sheets["Changes in Funds"]:
            assert row.label and row.label.strip(), f"Empty label: {row!r}"

    def test_numeric_fields_are_int_or_none(self, extracted):
        fields = (
            "foundation_capital",
            "temporarily_restricted_funds",
            "unrestricted_funds",
            "remeasurement_db_liability",
            "total",
        )
        for row in extracted.sheets["Changes in Funds"]:
            for field_name in fields:
                v = getattr(row, field_name)
                assert v is None or isinstance(v, Decimal), (
                    f"Field '{field_name}' is {type(v)}, expected int or None. Row: {row!r}"
                )
                assert not isinstance(v, float), f"Field '{field_name}' must not be float"
                assert not isinstance(v, str), f"Field '{field_name}' must not be str"


# ---------------------------------------------------------------------------
# TestMeta
# ---------------------------------------------------------------------------

class TestMeta:
    def test_meta_key_exists(self, extracted):
        assert "_meta" in extracted.sheets

    def test_meta_is_non_empty(self, extracted):
        assert extracted.sheets["_meta"]

    def test_meta_year_current_is_non_empty_string(self, extracted):
        meta = extracted.sheets["_meta"]
        # meta is a list of dicts; at least the first entry must have year labels
        first = meta[0] if isinstance(meta, list) else meta
        year_current = first.get("year_current", "")
        assert isinstance(year_current, str) and year_current.strip(), (
            f"year_current is not a non-empty string: {year_current!r}"
        )

    def test_meta_year_prior_is_non_empty_string(self, extracted):
        meta = extracted.sheets["_meta"]
        first = meta[0] if isinstance(meta, list) else meta
        year_prior = first.get("year_prior", "")
        assert isinstance(year_prior, str) and year_prior.strip(), (
            f"year_prior is not a non-empty string: {year_prior!r}"
        )

    def test_meta_sheet_field_matches_known_sheet(self, extracted):
        meta = extracted.sheets["_meta"]
        for entry in meta:
            assert entry.get("sheet") in EXPECTED_SHEET_NAMES, (
                f"Unexpected sheet name in _meta: {entry.get('sheet')!r}"
            )


# ---------------------------------------------------------------------------
# TestExcelOutput
# ---------------------------------------------------------------------------

class TestExcelOutput:
    def test_writer_produces_xlsx_file(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        Archive2025AnnualFinancialJune2025ReportEnExcelWriter().write(extracted, out)
        assert out.exists()
        assert out.stat().st_size > 0

    def test_workbook_has_expected_sheet_names(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        Archive2025AnnualFinancialJune2025ReportEnExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        for name in EXPECTED_SHEET_NAMES:
            assert name in wb.sheetnames, f"Sheet '{name}' missing from workbook"

    def test_income_sheet_has_header_row(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        Archive2025AnnualFinancialJune2025ReportEnExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["Income"]
        assert ws.max_row >= 2  # at least header + one data row

    def test_changes_in_funds_sheet_has_six_columns(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        Archive2025AnnualFinancialJune2025ReportEnExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["Changes in Funds"]
        # Header row: Label + 5 fund columns = 6
        header = [cell.value for cell in ws[1]]
        assert len([h for h in header if h is not None]) == 6

    def test_all_sheets_have_freeze_panes(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        Archive2025AnnualFinancialJune2025ReportEnExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        for name in EXPECTED_SHEET_NAMES:
            ws = wb[name]
            assert ws.freeze_panes == "A2", (
                f"Sheet '{name}' freeze_panes expected 'A2', got {ws.freeze_panes!r}"
            )

    def test_income_row_count_matches_extracted(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        Archive2025AnnualFinancialJune2025ReportEnExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["Income"]
        expected = 1 + len(extracted.sheets["Income"])
        assert ws.max_row == expected

    def test_financial_position_row_count_matches_extracted(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        Archive2025AnnualFinancialJune2025ReportEnExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["Financial Position"]
        expected = 1 + len(extracted.sheets["Financial Position"])
        assert ws.max_row == expected

    def test_cash_flows_row_count_matches_extracted(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        Archive2025AnnualFinancialJune2025ReportEnExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["Cash Flows"]
        expected = 1 + len(extracted.sheets["Cash Flows"])
        assert ws.max_row == expected

    def test_changes_in_funds_row_count_matches_extracted(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        Archive2025AnnualFinancialJune2025ReportEnExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["Changes in Funds"]
        expected = 1 + len(extracted.sheets["Changes in Funds"])
        assert ws.max_row == expected
