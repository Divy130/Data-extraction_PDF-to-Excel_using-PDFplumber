"""Tests for FinalAnnualReportExtractor and FinalAnnualReportExcelWriter.

Structure-and-type checks only — no golden values required.
"""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from pdf_to_excel.my_test_report import FinalAnnualReportExtractor
from pdf_to_excel.my_test_report.excel_writer import FinalAnnualReportExcelWriter
from pdf_to_excel.my_test_report.models import (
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

FIXTURE = Path(__file__).parent / "fixtures" / "my_test_report.pdf"

EXPECTED_SHEET_KEYS = [
    "FilingMetadata",
    "IncomeStatement",
    "BalanceSheet",
    "CashFlows",
    "StockholdersEquity",
    "RevenueDetail",
    "RevenueByGeography",
    "OperatingExpenses",
    "IntangibleAssets",
    "FutureAmortization",
    "DebtSchedule",
    "ContractualObligations",
    "CustomerConcentration",
    "AcquisitionPPA",
    "StockCompensation",
    "IncomeTaxes",
    "KeyMetrics",
    "Goodwill",
]

# Map sheet key -> expected model class
SHEET_MODEL_MAP: dict[str, type] = {
    "FilingMetadata": FilingMetadata,
    "IncomeStatement": IncomeRow,
    "BalanceSheet": BalanceSheetRow,
    "CashFlows": CashFlowRow,
    "StockholdersEquity": EquityRow,
    "RevenueDetail": RevenueDetailRow,
    "RevenueByGeography": GeographyRow,
    "OperatingExpenses": OpExRow,
    "IntangibleAssets": IntangibleRow,
    "FutureAmortization": AmortScheduleRow,
    "DebtSchedule": DebtRow,
    "ContractualObligations": ContractualObligationRow,
    "CustomerConcentration": CustomerConcentrationRow,
    "AcquisitionPPA": AcquisitionRow,
    "StockCompensation": StockCompRow,
    "IncomeTaxes": TaxRow,
    "KeyMetrics": KeyMetricRow,
    "Goodwill": GoodwillRow,
}


@pytest.fixture(scope="module")
def extracted():
    return FinalAnnualReportExtractor().extract(FIXTURE)


# ---------------------------------------------------------------------------
# TestSourceId
# ---------------------------------------------------------------------------

class TestSourceId:
    def test_source_id(self, extracted):
        assert extracted.source_id == "my_test_report"


# ---------------------------------------------------------------------------
# TestSheetPresence
# ---------------------------------------------------------------------------

class TestSheetPresence:
    def test_all_18_sheet_keys_present(self, extracted):
        for key in EXPECTED_SHEET_KEYS:
            assert key in extracted.sheets, f"Missing sheet key: {key}"

    def test_no_extra_sheets_without_model(self, extracted):
        """Every key in sheets must be in the known map."""
        for key in extracted.sheets:
            assert key in SHEET_MODEL_MAP, f"Unexpected sheet key: {key}"


# ---------------------------------------------------------------------------
# TestSheetNonEmpty
# ---------------------------------------------------------------------------

class TestSheetNonEmpty:
    @pytest.mark.parametrize("sheet_key", EXPECTED_SHEET_KEYS)
    def test_sheet_is_non_empty(self, extracted, sheet_key):
        rows = extracted.sheets.get(sheet_key, [])
        assert len(rows) > 0, f"Sheet '{sheet_key}' is empty"


# ---------------------------------------------------------------------------
# TestRowTypes
# ---------------------------------------------------------------------------

class TestRowTypes:
    @pytest.mark.parametrize("sheet_key,model_cls", list(SHEET_MODEL_MAP.items()))
    def test_rows_are_correct_model_instances(self, extracted, sheet_key, model_cls):
        rows = extracted.sheets.get(sheet_key, [])
        for i, row in enumerate(rows):
            assert isinstance(row, model_cls), (
                f"Sheet '{sheet_key}' row {i}: expected {model_cls.__name__}, "
                f"got {type(row).__name__}"
            )


# ---------------------------------------------------------------------------
# TestDecimalFields — Decimal fields must never be float or str
# ---------------------------------------------------------------------------

def _decimal_fields_of(instance) -> list[tuple[str, object]]:
    """Return (field_name, value) pairs for all Decimal|None typed fields."""
    import dataclasses
    import typing
    results = []
    for f in dataclasses.fields(instance):
        val = getattr(instance, f.name)
        # Only check fields whose annotation includes Decimal
        ann = str(f.type) if isinstance(f.type, str) else str(f.type)
        if "Decimal" in ann:
            results.append((f.name, val))
    return results


class TestDecimalFields:
    @pytest.mark.parametrize("sheet_key", EXPECTED_SHEET_KEYS)
    def test_no_float_or_str_in_decimal_fields(self, extracted, sheet_key):
        rows = extracted.sheets.get(sheet_key, [])
        for i, row in enumerate(rows):
            for field_name, val in _decimal_fields_of(row):
                assert not isinstance(val, float), (
                    f"Sheet '{sheet_key}' row {i} field '{field_name}': "
                    f"got float {val!r}, expected Decimal or None"
                )
                assert not isinstance(val, str), (
                    f"Sheet '{sheet_key}' row {i} field '{field_name}': "
                    f"got str {val!r}, expected Decimal or None"
                )
                assert val is None or isinstance(val, Decimal), (
                    f"Sheet '{sheet_key}' row {i} field '{field_name}': "
                    f"got {type(val).__name__} {val!r}, expected Decimal or None"
                )


# ---------------------------------------------------------------------------
# TestStringFields — str fields must be non-None strings
# ---------------------------------------------------------------------------

def _str_fields_of(instance) -> list[tuple[str, object]]:
    """Return (field_name, value) pairs for fields annotated as plain str (not str | None)."""
    import dataclasses
    results = []
    for f in dataclasses.fields(instance):
        ann = str(f.type) if isinstance(f.type, str) else repr(f.type)
        # Include fields typed exactly as str (not Optional[str] / str | None)
        if ann == "str" or ann == "<class 'str'>":
            results.append((f.name, getattr(instance, f.name)))
    return results


class TestStringFields:
    @pytest.mark.parametrize("sheet_key", EXPECTED_SHEET_KEYS)
    def test_str_fields_are_non_none_strings(self, extracted, sheet_key):
        rows = extracted.sheets.get(sheet_key, [])
        for i, row in enumerate(rows):
            for field_name, val in _str_fields_of(row):
                assert isinstance(val, str), (
                    f"Sheet '{sheet_key}' row {i} field '{field_name}': "
                    f"expected str, got {type(val).__name__} {val!r}"
                )


# ---------------------------------------------------------------------------
# TestExcelOutput
# ---------------------------------------------------------------------------

class TestExcelOutput:
    def test_writer_produces_xlsx_file(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        FinalAnnualReportExcelWriter().write(extracted, out)
        assert out.exists()
        assert out.suffix == ".xlsx"

    def test_workbook_has_all_18_sheet_names(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        FinalAnnualReportExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        for key in EXPECTED_SHEET_KEYS:
            assert key in wb.sheetnames, f"Missing Excel sheet: {key}"

    def test_all_sheets_have_freeze_panes_at_A2(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        FinalAnnualReportExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        for key in EXPECTED_SHEET_KEYS:
            ws = wb[key]
            assert ws.freeze_panes == "A2", (
                f"Sheet '{key}': freeze_panes={ws.freeze_panes!r}, expected 'A2'"
            )

    def test_row_count_income_statement(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        FinalAnnualReportExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["IncomeStatement"]
        expected = len(extracted.sheets["IncomeStatement"])
        assert ws.max_row == 1 + expected  # header + data rows

    def test_row_count_balance_sheet(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        FinalAnnualReportExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["BalanceSheet"]
        expected = len(extracted.sheets["BalanceSheet"])
        assert ws.max_row == 1 + expected

    def test_row_count_cash_flows(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        FinalAnnualReportExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["CashFlows"]
        expected = len(extracted.sheets["CashFlows"])
        assert ws.max_row == 1 + expected

    def test_row_count_filing_metadata(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        FinalAnnualReportExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["FilingMetadata"]
        expected = len(extracted.sheets["FilingMetadata"])
        assert ws.max_row == 1 + expected

    def test_row_count_stockholders_equity(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        FinalAnnualReportExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["StockholdersEquity"]
        expected = len(extracted.sheets["StockholdersEquity"])
        assert ws.max_row == 1 + expected

    def test_row_count_revenue_by_geography(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        FinalAnnualReportExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["RevenueByGeography"]
        expected = len(extracted.sheets["RevenueByGeography"])
        assert ws.max_row == 1 + expected


# ---------------------------------------------------------------------------
# TestEdgeCases
# ---------------------------------------------------------------------------

class TestEdgeCases:
    def test_filing_metadata_field_and_value_are_strings(self, extracted):
        """FilingMetadata rows must always carry non-empty str for both fields."""
        rows = extracted.sheets.get("FilingMetadata", [])
        assert rows, "FilingMetadata must not be empty"
        for r in rows:
            assert isinstance(r.field, str) and r.field, "field must be a non-empty str"
            assert isinstance(r.value, str) and r.value, "value must be a non-empty str"

    def test_income_row_unit_is_valid_string(self, extracted):
        """unit must be one of the three known values."""
        valid_units = {"thousands_usd", "per_share", "shares_thousands"}
        rows = extracted.sheets.get("IncomeStatement", [])
        for i, r in enumerate(rows):
            assert r.unit in valid_units, (
                f"IncomeStatement row {i}: unexpected unit {r.unit!r}"
            )

    def test_amort_schedule_year_ending_non_empty(self, extracted):
        """AmortScheduleRow.year_ending must never be blank."""
        rows = extracted.sheets.get("FutureAmortization", [])
        for i, r in enumerate(rows):
            assert r.year_ending and r.year_ending.strip(), (
                f"FutureAmortization row {i}: year_ending is blank"
            )

    def test_customer_concentration_metric_is_revenue_pct(self, extracted):
        """metric field must be 'revenue_pct' as set by the extractor."""
        rows = extracted.sheets.get("CustomerConcentration", [])
        for i, r in enumerate(rows):
            assert r.metric == "revenue_pct", (
                f"CustomerConcentration row {i}: metric={r.metric!r}"
            )

    def test_equity_rows_have_period(self, extracted):
        """Every EquityRow.period must be a non-empty string (period tracking)."""
        rows = extracted.sheets.get("StockholdersEquity", [])
        for i, r in enumerate(rows):
            assert isinstance(r.period, str), (
                f"StockholdersEquity row {i}: period is not a str"
            )

    def test_no_float_values_anywhere_in_decimal_columns(self, extracted):
        """Cross-sheet regression: no Decimal column must hold a raw float."""
        for sheet_key, rows in extracted.sheets.items():
            for i, row in enumerate(rows):
                for field_name, val in _decimal_fields_of(row):
                    assert not isinstance(val, float), (
                        f"{sheet_key} row {i} field '{field_name}': float leaked through"
                    )
