"""Excel writer for the Final Annual Report (PDF Solutions 10-K)."""

from __future__ import annotations

import logging
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from pdf_to_excel.base import ExcelWriter, ExtractedData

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

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
CENTER = Alignment(horizontal="center")

# Number formats
FMT_THOUSANDS = "#,##0;(#,##0)"
FMT_PERSHARE = "#,##0.00;(#,##0.00)"
FMT_PCT = '0.00"%"'   # pct stored as whole numbers e.g. 72
FMT_SHARES = "#,##0"
FMT_YEARS = "0"


def _val(v):
    """Return a Python-native value for openpyxl, or None to write an empty cell."""
    if v is None:
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return v


def _style_header(ws, col_widths: list[float]) -> None:
    """Apply header styling, column widths, freeze panes, and autofilter."""
    ncols = len(col_widths)
    for cell in ws[1][:ncols]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def _apply_fmt(ws, col_letter: str, fmt: str, start_row: int = 2) -> None:
    """Apply a number format to all data cells in a column."""
    for cell in ws[col_letter][start_row - 1:]:
        cell.number_format = fmt


class FinalAnnualReportExcelWriter(ExcelWriter):
    """Writes all 18 sheets for the Final Annual Report source."""

    def write(self, data: ExtractedData, output_path: Path) -> None:
        wb = Workbook()
        wb.remove(wb.active)

        sheets = data.sheets

        self._write_filing_metadata(wb, sheets.get("FilingMetadata", []))
        self._write_income_statement(wb, sheets.get("IncomeStatement", []))
        self._write_balance_sheet(wb, sheets.get("BalanceSheet", []))
        self._write_cash_flows(wb, sheets.get("CashFlows", []))
        self._write_stockholders_equity(wb, sheets.get("StockholdersEquity", []))
        self._write_revenue_detail(wb, sheets.get("RevenueDetail", []))
        self._write_revenue_by_geography(wb, sheets.get("RevenueByGeography", []))
        self._write_operating_expenses(wb, sheets.get("OperatingExpenses", []))
        self._write_intangible_assets(wb, sheets.get("IntangibleAssets", []))
        self._write_future_amortization(wb, sheets.get("FutureAmortization", []))
        self._write_debt_schedule(wb, sheets.get("DebtSchedule", []))
        self._write_contractual_obligations(wb, sheets.get("ContractualObligations", []))
        self._write_customer_concentration(wb, sheets.get("CustomerConcentration", []))
        self._write_acquisition_ppa(wb, sheets.get("AcquisitionPPA", []))
        self._write_stock_compensation(wb, sheets.get("StockCompensation", []))
        self._write_income_taxes(wb, sheets.get("IncomeTaxes", []))
        self._write_key_metrics(wb, sheets.get("KeyMetrics", []))
        self._write_goodwill(wb, sheets.get("Goodwill", []))

        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output_path)
        log.info("Wrote workbook to %s", output_path)

    # ------------------------------------------------------------------
    # Sheet writers
    # ------------------------------------------------------------------

    def _write_filing_metadata(self, wb: Workbook, rows: list[FilingMetadata]) -> None:
        ws = wb.create_sheet("FilingMetadata")
        ws.append(["Field", "Value"])
        for r in rows:
            ws.append([r.field, r.value])
        _style_header(ws, [40, 55])

    def _write_income_statement(self, wb: Workbook, rows: list[IncomeRow]) -> None:
        ws = wb.create_sheet("IncomeStatement")
        ws.append(["Section", "Label", "FY2025", "FY2024", "FY2023", "Unit"])
        for r in rows:
            ws.append([r.section, r.label, _val(r.fy2025), _val(r.fy2024), _val(r.fy2023), r.unit])
        _style_header(ws, [30, 50, 16, 16, 16, 20])
        for col in ("C", "D", "E"):
            _apply_fmt(ws, col, FMT_THOUSANDS)

    def _write_balance_sheet(self, wb: Workbook, rows: list[BalanceSheetRow]) -> None:
        ws = wb.create_sheet("BalanceSheet")
        ws.append(["Section", "Label", "FY2025", "FY2024"])
        for r in rows:
            ws.append([r.section, r.label, _val(r.fy2025), _val(r.fy2024)])
        _style_header(ws, [30, 50, 16, 16])
        for col in ("C", "D"):
            _apply_fmt(ws, col, FMT_THOUSANDS)

    def _write_cash_flows(self, wb: Workbook, rows: list[CashFlowRow]) -> None:
        ws = wb.create_sheet("CashFlows")
        ws.append(["Section", "Label", "FY2025", "FY2024", "FY2023"])
        for r in rows:
            ws.append([r.section, r.label, _val(r.fy2025), _val(r.fy2024), _val(r.fy2023)])
        _style_header(ws, [30, 50, 16, 16, 16])
        for col in ("C", "D", "E"):
            _apply_fmt(ws, col, FMT_THOUSANDS)

    def _write_stockholders_equity(self, wb: Workbook, rows: list[EquityRow]) -> None:
        ws = wb.create_sheet("StockholdersEquity")
        ws.append([
            "Period", "Transaction",
            "CommonShares", "CommonAmount", "APIC",
            "TreasuryShares", "TreasuryAmount",
            "AccumDeficit", "AOCI", "TotalEquity",
        ])
        for r in rows:
            ws.append([
                r.period, r.transaction,
                _val(r.common_shares), _val(r.common_amount), _val(r.apic),
                _val(r.treasury_shares), _val(r.treasury_amount),
                _val(r.accumulated_deficit), _val(r.aoci), _val(r.total_equity),
            ])
        _style_header(ws, [20, 45, 16, 16, 16, 16, 16, 16, 16, 16])
        # CommonShares (C) and TreasuryShares (F) as integer share counts
        for col in ("C", "F"):
            _apply_fmt(ws, col, FMT_SHARES)
        # Dollar amount columns
        for col in ("D", "E", "G", "H", "I", "J"):
            _apply_fmt(ws, col, FMT_THOUSANDS)

    def _write_revenue_detail(self, wb: Workbook, rows: list[RevenueDetailRow]) -> None:
        ws = wb.create_sheet("RevenueDetail")
        ws.append(["Period", "Category", "Amount_USD_thousands", "PctOfTotal"])
        for r in rows:
            ws.append([r.period, r.category, _val(r.amount), _val(r.pct_of_total)])
        _style_header(ws, [18, 45, 20, 16])
        _apply_fmt(ws, "C", FMT_THOUSANDS)
        _apply_fmt(ws, "D", FMT_PCT)

    def _write_revenue_by_geography(self, wb: Workbook, rows: list[GeographyRow]) -> None:
        ws = wb.create_sheet("RevenueByGeography")
        ws.append(["Period", "Region", "Revenue_USD_thousands", "PctOfTotal"])
        for r in rows:
            ws.append([r.period, r.region, _val(r.revenue), _val(r.pct_of_total)])
        _style_header(ws, [18, 40, 20, 16])
        _apply_fmt(ws, "C", FMT_THOUSANDS)
        _apply_fmt(ws, "D", FMT_PCT)

    def _write_operating_expenses(self, wb: Workbook, rows: list[OpExRow]) -> None:
        ws = wb.create_sheet("OperatingExpenses")
        ws.append(["Label", "FY2025", "FY2024", "FY2023"])
        for r in rows:
            ws.append([r.label, _val(r.fy2025), _val(r.fy2024), _val(r.fy2023)])
        _style_header(ws, [50, 16, 16, 16])
        for col in ("B", "C", "D"):
            _apply_fmt(ws, col, FMT_THOUSANDS)

    def _write_intangible_assets(self, wb: Workbook, rows: list[IntangibleRow]) -> None:
        ws = wb.create_sheet("IntangibleAssets")
        ws.append([
            "Category", "AmortPeriodYrs",
            "Gross2025", "AccumAmort2025", "Net2025",
            "Gross2024", "AccumAmort2024", "Net2024",
        ])
        for r in rows:
            ws.append([
                r.category, r.amort_period_yrs,
                _val(r.gross_2025), _val(r.accum_amort_2025), _val(r.net_2025),
                _val(r.gross_2024), _val(r.accum_amort_2024), _val(r.net_2024),
            ])
        _style_header(ws, [40, 16, 16, 16, 16, 16, 16, 16])
        _apply_fmt(ws, "B", FMT_YEARS)
        for col in ("C", "D", "E", "F", "G", "H"):
            _apply_fmt(ws, col, FMT_THOUSANDS)

    def _write_future_amortization(self, wb: Workbook, rows: list[AmortScheduleRow]) -> None:
        ws = wb.create_sheet("FutureAmortization")
        ws.append(["YearEnding", "Amount_USD_thousands"])
        for r in rows:
            ws.append([r.year_ending, _val(r.amount)])
        _style_header(ws, [20, 20])
        _apply_fmt(ws, "B", FMT_THOUSANDS)

    def _write_debt_schedule(self, wb: Workbook, rows: list[DebtRow]) -> None:
        ws = wb.create_sheet("DebtSchedule")
        ws.append(["DebtType", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "Total"])
        for r in rows:
            ws.append([
                r.debt_type,
                _val(r.fy2026), _val(r.fy2027), _val(r.fy2028),
                _val(r.fy2029), _val(r.fy2030), _val(r.total),
            ])
        _style_header(ws, [40, 16, 16, 16, 16, 16, 16])
        for col in ("B", "C", "D", "E", "F", "G"):
            _apply_fmt(ws, col, FMT_THOUSANDS)

    def _write_contractual_obligations(self, wb: Workbook, rows: list[ContractualObligationRow]) -> None:
        ws = wb.create_sheet("ContractualObligations")
        ws.append([
            "ObligationType",
            "FY2026", "FY2027", "FY2028", "FY2029", "FY2030",
            "Thereafter", "Total",
        ])
        for r in rows:
            ws.append([
                r.obligation_type,
                _val(r.fy2026), _val(r.fy2027), _val(r.fy2028),
                _val(r.fy2029), _val(r.fy2030),
                _val(r.thereafter), _val(r.total),
            ])
        _style_header(ws, [45, 16, 16, 16, 16, 16, 16, 16])
        for col in ("B", "C", "D", "E", "F", "G", "H"):
            _apply_fmt(ws, col, FMT_THOUSANDS)

    def _write_customer_concentration(self, wb: Workbook, rows: list[CustomerConcentrationRow]) -> None:
        ws = wb.create_sheet("CustomerConcentration")
        ws.append(["CustomerID", "Metric", "FY2025_Pct", "FY2024_Pct", "FY2023_Pct"])
        for r in rows:
            ws.append([
                r.customer_id, r.metric,
                _val(r.fy2025_pct), _val(r.fy2024_pct), _val(r.fy2023_pct),
            ])
        _style_header(ws, [20, 40, 16, 16, 16])
        for col in ("C", "D", "E"):
            _apply_fmt(ws, col, FMT_PCT)

    def _write_acquisition_ppa(self, wb: Workbook, rows: list[AcquisitionRow]) -> None:
        ws = wb.create_sheet("AcquisitionPPA")
        ws.append(["Acquiree", "AssetLabel", "Amount_USD_thousands", "AmortPeriodYrs"])
        for r in rows:
            ws.append([r.acquiree, r.asset_label, _val(r.amount), r.amort_period_yrs])
        _style_header(ws, [30, 45, 20, 16])
        _apply_fmt(ws, "C", FMT_THOUSANDS)
        _apply_fmt(ws, "D", FMT_YEARS)

    def _write_stock_compensation(self, wb: Workbook, rows: list[StockCompRow]) -> None:
        ws = wb.create_sheet("StockCompensation")
        ws.append(["Period", "CostCategory", "Amount_USD_thousands"])
        for r in rows:
            ws.append([r.period, r.cost_category, _val(r.amount)])
        _style_header(ws, [18, 45, 20])
        _apply_fmt(ws, "C", FMT_THOUSANDS)

    def _write_income_taxes(self, wb: Workbook, rows: list[TaxRow]) -> None:
        ws = wb.create_sheet("IncomeTaxes")
        ws.append(["Period", "Component", "TaxType", "Amount_USD_thousands"])
        for r in rows:
            ws.append([r.period, r.component, r.tax_type, _val(r.amount)])
        _style_header(ws, [18, 40, 25, 20])
        _apply_fmt(ws, "D", FMT_THOUSANDS)

    def _write_key_metrics(self, wb: Workbook, rows: list[KeyMetricRow]) -> None:
        ws = wb.create_sheet("KeyMetrics")
        ws.append(["Period", "MetricName", "Value", "Unit"])
        for r in rows:
            ws.append([r.period, r.metric_name, _val(r.value), r.unit])
        _style_header(ws, [18, 50, 18, 25])
        _apply_fmt(ws, "C", FMT_PERSHARE)

    def _write_goodwill(self, wb: Workbook, rows: list[GoodwillRow]) -> None:
        ws = wb.create_sheet("Goodwill")
        ws.append([
            "Period", "BeginBalance", "Additions",
            "MeasurementAdj", "FXAdj", "EndBalance",
        ])
        for r in rows:
            ws.append([
                r.period,
                _val(r.begin_balance), _val(r.additions),
                _val(r.measurement_adj), _val(r.fx_adj), _val(r.end_balance),
            ])
        _style_header(ws, [18, 16, 16, 16, 16, 16])
        for col in ("B", "C", "D", "E", "F"):
            _apply_fmt(ws, col, FMT_THOUSANDS)
