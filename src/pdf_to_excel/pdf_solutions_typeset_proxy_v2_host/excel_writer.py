"""Excel writer for the proxy_statement_pdfs source."""

from __future__ import annotations

import logging
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from pdf_to_excel.base import ExcelWriter, ExtractedData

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

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")

MONEY_FMT = "#,##0.00"
INT_FMT = "#,##0"
PCT_FMT = "0.00%"
DATE_FMT = "YYYY-MM-DD"


def _style_header(ws, col_widths: list[int]) -> None:
    """Apply bold white-on-dark-blue header style, freeze pane, and set column widths."""
    for cell in ws[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = max(15, min(width, 50))
    ws.freeze_panes = "A2"


class ProxyStatementPdfsExcelWriter(ExcelWriter):
    """Full openpyxl writer for proxy statement PDFs — 10 sheets."""

    def write(self, data: ExtractedData, output_path: Path) -> None:
        wb = Workbook()
        wb.remove(wb.active)

        sheets = data.sheets

        self._write_meeting_info(wb, sheets.get("MeetingInfo", []))
        self._write_proposals(wb, sheets.get("Proposals", []))
        self._write_directors(wb, sheets.get("Directors", []))
        self._write_audit_fees(wb, sheets.get("AuditFees", []))
        self._write_security_ownership(wb, sheets.get("SecurityOwnership", []))
        self._write_neo_comp_summary(wb, sheets.get("NEOCompSummary", []))
        self._write_neo_bonus_targets(wb, sheets.get("NEOBonusTargets", []))
        self._write_ppcp_payouts(wb, sheets.get("PPCPPayouts", []))
        self._write_director_comp(wb, sheets.get("DirectorComp", []))
        self._write_pay_vs_performance(wb, sheets.get("PayVsPerformance", []))

        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output_path)
        log.info("Wrote workbook to %s", output_path)

    # ------------------------------------------------------------------
    # Sheet 1: MeetingInfo — two-column key/value layout
    # ------------------------------------------------------------------
    def _write_meeting_info(self, wb: Workbook, rows: list[MeetingInfo]) -> None:
        ws = wb.create_sheet("MeetingInfo")
        ws.append(["Label", "Value"])

        if rows:
            info = rows[0]
            kv_pairs = [
                ("CompanyName", info.company_name),
                ("MeetingDate", info.meeting_date),
                ("MeetingTime", info.meeting_time),
                ("MeetingAddress", info.meeting_address),
                ("RecordDate", info.record_date),
                ("SharesOutstanding", info.shares_outstanding),
                ("ParValuePerShare", info.par_value_per_share),
                ("StockPriceRecordDate", info.stock_price_record_date),
                ("FiscalYearEnd", info.fiscal_year_end),
            ]
            for label, value in kv_pairs:
                ws.append([label, value])

            # Apply number formats to Value column (B) per row
            # Rows: 2=CompanyName, 3=MeetingDate, 4=MeetingTime, 5=MeetingAddress,
            #       6=RecordDate, 7=SharesOutstanding, 8=ParValuePerShare,
            #       9=StockPriceRecordDate, 10=FiscalYearEnd
            ws["B3"].number_format = DATE_FMT   # MeetingDate
            ws["B6"].number_format = DATE_FMT   # RecordDate
            ws["B7"].number_format = INT_FMT    # SharesOutstanding
            ws["B8"].number_format = MONEY_FMT  # ParValuePerShare
            ws["B9"].number_format = MONEY_FMT  # StockPriceRecordDate

        _style_header(ws, [30, 40])

    # ------------------------------------------------------------------
    # Sheet 2: Proposals
    # ------------------------------------------------------------------
    def _write_proposals(self, wb: Workbook, rows: list[Proposal]) -> None:
        ws = wb.create_sheet("Proposals")
        ws.append(["ProposalNumber", "ProposalDescription", "BoardRecommendation", "ProxyPageRef"])

        for r in rows:
            ws.append([
                r.proposal_number,
                r.proposal_description,
                r.board_recommendation,
                r.proxy_page_ref,
            ])

        for cell in ws["A"][1:]:
            cell.number_format = INT_FMT
        for cell in ws["D"][1:]:
            cell.number_format = INT_FMT

        _style_header(ws, [18, 50, 22, 15])

    # ------------------------------------------------------------------
    # Sheet 3: Directors
    # ------------------------------------------------------------------
    def _write_directors(self, wb: Workbook, rows: list[Director]) -> None:
        ws = wb.create_sheet("Directors")
        ws.append(["DirectorName", "Class", "ElectionYear", "Age", "IsNominee", "Position", "DirectorSince"])

        for r in rows:
            ws.append([
                r.director_name,
                r.director_class,
                r.election_year,
                r.age,
                r.is_nominee,
                r.position,
                r.director_since,
            ])

        for col_letter in ("C", "D", "G"):
            for cell in ws[col_letter][1:]:
                cell.number_format = INT_FMT

        _style_header(ws, [25, 15, 15, 10, 12, 30, 15])

    # ------------------------------------------------------------------
    # Sheet 4: AuditFees
    # ------------------------------------------------------------------
    def _write_audit_fees(self, wb: Workbook, rows: list[AuditFee]) -> None:
        ws = wb.create_sheet("AuditFees")
        ws.append(["FeeCategory", "FeeAmount2025", "FeeAmount2024"])

        for r in rows:
            ws.append([
                r.fee_category,
                r.fee_amount_2025,
                r.fee_amount_2024,
            ])

        for col_letter in ("B", "C"):
            for cell in ws[col_letter][1:]:
                cell.number_format = MONEY_FMT

        _style_header(ws, [30, 18, 18])

    # ------------------------------------------------------------------
    # Sheet 5: SecurityOwnership
    # ------------------------------------------------------------------
    def _write_security_ownership(self, wb: Workbook, rows: list[SecurityOwnership]) -> None:
        ws = wb.create_sheet("SecurityOwnership")
        ws.append(["OwnerName", "OwnerCategory", "SharesBeneficiallyOwned", "PercentOfClass"])

        for r in rows:
            ws.append([
                r.owner_name,
                r.owner_category,
                r.shares_beneficially_owned,
                # percent_of_class stored as a fraction (e.g. 0.05 = 5%)
                # If the model stores it as 5.0 (whole pct), divide by 100
                float(r.percent_of_class) / 100 if r.percent_of_class is not None else None,
            ])

        for cell in ws["C"][1:]:
            cell.number_format = INT_FMT
        for cell in ws["D"][1:]:
            cell.number_format = PCT_FMT

        _style_header(ws, [35, 20, 28, 18])

    # ------------------------------------------------------------------
    # Sheet 6: NEOCompSummary
    # ------------------------------------------------------------------
    def _write_neo_comp_summary(self, wb: Workbook, rows: list[NEOCompSummary]) -> None:
        ws = wb.create_sheet("NEOCompSummary")
        ws.append([
            "NEOName", "NEOTitle", "Year", "Salary", "Bonus",
            "StockAwards", "OptionAwards", "NonEquityIncentive",
            "AllOtherComp", "TotalComp",
        ])

        for r in rows:
            ws.append([
                r.neo_name,
                r.neo_title,
                r.year,
                r.salary,
                r.bonus,
                r.stock_awards,
                r.option_awards,
                r.non_equity_incentive,
                r.all_other_comp,
                r.total_comp,
            ])

        for cell in ws["C"][1:]:
            cell.number_format = INT_FMT
        for col_letter in ("D", "E", "F", "G", "H", "I", "J"):
            for cell in ws[col_letter][1:]:
                cell.number_format = MONEY_FMT

        _style_header(ws, [25, 30, 10, 15, 15, 18, 18, 22, 18, 15])

    # ------------------------------------------------------------------
    # Sheet 7: NEOBonusTargets
    # ------------------------------------------------------------------
    def _write_neo_bonus_targets(self, wb: Workbook, rows: list[NEOBonusTarget]) -> None:
        ws = wb.create_sheet("NEOBonusTargets")
        ws.append(["NEOName", "TargetPctOfSalary", "TargetDollar"])

        for r in rows:
            ws.append([
                r.neo_name,
                float(r.target_pct_of_salary) / 100,
                r.target_dollar,
            ])

        for cell in ws["B"][1:]:
            cell.number_format = PCT_FMT
        for cell in ws["C"][1:]:
            cell.number_format = MONEY_FMT

        _style_header(ws, [25, 20, 18])

    # ------------------------------------------------------------------
    # Sheet 8: PPCPPayouts
    # ------------------------------------------------------------------
    def _write_ppcp_payouts(self, wb: Workbook, rows: list[PPCPPayout]) -> None:
        ws = wb.create_sheet("PPCPPayouts")
        ws.append([
            "NEOName", "TargetIncentive", "PPCPGoalAchievementPct",
            "CorporateBonusFundingPct", "PPCPComponent", "DiscretionaryComponent",
            "TotalBonusDollar", "TotalBonusPctOfTarget",
        ])

        for r in rows:
            ws.append([
                r.neo_name,
                r.target_incentive,
                float(r.ppcp_goal_achievement_pct) / 100,
                float(r.corporate_bonus_funding_pct) / 100,
                r.ppcp_component,
                r.discretionary_component,
                r.total_bonus_dollar,
                float(r.total_bonus_pct_of_target) / 100,
            ])

        for cell in ws["B"][1:]:
            cell.number_format = MONEY_FMT
        for col_letter in ("C", "D", "H"):
            for cell in ws[col_letter][1:]:
                cell.number_format = PCT_FMT
        for col_letter in ("E", "F", "G"):
            for cell in ws[col_letter][1:]:
                cell.number_format = MONEY_FMT

        _style_header(ws, [25, 18, 26, 28, 20, 26, 20, 26])

    # ------------------------------------------------------------------
    # Sheet 9: DirectorComp
    # ------------------------------------------------------------------
    def _write_director_comp(self, wb: Workbook, rows: list[DirectorComp]) -> None:
        ws = wb.create_sheet("DirectorComp")
        ws.append(["DirectorName", "FeesEarnedCash", "StockAwards", "OptionAwards", "OtherComp", "TotalComp"])

        for r in rows:
            ws.append([
                r.director_name,
                r.fees_earned_cash,
                r.stock_awards,
                r.option_awards,
                r.other_comp,
                r.total_comp,
            ])

        for col_letter in ("B", "C", "D", "E", "F"):
            for cell in ws[col_letter][1:]:
                cell.number_format = MONEY_FMT

        _style_header(ws, [28, 18, 18, 18, 15, 15])

    # ------------------------------------------------------------------
    # Sheet 10: PayVsPerformance
    # ------------------------------------------------------------------
    def _write_pay_vs_performance(self, wb: Workbook, rows: list[PayVsPerformance]) -> None:
        ws = wb.create_sheet("PayVsPerformance")
        ws.append([
            "Year", "PEO_SCT_Total", "PEO_CAP", "AvgNonPEO_SCT_Total",
            "AvgNonPEO_CAP", "TotalTSR", "PeerGroupTSR",
            "NetIncomeLossMillions", "GAAPRevenueGrowthMillions",
        ])

        for r in rows:
            ws.append([
                r.year,
                r.peo_sct_total,
                r.peo_cap,
                r.avg_non_peo_sct_total,
                r.avg_non_peo_cap,
                r.total_tsr,
                r.peer_group_tsr,
                r.net_income_loss_millions,
                r.gaap_revenue_growth_millions,
            ])

        for cell in ws["A"][1:]:
            cell.number_format = INT_FMT
        for col_letter in ("B", "C", "D", "E", "F", "G", "H", "I"):
            for cell in ws[col_letter][1:]:
                cell.number_format = MONEY_FMT

        _style_header(ws, [10, 18, 15, 24, 20, 15, 18, 26, 30])
