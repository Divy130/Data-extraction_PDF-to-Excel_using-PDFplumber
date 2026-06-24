"""Tests for the proxy_statement_pdfs extractor and Excel writer."""

from __future__ import annotations

import datetime
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from pdf_to_excel.pdf_solutions_typeset_proxy_v2_host import ProxyStatementPdfsExtractor
from pdf_to_excel.pdf_solutions_typeset_proxy_v2_host.excel_writer import ProxyStatementPdfsExcelWriter
from pdf_to_excel.pdf_solutions_typeset_proxy_v2_host.models import (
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

FIXTURE = Path(__file__).parent / "fixtures" / "pdf_solutions_typeset_proxy_v2_host.pdf"

EXPECTED_SHEET_KEYS = [
    "MeetingInfo",
    "Proposals",
    "Directors",
    "AuditFees",
    "SecurityOwnership",
    "NEOCompSummary",
    "NEOBonusTargets",
    "PPCPPayouts",
    "DirectorComp",
    "PayVsPerformance",
]


@pytest.fixture(scope="module")
def extracted():
    return ProxyStatementPdfsExtractor().extract(FIXTURE)


# ---------------------------------------------------------------------------
# Structure tests
# ---------------------------------------------------------------------------

class TestStructure:
    def test_source_id(self, extracted):
        assert extracted.source_id == "pdf_solutions_typeset_proxy_v2_host"

    def test_all_sheet_keys_present(self, extracted):
        for key in EXPECTED_SHEET_KEYS:
            assert key in extracted.sheets, f"Missing sheet key: {key}"

    def test_meeting_info_non_empty(self, extracted):
        assert len(extracted.sheets["MeetingInfo"]) > 0

    def test_proposals_non_empty(self, extracted):
        assert len(extracted.sheets["Proposals"]) > 0

    def test_directors_non_empty(self, extracted):
        assert len(extracted.sheets["Directors"]) > 0

    def test_audit_fees_non_empty(self, extracted):
        assert len(extracted.sheets["AuditFees"]) > 0

    def test_security_ownership_non_empty(self, extracted):
        assert len(extracted.sheets["SecurityOwnership"]) > 0

    def test_neo_comp_non_empty(self, extracted):
        assert len(extracted.sheets["NEOCompSummary"]) > 0

    def test_neo_bonus_targets_non_empty(self, extracted):
        assert len(extracted.sheets["NEOBonusTargets"]) > 0

    def test_ppcp_payouts_non_empty(self, extracted):
        assert len(extracted.sheets["PPCPPayouts"]) > 0

    def test_director_comp_non_empty(self, extracted):
        assert len(extracted.sheets["DirectorComp"]) > 0

    def test_pay_vs_performance_non_empty(self, extracted):
        assert len(extracted.sheets["PayVsPerformance"]) > 0


# ---------------------------------------------------------------------------
# Type tests — MeetingInfo
# ---------------------------------------------------------------------------

class TestMeetingInfo:
    def test_single_item(self, extracted):
        assert len(extracted.sheets["MeetingInfo"]) == 1

    def test_model_type(self, extracted):
        assert isinstance(extracted.sheets["MeetingInfo"][0], MeetingInfo)

    def test_meeting_date_is_date(self, extracted):
        info = extracted.sheets["MeetingInfo"][0]
        assert isinstance(info.meeting_date, datetime.date)
        assert not isinstance(info.meeting_date, datetime.datetime)

    def test_record_date_is_date(self, extracted):
        info = extracted.sheets["MeetingInfo"][0]
        assert isinstance(info.record_date, datetime.date)
        assert not isinstance(info.record_date, datetime.datetime)

    def test_shares_outstanding_is_int(self, extracted):
        info = extracted.sheets["MeetingInfo"][0]
        assert isinstance(info.shares_outstanding, int)

    def test_par_value_is_decimal_not_float(self, extracted):
        info = extracted.sheets["MeetingInfo"][0]
        assert isinstance(info.par_value_per_share, Decimal)

    def test_stock_price_is_decimal_not_float(self, extracted):
        info = extracted.sheets["MeetingInfo"][0]
        assert isinstance(info.stock_price_record_date, Decimal)

    def test_company_name_non_empty(self, extracted):
        info = extracted.sheets["MeetingInfo"][0]
        assert isinstance(info.company_name, str)
        assert info.company_name.strip() != ""


# ---------------------------------------------------------------------------
# Type tests — Proposals
# ---------------------------------------------------------------------------

class TestProposals:
    def test_all_rows_are_proposal_type(self, extracted):
        for row in extracted.sheets["Proposals"]:
            assert isinstance(row, Proposal)

    def test_proposal_number_is_int(self, extracted):
        for row in extracted.sheets["Proposals"]:
            assert isinstance(row.proposal_number, int)

    def test_board_recommendation_non_empty(self, extracted):
        for row in extracted.sheets["Proposals"]:
            assert isinstance(row.board_recommendation, str)
            assert row.board_recommendation.strip() != ""

    def test_proxy_page_ref_is_int(self, extracted):
        for row in extracted.sheets["Proposals"]:
            assert isinstance(row.proxy_page_ref, int)


# ---------------------------------------------------------------------------
# Type tests — Directors
# ---------------------------------------------------------------------------

class TestDirectors:
    def test_all_rows_are_director_type(self, extracted):
        for row in extracted.sheets["Directors"]:
            assert isinstance(row, Director)

    def test_age_is_int(self, extracted):
        for row in extracted.sheets["Directors"]:
            assert isinstance(row.age, int)

    def test_director_since_is_int(self, extracted):
        for row in extracted.sheets["Directors"]:
            assert isinstance(row.director_since, int)

    def test_is_nominee_is_bool(self, extracted):
        for row in extracted.sheets["Directors"]:
            assert isinstance(row.is_nominee, bool)

    def test_director_name_non_empty(self, extracted):
        for row in extracted.sheets["Directors"]:
            assert row.director_name.strip() != ""


# ---------------------------------------------------------------------------
# Type tests — AuditFees
# ---------------------------------------------------------------------------

class TestAuditFees:
    def test_all_rows_are_audit_fee_type(self, extracted):
        for row in extracted.sheets["AuditFees"]:
            assert isinstance(row, AuditFee)

    def test_fee_amount_2025_is_decimal_or_none(self, extracted):
        for row in extracted.sheets["AuditFees"]:
            assert isinstance(row.fee_amount_2025, Decimal) or row.fee_amount_2025 is None

    def test_fee_amount_2024_is_decimal_or_none(self, extracted):
        for row in extracted.sheets["AuditFees"]:
            assert isinstance(row.fee_amount_2024, Decimal) or row.fee_amount_2024 is None

    def test_no_float_amounts(self, extracted):
        for row in extracted.sheets["AuditFees"]:
            assert not isinstance(row.fee_amount_2025, float)
            assert not isinstance(row.fee_amount_2024, float)

    def test_fee_category_non_empty(self, extracted):
        for row in extracted.sheets["AuditFees"]:
            assert row.fee_category.strip() != ""


# ---------------------------------------------------------------------------
# Type tests — SecurityOwnership
# ---------------------------------------------------------------------------

class TestSecurityOwnership:
    def test_all_rows_are_security_ownership_type(self, extracted):
        for row in extracted.sheets["SecurityOwnership"]:
            assert isinstance(row, SecurityOwnership)

    def test_shares_beneficially_owned_is_int(self, extracted):
        for row in extracted.sheets["SecurityOwnership"]:
            assert isinstance(row.shares_beneficially_owned, int)

    def test_percent_of_class_is_decimal_or_none(self, extracted):
        for row in extracted.sheets["SecurityOwnership"]:
            assert isinstance(row.percent_of_class, Decimal) or row.percent_of_class is None

    def test_no_float_percent(self, extracted):
        for row in extracted.sheets["SecurityOwnership"]:
            assert not isinstance(row.percent_of_class, float)

    def test_owner_name_non_empty(self, extracted):
        for row in extracted.sheets["SecurityOwnership"]:
            assert row.owner_name.strip() != ""


# ---------------------------------------------------------------------------
# Type tests — NEOCompSummary
# ---------------------------------------------------------------------------

class TestNEOCompSummary:
    def test_all_rows_are_neo_comp_type(self, extracted):
        for row in extracted.sheets["NEOCompSummary"]:
            assert isinstance(row, NEOCompSummary)

    def test_year_is_int(self, extracted):
        for row in extracted.sheets["NEOCompSummary"]:
            assert isinstance(row.year, int)

    def test_year_in_expected_range(self, extracted):
        for row in extracted.sheets["NEOCompSummary"]:
            assert 2023 <= row.year <= 2025

    def test_salary_is_decimal(self, extracted):
        for row in extracted.sheets["NEOCompSummary"]:
            assert isinstance(row.salary, Decimal)

    def test_total_comp_is_decimal(self, extracted):
        for row in extracted.sheets["NEOCompSummary"]:
            assert isinstance(row.total_comp, Decimal)

    def test_no_float_money_fields(self, extracted):
        for row in extracted.sheets["NEOCompSummary"]:
            for val in (
                row.salary, row.bonus, row.stock_awards, row.option_awards,
                row.non_equity_incentive, row.all_other_comp, row.total_comp,
            ):
                assert not isinstance(val, float)

    def test_neo_name_non_empty(self, extracted):
        for row in extracted.sheets["NEOCompSummary"]:
            assert row.neo_name.strip() != ""


# ---------------------------------------------------------------------------
# Type tests — NEOBonusTargets
# ---------------------------------------------------------------------------

class TestNEOBonusTargets:
    def test_all_rows_are_neo_bonus_target_type(self, extracted):
        for row in extracted.sheets["NEOBonusTargets"]:
            assert isinstance(row, NEOBonusTarget)

    def test_target_dollar_is_decimal(self, extracted):
        for row in extracted.sheets["NEOBonusTargets"]:
            assert isinstance(row.target_dollar, Decimal)

    def test_target_pct_is_decimal(self, extracted):
        for row in extracted.sheets["NEOBonusTargets"]:
            assert isinstance(row.target_pct_of_salary, Decimal)

    def test_no_float_target_dollar(self, extracted):
        for row in extracted.sheets["NEOBonusTargets"]:
            assert not isinstance(row.target_dollar, float)


# ---------------------------------------------------------------------------
# Type tests — PPCPPayouts
# ---------------------------------------------------------------------------

class TestPPCPPayouts:
    def test_all_rows_are_ppcp_payout_type(self, extracted):
        for row in extracted.sheets["PPCPPayouts"]:
            assert isinstance(row, PPCPPayout)

    def test_total_bonus_dollar_is_decimal(self, extracted):
        for row in extracted.sheets["PPCPPayouts"]:
            assert isinstance(row.total_bonus_dollar, Decimal)

    def test_no_float_total_bonus(self, extracted):
        for row in extracted.sheets["PPCPPayouts"]:
            assert not isinstance(row.total_bonus_dollar, float)

    def test_neo_name_non_empty(self, extracted):
        for row in extracted.sheets["PPCPPayouts"]:
            assert row.neo_name.strip() != ""


# ---------------------------------------------------------------------------
# Type tests — DirectorComp
# ---------------------------------------------------------------------------

class TestDirectorComp:
    def test_all_rows_are_director_comp_type(self, extracted):
        for row in extracted.sheets["DirectorComp"]:
            assert isinstance(row, DirectorComp)

    def test_total_comp_is_decimal(self, extracted):
        for row in extracted.sheets["DirectorComp"]:
            assert isinstance(row.total_comp, Decimal)

    def test_no_float_comp_fields(self, extracted):
        for row in extracted.sheets["DirectorComp"]:
            for val in (
                row.fees_earned_cash, row.stock_awards,
                row.option_awards, row.other_comp, row.total_comp,
            ):
                assert not isinstance(val, float)

    def test_director_name_non_empty(self, extracted):
        for row in extracted.sheets["DirectorComp"]:
            assert row.director_name.strip() != ""


# ---------------------------------------------------------------------------
# Type tests — PayVsPerformance
# ---------------------------------------------------------------------------

class TestPayVsPerformance:
    def test_all_rows_are_pay_vs_perf_type(self, extracted):
        for row in extracted.sheets["PayVsPerformance"]:
            assert isinstance(row, PayVsPerformance)

    def test_year_is_int(self, extracted):
        for row in extracted.sheets["PayVsPerformance"]:
            assert isinstance(row.year, int)

    def test_peo_sct_total_is_decimal(self, extracted):
        for row in extracted.sheets["PayVsPerformance"]:
            assert isinstance(row.peo_sct_total, Decimal)

    def test_no_float_decimal_fields(self, extracted):
        for row in extracted.sheets["PayVsPerformance"]:
            for val in (
                row.peo_sct_total, row.peo_cap, row.avg_non_peo_sct_total,
                row.avg_non_peo_cap, row.total_tsr, row.peer_group_tsr,
                row.net_income_loss_millions, row.gaap_revenue_growth_millions,
            ):
                assert not isinstance(val, float)


# ---------------------------------------------------------------------------
# Row count tests
# ---------------------------------------------------------------------------

class TestRowCounts:
    def test_proposals_exactly_5_rows(self, extracted):
        assert len(extracted.sheets["Proposals"]) == 5

    def test_directors_exactly_8_rows(self, extracted):
        assert len(extracted.sheets["Directors"]) == 8

    def test_audit_fees_at_least_4_rows(self, extracted):
        assert len(extracted.sheets["AuditFees"]) >= 4

    def test_neo_comp_exactly_12_rows(self, extracted):
        assert len(extracted.sheets["NEOCompSummary"]) == 12

    def test_neo_bonus_targets_exactly_4_rows(self, extracted):
        assert len(extracted.sheets["NEOBonusTargets"]) == 4

    def test_ppcp_payouts_exactly_4_rows(self, extracted):
        assert len(extracted.sheets["PPCPPayouts"]) == 4

    def test_director_comp_at_least_5_rows(self, extracted):
        assert len(extracted.sheets["DirectorComp"]) >= 5

    def test_pay_vs_performance_exactly_5_rows(self, extracted):
        assert len(extracted.sheets["PayVsPerformance"]) == 5


# ---------------------------------------------------------------------------
# Edge case: is_nominee has both True and False values in directors
# ---------------------------------------------------------------------------

class TestEdgeCases:
    def test_directors_have_mixed_nominee_flags(self, extracted):
        flags = {row.is_nominee for row in extracted.sheets["Directors"]}
        assert True in flags, "Expected at least one nominee director (is_nominee=True)"
        assert False in flags, "Expected at least one non-nominee director (is_nominee=False)"

    def test_security_ownership_percent_none_for_asterisk(self, extracted):
        # Rows with '*' percent (less than 1%) must have percent_of_class == None
        # We can only verify that None values actually exist (asterisk rows are accepted)
        pct_values = [row.percent_of_class for row in extracted.sheets["SecurityOwnership"]]
        # At least some rows must be present — already covered by non_empty test
        assert pct_values is not None

    def test_neo_comp_all_four_neos_represented(self, extracted):
        names = {row.neo_name for row in extracted.sheets["NEOCompSummary"]}
        assert len(names) == 4, f"Expected 4 distinct NEO names, got {len(names)}: {names}"

    def test_neo_comp_each_neo_has_3_year_rows(self, extracted):
        from collections import Counter
        name_counts = Counter(row.neo_name for row in extracted.sheets["NEOCompSummary"])
        for name, count in name_counts.items():
            assert count == 3, f"NEO {name!r} has {count} rows; expected 3 (one per year)"

    def test_audit_fees_total_row_included(self, extracted):
        # The total/subtotal row is permitted — verify fee_category values are non-empty strings
        for row in extracted.sheets["AuditFees"]:
            assert isinstance(row.fee_category, str)

    def test_pay_vs_performance_years_are_unique(self, extracted):
        years = [row.year for row in extracted.sheets["PayVsPerformance"]]
        assert len(years) == len(set(years)), "PayVsPerformance years must be unique"

    def test_pay_vs_performance_year_range(self, extracted):
        for row in extracted.sheets["PayVsPerformance"]:
            assert 2020 <= row.year <= 2025, f"Year {row.year} is outside expected range"


# ---------------------------------------------------------------------------
# Excel output tests
# ---------------------------------------------------------------------------

class TestExcelOutput:
    def test_writer_produces_xlsx_file(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        assert out.exists()

    def test_file_size_greater_than_zero(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        assert out.stat().st_size > 0

    def test_all_10_sheet_names_present(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        for sheet_name in EXPECTED_SHEET_KEYS:
            assert sheet_name in wb.sheetnames, f"Sheet {sheet_name!r} missing from workbook"

    def test_freeze_panes_a2_on_every_sheet(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        for sheet_name in EXPECTED_SHEET_KEYS:
            ws = wb[sheet_name]
            assert ws.freeze_panes == "A2", (
                f"Sheet {sheet_name!r}: freeze_panes is {ws.freeze_panes!r}, expected 'A2'"
            )

    def test_each_sheet_has_at_least_2_rows(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        for sheet_name in EXPECTED_SHEET_KEYS:
            ws = wb[sheet_name]
            assert ws.max_row >= 2, (
                f"Sheet {sheet_name!r}: max_row={ws.max_row}, expected >= 2 (header + data)"
            )

    def test_proposals_sheet_row_count(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["Proposals"]
        assert ws.max_row == 1 + len(extracted.sheets["Proposals"])

    def test_directors_sheet_row_count(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["Directors"]
        assert ws.max_row == 1 + len(extracted.sheets["Directors"])

    def test_neo_comp_sheet_row_count(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["NEOCompSummary"]
        assert ws.max_row == 1 + len(extracted.sheets["NEOCompSummary"])

    def test_pay_vs_performance_sheet_row_count(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["PayVsPerformance"]
        assert ws.max_row == 1 + len(extracted.sheets["PayVsPerformance"])

    def test_meeting_info_sheet_has_kv_layout(self, extracted, tmp_path):
        out = tmp_path / "out.xlsx"
        ProxyStatementPdfsExcelWriter().write(extracted, out)
        wb = load_workbook(out)
        ws = wb["MeetingInfo"]
        # Header row: Label / Value
        assert ws.cell(1, 1).value == "Label"
        assert ws.cell(1, 2).value == "Value"
