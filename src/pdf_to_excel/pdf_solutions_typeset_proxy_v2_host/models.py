"""Record models for the proxy_statement_pdfs source."""

from __future__ import annotations

import datetime
from dataclasses import dataclass
from decimal import Decimal


@dataclass(frozen=True)
class MeetingInfo:
    company_name: str
    meeting_date: datetime.date
    meeting_time: str
    meeting_address: str
    record_date: datetime.date
    shares_outstanding: int
    par_value_per_share: Decimal
    stock_price_record_date: Decimal
    fiscal_year_end: str


@dataclass(frozen=True)
class Proposal:
    proposal_number: int
    proposal_description: str
    board_recommendation: str
    proxy_page_ref: int


@dataclass(frozen=True)
class Director:
    director_name: str
    director_class: str
    election_year: int
    age: int
    position: str
    director_since: int
    is_nominee: bool


@dataclass(frozen=True)
class AuditFee:
    fee_category: str
    fee_amount_2025: Decimal
    fee_amount_2024: Decimal


@dataclass(frozen=True)
class SecurityOwnership:
    owner_name: str
    owner_category: str
    shares_beneficially_owned: int
    percent_of_class: Decimal | None


@dataclass(frozen=True)
class NEOCompSummary:
    neo_name: str
    neo_title: str
    year: int
    salary: Decimal
    bonus: Decimal
    stock_awards: Decimal
    option_awards: Decimal
    non_equity_incentive: Decimal
    all_other_comp: Decimal
    total_comp: Decimal


@dataclass(frozen=True)
class NEOBonusTarget:
    neo_name: str
    target_pct_of_salary: Decimal
    target_dollar: Decimal


@dataclass(frozen=True)
class PPCPPayout:
    neo_name: str
    target_incentive: Decimal
    ppcp_goal_achievement_pct: Decimal
    corporate_bonus_funding_pct: Decimal
    ppcp_component: Decimal
    discretionary_component: Decimal
    total_bonus_dollar: Decimal
    total_bonus_pct_of_target: Decimal


@dataclass(frozen=True)
class DirectorComp:
    director_name: str
    fees_earned_cash: Decimal
    stock_awards: Decimal
    option_awards: Decimal
    other_comp: Decimal
    total_comp: Decimal


@dataclass(frozen=True)
class PayVsPerformance:
    year: int
    peo_sct_total: Decimal
    peo_cap: Decimal
    avg_non_peo_sct_total: Decimal
    avg_non_peo_cap: Decimal
    total_tsr: Decimal
    peer_group_tsr: Decimal
    net_income_loss_millions: Decimal
    gaap_revenue_growth_millions: Decimal
