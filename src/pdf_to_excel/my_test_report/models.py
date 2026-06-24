"""Frozen dataclass models for the PDF Solutions 10-K Annual Report extractor."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal


@dataclass(frozen=True)
class FilingMetadata:
    field: str
    value: str


@dataclass(frozen=True)
class IncomeRow:
    section: str
    label: str
    fy2025: Decimal | None
    fy2024: Decimal | None
    fy2023: Decimal | None
    unit: str  # "thousands_usd" | "per_share" | "shares_thousands"


@dataclass(frozen=True)
class BalanceSheetRow:
    section: str
    label: str
    fy2025: Decimal | None
    fy2024: Decimal | None


@dataclass(frozen=True)
class CashFlowRow:
    section: str
    label: str
    fy2025: Decimal | None
    fy2024: Decimal | None
    fy2023: Decimal | None


@dataclass(frozen=True)
class EquityRow:
    period: str
    transaction: str
    common_shares: Decimal | None
    common_amount: Decimal | None
    apic: Decimal | None
    treasury_shares: Decimal | None
    treasury_amount: Decimal | None
    accumulated_deficit: Decimal | None
    aoci: Decimal | None
    total_equity: Decimal | None


@dataclass(frozen=True)
class RevenueDetailRow:
    period: str
    category: str
    amount: Decimal | None
    pct_of_total: Decimal | None


@dataclass(frozen=True)
class GeographyRow:
    period: str
    region: str
    revenue: Decimal | None
    pct_of_total: Decimal | None


@dataclass(frozen=True)
class OpExRow:
    label: str
    fy2025: Decimal | None
    fy2024: Decimal | None
    fy2023: Decimal | None


@dataclass(frozen=True)
class IntangibleRow:
    category: str
    amort_period_yrs: int | None
    gross_2025: Decimal | None
    accum_amort_2025: Decimal | None
    net_2025: Decimal | None
    gross_2024: Decimal | None
    accum_amort_2024: Decimal | None
    net_2024: Decimal | None


@dataclass(frozen=True)
class AmortScheduleRow:
    year_ending: str
    amount: Decimal | None


@dataclass(frozen=True)
class DebtRow:
    debt_type: str
    fy2026: Decimal | None
    fy2027: Decimal | None
    fy2028: Decimal | None
    fy2029: Decimal | None
    fy2030: Decimal | None
    total: Decimal | None


@dataclass(frozen=True)
class ContractualObligationRow:
    obligation_type: str
    fy2026: Decimal | None
    fy2027: Decimal | None
    fy2028: Decimal | None
    fy2029: Decimal | None
    fy2030: Decimal | None
    thereafter: Decimal | None
    total: Decimal | None


@dataclass(frozen=True)
class CustomerConcentrationRow:
    customer_id: str
    metric: str
    fy2025_pct: Decimal | None
    fy2024_pct: Decimal | None
    fy2023_pct: Decimal | None


@dataclass(frozen=True)
class AcquisitionRow:
    acquiree: str
    asset_label: str
    amount: Decimal | None
    amort_period_yrs: int | None


@dataclass(frozen=True)
class StockCompRow:
    period: str
    cost_category: str
    amount: Decimal | None


@dataclass(frozen=True)
class TaxRow:
    period: str
    component: str
    tax_type: str
    amount: Decimal | None


@dataclass(frozen=True)
class KeyMetricRow:
    period: str
    metric_name: str
    value: Decimal | None
    unit: str


@dataclass(frozen=True)
class GoodwillRow:
    period: str
    begin_balance: Decimal | None
    additions: Decimal | None
    measurement_adj: Decimal | None
    fx_adj: Decimal | None
    end_balance: Decimal | None
