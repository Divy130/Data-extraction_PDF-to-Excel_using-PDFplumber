"""Row models for the Global Fund 2025 Annual Financial Report."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal


@dataclass(frozen=True)
class TwoYearRow:
    """A line from a 2-column statement (Income, Financial Position, Cash Flows).

    Column labels (e.g. "2024", "2023") are stored in ExtractedData.sheets
    metadata and supplied by the extractor — not embedded in this model.
    """

    label: str
    value_current: Decimal | None
    value_prior: Decimal | None


@dataclass(frozen=True)
class ChangesInFundsRow:
    """A line from the Statement of Changes in Funds (4 fund columns + total)."""

    label: str
    foundation_capital: Decimal | None
    temporarily_restricted_funds: Decimal | None
    unrestricted_funds: Decimal | None
    remeasurement_db_liability: Decimal | None
    total: Decimal | None
