"""Row models for the Global Fund 2022 Annual Financial Report."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class TwoYearRow:
    """A line from a 2-column statement (Income, Financial Position, Cash Flows)."""

    label: str
    value_2022: int | None
    value_2021: int | None


@dataclass(frozen=True)
class ChangesInFundsRow:
    """A line from the Statement of Changes in Funds (4 numeric columns + total)."""

    label: str
    foundation_capital: int | None
    temporarily_restricted_funds: int | None
    unrestricted_funds: int | None
    remeasurement_db_liability: int | None
    total: int | None
