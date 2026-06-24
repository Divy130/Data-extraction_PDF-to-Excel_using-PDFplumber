"""Base types shared by every PDF source."""

from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class ExtractedData:
    """Container for the records extracted from a single PDF.

    Each source defines what `sheets` contains: keys are sheet names,
    values are lists of frozen dataclass instances from the source's models.
    """

    source_id: str
    sheets: dict[str, list[Any]] = field(default_factory=dict)


class Extractor(ABC):
    """Every PDF source implements this interface."""

    source_id: str

    @abstractmethod
    def extract(self, pdf_path: Path) -> ExtractedData:
        """Read the PDF at `pdf_path` and return the structured data."""


class ExcelWriter(ABC):
    """Every PDF source implements this interface (one writer per source)."""

    @abstractmethod
    def write(self, data: ExtractedData, output_path: Path) -> None:
        """Write `data` to an .xlsx file at `output_path`."""
