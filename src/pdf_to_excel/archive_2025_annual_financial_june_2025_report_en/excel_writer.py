"""Excel writer for the 2025 Annual Financial Report (June 2025 edition)."""

from __future__ import annotations

import logging
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from pdf_to_excel.base import ExcelWriter, ExtractedData

from .models import ChangesInFundsRow, TwoYearRow

log = logging.getLogger(__name__)

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="305496")
NUMBER_FMT = "#,##0;(#,##0)"


class Archive2025AnnualFinancialJune2025ReportEnExcelWriter(ExcelWriter):
    def write(self, data: ExtractedData, output_path: Path) -> None:
        wb = Workbook()
        wb.remove(wb.active)

        # Resolve dynamic year labels from _meta; fall back to generic names.
        meta = data.sheets.get("_meta", {})
        if isinstance(meta, list):
            meta = meta[0] if meta else {}
        year_current: str = str(meta.get("year_current", "Current Year"))
        year_prior: str = str(meta.get("year_prior", "Prior Year"))

        self._write_two_year(wb, "Income", data.sheets.get("Income", []), year_current, year_prior)
        self._write_two_year(wb, "Financial Position", data.sheets.get("Financial Position", []), year_current, year_prior)
        self._write_two_year(wb, "Cash Flows", data.sheets.get("Cash Flows", []), year_current, year_prior)
        self._write_changes(wb, "Changes in Funds", data.sheets.get("Changes in Funds", []))

        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output_path)
        log.info("Wrote %s", output_path)

    @staticmethod
    def _style_header(ws, ncols: int) -> None:
        for cell in ws[1][:ncols]:
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions["A"].width = 60
        for c in range(2, ncols + 1):
            ws.column_dimensions[get_column_letter(c)].width = 18
        ws.freeze_panes = "A2"

    def _write_two_year(
        self,
        wb: Workbook,
        sheet: str,
        rows: list[TwoYearRow],
        year_current: str,
        year_prior: str,
    ) -> None:
        ws = wb.create_sheet(sheet)
        ws.append(["Label", year_current, year_prior])
        for r in rows:
            ws.append([r.label, r.value_current, r.value_prior])
        for row in ws.iter_rows(min_row=2, min_col=2, max_col=3):
            for cell in row:
                cell.number_format = NUMBER_FMT
        self._style_header(ws, 3)

    def _write_changes(
        self,
        wb: Workbook,
        sheet: str,
        rows: list[ChangesInFundsRow],
    ) -> None:
        ws = wb.create_sheet(sheet)
        ws.append(
            [
                "Label",
                "Foundation Capital",
                "Temporarily Restricted Funds",
                "Unrestricted Funds",
                "Remeasurement of DB Liability",
                "Total",
            ]
        )
        for r in rows:
            ws.append(
                [
                    r.label,
                    r.foundation_capital,
                    r.temporarily_restricted_funds,
                    r.unrestricted_funds,
                    r.remeasurement_db_liability,
                    r.total,
                ]
            )
        for row in ws.iter_rows(min_row=2, min_col=2, max_col=6):
            for cell in row:
                cell.number_format = NUMBER_FMT
        self._style_header(ws, 6)
