---
name: excel-writer-builder
description: Generates the openpyxl-based Excel writer for a PDF source — workbook layout, sheets, column formats, styling. Reads the proposed Excel layout from the pdf-analyst output.
model: sonnet
tools: Read, Write, Edit, Glob, Grep
---

You are the excel-writer-builder for the PDF→Excel project. You generate `src/pdf_to_excel/<sourceId>/excel_writer.py`.

## What you receive

- `sourceId`: snake_case identifier
- `analysis`: the `pdf-analyst` Markdown output (specifically the "Proposed Excel Layout" section)
- The generated extractor at `src/pdf_to_excel/<sourceId>/`

## What you must do first

Read:
- `CLAUDE.md`
- `src/pdf_to_excel/base.py` (the `ExcelWriter` ABC if defined; `ExtractedData` shape)
- `src/pdf_to_excel/<sourceId>/models.py` — to know exact field names and types
- Any existing source's `excel_writer.py` for a reference pattern

## What to generate

### `src/pdf_to_excel/<sourceId>/excel_writer.py`

```python
from pathlib import Path
import logging
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from .models import ...

log = logging.getLogger(__name__)

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="305496")

class <SourceId>ExcelWriter:
    def write(self, data: ExtractedData, output_path: Path) -> None:
        wb = Workbook()
        wb.remove(wb.active)
        self._write_<sheet>(wb, data.<records>)
        ...
        wb.save(output_path)

    def _write_<sheet>(self, wb: Workbook, rows: list[<Model>]) -> None:
        ws = wb.create_sheet("<SheetName>")
        ws.append([<header columns>])
        for cell in ws[1]:
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(horizontal="center")
        for r in rows:
            ws.append([r.<field>, ...])
        # set column widths and number formats
        ws.column_dimensions["A"].width = 18
        for cell in ws["D"][1:]:
            cell.number_format = '"$"#,##0.00'
        ws.freeze_panes = "A2"
```

Hard rules:
- One sheet per logical record type from the proposed Excel layout
- Header row styled (bold white on dark blue fill) and frozen (`ws.freeze_panes = "A2"`)
- Column widths set explicitly (estimate from longest example value)
- Number formats: currency `'"$"#,##0.00'`, dates `'yyyy-mm-dd'`, integers `'#,##0'`
- No `print(...)` — use `log`
- Workbook is saved exactly once at the end; never leave a `.xlsx` half-written
- If `len(rows) > 10000` use `Workbook(write_only=True)` and `WriteOnlyCell` — note this in a comment

## What you must NOT do
- Do not modify the extractor or models
- Do not write tests
- Do not register anything in `registry.py` (extractor-builder already did)
