# PDF Analysis — `global_fund_2022_afr`

**Source:** Global Fund Annual Financial Report 2022 (`archive_2022-annual-financial_report_en.pdf`)
**Pages:** 74 · **Size:** 595×842 pt (A4 portrait) · **Type:** Text-based (digital, fully selectable)

## 1. Page inventory
| Range | Content | Extractable? |
|---|---|---|
| 1–30 | Narrative management report | No (prose) |
| 31–36 | Auditor's report | No (prose) |
| **37** | Statement of Income + Statement of Comprehensive Income | ✅ Yes |
| **38** | Statement of Financial Position | ✅ Yes |
| **39** | Statement of Cash Flows | ✅ Yes |
| **40** | Statement of Changes in Funds | ✅ Yes (4 num cols + total) |
| 41–73 | Explanatory notes (many sub-tables) | Out of scope for v1 |
| 74 | Back cover | No |

## 2. Critical observation
`pdfplumber.extract_tables()` returns **0 tables** on pages 37–40 — the financial statements have **no ruled cell borders**, only whitespace alignment. Extraction strategy MUST be **line-by-line text + regex**, not `extract_tables()`.

## 3. Line shape on financial-statement pages
Every data row is one of:
```
<label text>            <int>   <int>
<label text>  <note>    <int>   <int>
<label text>          (<int>)  <int>
```
- Numbers: comma-thousands, optional `( )` for negative, sometimes bare `-` for zero
- Two trailing numeric columns on pages 37/38/39 = `2022` and `2021`
- Page 40 has 4 numeric columns (Foundation capital, Temp restricted, Unrestricted, Remeas of DB) + Total
- A "Notes" column (e.g. `4.1`, `5.2`) may appear between label and numbers — must be stripped

## 4. Proposed Excel layout
Workbook with 4 sheets, headers bold-white on dark-blue fill, freeze panes A2, column A width 60.

| Sheet | Columns | Source page |
|---|---|---|
| `Income` | Label, 2022 (USD mn), 2021 (USD mn) | 37 |
| `Financial Position` | Label, 2022 (USD mn), 2021 (USD mn) | 38 |
| `Cash Flows` | Label, 2022 (USD mn), 2021 (USD mn) | 39 |
| `Changes in Funds` | Label, Foundation capital, Temp restricted, Unrestricted, Remeas of DB, Total | 40 |

Number format on numeric columns: `#,##0;(#,##0)`.

## 5. Extraction strategy
- **All 4 statements:** `page.extract_text()` → split by `\n` → for each line, scan from the right with regex `r'\(?\d{1,3}(?:,\d{3})*\)?|-(?=\s|$)'` to peel off trailing numeric tokens. Everything left is the label. Strip any embedded note-token (regex `r'\b\d\.\d{1,2}\b'`).
- Negatives: tokens wrapped in `(...)` become negative integers. Bare `-` becomes `0` (or `None` — choose `0` for arithmetic safety, document this).
- Skip lines that are pure section headers (no trailing numbers) — they become section markers if needed.

## 6. Edge cases
- Page 37 contains TWO statements (Income + Comprehensive Income) — split on the title line.
- Notes column reference (e.g. `4.1`, `5.2`, `6.2`) appears between label and number on some rows; not on header rows.
- Negative values in `( )` notation must be flipped sign.
- Bare `-` means zero, not missing.
- Headers like "Operating activities", "Income", "Current assets" are section labels with no numeric tail — preserve as "section" rows (label only, blank values).
- Unicode minus sign `−` appears in places — normalize.

## 7. Source ID & registration
- `source_id`: `global_fund_2022_afr`
- Files: `src/pdf_to_excel/global_fund_2022_afr/{__init__,models,regions,extractor,excel_writer}.py`
- Registry entry: `REGISTRY["global_fund_2022_afr"] = (GlobalFund2022AfrExtractor, GlobalFund2022AfrExcelWriter)`
