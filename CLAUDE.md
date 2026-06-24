# pdf-to-excel — project guide for Claude

This project extracts structured data from PDFs and writes it into Excel
workbooks (`.xlsx`). Each PDF format is onboarded as a "source" with its
own extractor, models, and Excel writer.

## Stack

- **Python 3.11+**
- **pdfplumber** — primary PDF reader (text + tables + positional crops)
- **PyPDF2** — used only for PDF metadata when needed
- **openpyxl** — Excel writer
- **pytest** — testing

## Repo layout

```
src/pdf_to_excel/
  base.py                  # Extractor ABC, ExtractedData dataclass
  registry.py              # REGISTRY: dict[str, type[Extractor]]
  __main__.py              # CLI: python -m pdf_to_excel <sourceId> <pdf> <xlsx>
  <sourceId>/
    __init__.py
    models.py              # @dataclass(frozen=True) record types
    regions.py             # bboxes, table_settings, compiled regexes
    extractor.py           # <SourceId>Extractor(Extractor)
    excel_writer.py        # <SourceId>ExcelWriter
tests/
  fixtures/<sourceId>.pdf
  test_<sourceId>_extractor.py
```

## Onboarding a new PDF source

Run the slash command `/add-pdf-source` — it orchestrates the full workflow:
analyze → build extractor → build Excel writer → build tests → audit → run.

Single-step commands are also available:
`/analyze-pdf`, `/gen-extractor`, `/gen-tests`, `/audit-extractor`.

## Coding conventions (enforced by hooks)

- `pdfplumber.open(...)` MUST be inside a `with` block — guarded by
  `.claude/hooks/guard-python-patterns.js`.
- No bare `except:` — always specify the exception class.
- No hardcoded absolute paths in `src/` — accept `pathlib.Path` parameters.
- No `print(...)` in `src/` — use `log = logging.getLogger(__name__)`.
- Models use `@dataclass(frozen=True)`.
- Money fields are `decimal.Decimal`, NOT `float`.
- Date fields are `datetime.date` / `datetime.datetime`, NOT `str`.

## Running the CLI

Three modes. In every mode the default extractor is `global_fund_2022_afr` —
override with `--source <id>`.

```
# 1. Batch (auto-detect) — process every PDF in ./input/ → ./out/
python -m pdf_to_excel

# 2. Single file — output goes to ./out/<pdf_stem>.xlsx
python -m pdf_to_excel path/to/some.pdf

# 3. Explicit — choose source + exact paths
python -m pdf_to_excel <source_id> <pdf_path> <xlsx_path>
```

Folder conventions:
- `input/` — drop PDFs here for batch mode
- `out/`   — produced workbooks land here, named `<pdf_stem>.xlsx`

## Multi-source dispatch

The CLI looks up the extractor class by `source_id` in `registry.py`. When
adding a new source, append exactly one line to `REGISTRY` — do not modify
any other source's files.
