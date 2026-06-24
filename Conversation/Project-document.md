# pdf-to-excel — Project Document

**Version:** 0.1.0
**Last Updated:** 12 June 2026
**Python:** 3.11+

---

## 1. Overview

`pdf-to-excel` is an automated data extraction pipeline that reads structured data from PDF documents and writes it into formatted Excel workbooks (`.xlsx`). Each PDF document type (e.g. proxy statement, annual financial report) is registered as a "source" with its own extractor, data models, and Excel writer. Once a document type is onboarded, any future PDF of the same layout is processed fully automatically — drop it in a folder, run one command, get an Excel file.

---

## 2. Purpose

Financial and corporate PDFs (annual reports, proxy statements, fund reports) contain structured data locked inside formatted pages. Manually copying this data into Excel is slow and error-prone. This project automates that process end-to-end:

- Reads the PDF using `pdfplumber`
- Identifies the document type automatically
- Extracts tables, text blocks, and numeric fields
- Writes clean, formatted Excel sheets with proper number/date formats, column widths, freeze panes, and header styling

---

## 3. Tech Stack

| Library | Role |
|---|---|
| `pdfplumber >= 0.11` | Primary PDF reader — text extraction, table detection, positional crops |
| `PyPDF2 >= 3.0` | PDF metadata extraction |
| `openpyxl >= 3.1` | Excel workbook writer |
| `pytest >= 8.0` | Automated testing |
| `watchdog` | File watcher for fully automatic processing |

---

## 4. Project Folder Structure

```
pdf-to-excel/
│
├── input/                          ← Drop new PDFs here
│   └── archive/                    ← Processed PDFs move here automatically
│
├── out/                            ← Generated Excel files land here
│
├── src/
│   └── pdf_to_excel/
│       ├── base.py                 ← Abstract base classes (Extractor, ExcelWriter, ExtractedData)
│       ├── registry.py             ← Maps source_id → (ExtractorClass, WriterClass)
│       ├── __main__.py             ← CLI entry point (batch, single-file, explicit modes)
│       │
│       ├── global_fund_2022_afr/              ← Source: Global Fund 2022 AFR
│       ├── archive_2025_annual_financial_
│       │   june_2025_report_en/              ← Source: Archive 2025 Annual Financial Report
│       ├── my_test_report/                    ← Source: My Test Report
│       └── pdf_solutions_typeset_proxy_v2_host/ ← Source: PDF Solutions Proxy Statement
│
├── tests/
│   ├── fixtures/                   ← Sample PDFs used for automated testing
│   │   ├── global_fund_2022_afr.pdf
│   │   ├── archive_2025_annual_financial_june_2025_report_en.pdf
│   │   ├── my_test_report.pdf
│   │   └── pdf_solutions_typeset_proxy_v2_host.pdf
│   ├── test_global_fund_2022_afr_extractor.py
│   ├── test_archive_2025_annual_financial_june_2025_report_en_extractor.py
│   ├── test_my_test_report_extractor.py
│   └── test_pdf_solutions_typeset_proxy_v2_host_extractor.py
│
├── watcher.py                      ← File watcher (auto-processes PDFs dropped in input/)
├── Conversation/                   ← Session notes and this document
├── CLAUDE.md                       ← Coding conventions for AI-assisted development
└── pyproject.toml                  ← Project dependencies and build config
```

---

## 5. Source Modules — What Each Folder Contains

Every PDF source lives in its own subfolder under `src/pdf_to_excel/`. Each folder contains exactly 5 files:

| File | Purpose |
|---|---|
| `models.py` | Frozen dataclasses representing extracted records (e.g. `Director`, `NEOCompSummary`) |
| `regions.py` | Page discovery strings, bounding boxes, table settings, compiled regexes |
| `extractor.py` | The `Extractor` subclass — reads the PDF and returns `ExtractedData` |
| `excel_writer.py` | The `ExcelWriter` subclass — writes `ExtractedData` to an `.xlsx` workbook |
| `__init__.py` | Exports the Extractor and ExcelWriter classes |

### Naming convention
The folder name matches the input PDF filename (snake_case). Example:
- Input PDF: `PDF Solutions_Typeset Proxy_v2_Host.pdf`
- Folder: `pdf_solutions_typeset_proxy_v2_host/`
- Fixture: `tests/fixtures/pdf_solutions_typeset_proxy_v2_host.pdf`
- Test file: `tests/test_pdf_solutions_typeset_proxy_v2_host_extractor.py`

---

## 6. Registered Sources

| source_id | Folder | Document Type |
|---|---|---|
| `global_fund_2022_afr` | `global_fund_2022_afr/` | Global Fund 2022 Annual Financial Report |
| `archive_2025_annual_financial_june_2025_report_en` | `archive_2025_annual_.../` | Archive 2025 Annual Financial Report |
| `my_test_report` | `my_test_report/` | My Test Report |
| `pdf_solutions_typeset_proxy_v2_host` | `pdf_solutions_typeset_proxy_v2_host/` | PDF Solutions 2025 Proxy Statement (Host typeset) |

---

## 7. File Naming Convention

All files follow a consistent `Name_Purpose` pattern across all folders:

| Folder | File Format | Example |
|---|---|---|
| `input/` | `OriginalName.pdf` | `PDF Solutions_Typeset Proxy_v2_Host.pdf` |
| `out/` | `OriginalName_output.xlsx` | `PDF Solutions_Typeset Proxy_v2_Host_output.xlsx` |
| `input/archive/` | `OriginalName_Archive.pdf` | `PDF Solutions_Typeset Proxy_v2_Host_Archive.pdf` |

---

## 8. How to Run

### Mode 1 — Batch (recommended for day-to-day use)
Processes all PDFs in `input/`, auto-detects each one, writes Excel to `out/`, archives PDFs.
```
python -m pdf_to_excel
```

### Mode 2 — Single file
Process one specific PDF. If it is in `input/`, it is archived after processing.
```
python -m pdf_to_excel input\MyDocument.pdf
```

### Mode 3 — Explicit (specify source + paths)
Force a specific source and output path. No archiving.
```
python -m pdf_to_excel pdf_solutions_typeset_proxy_v2_host input\MyDoc.pdf out\MyDoc_output.xlsx
```

### Mode 4 — File watcher (fully automatic)
Watches `input/` continuously. Any PDF dropped in is processed immediately.
```
python watcher.py
```
Press `Ctrl+C` to stop.

---

## 9. Auto-Detection

When running batch or single-file mode, the system automatically identifies which extractor to use:

1. Tries every registered extractor against the PDF
2. Counts how many data rows each extractor produces
3. Picks the extractor with the highest row count
4. Logs: `Auto-detected source_id 'xyz' (N rows) for filename.pdf`

**Important:** Auto-detection works reliably only when the PDF layout matches an onboarded source. If the wrong extractor is selected (row count is unexpectedly low or data looks wrong), the PDF needs to be onboarded as a new source.

---

## 10. When a New PDF Arrives

### Case 1 — Same document type as an already-onboarded source
The layout, page structure, and table positions are the same as a PDF already in the system.

**Steps:**
1. Drop PDF into `input/`
2. Run `python -m pdf_to_excel`
3. Excel appears in `out/`, PDF moves to `input/archive/`

### Case 2 — New document type (never seen before)
The PDF has a different structure — different company, different report format, or different typesetting.

**Steps:**
1. Drop PDF into `input/`
2. Run `/add-pdf-source` in Claude Code — this builds the extractor (one-time setup)
3. After onboarding completes, run `python -m pdf_to_excel`
4. From now on, any future PDF of this type is handled automatically (same as Case 1)

---

## 11. Onboarding a New Source — `/add-pdf-source`

Running `/add-pdf-source` triggers a 10-step automated workflow:

| Step | What happens |
|---|---|
| 1 | Gather inputs: source_id, PDF path, document context |
| 2 | Validate: source_id format, not already registered, PDF readable; copy to `tests/fixtures/` |
| 3 | **pdf-analyst** agent reads the PDF and produces a layout/schema analysis |
| 4 | **extractor-builder** agent generates `src/pdf_to_excel/<source>/` with all 5 files |
| 5 | **excel-writer-builder** agent generates the Excel writer with sheet layout and formatting |
| 6 | **test-builder** agent generates the pytest test suite |
| 7 | **extractor-auditor** agent audits the code against a 20-point quality checklist |
| 8 | Run `pytest tests/test_<source>_extractor.py -v` — must pass |
| 9 | Run CLI end-to-end — confirm Excel file is produced |
| 10 | Manual verification checklist — spot-check data against PDF |

---

## 12. Coding Conventions

| Rule | Detail |
|---|---|
| PDF reading | `pdfplumber.open(...)` always inside a `with` block |
| Error handling | No bare `except:` — always specify exception class |
| Paths | No hardcoded absolute paths — use `pathlib.Path` parameters |
| Logging | No `print()` in `src/` — use `logging.getLogger(__name__)` |
| Models | `@dataclass(frozen=True)` |
| Money fields | `decimal.Decimal` — never `float` |
| Date fields | `datetime.date` / `datetime.datetime` — never `str` |

---

## 13. Testing

Tests live in `tests/` and run against the fixture PDFs in `tests/fixtures/`.

```
# Run all tests
pytest tests/ -v

# Run tests for one source only
pytest tests/test_pdf_solutions_typeset_proxy_v2_host_extractor.py -v
```

Current test counts:
- `pdf_solutions_typeset_proxy_v2_host` — 87 tests
- `my_test_report` — varies
- `global_fund_2022_afr` — varies
- `archive_2025_annual_financial_june_2025_report_en` — varies
- **Total: 209 tests passing**

---

## 14. Adding a New Source — Quick Checklist

- [ ] PDF dropped in `input/`
- [ ] Run `/add-pdf-source` and provide source_id (snake_case, matches PDF filename)
- [ ] Review pdf-analyst output — confirm data fields and layout
- [ ] All tests passing
- [ ] CLI produces correct Excel output
- [ ] Spot-check 3 rows in Excel against PDF
- [ ] One line added to `registry.py` — no other source files touched

---

## 15. The `.claude` Folder — AI Development Configuration

The `.claude` folder is **not runtime code** — it does not run when you process PDFs. It is the configuration layer that controls how Claude Code behaves when helping you develop and maintain this project. Think of it as the "rules and tools" Claude follows when writing or editing code here.

```
.claude/
├── agents/           ← Specialist AI agents (each is an expert at one task)
├── commands/         ← Slash commands you can type in Claude Code
├── hooks/            ← Code quality guards that run automatically
├── logs/             ← Audit log of every action Claude took in each session
├── settings.json     ← Permissions + hook wiring
└── settings.local.json ← Local overrides (not shared)
```

---

### 15.1 `agents/` — Specialist AI Agents

Each file defines a specialist agent that Claude spawns during the `/add-pdf-source` workflow. Each agent has a narrow, specific job:

| Agent file | What it does |
|---|---|
| `pdf-analyst.md` | Reads a sample PDF and produces a full layout analysis — page inventory, table structures, field list, proposed Excel layout. **Read-only, writes no code.** |
| `extractor-builder.md` | Takes the analyst output and generates the complete `src/pdf_to_excel/<source>/` folder with all 5 Python files. |
| `excel-writer-builder.md` | Generates the `excel_writer.py` — sheet layout, column formats, styling, freeze panes. |
| `test-builder.md` | Generates the full pytest test suite in `tests/test_<source>_extractor.py`. |
| `extractor-auditor.md` | Audits the generated code against a 20-point quality checklist (PASS/FAIL per item). **Read-only, fixes nothing.** |

These agents run in sequence during `/add-pdf-source`. You can also invoke them individually — see Section 15.2.

---

### 15.2 `commands/` — Slash Commands

Slash commands are shortcuts you type directly in Claude Code chat. They trigger a pre-defined workflow.

| Command | How to use | What it does |
|---|---|---|
| `/add-pdf-source` | Type in chat | Full 10-step onboarding workflow — analyze → build → test → audit → run |
| `/analyze-pdf` | Type in chat | Runs only the `pdf-analyst` agent on a PDF |
| `/gen-extractor` | Type in chat | Runs only the `extractor-builder` agent |
| `/gen-tests` | Type in chat | Runs only the `test-builder` agent |
| `/audit-extractor` | Type in chat | Runs only the `extractor-auditor` agent |

**When to use individual commands:** If onboarding failed halfway through (e.g. tests failed, extractor needed fixing), you can re-run just the step that needs repeating instead of starting over.

---

### 15.3 `hooks/` — Automatic Code Quality Guards

Hooks are JavaScript scripts that run **automatically every time Claude writes or edits a Python file**. They act as a safety net — catching bad patterns before they reach disk.

#### `guard-python-patterns.js` — Blocks bad code (runs before every Write/Edit)

This hook **blocks** the file write if any of these violations are found:

| Rule | Why it is enforced |
|---|---|
| No bare `except:` | Must use `except ValueError:` etc. Bare except swallows `KeyboardInterrupt` and hides bugs |
| `pdfplumber.open()` must be inside a `with` block | Bare open leaks file handles if an exception occurs |
| No hardcoded absolute paths in `src/` | Code must be portable across machines — use `pathlib.Path` |

It also **warns** (but does not block) if `print()` is used in `src/` — Claude should use `logging` instead.

#### `session-logger.js` — Audit trail (runs before and after every tool use)

Every time Claude uses a tool (Write, Edit, Bash, Grep, Agent, etc.), this logger records:
- Timestamp
- Which tool was used
- What the inputs were
- What the output was

Logs are saved to `.claude/logs/` as JSON files named `{date}_{sessionId}.json`. This gives you a complete audit trail of everything Claude did in each session.

---

### 15.4 `settings.json` — Permissions and Hook Wiring

This file controls two things:

**1. Auto-allowed commands** — Claude can run these Bash commands without asking you first:
```
python -m pytest*       pytest*
pip install*            pip show*
python -m pdf_to_excel*
git status              git diff*       git log*
```
Any other command (e.g. deleting files, pushing to git) requires your explicit approval.

**2. Hook wiring** — Connects hooks to the right events:
- `PreToolUse` on Write/Edit → runs `guard-python-patterns.js` first (blocks bad code)
- `PreToolUse` + `PostToolUse` on all tools → runs `session-logger.js` (audit trail)
- `PostToolUse` on Write → shows reminders when `extractor.py`, `excel_writer.py`, `models.py`, or `registry.py` are written

---

### 15.5 `logs/` — Session Audit Logs

One JSON file per session, named `{date}_{sessionId}.json`. Each file contains a full list of every action Claude took — what was written, what commands were run, what searches were performed. Useful for reviewing what changed in a session or debugging unexpected behaviour.

---

### 15.6 Summary — What `.claude` Does vs Runtime Code

| | `.claude/` | `src/pdf_to_excel/` |
|---|---|---|
| **When it runs** | Only during development with Claude Code | When you run `python -m pdf_to_excel` |
| **Purpose** | Controls how Claude writes and maintains code | Actually processes PDFs and produces Excel |
| **If deleted** | Claude loses its specialist agents, guards, and commands — you'd need to re-onboard manually | The PDF processing pipeline breaks entirely |
| **Touched by users** | Never — managed by Claude | Never directly — Claude manages it |

---

## 16. Known Limitations

- **Scanned/image PDFs** — `pdfplumber` extracts text only from digital PDFs. Scanned PDFs require OCR (not currently implemented).
- **Auto-detection accuracy** — works best when sources have very different structures. Two similar document types may occasionally confuse the detector.
- **Split-cell tables** — some PDFs render `$` signs and numbers in separate table cells. These require text-based parsing instead of `extract_tables()`.
- **Multi-page tables** — tables spanning multiple pages require deduplication logic per source.
