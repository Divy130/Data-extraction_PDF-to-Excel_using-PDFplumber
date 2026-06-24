Run the `extractor-auditor` agent against a generated source module.

Inputs from user (ask if missing):
- `sourceId` (must exist in `src/pdf_to_excel/registry.py`)

Invoke `extractor-auditor` with that `sourceId`. Present the PASS/FAIL report.

If there are FAILs, ask the user whether to fix them now (you may then write code) or leave the report for manual review.

$ARGUMENTS
