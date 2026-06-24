Run the `test-builder` agent for an existing extractor.

Inputs from user (ask if missing):
- `sourceId` (must exist in `src/pdf_to_excel/registry.py`)
- Path to the sample PDF (will be copied to `tests/fixtures/<sourceId>.pdf` if not already there)

Steps:
1. Verify the extractor exists at `src/pdf_to_excel/<sourceId>/extractor.py`.
2. Copy the sample PDF to `tests/fixtures/<sourceId>.pdf` if missing.
3. Invoke `test-builder`. It generates `tests/test_<sourceId>_extractor.py`.
4. Run the suite:
   ```
   pytest tests/test_<sourceId>_extractor.py -v
   ```
5. Report pass/fail. Do NOT modify the extractor to make tests pass — escalate to the user.

$ARGUMENTS
