Run the full end-to-end onboarding workflow for a new PDF source.

Guide the user through every step in order. Do not skip any step. Do not proceed to the next step until the current one passes.

1. **Gather inputs** from the user:
   - `sourceId` (snake_case, e.g. `acme_invoices`)
   - Absolute path to a sample PDF
   - Display name / domain context (e.g. "ACME monthly vendor invoices")
   - Desired Excel layout hint (optional)

2. **Validate inputs**:
   - `sourceId` matches `^[a-z][a-z0-9_]*$`
   - `sourceId` not already a key in `src/pdf_to_excel/registry.py`
   - PDF file exists and is readable
   - Copy the sample PDF to `tests/fixtures/<sourceId>.pdf`

3. **Run the `pdf-analyst` agent** with the sample PDF.
   Present its Markdown output to the user. **Wait for explicit user confirmation** before continuing.
   If the analyst reports the PDF is scanned/image-only, STOP and ask the user whether to add OCR.

4. **Run the `extractor-builder` agent** with the analyst output.
   It generates `src/pdf_to_excel/<sourceId>/` and patches `registry.py`.

5. **Run the `excel-writer-builder` agent** with the proposed Excel layout.
   It generates `src/pdf_to_excel/<sourceId>/excel_writer.py`.

6. **Run the `test-builder` agent**.
   It generates `tests/test_<sourceId>_extractor.py`.

7. **Run the `extractor-auditor` agent** and fix every FAIL before proceeding.

8. **Run the tests**:
   ```
   pytest tests/test_<sourceId>_extractor.py -v
   ```

9. **Run the CLI end-to-end** against the fixture:
   ```
   python -m pdf_to_excel <sourceId> tests/fixtures/<sourceId>.pdf out.xlsx
   ```
   Confirm `out.xlsx` is produced.

10. **Present the manual-verification checklist**:
    - Open `out.xlsx` in Excel
    - Spot-check 3 random rows against the source PDF
    - Confirm header styling, column widths, freeze panes look right
    - Confirm number/date/currency formats render correctly

$ARGUMENTS
