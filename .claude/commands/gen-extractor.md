Run the `extractor-builder` and `excel-writer-builder` agents for an existing analysis.

Inputs from user (ask if missing):
- `sourceId` (must not collide with existing keys in `src/pdf_to_excel/registry.py`)
- The `pdf-analyst` Markdown output (paste, or path to file)
- Path to the sample PDF

Steps:
1. Invoke `extractor-builder` with the analysis. It generates the extractor module and patches `registry.py`.
2. Invoke `excel-writer-builder` with the proposed Excel layout from the analysis.
3. Run a syntax check:
   ```
   python -c "import ast, pathlib; [ast.parse(p.read_text()) for p in pathlib.Path('src/pdf_to_excel/<sourceId>').rglob('*.py')]"
   ```

Does NOT generate tests — use `/gen-tests` for that.

$ARGUMENTS
