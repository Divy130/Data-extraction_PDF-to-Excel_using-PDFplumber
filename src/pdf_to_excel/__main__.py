"""CLI entry point.

Three ways to call it:

  1. Batch (auto-detect):  python -m pdf_to_excel
     Scans `input/` for *.pdf (ignores input/archive/), auto-detects the
     source extractor for each file, writes .xlsx into `out/`, then moves
     the PDF to `input/archive/`.

  2. Single file:          python -m pdf_to_excel <pdf_path>
     Auto-detects source. Writes <pdf_stem>.xlsx into `out/`.

  3. Explicit:             python -m pdf_to_excel <source_id> <pdf_path> <xlsx_path>
     Pick a specific registered source and output path.
"""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path

from .registry import REGISTRY

log = logging.getLogger("pdf_to_excel")

PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_INPUT_DIR = PROJECT_ROOT / "input"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "out"


def _detect_source(pdf_path: Path) -> str | None:
    """Try every registered extractor; return the source_id that yields the most rows.

    Returns None if no extractor produces any data.
    """
    best_id: str | None = None
    best_count = 0
    for source_id, (extractor_cls, _) in REGISTRY.items():
        try:
            data = extractor_cls().extract(pdf_path)
            count = sum(
                len(rows) for key, rows in data.sheets.items() if key != "_meta"
            )
            log.debug("  %s → %d rows", source_id, count)
            if count > best_count:
                best_count = count
                best_id = source_id
        except Exception as exc:
            log.debug("  %s raised %s — skipping", source_id, exc)
    if best_id:
        log.info("Auto-detected source_id %r (%d rows) for %s", best_id, best_count, pdf_path.name)
    else:
        log.warning("Could not detect source for %s — no extractor produced rows", pdf_path.name)
    return best_id


def _process_one(source_id: str, pdf_path: Path, xlsx_path: Path) -> bool:
    if source_id not in REGISTRY:
        log.error(
            "Unknown source_id %r. Registered: %s",
            source_id,
            sorted(REGISTRY.keys()) or "(none)",
        )
        return False
    if not pdf_path.is_file():
        log.error("PDF not found: %s", pdf_path)
        return False

    extractor_cls, writer_cls = REGISTRY[source_id]
    log.info("Extracting %s with %s", pdf_path.name, extractor_cls.__name__)
    data = extractor_cls().extract(pdf_path)

    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    writer_cls().write(data, xlsx_path)
    log.info("  → wrote %s", xlsx_path)
    return True


def _batch(input_dir: Path, output_dir: Path) -> int:
    if not input_dir.is_dir():
        log.error("Input folder not found: %s", input_dir)
        log.error("Create it and drop your PDFs there, then re-run.")
        return 2

    archive_dir = input_dir / "archive"
    # glob only the top-level input/ folder — archive/ subfolder is excluded
    pdfs = sorted(input_dir.glob("*.pdf"))
    if not pdfs:
        log.warning("No .pdf files found in %s", input_dir)
        return 0

    log.info("Found %d PDF(s) in %s", len(pdfs), input_dir)
    archive_dir.mkdir(exist_ok=True)

    successes = 0
    failures = 0
    for pdf in pdfs:
        source_id = _detect_source(pdf)
        if source_id is None:
            log.error("Skipping %s — could not detect source extractor", pdf.name)
            failures += 1
            continue
        xlsx = output_dir / f"{pdf.stem}_output.xlsx"
        if _process_one(source_id, pdf, xlsx):
            dest = archive_dir / f"{pdf.stem}_Archive{pdf.suffix}"
            pdf.rename(dest)
            log.info("  → archived %s", pdf.name)
            successes += 1
        else:
            failures += 1

    log.info("Done. Success: %d, Failed: %d", successes, failures)
    return 0 if failures == 0 else 1


def main(argv: list[str] | None = None) -> int:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s - %(message)s",
    )

    parser = argparse.ArgumentParser(
        prog="python -m pdf_to_excel",
        description="Extract PDFs into Excel workbooks.",
    )
    parser.add_argument(
        "positional",
        nargs="*",
        help="Optional. Either: (a) nothing — batch mode; (b) <pdf_path>; "
             "(c) <source_id> <pdf_path> <xlsx_path>.",
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=DEFAULT_INPUT_DIR,
        help=f"Folder to scan in batch mode (default: {DEFAULT_INPUT_DIR}).",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help=f"Where to write .xlsx files (default: {DEFAULT_OUTPUT_DIR}).",
    )
    args = parser.parse_args(argv)

    n = len(args.positional)

    if n == 0:
        return _batch(args.input_dir, args.output_dir)

    if n == 1:
        pdf_path = Path(args.positional[0]).resolve()
        source_id = _detect_source(pdf_path)
        if source_id is None:
            log.error("Could not detect source for %s", pdf_path)
            return 2
        xlsx_path = args.output_dir / f"{pdf_path.stem}_output.xlsx"
        ok = _process_one(source_id, pdf_path, xlsx_path)
        if ok and pdf_path.parent.resolve() == DEFAULT_INPUT_DIR.resolve():
            archive_dir = DEFAULT_INPUT_DIR / "archive"
            archive_dir.mkdir(exist_ok=True)
            pdf_path.rename(archive_dir / f"{pdf_path.stem}_Archive{pdf_path.suffix}")
            log.info("  → archived %s", pdf_path.name)
        return 0 if ok else 2

    if n == 3:
        source_id, pdf_str, xlsx_str = args.positional
        return 0 if _process_one(source_id, Path(pdf_str), Path(xlsx_str)) else 2

    parser.error("Expected 0, 1, or 3 positional arguments.")
    return 2


if __name__ == "__main__":
    sys.exit(main())
