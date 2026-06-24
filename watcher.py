"""File watcher — monitors input/ for new PDFs and processes them automatically.

Usage:
    python watcher.py

Drop any PDF into input/ and it will be:
  1. Auto-detected against all registered extractors
  2. Converted to .xlsx in out/
  3. Moved to input/archive/

Press Ctrl+C to stop.
"""

from __future__ import annotations

import logging
import time
from pathlib import Path

from watchdog.events import FileCreatedEvent, FileMovedEvent, FileSystemEventHandler
from watchdog.observers import Observer

from src.pdf_to_excel.__main__ import (
    DEFAULT_INPUT_DIR,
    DEFAULT_OUTPUT_DIR,
    _detect_source,
    _process_one,
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s - %(message)s",
)
log = logging.getLogger("watcher")

ARCHIVE_DIR = DEFAULT_INPUT_DIR / "archive"


def _handle_pdf(pdf_path: Path) -> None:
    if not pdf_path.is_file():
        return
    log.info("New PDF detected: %s", pdf_path.name)

    source_id = _detect_source(pdf_path)
    if source_id is None:
        log.error("Could not detect source for %s — leaving in input/", pdf_path.name)
        return

    xlsx_path = DEFAULT_OUTPUT_DIR / f"{pdf_path.stem}_output.xlsx"
    DEFAULT_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    if _process_one(source_id, pdf_path, xlsx_path):
        ARCHIVE_DIR.mkdir(exist_ok=True)
        dest = ARCHIVE_DIR / f"{pdf_path.stem}_Archive{pdf_path.suffix}"
        pdf_path.rename(dest)
        log.info("Done → %s  (archived %s)", xlsx_path.name, pdf_path.name)
    else:
        log.error("Processing failed — %s left in input/", pdf_path.name)


class _PDFHandler(FileSystemEventHandler):
    def on_created(self, event: FileCreatedEvent) -> None:
        path = Path(event.src_path)
        # Ignore files inside archive/ subfolder
        if path.suffix.lower() == ".pdf" and path.parent == DEFAULT_INPUT_DIR:
            # Brief pause — let the file finish copying before reading
            time.sleep(1)
            _handle_pdf(path)

    def on_moved(self, event: FileMovedEvent) -> None:
        path = Path(event.dest_path)
        if path.suffix.lower() == ".pdf" and path.parent == DEFAULT_INPUT_DIR:
            time.sleep(1)
            _handle_pdf(path)


if __name__ == "__main__":
    DEFAULT_INPUT_DIR.mkdir(exist_ok=True)
    log.info("Watching %s  (Ctrl+C to stop)", DEFAULT_INPUT_DIR)

    observer = Observer()
    observer.schedule(_PDFHandler(), str(DEFAULT_INPUT_DIR), recursive=False)
    observer.start()
    try:
        while True:
            time.sleep(2)
    except KeyboardInterrupt:
        observer.stop()
    observer.join()
    log.info("Watcher stopped.")
