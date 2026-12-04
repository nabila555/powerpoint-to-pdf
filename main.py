"""PowerPoint to PDF Converter (PowerPoint and Word files) - entry point.

Usage:
    python main.py                      # start the desktop app
    python main.py deck.pptx            # start the app with a file loaded (.pptx/.ppt/.docx/.doc ...)
    python main.py --convert report.docx [-o out.pdf] [--overwrite]   # convert without a window
    python main.py --check              # report whether LibreOffice was found
"""

from __future__ import annotations

import argparse
import logging
import os
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path

from converter import (
    LIBREOFFICE_INSTALL_HELP,
    ConverterError,
    PowerPointConverter,
    __version__,
    default_cache_dir,
    find_soffice,
)

APP_ID = "OpenSource.PowerPointToPDF.Desktop.1"


def setup_logging(verbose: bool = False) -> Path:
    log_dir = default_cache_dir() / "logs"
    handlers: list[logging.Handler] = []
    log_file = log_dir / "app.log"
    try:
        log_dir.mkdir(parents=True, exist_ok=True)
        handlers.append(RotatingFileHandler(log_file, maxBytes=1_000_000, backupCount=3, encoding="utf-8"))
    except OSError:
        pass
    if sys.stderr is not None and getattr(sys.stderr, "name", "") != os.devnull:
        handlers.append(logging.StreamHandler())
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="%(asctime)s %(levelname)-7s %(name)s: %(message)s",
        handlers=handlers,
        force=True,
    )
    return log_file


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(prog="PowerPointToPDF", description="Convert PowerPoint and Word files to PDF (PDF files are copied).")
    parser.add_argument("file", nargs="?", help="PowerPoint, Word or PDF file to open (GUI) or convert (--convert)")
    parser.add_argument("--convert", action="store_true", help="convert FILE without opening a window")
    parser.add_argument("-o", "--output", help="output PDF path (default: next to the original file)")
    parser.add_argument("--overwrite", action="store_true", help="replace an existing output PDF")
    parser.add_argument("--timeout", type=float, default=300, help="conversion timeout in seconds (default 300)")
    parser.add_argument("--check", action="store_true", help="check whether LibreOffice is installed")
    parser.add_argument("-v", "--verbose", action="store_true", help="verbose logging")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser.parse_args(argv)


def run_cli(args: argparse.Namespace) -> int:
    if args.check:
        path = find_soffice()
        if path:
            print(f"LibreOffice found: {path}")
            return 0
        print(LIBREOFFICE_INSTALL_HELP, file=sys.stderr)
        return 2

    if not args.file:
        print("error: --convert needs a PowerPoint or Word file", file=sys.stderr)
        return 2
    src = Path(args.file)
    out = Path(args.output) if args.output else src.with_suffix(".pdf")

    def progress(pct: int, msg: str) -> None:
        print(f"\r[{pct:3d}%] {msg:<60}", end="", flush=True)

    try:
        result = PowerPointConverter(timeout=args.timeout).convert(
            src, out, overwrite=args.overwrite, progress=progress
        )
    except ConverterError as exc:
        print(f"\n{exc.title}: {exc}", file=sys.stderr)
        if exc.details:
            print(exc.details, file=sys.stderr)
        return 1
    print(f"\nSaved {result.pdf_path} ({result.page_count} pages, {result.duration_seconds:.1f} s)")
    return 0


def run_gui(args: argparse.Namespace) -> int:
    if sys.platform == "win32":
        try:  # own taskbar icon/grouping instead of python.exe's
            import ctypes

            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
        except (AttributeError, OSError):
            pass

    from PySide6.QtCore import QTimer
    from PySide6.QtWidgets import QApplication, QMessageBox

    from ui import APP_NAME, MainWindow
    from ui.resources import app_icon

    app = QApplication(sys.argv[:1])
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(__version__)
    app.setOrganizationName("PowerPointToPDF")
    app.setStyle("Fusion")
    app.setWindowIcon(app_icon())

    def excepthook(exc_type, exc, tb) -> None:
        logging.getLogger("main").critical("Unhandled exception", exc_info=(exc_type, exc, tb))
        QMessageBox.critical(None, "Unexpected error",
                             f"An unexpected error occurred:\n\n{exc}\n\nDetails were written to the log file.")

    sys.excepthook = excepthook

    window = MainWindow()
    window.show()
    if args.file:
        QTimer.singleShot(0, lambda: window.load_file(args.file))
    return app.exec()


def main(argv: list[str] | None = None) -> int:
    # A windowed (--noconsole) build has no stdout/stderr; give print() somewhere to go.
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    for stream in (sys.stdout, sys.stderr):  # legacy consoles (cp1252) can't print every character
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    args = parse_args(sys.argv[1:] if argv is None else argv)
    log_file = setup_logging(args.verbose)
    logging.getLogger("main").info("PowerPoint to PDF Converter %s starting (log: %s)", __version__, log_file)
    if args.convert or args.check:
        return run_cli(args)
    return run_gui(args)


if __name__ == "__main__":
    sys.exit(main())
