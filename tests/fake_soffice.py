"""Stand-in for LibreOffice's soffice used by the tests.

Behaves like ``soffice --headless --convert-to pdf:<filter> --outdir DIR FILE``.
For presentations it writes one PDF page per slide (with the slide title), for
.docx files one page per Word page (with the page heading), so the tests can
verify order. It also checks that the right export filter was requested.
Behaviour is selected with FAKE_SOFFICE_MODE:
ok (default) | fail | silent | hang | badpdf | flaky
"""

from __future__ import annotations

import os
import re
import sys
import time
import zipfile
from pathlib import Path

DOCUMENT_SUFFIXES = {".docx", ".doc", ".docm", ".odt", ".rtf"}


def _docx_page_titles(src: Path) -> list[str]:
    xml = zipfile.ZipFile(src).read("word/document.xml").decode("utf-8")
    pages = re.split(r"<w:pageBreakBefore/>|<w:br w:type=\"page\"/>", xml)
    titles = []
    for chunk in pages:
        m = re.search(r"<w:t[^>]*>([^<]*)</w:t>", chunk)
        if m:
            titles.append(m.group(1))
    return titles or [""]


def main(argv: list[str]) -> int:
    mode = os.environ.get("FAKE_SOFFICE_MODE", "ok")
    outdir = Path(argv[argv.index("--outdir") + 1])
    src = Path(argv[-1])
    convert_to = argv[argv.index("--convert-to") + 1]
    assert any(a.startswith("-env:UserInstallation=file:") for a in argv), "isolated profile missing"
    assert "--headless" in argv
    is_document = src.suffix.lower() in DOCUMENT_SUFFIXES
    expected = "pdf:writer_pdf_Export" if is_document else "pdf:impress_pdf_Export"
    assert convert_to == expected, f"wrong export filter {convert_to!r} for {src.suffix}"

    if mode == "hang":
        time.sleep(60)
        return 0
    if mode == "fail":
        print(f"Error: source file could not be loaded: {src}")
        return 1
    if mode == "flaky":  # first run in a job produces nothing, the retry works
        marker = outdir.parent / "flaky-marker"
        if not marker.exists():
            marker.write_text("x")
            return 0
    if mode == "silent":
        print("convert ... using filter : impress_pdf_Export")  # LibreOffice-style lie
        return 0
    target = outdir / (src.stem + ".pdf")
    if mode == "badpdf":
        target.write_text("not a pdf")
        return 0

    import pymupdf

    doc = pymupdf.open()
    if is_document:
        for title in _docx_page_titles(src):
            page = doc.new_page(width=595, height=842)  # A4 portrait
            page.insert_text((50, 100), title, fontsize=18)
    else:
        from pptx import Presentation

        for slide in Presentation(str(src)).slides:
            page = doc.new_page(width=960, height=540)
            title = slide.shapes.title.text if slide.shapes.title is not None else ""
            page.insert_text((50, 100), title, fontsize=28)
    doc.save(target)
    print(f"convert {src} -> {target} using filter : {convert_to.split(':', 1)[1]}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
