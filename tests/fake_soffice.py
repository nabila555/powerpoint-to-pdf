"""Stand-in for LibreOffice's soffice used by the tests.

Behaves like ``soffice --headless --convert-to pdf --outdir DIR FILE`` and
produces one PDF page per slide (slide titles are drawn on the pages so the
tests can verify slide order). Behaviour is selected with FAKE_SOFFICE_MODE:
ok (default) | fail | silent | hang | badpdf | flaky
"""

from __future__ import annotations

import os
import sys
import time
from pathlib import Path


def main(argv: list[str]) -> int:
    mode = os.environ.get("FAKE_SOFFICE_MODE", "ok")
    outdir = Path(argv[argv.index("--outdir") + 1])
    src = Path(argv[-1])
    assert any(a.startswith("-env:UserInstallation=file:") for a in argv), "isolated profile missing"
    assert "--headless" in argv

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
    from pptx import Presentation

    prs = Presentation(str(src))
    doc = pymupdf.open()
    for slide in prs.slides:
        page = doc.new_page(width=960, height=540)
        title = slide.shapes.title.text if slide.shapes.title is not None else ""
        page.insert_text((50, 100), title, fontsize=28)
    doc.save(target)
    print(f"convert {src} as a Impress document -> {target} using filter : impress_pdf_Export")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
