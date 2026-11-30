from __future__ import annotations

from pathlib import Path

import pymupdf
import pytest

from converter import PdfError, PdfRenderer, get_pdf_info


@pytest.fixture
def pdf(tmp_path: Path) -> Path:
    doc = pymupdf.open()
    for i in range(3):
        page = doc.new_page(width=960, height=540)
        page.insert_text((50, 100), f"Page {i + 1}", fontsize=30)
    doc.set_metadata({"title": "Deck", "author": "Tester"})
    path = tmp_path / "deck.pdf"
    doc.save(path)
    return path


def test_info(pdf: Path) -> None:
    info = get_pdf_info(pdf)
    assert info.page_count == 3
    assert info.title == "Deck" and info.author == "Tester"
    assert info.aspect_ratio == pytest.approx(16 / 9)
    assert info.file_size == pdf.stat().st_size


def test_render_fits_box(pdf: Path) -> None:
    with PdfRenderer(pdf) as r:
        page = r.render(1, 320, 320)
        assert page.width == 320 and page.height == 180
        assert len(page.samples) == page.stride * page.height
        assert r.render_png(0, 100).startswith(b"\x89PNG")
        with pytest.raises(PdfError):
            r.render(3, 100)


def test_closed_renderer(pdf: Path) -> None:
    r = PdfRenderer(pdf)
    r.close()
    with pytest.raises(PdfError):
        r.render(0, 100)


def test_invalid_pdf(tmp_path: Path) -> None:
    bad = tmp_path / "bad.pdf"
    bad.write_text("nope")
    with pytest.raises(PdfError):
        get_pdf_info(bad)
    with pytest.raises(PdfError):
        get_pdf_info(tmp_path / "missing.pdf")
