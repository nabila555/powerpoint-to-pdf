from __future__ import annotations

import os
import sys
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")  # headless GUI tests

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))

from converter import PowerPointConverter  # noqa: E402
from make_sample import make_sample  # noqa: E402

FAKE_SOFFICE = Path(__file__).resolve().parent / "fake_soffice.py"


class FakeConverter(PowerPointConverter):
    """Runs tests/fake_soffice.py instead of LibreOffice."""

    def __init__(self, **kwargs) -> None:
        super().__init__(soffice_path=FAKE_SOFFICE, **kwargs)

    def _base_command(self, soffice: Path) -> list[str]:
        return [sys.executable, str(FAKE_SOFFICE)]


@pytest.fixture
def sample_pptx(tmp_path: Path) -> Path:
    return make_sample(tmp_path / "in" / "Quarterly Review – ünïcode.pptx", slides=4)


@pytest.fixture
def fake_converter(tmp_path: Path) -> FakeConverter:
    return FakeConverter(work_root=tmp_path / "work", timeout=20)


@pytest.fixture
def sample_docx(tmp_path: Path) -> Path:
    from make_sample import make_sample_docx

    return make_sample_docx(tmp_path / "in" / "Annual Report – ünïcode.docx", pages=3)


@pytest.fixture
def sample_pdf(tmp_path: Path) -> Path:
    import pymupdf

    doc = pymupdf.open()
    for i in range(1, 6):
        page = doc.new_page(width=595, height=842)
        page.insert_text((50, 100), f"PDF page {i}", fontsize=24)
    path = tmp_path / "in" / "Handout – ünïcode.pdf"
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    return path
