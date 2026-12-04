"""GUI tests (run headless with QT_QPA_PLATFORM=offscreen, see pytest.ini)."""

from __future__ import annotations

from pathlib import Path

import pytest
from PySide6.QtCore import QSettings

import ui.main_window as mw
from converter import PowerPointConverter


@pytest.fixture(autouse=True)
def isolated_cache(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(mw, "default_cache_dir", lambda: tmp_path / "cache")


@pytest.fixture
def settings(tmp_path: Path) -> QSettings:
    return QSettings(str(tmp_path / "settings.ini"), QSettings.Format.IniFormat)


def _wait_idle(qtbot, window, timeout=30_000) -> None:
    qtbot.waitUntil(lambda: not window.is_busy, timeout=timeout)


def test_missing_libreoffice_path(qtbot, settings, sample_pptx: Path, tmp_path: Path,
                                  monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr("converter.powerpoint_converter.find_soffice", lambda *a, **k: None)
    window = mw.MainWindow(settings=settings, converter=PowerPointConverter(work_root=tmp_path / "w"))
    qtbot.addWidget(window)
    window.show()

    assert window.banner.isVisible()
    assert window.lo_pill.property("state") == "missing"
    window.load_file(str(sample_pptx))
    assert window.info_labels["name"].text() == sample_pptx.name
    assert not window.convert_btn.isEnabled()
    assert not window.view_btn.isEnabled()
    assert "Install LibreOffice" in window.preview.view.text()
    assert not window.is_busy

    window.convert()  # no-op path must not crash or start a task
    assert not window.is_busy
    window._recheck_libreoffice()
    assert window.toast.isVisible() and "still not installed" in window.toast.title.text()


def test_full_flow_preview_and_convert(qtbot, settings, sample_pptx: Path, tmp_path: Path,
                                       fake_converter) -> None:
    window = mw.MainWindow(settings=settings, converter=fake_converter)
    qtbot.addWidget(window)
    window.show()
    assert not window.banner.isVisible()

    window.load_file(str(sample_pptx))
    assert window.is_busy  # preview started automatically
    _wait_idle(qtbot, window)
    assert window.preview.slide_count == 4
    assert window.preview.thumbs.count() == 4
    assert window.info_labels["slides"].text() == "4"
    assert window.preview.view.pixmap() is not None and not window.preview.view.pixmap().isNull()

    window.preview.next()
    window.preview.next()
    assert window.preview.current_index == 2
    assert window.preview.counter.text() == "Slide 3 / 4"
    window.preview.last()
    assert not window.preview.next_btn.isEnabled()
    window.preview.previous()
    assert window.preview.current_index == 2

    out_dir = tmp_path / "exports"
    out_dir.mkdir()
    window.output_dir_edit.setText(str(out_dir))
    window._output_dir_explicit = True
    window.output_name_edit.setText("My Deck")
    assert window.convert_btn.isEnabled()
    window.convert()
    _wait_idle(qtbot, window)

    out = out_dir / "My Deck.pdf"
    assert out.is_file()
    assert window.open_pdf_btn.isEnabled()
    assert window.toast.title.text() == "PDF created successfully"
    assert window.progress.value() == 100
    window.close()


def test_rejects_bad_file(qtbot, settings, tmp_path: Path, fake_converter) -> None:
    window = mw.MainWindow(settings=settings, converter=fake_converter)
    qtbot.addWidget(window)
    window.show()
    bad = tmp_path / "broken.pptx"
    bad.write_bytes(b"definitely not a zip")
    window.load_file(str(bad))
    assert window._source is None
    assert window.toast.isVisible() and window.toast.property("kind") == "error"


def test_theme_toggle_persists(qtbot, settings, fake_converter) -> None:
    window = mw.MainWindow(settings=settings, converter=fake_converter)
    qtbot.addWidget(window)
    window.set_theme("light")
    window.toggle_theme()
    assert settings.value("theme") == "dark"
    assert "Light mode" in window.theme_btn.text()
    window.toggle_theme()
    assert settings.value("theme") == "light"


def test_word_document_flow(qtbot, settings, sample_docx: Path, tmp_path: Path, fake_converter) -> None:
    window = mw.MainWindow(settings=settings, converter=fake_converter)
    qtbot.addWidget(window)
    window.show()
    window.load_file(str(sample_docx))
    assert window.preview.unit == "page"
    assert window.preview.title.text() == "Page preview"
    _wait_idle(qtbot, window)
    assert window.preview.slide_count == 3
    assert window.preview.counter.text() == "Page 1 / 3"
    assert "3 pages" in window.status_label.text()

    window.output_name_edit.setText("Report")
    window.convert()
    _wait_idle(qtbot, window)
    assert (sample_docx.parent / "Report.pdf").is_file()
    assert window.toast.title.text() == "PDF created successfully"

    # switching back to a presentation relabels the preview
    from make_sample import make_sample

    deck = make_sample(tmp_path / "deck.pptx", slides=2)
    window.load_file(str(deck))
    assert window.preview.unit == "slide" and window.preview.title.text() == "Slide preview"
    _wait_idle(qtbot, window)
    assert window.preview.counter.text() == "Slide 1 / 2"
    window.close()


def test_pdf_view_and_save_copy_without_libreoffice(qtbot, settings, sample_pdf: Path, tmp_path: Path,
                                                     monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr("converter.powerpoint_converter.find_soffice", lambda *a, **k: None)
    window = mw.MainWindow(settings=settings, converter=PowerPointConverter(work_root=tmp_path / "w"))
    qtbot.addWidget(window)
    window.show()
    assert window.banner.isVisible()  # LibreOffice missing...

    window.load_file(str(sample_pdf))  # ...but PDFs still open
    assert window.convert_btn.text() == "Save PDF Copy"
    assert window.output_name_edit.text() == f"{sample_pdf.stem} (copy)"
    assert window.open_pdf_btn.isEnabled()  # opens the loaded PDF itself
    _wait_idle(qtbot, window)
    assert window.preview.unit == "page"
    assert window.preview.slide_count == 5 and window.preview.thumbs.count() == 5
    assert window.preview.counter.text() == "Page 1 / 5"
    assert window.view_btn.isEnabled() and window.convert_btn.isEnabled()

    window.convert()
    _wait_idle(qtbot, window)
    copy = sample_pdf.with_name(f"{sample_pdf.stem} (copy).pdf")
    assert copy.read_bytes() == sample_pdf.read_bytes()
    assert window.toast.title.text() == "PDF copy saved"

    # Saving under the original name must be refused, never overwrite the original.
    before = sample_pdf.read_bytes()
    window.output_name_edit.setText(sample_pdf.stem)
    window.convert()
    assert not window.is_busy
    assert window.toast.property("kind") == "error"
    assert sample_pdf.read_bytes() == before

    # Loading a PowerPoint afterwards restores the normal button.
    from make_sample import make_sample

    window.load_file(str(make_sample(tmp_path / "deck.pptx", slides=2)))
    assert window.convert_btn.text() == "Convert to PDF"
    window.close()
