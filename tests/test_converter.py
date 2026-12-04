from __future__ import annotations

import hashlib
import shutil
import threading
from pathlib import Path

import pymupdf
import pytest

from converter import (
    ConversionCancelledError,
    ConversionFailedError,
    ConversionTimeoutError,
    CorruptedFileError,
    EncryptedFileError,
    InvalidInputError,
    LibreOfficeNotFoundError,
    OutputError,
    PowerPointConverter,
    find_soffice,
    sanitize_pdf_filename,
    unique_path,
    validate_input,
)
from converter.powerpoint_converter import SOFFICE_ENV_VAR


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


# ---------------------------------------------------------------- validation
def test_validate_accepts_real_pptx(sample_pptx: Path) -> None:
    assert validate_input(sample_pptx) == sample_pptx.resolve()


def test_validate_missing_file(tmp_path: Path) -> None:
    with pytest.raises(InvalidInputError, match="does not exist"):
        validate_input(tmp_path / "nope.pptx")


def test_validate_folder(tmp_path: Path) -> None:
    d = tmp_path / "deck.pptx"
    d.mkdir()
    with pytest.raises(InvalidInputError, match="folder"):
        validate_input(d)


def test_validate_unsupported_extension(tmp_path: Path) -> None:
    f = tmp_path / "budget.xlsx"
    f.write_bytes(b"PK\x03\x04junk")
    with pytest.raises(InvalidInputError, match="not a supported"):
        validate_input(f)


def test_validate_empty_file(tmp_path: Path) -> None:
    f = tmp_path / "empty.pptx"
    f.write_bytes(b"")
    with pytest.raises(CorruptedFileError, match="empty"):
        validate_input(f)


def test_validate_garbage(tmp_path: Path) -> None:
    f = tmp_path / "garbage.ppt"
    f.write_bytes(b"hello this is not powerpoint" * 10)
    with pytest.raises(CorruptedFileError):
        validate_input(f)


def test_validate_truncated_zip(sample_pptx: Path, tmp_path: Path) -> None:
    data = sample_pptx.read_bytes()
    f = tmp_path / "truncated.pptx"
    f.write_bytes(data[: len(data) // 3])
    with pytest.raises(CorruptedFileError, match="damaged"):
        validate_input(f)


def test_validate_zip_that_is_not_a_presentation(tmp_path: Path) -> None:
    import zipfile

    f = tmp_path / "fake.pptx"
    with zipfile.ZipFile(f, "w") as zf:
        zf.writestr("word/document.xml", "<doc/>")
    with pytest.raises(CorruptedFileError, match="not a valid PowerPoint presentation"):
        validate_input(f)


def test_validate_encrypted_ooxml(tmp_path: Path) -> None:
    f = tmp_path / "secret.pptx"
    f.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 600 + "EncryptedPackage".encode("utf-16-le"))
    with pytest.raises(EncryptedFileError):
        validate_input(f)


def test_validate_legacy_ole_ppt(tmp_path: Path) -> None:
    f = tmp_path / "old.ppt"
    f.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 1024)
    assert validate_input(f) == f.resolve()


# ------------------------------------------------------------------ helpers
@pytest.mark.parametrize(
    "raw, expected",
    [
        ("report", "report.pdf"),
        ("report.pdf", "report.pdf"),
        ("  my: deck?  ", "my_ deck_.pdf"),
        ("a/b\\c", "a_b_c.pdf"),
        ("CON", "_CON.pdf"),
        ("trailing...", "trailing.pdf"),
        ("Präsentation – 2026", "Präsentation – 2026.pdf"),
    ],
)
def test_sanitize_pdf_filename(raw: str, expected: str) -> None:
    assert sanitize_pdf_filename(raw) == expected


@pytest.mark.parametrize("raw", ["", "   ", ".pdf", "..."])
def test_sanitize_rejects_empty(raw: str) -> None:
    with pytest.raises(OutputError):
        sanitize_pdf_filename(raw)


def test_unique_path(tmp_path: Path) -> None:
    p = tmp_path / "a.pdf"
    assert unique_path(p) == p
    p.write_bytes(b"x")
    (tmp_path / "a (1).pdf").write_bytes(b"x")
    assert unique_path(p) == tmp_path / "a (2).pdf"


# -------------------------------------------------------------- discovery
def test_find_soffice_env_override(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    exe = tmp_path / "soffice.exe"
    exe.write_bytes(b"")
    monkeypatch.setenv(SOFFICE_ENV_VAR, str(exe))
    assert find_soffice() == exe.resolve()


def test_find_soffice_accepts_program_dir(tmp_path: Path) -> None:
    exe = tmp_path / "soffice.exe"
    exe.write_bytes(b"")
    import sys

    if sys.platform == "win32":
        assert find_soffice([tmp_path]) == exe.resolve()


def test_missing_libreoffice_raises_with_install_help(sample_pptx: Path, tmp_path: Path,
                                                       monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr("converter.powerpoint_converter.find_soffice", lambda *a, **k: None)
    conv = PowerPointConverter(work_root=tmp_path / "work")
    assert not conv.is_available()
    with pytest.raises(LibreOfficeNotFoundError) as info:
        conv.convert(sample_pptx, tmp_path / "out.pdf")
    assert "libreoffice.org" in str(info.value).lower()
    assert not (tmp_path / "out.pdf").exists()


# ------------------------------------------------------------- conversion
def test_convert_end_to_end_preserves_order_and_original(fake_converter, sample_pptx: Path, tmp_path: Path) -> None:
    before = _sha(sample_pptx)
    events: list[tuple[int, str]] = []
    out = tmp_path / "out dir" / "Résumé deck.pdf"
    result = fake_converter.convert(sample_pptx, out, progress=lambda p, m: events.append((p, m)))

    assert result.pdf_path == out.resolve() and out.is_file()
    assert result.page_count == 4
    with pymupdf.open(out) as doc:
        titles = [doc[i].get_text().strip().splitlines()[0] for i in range(doc.page_count)]
    assert titles[0] == "Sample Presentation"
    assert titles[1:] == [f"Slide {i}: Ordered content" for i in (2, 3, 4)]
    # original untouched, no leftovers next to it or in the work dir
    assert _sha(sample_pptx) == before
    assert sorted(p.name for p in sample_pptx.parent.iterdir()) == [sample_pptx.name]
    assert list((tmp_path / "work").iterdir()) == []
    assert [p.name for p in out.parent.iterdir()] == [out.name]
    # progress is monotonic-ish and ends at 100
    assert events[-1][0] == 100
    assert all(0 <= p <= 100 for p, _ in events)


def test_convert_adds_pdf_suffix(fake_converter, sample_pptx: Path, tmp_path: Path) -> None:
    result = fake_converter.convert(sample_pptx, tmp_path / "noext")
    assert result.pdf_path.name == "noext.pdf"


def test_convert_refuses_to_overwrite_without_flag(fake_converter, sample_pptx: Path, tmp_path: Path) -> None:
    out = tmp_path / "out.pdf"
    out.write_bytes(b"keep me")
    with pytest.raises(OutputError, match="already exists"):
        fake_converter.convert(sample_pptx, out)
    assert out.read_bytes() == b"keep me"
    fake_converter.convert(sample_pptx, out, overwrite=True)
    assert out.read_bytes().startswith(b"%PDF")


@pytest.mark.parametrize("mode, error", [("fail", ConversionFailedError), ("silent", ConversionFailedError),
                                         ("badpdf", ConversionFailedError)])
def test_conversion_failures(fake_converter, sample_pptx: Path, tmp_path: Path,
                             monkeypatch: pytest.MonkeyPatch, mode: str, error: type) -> None:
    monkeypatch.setenv("FAKE_SOFFICE_MODE", mode)
    out = tmp_path / "out.pdf"
    with pytest.raises(error):
        fake_converter.convert(sample_pptx, out)
    assert not out.exists()
    assert list((tmp_path / "work").iterdir()) == []


def test_first_run_without_output_is_retried(fake_converter, sample_pptx: Path, tmp_path: Path,
                                             monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("FAKE_SOFFICE_MODE", "flaky")
    result = fake_converter.convert(sample_pptx, tmp_path / "out.pdf")
    assert result.page_count == 4
    assert list((tmp_path / "work").iterdir()) == []


def test_conversion_timeout(sample_pptx: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from conftest import FakeConverter

    monkeypatch.setenv("FAKE_SOFFICE_MODE", "hang")
    conv = FakeConverter(work_root=tmp_path / "work", timeout=1.5)
    with pytest.raises(ConversionTimeoutError):
        conv.convert(sample_pptx, tmp_path / "out.pdf")
    assert not (tmp_path / "out.pdf").exists()


def test_conversion_cancel(fake_converter, sample_pptx: Path, tmp_path: Path,
                           monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("FAKE_SOFFICE_MODE", "hang")
    cancel = threading.Event()
    threading.Timer(0.8, cancel.set).start()
    with pytest.raises(ConversionCancelledError):
        fake_converter.convert(sample_pptx, tmp_path / "out.pdf", cancel_event=cancel)
    assert not (tmp_path / "out.pdf").exists()


def test_unwritable_output_folder(fake_converter, sample_pptx: Path, tmp_path: Path) -> None:
    blocker = tmp_path / "file-not-folder"
    blocker.write_text("x")
    with pytest.raises(OutputError):
        fake_converter.convert(sample_pptx, blocker / "out.pdf")


def test_convert_to_temp_and_reuse(fake_converter, sample_pptx: Path, tmp_path: Path,
                                   monkeypatch: pytest.MonkeyPatch) -> None:
    preview = fake_converter.convert_to_temp_pdf(sample_pptx, tmp_path / "preview")
    assert preview.is_file()
    # With reuse_pdf, LibreOffice must not run at all (fail mode would raise).
    monkeypatch.setenv("FAKE_SOFFICE_MODE", "fail")
    result = fake_converter.convert(sample_pptx, tmp_path / "final.pdf", reuse_pdf=preview)
    assert result.page_count == 4
    assert preview.is_file()


def test_source_locked_copy_is_isolated(fake_converter, sample_pptx: Path, tmp_path: Path) -> None:
    """The converter works on a copy, so a read-only original is fine."""
    import os
    import stat

    os.chmod(sample_pptx, stat.S_IREAD)
    try:
        result = fake_converter.convert(sample_pptx, tmp_path / "ro.pdf")
        assert result.page_count == 4
    finally:
        os.chmod(sample_pptx, stat.S_IWRITE | stat.S_IREAD)
    shutil.rmtree(tmp_path / "work", ignore_errors=True)


# ------------------------------------------------------------ Word documents
def test_document_kind() -> None:
    from converter import document_kind

    assert document_kind("a.DOCX") == "document"
    assert document_kind("a.doc") == "document"
    assert document_kind("a.rtf") == "document"
    assert document_kind("a.pptx") == "presentation"
    assert document_kind("a.PPS") == "presentation"


def test_validate_accepts_real_docx(sample_docx: Path) -> None:
    assert validate_input(sample_docx) == sample_docx.resolve()


def test_validate_docx_without_word_part(tmp_path: Path) -> None:
    import zipfile

    f = tmp_path / "fake.docx"
    with zipfile.ZipFile(f, "w") as zf:
        zf.writestr("xl/workbook.xml", "<wb/>")
    with pytest.raises(CorruptedFileError, match="not a valid Word document"):
        validate_input(f)


def test_validate_pptx_renamed_to_docx(sample_pptx: Path, tmp_path: Path) -> None:
    f = tmp_path / "renamed.docx"
    f.write_bytes(sample_pptx.read_bytes())
    with pytest.raises(CorruptedFileError, match="Word document"):
        validate_input(f)


def test_validate_legacy_doc_and_rtf(tmp_path: Path) -> None:
    doc = tmp_path / "old.doc"
    doc.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 1024)
    rtf = tmp_path / "note.rtf"
    rtf.write_text(r"{\rtf1\ansi Hello}")
    rtf_as_doc = tmp_path / "saved-as-rtf.doc"
    rtf_as_doc.write_text(r"{\rtf1\ansi Hello}")
    for f in (doc, rtf, rtf_as_doc):
        assert validate_input(f) == f.resolve()


def test_validate_rtf_disguised_as_pptx(tmp_path: Path) -> None:
    f = tmp_path / "text.pptx"
    f.write_text(r"{\rtf1\ansi Hello}")
    with pytest.raises(CorruptedFileError):
        validate_input(f)


def test_validate_encrypted_docx(tmp_path: Path) -> None:
    f = tmp_path / "secret.docx"
    f.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 600 + "EncryptedPackage".encode("utf-16-le"))
    with pytest.raises(EncryptedFileError):
        validate_input(f)


def test_convert_docx_end_to_end_uses_writer_and_keeps_order(fake_converter, sample_docx: Path,
                                                              tmp_path: Path) -> None:
    before = _sha(sample_docx)
    out = tmp_path / "out" / "report.pdf"
    result = fake_converter.convert(sample_docx, out)  # fake_soffice asserts writer_pdf_Export
    assert result.page_count == 3
    with pymupdf.open(out) as doc:
        titles = [doc[i].get_text().strip().splitlines()[0] for i in range(doc.page_count)]
        assert doc[0].rect.height > doc[0].rect.width  # portrait pages
    assert titles == [f"Page {i}: Sample Word document" for i in (1, 2, 3)]
    assert _sha(sample_docx) == before
    assert list((tmp_path / "work").iterdir()) == []


# ---------------------------------------------------------------- PDF input
def test_pdf_kind_and_validation(sample_pdf: Path) -> None:
    from converter import document_kind

    assert document_kind(sample_pdf) == "pdf"
    assert validate_input(sample_pdf) == sample_pdf.resolve()


def test_damaged_pdf(tmp_path: Path) -> None:
    f = tmp_path / "broken.pdf"
    f.write_bytes(b"%PDF-1.7\nthis is not really a pdf")
    with pytest.raises(CorruptedFileError):
        validate_input(f)
    g = tmp_path / "text.pdf"
    g.write_text("hello")
    with pytest.raises(CorruptedFileError, match="not a valid PDF"):
        validate_input(g)


def test_password_protected_pdf(tmp_path: Path) -> None:
    doc = pymupdf.open()
    doc.new_page()
    f = tmp_path / "locked.pdf"
    doc.save(f, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="user", owner_pw="owner")
    with pytest.raises(EncryptedFileError):
        validate_input(f)


def test_pdf_copy_never_runs_libreoffice(sample_pdf: Path, tmp_path: Path,
                                         monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr("converter.powerpoint_converter.find_soffice", lambda *a, **k: None)
    conv = PowerPointConverter(work_root=tmp_path / "work")
    assert not conv.is_available()
    before = _sha(sample_pdf)
    preview = conv.convert_to_temp_pdf(sample_pdf, tmp_path / "preview")
    assert preview.read_bytes() == sample_pdf.read_bytes()
    result = conv.convert(sample_pdf, tmp_path / "out" / "renamed.pdf")
    assert result.page_count == 5
    assert result.pdf_path.read_bytes() == sample_pdf.read_bytes()
    assert _sha(sample_pdf) == before


def test_pdf_copy_refuses_to_replace_original(sample_pdf: Path, tmp_path: Path) -> None:
    conv = PowerPointConverter(work_root=tmp_path / "work")
    before = _sha(sample_pdf)
    with pytest.raises(OutputError, match="same as the original"):
        conv.convert(sample_pdf, sample_pdf, overwrite=True)
    assert _sha(sample_pdf) == before
