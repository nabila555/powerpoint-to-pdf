"""PDF inspection and page rendering with PyMuPDF.

Qt-free on purpose: pages are returned as raw RGB buffers that the UI wraps in
a ``QImage``. This keeps the module usable from worker threads and tests.
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import pymupdf as fitz  # PyMuPDF (the legacy "fitz" import name is deprecated)


class PdfError(Exception):
    """Raised when a PDF cannot be opened or rendered."""


class PasswordProtectedPdfError(PdfError):
    """Raised when a PDF needs a password to open."""


@dataclass(frozen=True)
class PdfInfo:
    path: Path
    page_count: int
    file_size: int
    title: str
    author: str
    page_width_pt: float
    page_height_pt: float

    @property
    def aspect_ratio(self) -> float:
        return self.page_width_pt / self.page_height_pt if self.page_height_pt else 16 / 9


@dataclass(frozen=True)
class RenderedPage:
    """A rendered page as tightly described RGB888 pixels."""

    index: int
    width: int
    height: int
    stride: int
    samples: bytes


def _open(path: str | os.PathLike[str]) -> "fitz.Document":
    p = Path(path)
    if not p.is_file():
        raise PdfError(f"PDF not found: {p}")
    try:
        doc = fitz.open(p)
    except Exception as exc:  # PyMuPDF raises several unrelated types
        raise PdfError(f"Could not open PDF {p.name}: {exc}") from exc
    if not doc.is_pdf:
        doc.close()
        raise PdfError(f"{p.name} is not a PDF document.")
    if doc.needs_pass:
        doc.close()
        raise PasswordProtectedPdfError(f"{p.name} is password-protected.")
    return doc


def get_pdf_info(path: str | os.PathLike[str]) -> PdfInfo:
    p = Path(path)
    doc = _open(p)
    try:
        if doc.page_count == 0:
            raise PdfError(f"{p.name} has no pages.")
        rect = doc[0].rect
        meta = doc.metadata or {}
        return PdfInfo(
            path=p,
            page_count=doc.page_count,
            file_size=p.stat().st_size,
            title=meta.get("title") or "",
            author=meta.get("author") or "",
            page_width_pt=float(rect.width),
            page_height_pt=float(rect.height),
        )
    finally:
        doc.close()


class PdfRenderer:
    """Keeps a PDF open to render many pages efficiently.

    Not thread-safe: use one instance per thread. Use as a context manager or
    call :meth:`close`.
    """

    def __init__(self, path: str | os.PathLike[str]) -> None:
        self.path = Path(path)
        self._doc: Optional[fitz.Document] = _open(self.path)

    @property
    def page_count(self) -> int:
        return self._doc.page_count if self._doc else 0

    def page_size(self, index: int) -> tuple[float, float]:
        rect = self._page(index).rect
        return float(rect.width), float(rect.height)

    def render(self, index: int, max_width: int, max_height: Optional[int] = None) -> RenderedPage:
        """Render page ``index`` to fit inside ``max_width`` x ``max_height`` pixels."""
        page = self._page(index)
        rect = page.rect
        if rect.width <= 0 or rect.height <= 0:
            raise PdfError(f"Page {index + 1} has an invalid size.")
        scale = max_width / rect.width
        if max_height:
            scale = min(scale, max_height / rect.height)
        scale = max(scale, 0.05)
        try:
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False, colorspace=fitz.csRGB)
        except Exception as exc:
            raise PdfError(f"Could not render page {index + 1}: {exc}") from exc
        return RenderedPage(index, pix.width, pix.height, pix.stride, bytes(pix.samples))

    def render_png(self, index: int, max_width: int) -> bytes:
        page = self._page(index)
        scale = max(max_width / page.rect.width, 0.05)
        return page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False).tobytes("png")

    def _page(self, index: int) -> "fitz.Page":
        if self._doc is None:
            raise PdfError("The PDF has been closed.")
        if not 0 <= index < self._doc.page_count:
            raise PdfError(f"Page {index + 1} does not exist (the PDF has {self._doc.page_count} pages).")
        return self._doc[index]

    def close(self) -> None:
        if self._doc is not None:
            self._doc.close()
            self._doc = None

    def __enter__(self) -> "PdfRenderer":
        return self

    def __exit__(self, *exc) -> None:
        self.close()

    def __del__(self) -> None:  # pragma: no cover - best effort
        try:
            self.close()
        except Exception:
            pass
