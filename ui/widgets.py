"""Reusable widgets: drop zone, toast notifications and the slide/page preview panel."""

from __future__ import annotations

from collections import OrderedDict
from pathlib import Path
from typing import Callable, Optional

from PySide6.QtCore import (
    QEasingCurve, QMimeData, QPropertyAnimation, QSize, Qt, QTimer, Signal,
)
from PySide6.QtGui import QImage, QIcon, QPixmap
from PySide6.QtWidgets import (
    QFrame, QGraphicsOpacityEffect, QHBoxLayout, QLabel, QListView, QListWidget,
    QListWidgetItem, QPushButton, QSizePolicy, QVBoxLayout, QWidget,
)

from converter import PdfError, PdfRenderer, RenderedPage, is_supported_file

DROP_TITLE = "Drag & drop a PowerPoint, Word or PDF file here"
DROP_HINT = "or click to browse  \u2022  .pptx, .ppt, .docx, .doc, .pdf and more"


def repolish(widget: QWidget) -> None:
    """Re-apply the style sheet after a dynamic property changed."""
    widget.style().unpolish(widget)
    widget.style().polish(widget)
    widget.update()


def split_dropped_files(mime: QMimeData) -> tuple[list[str], list[str]]:
    """Return (supported file paths, other local paths) from a drag."""
    good, bad = [], []
    if mime.hasUrls():
        for url in mime.urls():
            if not url.isLocalFile():
                continue
            path = url.toLocalFile()
            (good if is_supported_file(path) and Path(path).is_file() else bad).append(path)
    return good, bad


def image_from_rendered(page: RenderedPage) -> QImage:
    img = QImage(page.samples, page.width, page.height, page.stride, QImage.Format.Format_RGB888)
    return img.copy()  # detach from the Python bytes buffer


# --------------------------------------------------------------------------- #
class DropZone(QFrame):
    """Large drag-and-drop target that is also clickable."""

    fileDropped = Signal(str)
    filesRejected = Signal(list)
    browseRequested = Signal()

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setObjectName("DropZone")
        self.setAcceptDrops(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setMinimumHeight(150)
        self.setToolTip("Drop a PowerPoint (.pptx, .ppt), Word (.docx, .doc) or PDF file here, or click to browse")
        self.setProperty("dragActive", False)
        self.setProperty("dragInvalid", False)

        self.icon = QLabel("⇣", objectName="DropIcon", alignment=Qt.AlignmentFlag.AlignCenter)
        self.title = QLabel(DROP_TITLE, objectName="DropTitle",
                            alignment=Qt.AlignmentFlag.AlignCenter)
        self.title.setWordWrap(True)
        self.hint = QLabel(DROP_HINT, objectName="DropHint",
                           alignment=Qt.AlignmentFlag.AlignCenter)
        self.hint.setWordWrap(True)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.addStretch(1)
        lay.addWidget(self.icon)
        lay.addWidget(self.title)
        lay.addWidget(self.hint)
        lay.addStretch(1)

    def set_file(self, name: Optional[str], details: str = "") -> None:
        if name:
            self.icon.setText("✔")
            self.title.setText(name)
            self.hint.setText((details + "  •  " if details else "") + "Drop or click to choose another file")
        else:
            self.icon.setText("⇣")
            self.title.setText(DROP_TITLE)
            self.hint.setText(DROP_HINT)

    def _set_state(self, active: bool, invalid: bool) -> None:
        self.setProperty("dragActive", active)
        self.setProperty("dragInvalid", invalid)
        repolish(self)

    def mouseReleaseEvent(self, event) -> None:  # noqa: N802 (Qt naming)
        if event.button() == Qt.MouseButton.LeftButton and self.isEnabled():
            self.browseRequested.emit()
        super().mouseReleaseEvent(event)

    def dragEnterEvent(self, event) -> None:  # noqa: N802
        good, bad = split_dropped_files(event.mimeData())
        if good or bad:
            event.acceptProposedAction()
            self._set_state(bool(good), not good)
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:  # noqa: N802
        self._set_state(False, False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event) -> None:  # noqa: N802
        self._set_state(False, False)
        good, bad = split_dropped_files(event.mimeData())
        event.acceptProposedAction()
        if good:
            self.fileDropped.emit(good[0])
        elif bad:
            self.filesRejected.emit(bad)


# --------------------------------------------------------------------------- #
class Toast(QFrame):
    """Non-blocking notification shown in the bottom-right corner of its parent."""

    ICONS = {"success": "✔", "error": "✖", "info": "ℹ"}

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.setObjectName("Toast")
        self.setProperty("kind", "info")
        self.setFixedWidth(400)
        self._action: Optional[Callable[[], None]] = None

        self.icon = QLabel(objectName="ToastIcon")
        self.icon.setFixedWidth(26)
        self.icon.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignHCenter)
        self.title = QLabel(objectName="ToastTitle")
        self.title.setWordWrap(True)
        self.message = QLabel()
        self.message.setWordWrap(True)
        self.message.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.action_btn = QPushButton()
        self.action_btn.clicked.connect(self._run_action)
        close = QPushButton("✕", objectName="Subtle")
        close.setFixedSize(28, 28)
        close.setToolTip("Dismiss")
        close.clicked.connect(self.dismiss)

        text = QVBoxLayout()
        text.setSpacing(4)
        text.addWidget(self.title)
        text.addWidget(self.message)
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(self.action_btn)
        text.addLayout(row)

        lay = QHBoxLayout(self)
        lay.setContentsMargins(14, 12, 8, 12)
        lay.addWidget(self.icon)
        lay.addLayout(text, 1)
        lay.addWidget(close, 0, Qt.AlignmentFlag.AlignTop)

        self._opacity = QGraphicsOpacityEffect(self)
        self.setGraphicsEffect(self._opacity)
        self._anim = QPropertyAnimation(self._opacity, b"opacity", self)
        self._anim.setDuration(180)
        self._anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._anim.finished.connect(self._on_anim_finished)
        self._timer = QTimer(self, singleShot=True)
        self._timer.timeout.connect(self.dismiss)
        self.hide()

    def show_message(self, kind: str, title: str, message: str = "", timeout_ms: int = 6000,
                     action: Optional[tuple[str, Callable[[], None]]] = None) -> None:
        self.setProperty("kind", kind)
        self.icon.setText(self.ICONS.get(kind, ""))
        self.title.setText(title)
        self.message.setText(message)
        self.message.setVisible(bool(message))
        if action:
            self.action_btn.setText(action[0])
            self._action = action[1]
            self.action_btn.show()
        else:
            self._action = None
            self.action_btn.hide()
        repolish(self)
        for child in self.findChildren(QLabel):
            repolish(child)
        was_visible = self.isVisible()
        self.adjustSize()
        self.reposition()
        self.raise_()
        self.show()
        self._anim.stop()
        self._anim.setStartValue(self._opacity.opacity() if was_visible else 0.0)
        self._anim.setEndValue(1.0)
        self._anim.start()
        self._timer.stop()
        if timeout_ms > 0:
            self._timer.start(timeout_ms)

    def dismiss(self) -> None:
        self._timer.stop()
        self._anim.stop()
        self._anim.setStartValue(self._opacity.opacity())
        self._anim.setEndValue(0.0)
        self._anim.start()

    def _on_anim_finished(self) -> None:
        if self._anim.endValue() == 0.0:
            self.hide()

    def _run_action(self) -> None:
        action = self._action
        self.dismiss()
        if action:
            action()

    def reposition(self) -> None:
        parent = self.parentWidget()
        if parent is None:
            return
        self.adjustSize()
        margin = 20
        self.move(parent.width() - self.width() - margin, parent.height() - self.height() - margin)

    def enterEvent(self, event) -> None:  # noqa: N802 - keep visible while hovered
        self._timer.stop()
        super().enterEvent(event)

    def leaveEvent(self, event) -> None:  # noqa: N802
        if self.isVisible() and self.property("kind") != "error":
            self._timer.start(3000)
        super().leaveEvent(event)


# --------------------------------------------------------------------------- #
class SlidePreview(QFrame):
    """Large slide/page view with previous/next navigation and a thumbnail strip.

    Call :meth:`set_unit` with ``"slide"`` (presentations) or ``"page"`` (documents)
    so labels and thumbnail shapes match the file being previewed.
    """

    THUMB_SIZE = QSize(168, 96)          # landscape slides
    PAGE_THUMB_SIZE = QSize(96, 128)     # portrait document pages
    _CACHE_LIMIT = 12

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setObjectName("Card")
        self._renderer: Optional[PdfRenderer] = None
        self._count = 0
        self._current = -1
        self._cache: "OrderedDict[tuple[int, int, int], QPixmap]" = OrderedDict()
        self._unit = "slide"

        self.title = QLabel("Slide preview", objectName="CardTitle")
        self.counter = QLabel("No slides", objectName="SlideCounter", alignment=Qt.AlignmentFlag.AlignCenter)
        self.prev_btn = QPushButton("‹", objectName="NavButton")
        self.next_btn = QPushButton("›", objectName="NavButton")
        self.prev_btn.clicked.connect(self.previous)
        self.next_btn.clicked.connect(self.next)

        header = QHBoxLayout()
        header.addWidget(self.title)
        header.addStretch(1)
        header.addWidget(self.prev_btn)
        header.addWidget(self.counter)
        header.addWidget(self.next_btn)

        self.view = QLabel(objectName="SlideView", alignment=Qt.AlignmentFlag.AlignCenter)
        self.view.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Ignored)
        self.view.setMinimumSize(320, 200)
        self.view.setWordWrap(True)

        self.thumbs = QListWidget(objectName="Thumbnails")
        self.thumbs.setViewMode(QListView.ViewMode.IconMode)
        self.thumbs.setFlow(QListView.Flow.LeftToRight)
        self.thumbs.setWrapping(False)
        self.thumbs.setMovement(QListView.Movement.Static)
        self.thumbs.setResizeMode(QListView.ResizeMode.Adjust)
        self.thumbs.setUniformItemSizes(True)
        self.thumbs.setSpacing(4)
        self.thumbs.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.thumbs.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.thumbs.currentRowChanged.connect(self._on_thumb_selected)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 16)
        lay.setSpacing(10)
        lay.addLayout(header)
        lay.addWidget(self.view, 1)
        lay.addWidget(self.thumbs)

        self._resize_timer = QTimer(self, singleShot=True, interval=120)
        self._resize_timer.timeout.connect(self._render_current)
        self.set_unit("slide")
        self.clear("Select a PowerPoint, Word or PDF file to preview it here.")

    # -- slides vs pages ------------------------------------------------------ #
    @property
    def unit(self) -> str:
        return self._unit

    @property
    def thumb_size(self) -> QSize:
        return self.THUMB_SIZE if self._unit == "slide" else self.PAGE_THUMB_SIZE

    def set_unit(self, unit: str) -> None:
        """Label the preview as ``"slide"`` (presentations) or ``"page"`` (documents)."""
        self._unit = "page" if unit == "page" else "slide"
        word = self._unit.capitalize()
        self.title.setText(f"{word} preview")
        self.prev_btn.setToolTip(f"Previous {self._unit} (Left arrow / Page Up)")
        self.next_btn.setToolTip(f"Next {self._unit} (Right arrow / Page Down)")
        size = self.thumb_size
        self.thumbs.setIconSize(size)
        self.thumbs.setFixedHeight(size.height() + 62)
        self._update_nav()

    # -- state ------------------------------------------------------------- #
    @property
    def slide_count(self) -> int:
        return self._count

    @property
    def current_index(self) -> int:
        return self._current

    def clear(self, message: str = "") -> None:
        self._close_renderer()
        self._count = 0
        self._current = -1
        self._cache.clear()
        self.thumbs.blockSignals(True)
        self.thumbs.clear()
        self.thumbs.blockSignals(False)
        self.view.clear()
        self.view.setText(message)
        self._update_nav()

    def show_message(self, message: str) -> None:
        """Replace the large view with a message, keeping thumbnails (e.g. while loading)."""
        self.view.clear()
        self.view.setText(message)

    def add_thumbnail(self, index: int, total: int, image: QImage) -> None:
        if self.thumbs.count() == 0:
            self.counter.setText(f"0 / {total}")
        pix = QPixmap.fromImage(image)
        icon = QIcon(pix)
        icon.addPixmap(pix, QIcon.Mode.Selected)  # no highlight tint over the selected item
        item = QListWidgetItem(icon, str(index + 1))
        item.setTextAlignment(Qt.AlignmentFlag.AlignHCenter)
        item.setToolTip(f"{self._unit.capitalize()} {index + 1}")
        self.thumbs.addItem(item)

    def set_document(self, pdf_path: Path) -> int:
        """Open the rendered PDF for full-size previews. Returns the slide/page count."""
        self._close_renderer()
        self._cache.clear()
        self._renderer = PdfRenderer(pdf_path)
        self._count = self._renderer.page_count
        self.show_slide(0)
        return self._count

    def release_document(self) -> None:
        """Close the PDF file handle but keep what is on screen."""
        self._close_renderer()

    def _close_renderer(self) -> None:
        if self._renderer is not None:
            self._renderer.close()
            self._renderer = None

    # -- navigation -------------------------------------------------------- #
    def show_slide(self, index: int) -> None:
        if self._count == 0:
            return
        index = max(0, min(index, self._count - 1))
        self._current = index
        self.thumbs.blockSignals(True)
        if index < self.thumbs.count():
            self.thumbs.setCurrentRow(index)
            self.thumbs.scrollToItem(self.thumbs.item(index))
        self.thumbs.blockSignals(False)
        self._render_current()
        self._update_nav()

    def next(self) -> None:
        self.show_slide(self._current + 1)

    def previous(self) -> None:
        self.show_slide(self._current - 1)

    def first(self) -> None:
        self.show_slide(0)

    def last(self) -> None:
        self.show_slide(self._count - 1)

    def _on_thumb_selected(self, row: int) -> None:
        if row >= 0 and self._count:
            self.show_slide(row)

    def _update_nav(self) -> None:
        has = self._count > 0
        self.prev_btn.setEnabled(has and self._current > 0)
        self.next_btn.setEnabled(has and self._current < self._count - 1)
        if has:
            self.counter.setText(f"{self._unit.capitalize()} {self._current + 1} / {self._count}")
        elif self.thumbs.count() == 0:
            self.counter.setText(f"No {self._unit}s")

    # -- rendering ---------------------------------------------------------- #
    def _render_current(self) -> None:
        if self._renderer is None or self._current < 0:
            return
        ratio = self.view.devicePixelRatioF()
        w = max(int((self.view.width() - 24) * ratio), 50)
        h = max(int((self.view.height() - 24) * ratio), 50)
        key = (self._current, w, h)
        pix = self._cache.get(key)
        if pix is None:
            try:
                page = self._renderer.render(self._current, w, h)
            except PdfError as exc:
                self.view.setText(f"Could not render {self._unit} {self._current + 1}.\n{exc}")
                return
            pix = QPixmap.fromImage(image_from_rendered(page))
            pix.setDevicePixelRatio(ratio)
            self._cache[key] = pix
            while len(self._cache) > self._CACHE_LIMIT:
                self._cache.popitem(last=False)
        else:
            self._cache.move_to_end(key)
        self.view.setPixmap(pix)

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        if self._renderer is not None:
            self._resize_timer.start()
