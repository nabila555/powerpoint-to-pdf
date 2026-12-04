"""Main application window: dashboard, preview, conversion orchestration."""

from __future__ import annotations

import logging
import os
import shutil
import subprocess
import sys
import time
import traceback
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Optional

from PySide6.QtCore import QSettings, Qt, QThread, QTimer, QUrl, Slot
from PySide6.QtGui import QCloseEvent, QDesktopServices, QGuiApplication, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit,
    QMainWindow, QMessageBox, QProgressBar, QPushButton, QScrollArea, QSizePolicy,
    QVBoxLayout, QWidget,
)

from converter import (
    LIBREOFFICE_DOWNLOAD_URL,
    LIBREOFFICE_INSTALL_HELP,
    ConversionCancelledError,
    ConversionResult,
    ConverterError,
    LibreOfficeNotFoundError,
    OutputError,
    PdfError,
    PdfRenderer,
    PowerPointConverter,
    KIND_PDF,
    KIND_PRESENTATION,
    SourceSignature,
    __version__,
    default_cache_dir,
    document_kind,
    libreoffice_version,
    sanitize_pdf_filename,
    unique_path,
    validate_input,
)
from converter.powerpoint_converter import ConversionTimeoutError

from .resources import app_icon, human_size
from .styles import THEMES, apply_theme
from .widgets import DropZone, SlidePreview, Toast, image_from_rendered, repolish, split_dropped_files
from .workers import TaskWorker

log = logging.getLogger(__name__)

APP_NAME = "PowerPoint to PDF Converter"
WINGET_COMMAND = "winget install --id TheDocumentFoundation.LibreOffice -e"
FILE_FILTER = (
    "PowerPoint, Word and PDF files (*.pptx *.ppt *.pptm *.ppsx *.pps *.docx *.doc *.docm *.odt *.rtf *.pdf);;"
    "PowerPoint presentations (*.pptx *.ppt *.pptm *.ppsx *.pps);;"
    "Word documents (*.docx *.doc *.docm *.odt *.rtf);;"
    "PDF files (*.pdf);;"
    "All files (*.*)"
)
SUPPORTED_TEXT = ".pptx, .ppt, .pptm, .ppsx, .pps, .docx, .doc, .docm, .odt, .rtf, .pdf"
CONVERT_LABEL = "Convert to PDF"
SAVE_COPY_LABEL = "Save PDF Copy"


@dataclass
class PreviewData:
    signature: SourceSignature
    pdf_path: Path
    work_dir: Path
    slide_count: int


@dataclass
class _Task:
    kind: str
    worker: TaskWorker
    thread: QThread
    on_success: Callable[[Any], None]
    on_failure: Callable[[BaseException], None]
    on_item: Optional[Callable[[Any], None]] = None


def _card(title: Optional[str] = None) -> tuple[QFrame, QVBoxLayout]:
    frame = QFrame(objectName="Card")
    lay = QVBoxLayout(frame)
    lay.setContentsMargins(16, 12, 16, 14)
    lay.setSpacing(8)
    if title:
        lay.addWidget(QLabel(title, objectName="CardTitle"))
    return frame, lay


class MainWindow(QMainWindow):
    def __init__(self, settings: Optional[QSettings] = None,
                 converter: Optional[PowerPointConverter] = None) -> None:
        super().__init__()
        self.settings = settings or QSettings("PowerPointToPDF", "PowerPointToPDF")
        self.converter = converter or PowerPointConverter(
            soffice_path=self.settings.value("soffice_path", "", str) or None,
            work_root=default_cache_dir() / "work",
        )
        self._session_dir = default_cache_dir() / "sessions" / uuid.uuid4().hex[:12]
        self._source: Optional[Path] = None
        self._preview: Optional[PreviewData] = None
        self._last_pdf: Optional[Path] = None
        self._task: Optional[_Task] = None
        self._pending: Optional[Callable[[], None]] = None
        self._closing = False
        self._soffice: Optional[Path] = None
        self._output_dir_explicit = bool(self.settings.value("output_dir", "", str))

        self.setWindowTitle(APP_NAME)
        self.setWindowIcon(app_icon())
        self.setMinimumSize(1060, 700)
        self.setAcceptDrops(True)

        self._build_ui()
        self._build_shortcuts()
        theme = self.settings.value("theme", "", str) or self._system_theme()
        self.set_theme(theme)
        self.refresh_libreoffice_status()
        self._update_actions()
        _cleanup_stale_sessions(default_cache_dir() / "sessions")

        geometry = self.settings.value("geometry")
        if geometry is not None:
            self.restoreGeometry(geometry)
        else:
            self.resize(1280, 860)

    # ================================================================== UI ==
    def _build_ui(self) -> None:
        root = QWidget(objectName="Root")
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        outer.setContentsMargins(24, 18, 24, 20)
        outer.setSpacing(14)

        # Header ---------------------------------------------------------- #
        header = QHBoxLayout()
        logo = QLabel()
        logo.setPixmap(app_icon().pixmap(40, 40))
        titles = QVBoxLayout()
        titles.setSpacing(0)
        titles.addWidget(QLabel(APP_NAME, objectName="AppTitle"))
        titles.addWidget(QLabel("Convert PowerPoint and Word files to PDF and view PDFs \u2014 no Microsoft Office needed",
                                objectName="AppSubtitle"))
        self.lo_pill = QLabel(objectName="StatusPill")
        self.theme_btn = QPushButton(objectName="Subtle")
        self.theme_btn.setToolTip("Switch between light and dark mode (Ctrl+T)")
        self.theme_btn.clicked.connect(self.toggle_theme)
        header.addWidget(logo)
        header.addSpacing(8)
        header.addLayout(titles)
        header.addStretch(1)
        header.addWidget(self.lo_pill)
        header.addSpacing(8)
        header.addWidget(self.theme_btn)
        outer.addLayout(header)

        # LibreOffice missing banner ------------------------------------- #
        self.banner = QFrame(objectName="Banner")
        b_lay = QHBoxLayout(self.banner)
        b_lay.setContentsMargins(16, 12, 16, 12)
        b_text = QVBoxLayout()
        b_text.addWidget(QLabel("\u26a0  LibreOffice is required for conversion", objectName="BannerTitle"))
        msg = QLabel(
            "This app uses the free LibreOffice suite to read PowerPoint and Word files (Microsoft Office is not needed). "
            "Install it from libreoffice.org or with the command "
            f"<code>{WINGET_COMMAND}</code>, then click <b>Check again</b>.",
            objectName="BannerText",
        )
        msg.setWordWrap(True)
        msg.setTextFormat(Qt.TextFormat.RichText)
        b_text.addWidget(msg)
        b_lay.addLayout(b_text, 1)
        for text, slot, name in (
            ("Download LibreOffice", self._open_download_page, "Primary"),
            ("Copy install command", self._copy_winget, None),
            ("Locate soffice.exe\u2026", self.locate_soffice, None),
            ("Check again", self._recheck_libreoffice, None),
        ):
            btn = QPushButton(text)
            if name:
                btn.setObjectName(name)
            btn.clicked.connect(slot)
            b_lay.addWidget(btn)
        outer.addWidget(self.banner)

        # Body: left dashboard + right preview --------------------------- #
        body = QHBoxLayout()
        body.setSpacing(16)
        outer.addLayout(body, 1)

        left = QWidget()
        left_lay = QVBoxLayout(left)
        left_lay.setContentsMargins(0, 0, 6, 0)
        left_lay.setSpacing(12)

        self.drop_zone = DropZone()
        self.drop_zone.fileDropped.connect(self.load_file)
        self.drop_zone.filesRejected.connect(self._on_files_rejected)
        self.drop_zone.browseRequested.connect(self.select_file)
        left_lay.addWidget(self.drop_zone)

        # File info
        info_card, info_lay = _card("Details")
        grid = QGridLayout()
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(6)
        self.info_labels: dict[str, QLabel] = {}
        for row, (key, label) in enumerate((("name", "File"), ("size", "Type / size"), ("slides", "Slides / pages"))):
            grid.addWidget(QLabel(label, objectName="FieldLabel"), row, 0, Qt.AlignmentFlag.AlignTop)
            value = QLabel("\u2014", objectName="ValueLabel")
            value.setWordWrap(True)
            value.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            value.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
            grid.addWidget(value, row, 1)
            self.info_labels[key] = value
        grid.setColumnStretch(1, 1)
        info_lay.addLayout(grid)
        left_lay.addWidget(info_card)

        # Output settings
        out_card, out_lay = _card("Output")
        out_lay.addWidget(QLabel("Save to folder", objectName="FieldLabel"))
        folder_row = QHBoxLayout()
        self.output_dir_edit = QLineEdit()
        self.output_dir_edit.setPlaceholderText("Same folder as the original file")
        self.output_dir_edit.textEdited.connect(self._on_output_dir_edited)
        browse_out = QPushButton("Browse\u2026")
        browse_out.clicked.connect(self.choose_output_dir)
        self.browse_out_btn = browse_out
        folder_row.addWidget(self.output_dir_edit, 1)
        folder_row.addWidget(browse_out)
        out_lay.addLayout(folder_row)
        out_lay.addWidget(QLabel("PDF file name", objectName="FieldLabel"))
        name_row = QHBoxLayout()
        self.output_name_edit = QLineEdit()
        self.output_name_edit.setPlaceholderText("document")
        self.output_name_edit.textChanged.connect(self._update_actions)
        name_row.addWidget(self.output_name_edit, 1)
        name_row.addWidget(QLabel(".pdf", objectName="Muted"))
        out_lay.addLayout(name_row)
        saved = self.settings.value("output_dir", "", str)
        if saved:
            self.output_dir_edit.setText(saved)
        left_lay.addWidget(out_card)

        # Actions
        act_card, act_lay = _card("Actions")
        self.select_btn = QPushButton("Select File")
        self.select_btn.setToolTip("Choose a PowerPoint, Word or PDF file (Ctrl+O)")
        self.select_btn.clicked.connect(self.select_file)
        self.view_btn = QPushButton("View File")
        self.view_btn.setToolTip("Show the slides or pages in the preview panel")
        self.view_btn.clicked.connect(self.view_presentation)
        self.convert_btn = QPushButton(CONVERT_LABEL, objectName="Primary")
        self.convert_btn.setToolTip("Convert and save the PDF (Ctrl+Enter)")
        self.convert_btn.clicked.connect(self.convert)
        self.open_pdf_btn = QPushButton("Open PDF")
        self.open_pdf_btn.clicked.connect(self.open_pdf)
        self.open_folder_btn = QPushButton("Open Output Folder")
        self.open_folder_btn.clicked.connect(self.open_output_folder)
        btn_grid = QGridLayout()
        btn_grid.setSpacing(8)
        btn_grid.addWidget(self.select_btn, 0, 0)
        btn_grid.addWidget(self.view_btn, 0, 1)
        btn_grid.addWidget(self.convert_btn, 1, 0, 1, 2)
        btn_grid.addWidget(self.open_pdf_btn, 2, 0)
        btn_grid.addWidget(self.open_folder_btn, 2, 1)
        act_lay.addLayout(btn_grid)

        # Progress
        self.status_label = QLabel("Ready", objectName="Muted")
        self.status_label.setWordWrap(True)
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setTextVisible(False)
        self.cancel_btn = QPushButton("Cancel")
        self.cancel_btn.clicked.connect(self.cancel_task)
        prog_row = QHBoxLayout()
        prog_row.addWidget(self.progress, 1)
        prog_row.addWidget(self.cancel_btn)
        act_lay.addSpacing(4)
        act_lay.addWidget(self.status_label)
        act_lay.addLayout(prog_row)
        left_lay.addWidget(act_card)
        left_lay.addStretch(1)

        scroll = QScrollArea()
        scroll.setWidget(left)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setFixedWidth(420)
        scroll.setStyleSheet("QScrollArea, QScrollArea > QWidget > QWidget { background: transparent; }")
        body.addWidget(scroll)

        self.preview = SlidePreview()
        body.addWidget(self.preview, 1)

        self.toast = Toast(root)

    def _build_shortcuts(self) -> None:
        def sc(keys, slot) -> None:
            for key in keys if isinstance(keys, (list, tuple)) else [keys]:
                QShortcut(QKeySequence(key), self, activated=slot)

        sc(QKeySequence.StandardKey.Open, self.select_file)
        sc(["Ctrl+Return", "Ctrl+Enter"], self.convert)
        sc("Ctrl+T", self.toggle_theme)
        sc(["Right", "PgDown"], self.preview.next)
        sc(["Left", "PgUp"], self.preview.previous)
        sc("Home", self.preview.first)
        sc("End", self.preview.last)
        sc("Escape", self.cancel_task)

    # ============================================================== theme ==
    @staticmethod
    def _system_theme() -> str:
        try:
            scheme = QGuiApplication.styleHints().colorScheme()
            return "dark" if scheme == Qt.ColorScheme.Dark else "light"
        except AttributeError:  # Qt < 6.5
            return "light"

    def set_theme(self, name: str) -> None:
        name = name if name in THEMES else "light"
        self._theme = name
        app = QApplication.instance()
        if app is not None:
            apply_theme(app, THEMES[name])
        self.theme_btn.setText("\u2600  Light mode" if name == "dark" else "\u263e  Dark mode")
        self.settings.setValue("theme", name)

    def toggle_theme(self) -> None:
        self.set_theme("light" if self._theme == "dark" else "dark")

    # ========================================================= LibreOffice ==
    def refresh_libreoffice_status(self) -> bool:
        self._soffice = self.converter.soffice_path
        if self._soffice:
            version = libreoffice_version(self._soffice)
            self.lo_pill.setText(f"\u2714 LibreOffice {version}" if version else "\u2714 LibreOffice ready")
            self.lo_pill.setProperty("state", "ok")
            self.lo_pill.setToolTip(f"Using {self._soffice}")
        else:
            self.lo_pill.setText("\u2716 LibreOffice not found")
            self.lo_pill.setProperty("state", "missing")
            self.lo_pill.setToolTip(LIBREOFFICE_INSTALL_HELP)
        repolish(self.lo_pill)
        self.banner.setVisible(self._soffice is None)
        self._update_actions()
        return self._soffice is not None

    def _recheck_libreoffice(self) -> None:
        if self.refresh_libreoffice_status():
            self.toast.show_message("success", "LibreOffice found", str(self._soffice))
            if self._source and not self._preview and not self._task:
                self.view_presentation()
        else:
            self.toast.show_message("error", "LibreOffice is still not installed",
                                    "Install it, then click \u201cCheck again\u201d.")

    def locate_soffice(self) -> None:
        start = os.environ.get("ProgramFiles", "C:\\Program Files")
        path, _ = QFileDialog.getOpenFileName(self, "Locate LibreOffice (soffice.exe)", start,
                                              "LibreOffice (soffice.exe soffice);;All files (*.*)")
        if not path:
            return
        if "soffice" not in Path(path).name.lower():
            self.toast.show_message("error", "That is not LibreOffice",
                                    "Choose soffice.exe inside the LibreOffice \u201cprogram\u201d folder.")
            return
        self.settings.setValue("soffice_path", path)
        self.converter = PowerPointConverter(soffice_path=path, timeout=self.converter.timeout,
                                             work_root=self.converter.work_root)
        self._recheck_libreoffice()

    def _open_download_page(self) -> None:
        QDesktopServices.openUrl(QUrl(LIBREOFFICE_DOWNLOAD_URL))

    def _copy_winget(self) -> None:
        QGuiApplication.clipboard().setText(WINGET_COMMAND)
        self.toast.show_message("info", "Command copied",
                                "Paste it into Windows Terminal or PowerShell and press Enter.")

    # ======================================================== file loading ==
    def select_file(self) -> None:
        if self._task and self._task.kind == "convert":
            return
        start = str(self._source.parent) if self._source else self.settings.value(
            "last_open_dir", str(Path.home() / "Documents"), str)
        path, _ = QFileDialog.getOpenFileName(self, "Select a PowerPoint, Word or PDF file", start, FILE_FILTER)
        if path:
            self.load_file(path)

    @Slot(str)
    def load_file(self, path: str) -> None:
        if self._task:
            if self._task.kind == "convert":
                self.toast.show_message("info", "Please wait", "A conversion is in progress.")
                return
            self._pending = lambda: self.load_file(path)
            self.cancel_task()
            return
        try:
            src = validate_input(path)
        except ConverterError as exc:
            self._show_error(exc)
            return
        self.settings.setValue("last_open_dir", str(src.parent))
        self._discard_preview()
        self._source = src
        self._last_pdf = None

        st = src.stat()
        self.drop_zone.set_file(src.name, human_size(st.st_size))
        self.info_labels["name"].setText(src.name)
        self.info_labels["size"].setText(f"{src.suffix.lower().lstrip('.').upper()} \u2022 {human_size(st.st_size)}")
        self.info_labels["slides"].setText("\u2014")
        is_pdf = self._source_is_pdf
        self.preview.set_unit("slide" if document_kind(src) == KIND_PRESENTATION else "page")
        self.info_labels["name"].setToolTip(str(src))
        # A PDF is saved as a copy, so default to a name that cannot clash with the original.
        self.output_name_edit.setText(f"{src.stem} (copy)" if is_pdf else src.stem)
        self.convert_btn.setText(SAVE_COPY_LABEL if is_pdf else CONVERT_LABEL)
        self.convert_btn.setToolTip("Save a copy of the PDF under the chosen name and folder (Ctrl+Enter)" if is_pdf
                                    else "Convert and save the PDF (Ctrl+Enter)")
        if not self._output_dir_explicit:
            self.output_dir_edit.setText(str(src.parent))
        self._set_status("PDF opened" if is_pdf else "File loaded", 0)
        self._update_actions()

        if self._soffice or is_pdf:
            self.view_presentation()
        else:
            self.preview.clear("Install LibreOffice to preview and convert this file.")

    def _on_files_rejected(self, paths: list) -> None:
        names = ", ".join(Path(p).name for p in paths[:3])
        self.toast.show_message("error", "Unsupported file",
                                f"{names} is not a supported PowerPoint, Word or PDF file ({SUPPORTED_TEXT}).")

    def dragEnterEvent(self, event) -> None:  # noqa: N802 - drop anywhere in the window
        good, bad = split_dropped_files(event.mimeData())
        if good or bad:
            event.acceptProposedAction()

    def dropEvent(self, event) -> None:  # noqa: N802
        good, bad = split_dropped_files(event.mimeData())
        event.acceptProposedAction()
        if good:
            self.load_file(good[0])
        elif bad:
            self._on_files_rejected(bad)

    # ============================================================= preview ==
    def view_presentation(self) -> None:
        if not self._source or self._task:
            return
        try:
            signature = SourceSignature.of(self._source)
        except OSError:
            self._show_error(ConverterError(f"\u201c{self._source.name}\u201d is no longer available."))
            return
        if self._preview and self._preview.signature == signature:
            self.preview.first()
            self.preview.setFocus()
            return
        if not self._source_is_pdf and not self._soffice and not self.refresh_libreoffice_status():
            self._show_error(LibreOfficeNotFoundError(LIBREOFFICE_INSTALL_HELP))
            return

        self._discard_preview()
        src = self._source
        converter = self.converter
        work_dir = self._session_dir / uuid.uuid4().hex[:8]
        thumb = self.preview.thumb_size
        unit = self.preview.unit
        self.preview.clear(f"Preparing {unit} preview\u2026")

        def job(w: TaskWorker) -> PreviewData:
            pdf = converter.convert_to_temp_pdf(src, work_dir, progress=w.report, cancel_event=w.cancel_event)
            with PdfRenderer(pdf) as renderer:
                total = renderer.page_count
                for i in range(total):
                    if w.cancel_event.is_set():
                        raise ConversionCancelledError("The preview was cancelled.")
                    page = renderer.render(i, thumb.width() * 2, thumb.height() * 2)
                    w.emit_item((i, total, image_from_rendered(page)))
                    w.report(95 + int(5 * (i + 1) / total), f"Rendering {unit} thumbnails {i + 1} / {total}\u2026")
            return PreviewData(signature, pdf, work_dir, total)

        def on_item(item: tuple) -> None:
            i, total, image = item
            self.preview.add_thumbnail(i, total, image)
            if i == 0:
                self.preview.show_message(f"Rendering {total} {unit}{'s' if total != 1 else ''}\u2026")

        def on_success(data: PreviewData) -> None:
            if self._source != src:
                shutil.rmtree(data.work_dir, ignore_errors=True)
                return
            self._preview = data
            try:
                count = self.preview.set_document(data.pdf_path)
            except PdfError as exc:
                self._show_error(exc)
                return
            self.info_labels["slides"].setText(str(count))
            self._set_status(f"Preview ready \u2014 {count} {unit}{'s' if count != 1 else ''}", 100)

        def on_failure(exc: BaseException) -> None:
            shutil.rmtree(work_dir, ignore_errors=True)
            if isinstance(exc, ConversionCancelledError):
                self.preview.clear("Preview cancelled. Click \u201cView File\u201d to try again.")
                self._set_status("Preview cancelled", 0)
                return
            self.preview.clear(f"The {unit}s could not be previewed.")
            self._set_status("Preview failed", 0)
            self._show_error(exc)

        self._start_task("preview", job, on_success, on_failure, on_item)

    def _discard_preview(self) -> None:
        self.preview.clear("Select a PowerPoint, Word or PDF file to preview it here.")
        if self._preview:
            shutil.rmtree(self._preview.work_dir, ignore_errors=True)
            self._preview = None

    # ========================================================== conversion ==
    def _on_output_dir_edited(self, text: str) -> None:
        self._output_dir_explicit = bool(text.strip())
        self._update_actions()

    def choose_output_dir(self) -> None:
        start = self.output_dir_edit.text().strip() or (str(self._source.parent) if self._source else str(Path.home()))
        folder = QFileDialog.getExistingDirectory(self, "Choose where to save the PDF", start)
        if folder:
            self.output_dir_edit.setText(os.path.normpath(folder))
            self._output_dir_explicit = True
            self.settings.setValue("output_dir", os.path.normpath(folder))
            self._update_actions()

    def _output_dir(self) -> Optional[Path]:
        text = self.output_dir_edit.text().strip().strip('"')
        if text:
            return Path(os.path.expandvars(os.path.expanduser(text)))
        return self._source.parent if self._source else None

    def convert(self) -> None:
        if not self._source or self._task:
            return
        src = self._source
        try:
            filename = sanitize_pdf_filename(self.output_name_edit.text() or src.stem)
            folder = self._output_dir()
            if folder is None:
                raise OutputError("Please choose an output folder.")
            if not folder.is_absolute():
                raise OutputError("Please choose a full folder path (for example C:\\Users\\you\\Documents).")
            signature = SourceSignature.of(src)
        except ConverterError as exc:
            self._show_error(exc)
            return
        except OSError:
            self._show_error(ConverterError(f"\u201c{src.name}\u201d is no longer available."))
            return

        out = folder / filename
        if _same_file(out, src):
            self._show_error(OutputError(
                "The new PDF would replace the original file. Choose a different name or folder."))
            return
        overwrite = False
        if out.exists():
            choice = self._ask_overwrite(out)
            if choice == "cancel":
                return
            if choice == "rename":
                out = unique_path(out)
                self.output_name_edit.setText(out.stem)
            else:
                overwrite = True

        reuse = None
        is_pdf = self._source_is_pdf
        if is_pdf:
            pass  # copied directly; LibreOffice is not needed
        elif self._preview and self._preview.signature == signature and self._preview.pdf_path.is_file():
            reuse = self._preview.pdf_path
        elif not self._soffice and not self.refresh_libreoffice_status():
            self._show_error(LibreOfficeNotFoundError(LIBREOFFICE_INSTALL_HELP))
            return

        converter = self.converter

        def job(w: TaskWorker) -> ConversionResult:
            return converter.convert(src, out, overwrite=overwrite, progress=w.report,
                                     cancel_event=w.cancel_event, reuse_pdf=reuse)

        def on_success(result: ConversionResult) -> None:
            self._last_pdf = result.pdf_path
            self.info_labels["slides"].setText(str(result.page_count))
            self._set_status(f"Saved {result.pdf_path.name} ({result.page_count} pages, "
                             f"{result.duration_seconds:.1f} s)", 100)
            self.toast.show_message(
                "success", "PDF copy saved" if is_pdf else "PDF created successfully",
                f"{result.pdf_path.name} \u2022 {result.page_count} page{'s' if result.page_count != 1 else ''}"
                f"\n{result.pdf_path.parent}",
                timeout_ms=8000, action=("Open PDF", self.open_pdf),
            )

        def on_failure(exc: BaseException) -> None:
            if isinstance(exc, ConversionCancelledError):
                self._set_status("Cancelled", 0)
                self.toast.show_message("info", "Cancelled", "No file was saved.")
                return
            self._set_status("Saving failed" if is_pdf else "Conversion failed", 0)
            self._show_error(exc)

        self._start_task("convert", job, on_success, on_failure)

    def _ask_overwrite(self, out: Path) -> str:
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Question)
        box.setWindowTitle("File already exists")
        box.setText(f"\u201c{out.name}\u201d already exists in this folder.")
        box.setInformativeText("Do you want to replace it, or keep both files?")
        replace = box.addButton("Replace", QMessageBox.ButtonRole.DestructiveRole)
        keep = box.addButton("Keep both", QMessageBox.ButtonRole.AcceptRole)
        box.addButton(QMessageBox.StandardButton.Cancel)
        box.setDefaultButton(keep)
        box.exec()
        clicked = box.clickedButton()
        if clicked is replace:
            return "replace"
        if clicked is keep:
            return "rename"
        return "cancel"

    # ============================================================ opening ==
    def open_pdf(self) -> None:
        target = self._openable_pdf()
        if target is None:
            self.toast.show_message("error", "PDF not found", "Convert the file first.")
            self._update_actions()
            return
        self._open_path(target, "the PDF")

    def _openable_pdf(self) -> Optional[Path]:
        """The last saved PDF, or the loaded file itself when it is a PDF."""
        if self._last_pdf and self._last_pdf.is_file():
            return self._last_pdf
        if self._source_is_pdf and self._source and self._source.is_file():
            return self._source
        return None

    @property
    def _source_is_pdf(self) -> bool:
        return self._source is not None and document_kind(self._source) == KIND_PDF

    def open_output_folder(self) -> None:
        if self._last_pdf and self._last_pdf.is_file() and sys.platform == "win32":
            subprocess.Popen(["explorer", "/select,", str(self._last_pdf)])
            return
        folder = self._output_dir()
        if not folder or not folder.is_dir():
            self.toast.show_message("error", "Folder not found", "The output folder does not exist yet.")
            return
        self._open_path(folder, "the folder")

    def _open_path(self, path: Path, what: str) -> None:
        try:
            if sys.platform == "win32":
                os.startfile(str(path))  # type: ignore[attr-defined]
            elif not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
                raise OSError("no application available")
        except OSError as exc:
            hint = ("No app is set to open PDF files. In Windows 11 you can right-click the PDF, choose "
                    "\u201cOpen with\u201d and pick Microsoft Edge.") if path.suffix.lower() == ".pdf" else str(exc)
            self.toast.show_message("error", f"Could not open {what}", hint, timeout_ms=10000)

    # ========================================================= task engine ==
    def _start_task(self, kind: str, fn: Callable[[TaskWorker], Any], on_success: Callable[[Any], None],
                    on_failure: Callable[[BaseException], None],
                    on_item: Optional[Callable[[Any], None]] = None) -> None:
        worker = TaskWorker(kind, fn)
        thread = QThread(self)
        worker.moveToThread(thread)
        thread.started.connect(worker.run)
        worker.progress.connect(self._on_task_progress)
        worker.item.connect(self._on_task_item)
        worker.succeeded.connect(self._on_task_succeeded)
        worker.failed.connect(self._on_task_failed)
        worker.finished.connect(thread.quit)
        thread.finished.connect(self._on_thread_finished)
        self._task = _Task(kind, worker, thread, on_success, on_failure, on_item)
        self._set_status("Starting\u2026", 1)
        self._update_actions()
        thread.start()

    @Slot(int, str)
    def _on_task_progress(self, pct: int, message: str) -> None:
        if self._task and self.sender() is self._task.worker:
            self._set_status(message, pct)

    @Slot(object)
    def _on_task_item(self, item: object) -> None:
        if self._task and self.sender() is self._task.worker and self._task.on_item and not self._closing:
            self._task.on_item(item)

    @Slot(object)
    def _on_task_succeeded(self, result: object) -> None:
        if self._task and self.sender() is self._task.worker and not self._closing:
            self._task.on_success(result)

    @Slot(object)
    def _on_task_failed(self, exc: object) -> None:
        if self._task and self.sender() is self._task.worker and not self._closing:
            assert isinstance(exc, BaseException)
            self._task.on_failure(exc)

    @Slot()
    def _on_thread_finished(self) -> None:
        task = self._task
        if task is None:
            return
        self._task = None
        task.worker.deleteLater()
        task.thread.deleteLater()
        self._update_actions()
        if self._pending and not self._closing:
            pending, self._pending = self._pending, None
            QTimer.singleShot(0, pending)

    def cancel_task(self) -> None:
        if self._task:
            self._task.worker.cancel()
            self._set_status("Cancelling\u2026", self.progress.value())
            self.cancel_btn.setEnabled(False)

    @property
    def is_busy(self) -> bool:
        return self._task is not None

    # ============================================================= helpers ==
    def _set_status(self, message: str, pct: int) -> None:
        self.status_label.setText(message)
        self.progress.setValue(pct)

    def _update_actions(self) -> None:
        busy = self._task is not None
        has_file = self._source is not None
        no_libreoffice_needed = self._source_is_pdf
        can_convert = has_file and bool(self._soffice or self._preview or no_libreoffice_needed)
        self.select_btn.setEnabled(not busy or (self._task is not None and self._task.kind == "preview"))
        self.drop_zone.setEnabled(not (busy and self._task is not None and self._task.kind == "convert"))
        self.view_btn.setEnabled(has_file and not busy and bool(self._soffice or self._preview or no_libreoffice_needed))
        self.convert_btn.setEnabled(can_convert and not busy and bool(self.output_name_edit.text().strip()))
        self.open_pdf_btn.setEnabled(self._openable_pdf() is not None)
        out_dir = self._output_dir()
        self.open_folder_btn.setEnabled(bool(out_dir and out_dir.is_dir()))
        self.output_dir_edit.setEnabled(not busy)
        self.output_name_edit.setEnabled(not busy)
        self.browse_out_btn.setEnabled(not busy)
        self.cancel_btn.setVisible(busy)
        self.cancel_btn.setEnabled(busy)

    def _show_error(self, exc: BaseException) -> None:
        if isinstance(exc, LibreOfficeNotFoundError):
            self.refresh_libreoffice_status()
        if isinstance(exc, ConverterError):
            title, message, details = exc.title, str(exc), exc.details
        elif isinstance(exc, PdfError):
            title, message, details = "PDF error", str(exc), ""
        else:
            title = "Unexpected error"
            message = f"Something went wrong: {exc}"
            details = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
        log.warning("%s: %s", title, message)
        short = message.split("\n\n")[0]
        action = None
        if details or isinstance(exc, (LibreOfficeNotFoundError, ConversionTimeoutError)) or len(message) > 220:
            action = ("Details\u2026", lambda: self._error_dialog(title, message, details))
        self.toast.show_message("error", title, short if len(short) <= 220 else short[:217] + "\u2026",
                                timeout_ms=12000, action=action)

    def _error_dialog(self, title: str, message: str, details: str) -> None:
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Icon.Critical)
        box.setWindowTitle(title)
        box.setText(message)
        if details:
            box.setDetailedText(details)
        box.exec()

    # ============================================================ lifecycle ==
    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        if self.toast.isVisible():
            self.toast.reposition()

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        self._closing = True
        self._pending = None
        if self._task:
            task = self._task
            task.worker.cancel()
            deadline = time.monotonic() + 15
            while task.thread.isRunning() and time.monotonic() < deadline:
                task.thread.wait(100)
                QApplication.processEvents()
        self.preview.clear()
        self.settings.setValue("geometry", self.saveGeometry())
        self.settings.sync()
        shutil.rmtree(self._session_dir, ignore_errors=True)
        super().closeEvent(event)


def _same_file(a: Path, b: Path) -> bool:
    try:
        return a.exists() and os.path.samefile(a, b)
    except OSError:
        return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def _cleanup_stale_sessions(sessions_root: Path, max_age_hours: float = 24) -> None:
    """Remove preview folders left behind by crashed sessions (best effort)."""
    try:
        cutoff = time.time() - max_age_hours * 3600
        for child in sessions_root.iterdir():
            if child.is_dir() and child.stat().st_mtime < cutoff:
                shutil.rmtree(child, ignore_errors=True)
    except OSError:
        pass
