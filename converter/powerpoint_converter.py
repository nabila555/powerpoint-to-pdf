"""PowerPoint / Word -> PDF conversion using LibreOffice in headless mode.

PDF files are accepted too: they need no conversion, so they are previewed and
saved as a (renamed) copy without starting LibreOffice.

Design notes
------------
* Presentations are exported with LibreOffice Impress' PDF filter and text
  documents with Writer's, so each keeps its native page layout.
* The original file is never modified, moved or deleted. It is copied
  into a private temporary directory under an ASCII-only name and LibreOffice
  only ever sees that copy.
* LibreOffice is started with its own throw-away user profile
  (``-env:UserInstallation``). Without this, a headless conversion silently
  does nothing when the user already has LibreOffice open.
* LibreOffice often exits with code 0 even when it failed, so success is
  decided by checking that a valid PDF was actually produced.
* The finished PDF is written next to the destination under a temporary name
  and then atomically renamed, so a half-written PDF is never left behind.

This module has no Qt dependency so it can be reused from the CLI and tests.
"""

from __future__ import annotations

import logging
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable, Optional, Sequence

log = logging.getLogger(__name__)

APP_DIR_NAME = "PowerPointToPDF"

#: Extensions accepted by the converter (lower case, with dot).
PRESENTATION_EXTENSIONS: tuple[str, ...] = (".pptx", ".ppt", ".pptm", ".ppsx", ".pps")
DOCUMENT_EXTENSIONS: tuple[str, ...] = (".docx", ".doc", ".docm", ".odt", ".rtf")
PDF_EXTENSIONS: tuple[str, ...] = (".pdf",)
SUPPORTED_EXTENSIONS: tuple[str, ...] = PRESENTATION_EXTENSIONS + DOCUMENT_EXTENSIONS + PDF_EXTENSIONS
OOXML_EXTENSIONS = {".pptx", ".pptm", ".ppsx", ".docx", ".docm"}
LEGACY_EXTENSIONS = {".ppt", ".pps", ".doc"}

KIND_PRESENTATION = "presentation"
KIND_DOCUMENT = "document"
KIND_PDF = "pdf"

#: File that must exist inside a ZIP-based file of each extension.
_ZIP_MARKERS = {
    ".pptx": "ppt/presentation.xml", ".pptm": "ppt/presentation.xml", ".ppsx": "ppt/presentation.xml",
    ".docx": "word/document.xml", ".docm": "word/document.xml",
    ".odt": "content.xml",
}
#: LibreOffice PDF export filter per kind of file.
_PDF_FILTERS = {KIND_PRESENTATION: "impress_pdf_Export", KIND_DOCUMENT: "writer_pdf_Export"}
_KIND_LABELS = {KIND_PRESENTATION: "PowerPoint presentation", KIND_DOCUMENT: "Word document", KIND_PDF: "PDF file"}

#: Environment variable that overrides LibreOffice auto-detection.
SOFFICE_ENV_VAR = "PPT2PDF_SOFFICE"

DEFAULT_TIMEOUT_SECONDS = 300

LIBREOFFICE_DOWNLOAD_URL = "https://www.libreoffice.org/download/download-libreoffice/"
LIBREOFFICE_INSTALL_HELP = (
    "LibreOffice is required to convert PowerPoint and Word files, but it was not found on this computer.\n\n"
    "How to fix it:\n"
    "  1. Download LibreOffice (free) from " + LIBREOFFICE_DOWNLOAD_URL + "\n"
    "     or run:  winget install --id TheDocumentFoundation.LibreOffice -e\n"
    "  2. Install it with the default options.\n"
    "  3. Restart this app (or click \"Check again\").\n\n"
    "If LibreOffice is installed in a custom location, use \"Locate soffice.exe\" or set the "
    + SOFFICE_ENV_VAR
    + " environment variable to the full path of soffice.exe."
)

_OLE2_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")
_ZIP_MAGIC = b"PK\x03\x04"
_PDF_MAGIC = b"%PDF-"
_RTF_MAGIC = b"{\\rtf"
_ENCRYPTED_MARKER = "EncryptedPackage".encode("utf-16-le")

_INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVED_WINDOWS_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}

ProgressCallback = Callable[[int, str], None]


# --------------------------------------------------------------------------- #
# Errors
# --------------------------------------------------------------------------- #
class ConverterError(Exception):
    """Base class for all conversion errors.

    ``title`` is a short headline suitable for a dialog title; ``str(err)`` is a
    user-facing explanation; ``details`` holds technical output (may be empty).
    """

    title = "Conversion error"

    def __init__(self, message: str, details: str = "") -> None:
        super().__init__(message)
        self.details = details


class LibreOfficeNotFoundError(ConverterError):
    title = "LibreOffice not found"


class InvalidInputError(ConverterError):
    title = "Unsupported file"


class CorruptedFileError(ConverterError):
    title = "File looks damaged"


class EncryptedFileError(ConverterError):
    title = "Password-protected file"


class ConversionTimeoutError(ConverterError):
    title = "Conversion timed out"


class ConversionCancelledError(ConverterError):
    title = "Conversion cancelled"


class ConversionFailedError(ConverterError):
    title = "Conversion failed"


class OutputError(ConverterError):
    title = "Could not save the PDF"


# --------------------------------------------------------------------------- #
# Results
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class ConversionResult:
    source: Path
    pdf_path: Path
    page_count: int
    duration_seconds: float


@dataclass(frozen=True)
class SourceSignature:
    """Identifies a specific version of a source file (used to reuse previews)."""

    path: str
    size: int
    mtime_ns: int

    @classmethod
    def of(cls, path: Path) -> "SourceSignature":
        st = Path(path).stat()
        return cls(str(Path(path).resolve()).lower(), st.st_size, st.st_mtime_ns)


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def default_cache_dir() -> Path:
    """Per-user cache directory (LibreOffice profile, temp work dirs)."""
    if sys.platform == "win32":
        base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Caches"
    else:
        base = Path(os.environ.get("XDG_CACHE_HOME") or Path.home() / ".cache")
    return base / APP_DIR_NAME


def is_supported_file(path: str | os.PathLike[str]) -> bool:
    return Path(path).suffix.lower() in SUPPORTED_EXTENSIONS


def document_kind(path: str | os.PathLike[str]) -> str:
    """``"presentation"`` (PowerPoint), ``"document"`` (Word) or ``"pdf"``."""
    ext = Path(path).suffix.lower()
    if ext in PDF_EXTENSIONS:
        return KIND_PDF
    return KIND_DOCUMENT if ext in DOCUMENT_EXTENSIONS else KIND_PRESENTATION


def sanitize_pdf_filename(name: str) -> str:
    """Turn user input into a safe ``*.pdf`` file name (no directories).

    Raises :class:`OutputError` if nothing usable is left.
    """
    name = (name or "").strip()
    if name.lower().endswith(".pdf"):
        name = name[:-4]
    name = _INVALID_FILENAME_CHARS.sub("_", name)
    name = name.strip().rstrip(". ")
    if not name:
        raise OutputError("Please enter a name for the PDF file.")
    if name.upper().split(".")[0] in _RESERVED_WINDOWS_NAMES:
        name = f"_{name}"
    # Keep well below the 255-character component limit.
    name = name[:200].rstrip(". ")
    return f"{name}.pdf"


def unique_path(path: Path) -> Path:
    """Return ``path`` or ``path (1)``, ``path (2)``... whichever does not exist."""
    if not path.exists():
        return path
    for i in range(1, 10_000):
        candidate = path.with_name(f"{path.stem} ({i}){path.suffix}")
        if not candidate.exists():
            return candidate
    raise OutputError(f"Could not find a free file name for {path.name}.")


def is_pdf_file(path: Path) -> bool:
    try:
        with open(path, "rb") as fh:
            head = fh.read(1024)
    except OSError:
        return False
    return _PDF_MAGIC in head


def _file_contains(path: Path, needle: bytes, chunk_size: int = 1 << 20) -> bool:
    overlap = len(needle) - 1
    tail = b""
    with open(path, "rb") as fh:
        while True:
            chunk = fh.read(chunk_size)
            if not chunk:
                return False
            if needle in tail + chunk:
                return True
            tail = chunk[-overlap:]


def validate_input(path: str | os.PathLike[str]) -> Path:
    """Check that ``path`` is a readable, plausible PowerPoint, Word or PDF file.

    Returns the resolved path. Raises a :class:`ConverterError` subclass with a
    friendly message otherwise. This is a fast sanity check; deeper damage is
    reported by LibreOffice during conversion.
    """
    p = Path(path)
    if not p.exists():
        raise InvalidInputError(f"The file \u201c{p.name}\u201d does not exist (it may have been moved or deleted).")
    if not p.is_file():
        raise InvalidInputError(f"\u201c{p.name}\u201d is a folder, not a file.")
    ext = p.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        raise InvalidInputError(
            f"\u201c{p.name}\u201d is not a supported file type.\n"
            f"Supported types: {', '.join(SUPPORTED_EXTENSIONS)}"
        )
    try:
        size = p.stat().st_size
        with open(p, "rb") as fh:
            head = fh.read(1024)
    except PermissionError as exc:
        raise InvalidInputError(
            f"Windows denied access to \u201c{p.name}\u201d. Close it in other programs and check that you "
            "have permission to read it.",
            details=str(exc),
        ) from exc
    except OSError as exc:
        raise InvalidInputError(f"Could not read \u201c{p.name}\u201d: {exc.strerror or exc}", details=str(exc)) from exc

    kind_label = _KIND_LABELS[document_kind(p)]
    if size == 0:
        raise CorruptedFileError(f"\u201c{p.name}\u201d is empty (0 bytes).")

    if document_kind(p) == KIND_PDF:
        _validate_pdf(p, head)
    elif head.startswith(_ZIP_MAGIC):
        try:
            with zipfile.ZipFile(p) as zf:
                names = set(zf.namelist())
        except (zipfile.BadZipFile, OSError) as exc:
            raise CorruptedFileError(
                f"\u201c{p.name}\u201d is damaged and cannot be opened (invalid ZIP structure).", details=str(exc)
            ) from exc
        marker = _ZIP_MARKERS.get(ext)
        if marker is None or marker not in names:
            raise CorruptedFileError(
                f"\u201c{p.name}\u201d is not a valid {kind_label} (it may be a renamed file of another "
                "type, such as an Excel workbook or another archive)."
            )
    elif head.startswith(_OLE2_MAGIC):
        # Password-protected OOXML files are stored in an OLE2 container.
        if _file_contains(p, _ENCRYPTED_MARKER):
            raise EncryptedFileError(
                f"\u201c{p.name}\u201d is password-protected. Remove the password in the app that created it "
                "(PowerPoint, Word or LibreOffice) and try again."
            )
    elif head.startswith(_RTF_MAGIC) and document_kind(p) == KIND_DOCUMENT:
        pass  # RTF text (also used by some files saved as .doc)
    else:
        raise CorruptedFileError(
            f"\u201c{p.name}\u201d is not a valid {kind_label} or it is damaged (unrecognised file format)."
        )
    return p.resolve()


# --------------------------------------------------------------------------- #
# LibreOffice discovery
# --------------------------------------------------------------------------- #
def _registry_candidates() -> Iterable[Path]:
    if sys.platform != "win32":
        return []
    try:
        import winreg
    except ImportError:  # pragma: no cover
        return []

    found: list[Path] = []
    hives = (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER)
    views = (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY)
    queries = (
        (r"SOFTWARE\LibreOffice\UNO\InstallPath", True),  # value = ...\program
        (r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe", False),  # value = full exe
    )
    for hive in hives:
        for view in views:
            for key_path, is_dir in queries:
                try:
                    with winreg.OpenKey(hive, key_path, 0, winreg.KEY_READ | view) as key:
                        value, _ = winreg.QueryValueEx(key, "")
                except OSError:
                    continue
                if not value:
                    continue
                value = os.path.expandvars(str(value).strip('"'))
                found.append(Path(value) / "soffice.exe" if is_dir else Path(value))
    return found


def _standard_candidates() -> Iterable[Path]:
    if sys.platform == "win32":
        roots = []
        for var in ("ProgramFiles", "ProgramW6432", "ProgramFiles(x86)", "LOCALAPPDATA"):
            val = os.environ.get(var)
            if val:
                roots.append(Path(val) / "Programs" if var == "LOCALAPPDATA" else Path(val))
        roots += [Path(r"C:\Program Files"), Path(r"C:\Program Files (x86)")]
        out: list[Path] = []
        for root in dict.fromkeys(roots):
            out.append(root / "LibreOffice" / "program" / "soffice.exe")
            # Versioned folders, e.g. "LibreOffice 7" or "LibreOffice 24.2".
            try:
                out += sorted(root.glob("LibreOffice*/program/soffice.exe"), reverse=True)
            except OSError:
                pass
        return out
    if sys.platform == "darwin":
        return [Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
    return [Path("/usr/bin/soffice"), Path("/usr/local/bin/soffice"), Path("/usr/lib/libreoffice/program/soffice"),
            Path("/snap/bin/libreoffice")]


def find_soffice(extra_candidates: Sequence[str | os.PathLike[str]] = ()) -> Optional[Path]:
    """Locate the LibreOffice ``soffice`` executable.

    Search order: explicit candidates (e.g. a path the user picked), the
    ``PPT2PDF_SOFFICE`` environment variable, ``PATH``, standard install
    folders, then the Windows registry. Returns ``None`` if not found.
    """
    candidates: list[Path] = [Path(c) for c in extra_candidates if c]
    env = os.environ.get(SOFFICE_ENV_VAR)
    if env:
        candidates.append(Path(env.strip('"')))
    for name in ("soffice", "soffice.exe", "libreoffice"):
        hit = shutil.which(name)
        if hit:
            candidates.append(Path(hit))
    candidates += list(_standard_candidates())
    candidates += list(_registry_candidates())

    for cand in candidates:
        try:
            if cand.is_dir():
                cand = cand / ("soffice.exe" if sys.platform == "win32" else "soffice")
            if cand.is_file():
                log.debug("Found LibreOffice at %s", cand)
                return cand.resolve()
        except OSError:
            continue
    return None


def libreoffice_version(soffice: Path) -> Optional[str]:
    """Best-effort version string read from LibreOffice's ``version.ini`` (Windows)."""
    for ini in (soffice.parent / "version.ini", soffice.parent / "versionrc"):
        try:
            text = ini.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        m = re.search(r"^(?:MsiProductVersion|ProductMajor)=(.+)$", text, re.MULTILINE)
        if m:
            return m.group(1).strip()
    return None


# --------------------------------------------------------------------------- #
# Converter
# --------------------------------------------------------------------------- #
class PowerPointConverter:
    """Converts presentations and Word documents to PDF with a headless LibreOffice process.

    Instances are cheap; one conversion runs at a time per instance.
    """

    def __init__(
        self,
        soffice_path: str | os.PathLike[str] | None = None,
        timeout: float = DEFAULT_TIMEOUT_SECONDS,
        work_root: str | os.PathLike[str] | None = None,
    ) -> None:
        self._explicit_soffice = Path(soffice_path) if soffice_path else None
        self.timeout = timeout
        self.work_root = Path(work_root) if work_root else default_cache_dir()
        self._lock = threading.Lock()

    # -- discovery --------------------------------------------------------- #
    @property
    def soffice_path(self) -> Optional[Path]:
        if self._explicit_soffice and self._explicit_soffice.is_file():
            return self._explicit_soffice
        return find_soffice()

    def is_available(self) -> bool:
        return self.soffice_path is not None

    def _require_soffice(self) -> Path:
        path = self.soffice_path
        if path is None:
            raise LibreOfficeNotFoundError(LIBREOFFICE_INSTALL_HELP)
        return path

    def _base_command(self, soffice: Path) -> list[str]:
        """Executable part of the command line (overridable in tests)."""
        return [str(soffice)]

    # -- public API -------------------------------------------------------- #
    def convert_to_temp_pdf(
        self,
        source: str | os.PathLike[str],
        dest_dir: str | os.PathLike[str],
        progress: Optional[ProgressCallback] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> Path:
        """Convert ``source`` into ``dest_dir/preview.pdf`` (used for previews)."""
        src = validate_input(source)
        dest_dir = Path(dest_dir)
        dest_dir.mkdir(parents=True, exist_ok=True)
        target = dest_dir / "preview.pdf"
        if document_kind(src) == KIND_PDF:
            # Work on a copy so the original is never kept open (and locked) by the preview.
            if progress:
                progress(50, "Opening the PDF\u2026")
            _check_cancel(cancel_event)
            shutil.copyfile(src, target)
            if progress:
                progress(95, "PDF opened")
            return target
        pdf = self._run_conversion(src, progress, cancel_event, start_pct=5, end_pct=95)
        try:
            shutil.move(str(pdf), target)
        finally:
            shutil.rmtree(pdf.parent.parent, ignore_errors=True)
        return target

    def convert(
        self,
        source: str | os.PathLike[str],
        output_path: str | os.PathLike[str],
        *,
        overwrite: bool = False,
        progress: Optional[ProgressCallback] = None,
        cancel_event: Optional[threading.Event] = None,
        reuse_pdf: Optional[Path] = None,
    ) -> ConversionResult:
        """Convert ``source`` and save the PDF at ``output_path``.

        ``reuse_pdf`` may point to a PDF previously produced from the *same*
        source version (e.g. by the preview); it is copied instead of running
        LibreOffice again.
        """
        started = time.monotonic()
        report = progress or (lambda pct, msg: None)
        report(2, "Checking the file\u2026")
        src = validate_input(source)
        out = Path(output_path)
        if out.suffix.lower() != ".pdf":
            out = out.with_suffix(".pdf")
        out = out.resolve() if out.parent.exists() else out.absolute()
        if out == src:
            raise OutputError("The output file cannot be the same as the original file.")

        self._prepare_output(out, overwrite)

        work_pdf: Path
        cleanup_dir: Optional[Path] = None
        if document_kind(src) == KIND_PDF:
            report(50, "Copying the PDF\u2026")
            work_pdf = src
        elif reuse_pdf is not None and Path(reuse_pdf).is_file() and is_pdf_file(Path(reuse_pdf)):
            report(60, "Using the already converted preview\u2026")
            work_pdf = Path(reuse_pdf)
        else:
            work_pdf = self._run_conversion(src, report, cancel_event, start_pct=5, end_pct=90)
            cleanup_dir = work_pdf.parent.parent
        try:
            _check_cancel(cancel_event)
            report(92, "Saving the PDF\u2026")
            page_count = _count_pages(work_pdf)
            self._atomic_copy(work_pdf, out, overwrite)
        finally:
            if cleanup_dir is not None:
                shutil.rmtree(cleanup_dir, ignore_errors=True)
        report(100, "Done")
        return ConversionResult(src, out, page_count, time.monotonic() - started)

    # -- internals --------------------------------------------------------- #
    @staticmethod
    def _prepare_output(out: Path, overwrite: bool) -> None:
        try:
            out.parent.mkdir(parents=True, exist_ok=True)
        except PermissionError as exc:
            raise OutputError(
                f"You don't have permission to create the folder \u201c{out.parent}\u201d. Choose another output folder.",
                details=str(exc),
            ) from exc
        except OSError as exc:
            raise OutputError(f"Could not create the folder \u201c{out.parent}\u201d: {exc.strerror or exc}",
                              details=str(exc)) from exc
        if out.exists() and not overwrite:
            raise OutputError(f"\u201c{out.name}\u201d already exists in the output folder.")
        if out.exists() and out.is_dir():
            raise OutputError(f"\u201c{out}\u201d is a folder.")
        probe = out.parent / f".ppt2pdf-write-test-{uuid.uuid4().hex}"
        try:
            probe.write_bytes(b"")
            probe.unlink()
        except PermissionError as exc:
            raise OutputError(
                f"You don't have permission to save files in \u201c{out.parent}\u201d. Choose another output folder "
                "(for example Documents or Desktop).",
                details=str(exc),
            ) from exc
        except OSError as exc:
            raise OutputError(f"Cannot write to \u201c{out.parent}\u201d: {exc.strerror or exc}", details=str(exc)) from exc

    @staticmethod
    def _atomic_copy(src_pdf: Path, out: Path, overwrite: bool) -> None:
        tmp = out.parent / f".{out.stem}.{uuid.uuid4().hex[:8]}.part"
        try:
            shutil.copyfile(src_pdf, tmp)
            if overwrite:
                os.replace(tmp, out)
            else:
                if out.exists():
                    raise OutputError(f"\u201c{out.name}\u201d already exists in the output folder.")
                os.rename(tmp, out)
        except PermissionError as exc:
            raise OutputError(
                f"Could not write \u201c{out.name}\u201d. If the PDF is open in a viewer, close it and try again; "
                "otherwise choose another folder.",
                details=str(exc),
            ) from exc
        except OSError as exc:
            raise OutputError(f"Could not save \u201c{out.name}\u201d: {exc.strerror or exc}", details=str(exc)) from exc
        finally:
            try:
                if tmp.exists():
                    tmp.unlink()
            except OSError:
                pass

    def _run_conversion(
        self,
        src: Path,
        progress: Optional[ProgressCallback],
        cancel_event: Optional[threading.Event],
        start_pct: int,
        end_pct: int,
    ) -> Path:
        """Run LibreOffice on a private copy of ``src``. Returns the produced PDF
        (located at ``<job>/out/input.pdf``; the caller removes ``<job>``)."""
        report = progress or (lambda pct, msg: None)
        soffice = self._require_soffice()
        _check_cancel(cancel_event)

        if not self._lock.acquire(blocking=False):
            raise ConversionFailedError("Another conversion is already running. Please wait for it to finish.")
        try:
            self.work_root.mkdir(parents=True, exist_ok=True)
            job = Path(tempfile.mkdtemp(prefix="job-", dir=self.work_root))
            try:
                in_dir, out_dir, profile = job / "in", job / "out", job / "profile"
                for d in (in_dir, out_dir, profile):
                    d.mkdir()
                report(start_pct, "Preparing a safe working copy\u2026")
                local_src = in_dir / f"input{src.suffix.lower()}"
                try:
                    shutil.copyfile(src, local_src)
                except PermissionError as exc:
                    raise InvalidInputError(
                        f"Windows denied access to \u201c{src.name}\u201d. If it is open in another program that "
                        "locks it, close it and try again.",
                        details=str(exc),
                    ) from exc

                cmd = self._base_command(soffice) + [
                    "--headless", "--invisible", "--nologo", "--nodefault", "--nofirststartwizard",
                    "--norestore", "--nolockcheck",
                    f"-env:UserInstallation={profile.absolute().as_uri()}",
                    "--convert-to", f"pdf:{_PDF_FILTERS[document_kind(src)]}",
                    "--outdir", str(out_dir),
                    str(local_src),
                ]
                # A brand-new LibreOffice profile occasionally makes the first run exit
                # without producing anything (seen right after installing LibreOffice),
                # so one failed attempt is retried before reporting an error.
                attempts = 2
                for attempt in range(1, attempts + 1):
                    log.info("Running (attempt %d): %s", attempt, " ".join(cmd))
                    try:
                        output = self._run_process(cmd, src, report, cancel_event, start_pct, end_pct)
                    except ConversionFailedError:
                        if attempt == attempts:
                            raise
                        log.warning("LibreOffice failed on attempt %d; retrying", attempt)
                        continue
                    pdf = _find_output_pdf(out_dir)
                    if pdf is not None:
                        report(end_pct, "Conversion finished")
                        return pdf
                    if attempt < attempts:
                        log.warning("LibreOffice produced no PDF on attempt %d; retrying", attempt)
                raise ConversionFailedError(
                    f"LibreOffice could not convert \u201c{src.name}\u201d. The file may be damaged or use "
                    "features LibreOffice cannot read.",
                    details=output.strip(),
                )
            except BaseException:
                shutil.rmtree(job, ignore_errors=True)
                raise
        finally:
            self._lock.release()

    def _run_process(
        self,
        cmd: list[str],
        src: Path,
        report: ProgressCallback,
        cancel_event: Optional[threading.Event],
        start_pct: int,
        end_pct: int,
    ) -> str:
        creationflags = 0
        startupinfo = None
        if sys.platform == "win32":
            creationflags = subprocess.CREATE_NO_WINDOW | subprocess.CREATE_NEW_PROCESS_GROUP
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        try:
            proc = subprocess.Popen(
                cmd,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                creationflags=creationflags,
                startupinfo=startupinfo,
            )
        except OSError as exc:
            raise LibreOfficeNotFoundError(
                f"LibreOffice could not be started ({exc.strerror or exc}).\n\n" + LIBREOFFICE_INSTALL_HELP,
                details=str(exc),
            ) from exc

        # LibreOffice reports no progress, so show a smooth estimate based on
        # elapsed time and file size (larger decks take longer).
        size_mb = max(src.stat().st_size / (1 << 20), 0.1)
        expected = 8.0 + 2.5 * size_mb
        span = end_pct - start_pct - 5
        started = time.monotonic()
        chunks: list[bytes] = []
        while True:
            try:
                out, _ = proc.communicate(timeout=0.25)
                if out:
                    chunks.append(out)
                break
            except subprocess.TimeoutExpired:
                pass
            elapsed = time.monotonic() - started
            if cancel_event is not None and cancel_event.is_set():
                _kill_tree(proc)
                raise ConversionCancelledError("The conversion was cancelled.")
            if elapsed > self.timeout:
                _kill_tree(proc)
                raise ConversionTimeoutError(
                    f"LibreOffice did not finish converting \u201c{src.name}\u201d within {int(self.timeout)} seconds. "
                    "The file may be very large or damaged. Try again, or increase the timeout."
                )
            pct = start_pct + 5 + int(span * (1 - math.exp(-elapsed / expected)))
            report(min(pct, end_pct - 1), f"Converting with LibreOffice\u2026 ({int(elapsed)} s)")

        text = b"".join(chunks).decode("utf-8", errors="replace")
        log.info("LibreOffice exited with %s: %s", proc.returncode, text.strip())
        if proc.returncode not in (0, None):
            raise ConversionFailedError(
                f"LibreOffice reported an error while converting \u201c{src.name}\u201d (exit code {proc.returncode}). "
                "The file may be damaged or unsupported.",
                details=text.strip(),
            )
        return text


def _find_output_pdf(out_dir: Path) -> Optional[Path]:
    """Return the valid, non-empty PDF LibreOffice wrote to ``out_dir``, if any."""
    pdf = out_dir / "input.pdf"
    if not pdf.is_file():
        pdfs = list(out_dir.glob("*.pdf"))
        pdf = pdfs[0] if pdfs else pdf
    if pdf.is_file() and pdf.stat().st_size > 0 and is_pdf_file(pdf):
        return pdf
    for stale in out_dir.glob("*"):  # clear junk before a retry
        try:
            stale.unlink()
        except OSError:
            pass
    return None


def _validate_pdf(p: Path, head: bytes) -> None:
    from .pdf_handler import PasswordProtectedPdfError, PdfError, get_pdf_info

    if _PDF_MAGIC not in head:
        raise CorruptedFileError(f"\u201c{p.name}\u201d is not a valid PDF file or it is damaged.")
    try:
        get_pdf_info(p)
    except PasswordProtectedPdfError as exc:
        raise EncryptedFileError(
            f"\u201c{p.name}\u201d is password-protected and cannot be previewed.", details=str(exc)
        ) from exc
    except PdfError as exc:
        raise CorruptedFileError(f"\u201c{p.name}\u201d is damaged and cannot be opened.", details=str(exc)) from exc


def _check_cancel(event: Optional[threading.Event]) -> None:
    if event is not None and event.is_set():
        raise ConversionCancelledError("The conversion was cancelled.")


def _kill_tree(proc: subprocess.Popen) -> None:
    """Kill LibreOffice and its child processes (soffice.exe spawns soffice.bin)."""
    if proc.poll() is not None:
        return
    if sys.platform == "win32":
        subprocess.run(
            ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
    try:
        proc.kill()
    except OSError:
        pass
    try:
        proc.communicate(timeout=10)
    except (subprocess.TimeoutExpired, OSError, ValueError):
        pass


def _count_pages(pdf: Path) -> int:
    from .pdf_handler import get_pdf_info, PdfError

    try:
        return get_pdf_info(pdf).page_count
    except PdfError as exc:
        raise ConversionFailedError("The generated PDF is invalid.", details=str(exc)) from exc


#: Clearer name now that Word documents are supported too.
DocumentConverter = PowerPointConverter
