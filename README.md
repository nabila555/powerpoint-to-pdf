# PowerPoint to PDF Converter

A free, open-source Windows 11 desktop app that converts PowerPoint presentations (`.pptx`, `.ppt`, `.pptm`,
`.ppsx`, `.pps`) to PDF **without Microsoft Office**. It uses [LibreOffice](https://www.libreoffice.org/)
in headless mode as the conversion engine and shows a slide-by-slide preview before you save.

![Preview in dark mode](screenshots/preview-dark.png)

| LibreOffice missing (light mode) |
| --- |
| ![Missing LibreOffice banner](screenshots/missing-libreoffice-light.png) |

> The slide images in `preview-dark.png` come from the test suite's stand-in renderer
> (`tests/fake_soffice.py`), which draws only slide titles. With LibreOffice installed the preview shows the
> real slide content.

## Features

- **Drag & drop** a presentation anywhere on the window, or use **Select PowerPoint** (Ctrl+O).
- **Slide preview**: thumbnail strip, large preview, slide counter, previous/next buttons and keyboard
  navigation (← → / Page Up / Page Down / Home / End).
- **Convert to PDF** with a progress bar and **Cancel** (Esc). Conversion runs on a background thread, so the
  window never freezes.
- Choose the **output folder** and **rename** the PDF. If the file exists you can *Replace* it or *Keep both*.
- **Open PDF** and **Open Output Folder** (selects the file in Explorer) after conversion.
- **Light / dark mode** (Ctrl+T), following the Windows setting on first start.
- Non-blocking **success/error notifications** with a *Details…* button for technical output.
- Slide order is preserved (one PDF page per slide, in order).
- **Safe by design**: the original file is never modified, moved or deleted. Conversion happens on a private
  copy in a temporary folder and the finished PDF is written atomically.
- Graceful handling of missing files, wrong file types, damaged files, password-protected files, permission
  errors, a locked/open output PDF, timeouts and LibreOffice failures.
- Optional command-line mode for scripts: `python main.py --convert deck.pptx -o deck.pdf`.

## Architecture

```
main.py                      Entry point: logging, GUI start-up, CLI mode (--convert / --check)
converter/                   Qt-free engine (usable from CLI and tests)
  powerpoint_converter.py    LibreOffice discovery, input validation, headless conversion, safe output
  pdf_handler.py             PyMuPDF: PDF info, page count, page rendering for thumbnails/preview
ui/                          PySide6 user interface
  main_window.py             Dashboard, preview orchestration, conversion flow, notifications
  widgets.py                 DropZone, Toast notification, SlidePreview panel
  workers.py                 TaskWorker run on a QThread (progress, cancel, streamed thumbnails)
  styles.py                  Windows 11-style light and dark themes (QSS + palette)
  resources.py               Asset paths that work from source and from a PyInstaller build
assets/icons/                App icon (SVG source, PNG, multi-size ICO)
scripts/                     setup.bat, run.bat, build.bat, make_icon.py, make_sample.py
installer/                   Inno Setup script for an optional Windows installer
tests/                       pytest suite (engine, PDF handler, headless GUI tests)
```

**How a conversion works**

1. `validate_input()` checks the file exists, is readable, has a supported extension and the right internal
   format (ZIP with `ppt/presentation.xml` for `.pptx`; OLE2 for `.ppt`; detects password-protected files).
2. The file is copied into a fresh job folder under `%LOCALAPPDATA%\PowerPointToPDF\work` with an ASCII name.
3. LibreOffice runs as
   `soffice --headless --convert-to pdf:impress_pdf_Export --outdir <job>\out <copy>` with its **own temporary
   user profile** (`-env:UserInstallation=…`), so it works even when LibreOffice is already open.
   The process is polled for cancel/timeout and killed (whole process tree) if needed.
4. Success is decided by checking that a real PDF was produced (LibreOffice can exit with code 0 on failure).
5. The PDF is copied to `<output>.part` and renamed into place, then the job folder is deleted.

The preview uses the same conversion into a session folder, then PyMuPDF renders thumbnails on the worker
thread and the large preview on demand. When you click **Convert to PDF** after previewing an unchanged file,
the preview PDF is reused, so the second step is instant.

**Tech choices**

| Need | Choice | Why |
| --- | --- | --- |
| GUI | PySide6 (Qt 6, LGPL) | Native-feeling Windows UI, threads, drag & drop, high-DPI; official Qt binding |
| Conversion | LibreOffice headless | Best free PowerPoint renderer; no Microsoft Office needed |
| PDF info & thumbnails | PyMuPDF | Fast page rendering and metadata with no external tools |
| Packaging | PyInstaller (+ optional Inno Setup) | Standard way to ship a Python app as a Windows `.exe` |

## Requirements

- Windows 10 or 11 (64-bit). The engine also works on macOS/Linux, but the scripts target Windows.
- Python **3.10 – 3.13** to run from source (PySide6 wheels may lag behind the newest Python release).
- **LibreOffice 7.x or newer** — an external dependency that must be installed separately (free):
  - Download: <https://www.libreoffice.org/download/download-libreoffice/>, or
  - `winget install --id TheDocumentFoundation.LibreOffice -e`

  The app looks for `soffice.exe` in this order: a path you picked with **Locate soffice.exe…**, the
  `PPT2PDF_SOFFICE` environment variable, `PATH`, `C:\Program Files\LibreOffice\program`,
  `C:\Program Files (x86)\LibreOffice\program`, versioned `LibreOffice*` folders, and the Windows registry.
  If it is missing, the app shows an install banner and conversion buttons stay disabled.

## Install (from source)

```powershell
git clone https://github.com/<your-user>/powerpoint-to-pdf.git
cd powerpoint-to-pdf
scripts\setup.bat
```

`setup.bat` creates `.venv`, installs `requirements-dev.txt` and checks for LibreOffice. Manual alternative:

```powershell
py -3.12 -m venv .venv
.venv\Scripts\python -m pip install -r requirements-dev.txt
```

## Run

```powershell
scripts\run.bat
```

or `.venv\Scripts\python main.py` (optionally followed by a file path to open it straight away).

## Convert a presentation

1. Drag a `.pptx`/`.ppt` onto the window, or click **Select PowerPoint**.
2. The slides appear in the preview; browse them with the arrows or thumbnails (**View PowerPoint** jumps back
   to slide 1 or regenerates the preview).
3. Optionally change **Save to folder** and **PDF file name**.
4. Click **Convert to PDF** and wait for the notification.
5. Click **Open PDF** or **Open Output Folder**.

Command line (no window):

```powershell
.venv\Scripts\python main.py --convert "C:\Slides\deck.pptx" -o "C:\Slides\deck.pdf" --overwrite
.venv\Scripts\python main.py --check
```

Need a test file? `.venv\Scripts\python scripts\make_sample.py samples\sample.pptx --slides 8`

## Tests

```powershell
.venv\Scripts\python -m pytest
```

The suite uses `tests/fake_soffice.py`, a stand-in for LibreOffice, so it runs without LibreOffice. It covers
validation, slide order, overwrite rules, failures, timeout, cancel, read-only sources and the GUI flow
(headless via `QT_QPA_PLATFORM=offscreen`).

## Build the EXE

```powershell
scripts\build.bat            # one-folder build: dist\PowerPointToPDF\PowerPointToPDF.exe (recommended)
scripts\build.bat onefile    # single file:      dist\PowerPointToPDF.exe (slower start-up)
```

The script runs the tests, then PyInstaller with `--windowed`, the app icon and the `assets` folder. Unused Qt
modules (WebEngine, QML, Multimedia…) are excluded to keep the size down. LibreOffice is **not** bundled
(it is ~350 MB and has its own licence); users install it once.

The built app writes logs to `%LOCALAPPDATA%\PowerPointToPDF\logs\app.log`.

## Windows installer (optional)

1. Build the one-folder app: `scripts\build.bat`
2. Install [Inno Setup 6](https://jrsoftware.org/isinfo.php).
3. Compile: `"C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer\PowerPointToPDF.iss`
4. The installer is written to `installer\Output\PowerPointToPDF-Setup-1.0.0.exe`. It creates Start menu (and
   optional desktop) shortcuts, and offers to open the LibreOffice download page if LibreOffice is missing.

Unsigned executables may trigger Windows SmartScreen ("More info" → "Run anyway"). Sign the EXE and installer
with a code-signing certificate for public distribution.

## Troubleshooting

| Problem | Fix |
| --- | --- |
| "LibreOffice not found" | Install LibreOffice, then click **Check again**, or **Locate soffice.exe…** for custom installs. |
| Conversion times out | Very large decks can take minutes; try again or use `--timeout 900` on the CLI. |
| "Could not write … close it" | The PDF is open in a viewer that locks it — close it, or choose *Keep both*. |
| Password-protected file | Remove the password in the app that created it, then convert. |
| Fonts look different | LibreOffice substitutes fonts that are not installed; install the fonts used in the deck. |

## Upload to GitHub

Create an **empty** repository on GitHub (no README/licence), then from the project folder:

```powershell
git init -b main
git add .
git commit -m "Initial release: PowerPoint to PDF Converter"
git remote add origin https://github.com/<your-user>/powerpoint-to-pdf.git
git push -u origin main
```

Or with the GitHub CLI: `gh repo create powerpoint-to-pdf --public --source . --push`.
`.gitignore` already excludes `.venv`, `build`, `dist` and generated PDFs. Never commit tokens or passwords —
GitHub sign-in is handled by Git Credential Manager or `gh auth login`.

To publish the EXE, zip `dist\PowerPointToPDF` (or attach the installer) to a GitHub **Release** rather than
committing binaries.

## License

[MIT](LICENSE). LibreOffice is a separate product under the MPL 2.0; PySide6 is LGPL v3; PyMuPDF is AGPL v3
(or commercial) — if you redistribute builds, comply with those licences (for example by publishing your
source, which this repository does).
