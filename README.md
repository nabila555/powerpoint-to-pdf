# PowerPoint to PDF Converter

A free, open-source Windows desktop app that converts PowerPoint presentations to PDF — **no Microsoft Office
required**. Drop in a `.pptx` or `.ppt` file, preview the slides, and save a PDF in one click.

![Slide preview in dark mode](screenshots/preview-dark.png)

<sub>Screenshot taken with the test renderer, which draws slide titles only. With LibreOffice installed, the
preview shows the full slide content.</sub>

## Features

- Drag and drop a presentation, or browse for one with **Select PowerPoint**
- Preview every slide with thumbnails and previous/next navigation
- Choose where the PDF is saved and what it is called
- Progress bar with a **Cancel** button; the window stays responsive while converting
- **Open PDF** and **Open Output Folder** buttons once the conversion is done
- Light and dark mode
- Slide order is always preserved
- Your original presentation is never changed, moved or deleted
- Clear messages for damaged, unsupported or password-protected files

Supported formats: `.pptx`, `.ppt`, `.pptm`, `.ppsx`, `.pps`

## Requirements

| Requirement | Notes |
| --- | --- |
| Windows 10 or 11 (64-bit) | |
| [Python 3.10 – 3.13](https://www.python.org/downloads/) | During installation, tick **"Add python.exe to PATH"**. |
| [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/) (free) | Does the actual conversion. Must be installed separately. |
| [Git](https://git-scm.com/download/win) | Only needed to clone the project. You can also download it as a ZIP. |

The easiest way to install LibreOffice is from PowerShell:

```powershell
winget install --id TheDocumentFoundation.LibreOffice -e
```

## Installation

**1. Download the project**

```powershell
git clone https://github.com/nabila555/powerpoint-to-pdf.git
cd powerpoint-to-pdf
```

No Git? On the GitHub page click **Code → Download ZIP**, extract it, and open PowerShell in the extracted folder.

**2. Install the dependencies**

```powershell
scripts\setup.bat
```

This creates a private Python environment in `.venv`, installs everything the app needs, and checks that
LibreOffice can be found. It only needs to be run once.

## Running the app

```powershell
scripts\run.bat
```

## Converting a presentation

1. Drag a PowerPoint file onto the window, or click **Select PowerPoint**.
2. Wait a moment for the slide preview to appear. Use the arrows or click a thumbnail to browse slides.
3. *(Optional)* Change **Save to folder** or **PDF file name**. By default the PDF is saved next to the original.
4. Click **Convert to PDF**.
5. When the success message appears, click **Open PDF** or **Open Output Folder**.

### Keyboard shortcuts

| Shortcut | Action |
| --- | --- |
| `Ctrl+O` | Select a presentation |
| `Ctrl+Enter` | Convert to PDF |
| `←` / `→` | Previous / next slide |
| `Esc` | Cancel the current conversion |
| `Ctrl+T` | Switch light / dark mode |

### Command line (optional)

You can also convert without opening the window:

```powershell
.venv\Scripts\python main.py --convert "C:\Slides\deck.pptx" -o "C:\Slides\deck.pdf"
```

Add `--overwrite` to replace an existing PDF. Run `.venv\Scripts\python main.py --check` to confirm LibreOffice
is detected.

## Troubleshooting

| Problem | Solution |
| --- | --- |
| **"LibreOffice not found"** | Install LibreOffice, then click **Check again** in the app. If it is installed in a custom location, click **Locate soffice.exe…** and select `soffice.exe` from LibreOffice's `program` folder. |
| **`setup.bat` says Python was not found** | Install Python 3.12 from python.org with **"Add python.exe to PATH"** ticked, then open a new PowerShell window. |
| **"Could not write … close it"** | The PDF is open in another program. Close it, or choose **Keep both** when asked. |
| **Password-protected file** | Remove the password in the program that created the presentation, then try again. |
| **Conversion takes very long** | Large presentations can take a few minutes. On the command line you can raise the limit with `--timeout 900`. |
| **Fonts look different** | LibreOffice replaces fonts that are not installed on your PC. Install the fonts used in the presentation. |

Log files are stored in `%LOCALAPPDATA%\PowerPointToPDF\logs\app.log` and are useful when reporting a problem.

## For developers

<details>
<summary>Running tests, building the EXE and creating an installer</summary>

### Run the tests

```powershell
.venv\Scripts\python -m pytest
```

The tests use a stand-in for LibreOffice (`tests/fake_soffice.py`), so they run even without LibreOffice
installed.

### Build a standalone EXE

```powershell
scripts\build.bat            # folder build: dist\PowerPointToPDF\PowerPointToPDF.exe
scripts\build.bat onefile    # single file:  dist\PowerPointToPDF.exe (starts more slowly)
```

LibreOffice is not bundled inside the EXE; it must still be installed on the computer that runs it.

### Create a Windows installer (optional)

1. Build the folder version with `scripts\build.bat`.
2. Install [Inno Setup 6](https://jrsoftware.org/isinfo.php).
3. Run `"C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer\PowerPointToPDF.iss`.

The installer is written to `installer\Output\`.

### Project structure

```
main.py                 App entry point and command-line mode
converter/              Conversion engine (LibreOffice) and PDF handling (PyMuPDF)
ui/                     PySide6 user interface, themes and background workers
assets/icons/           Application icon
scripts/                setup, run and build scripts
installer/              Inno Setup installer script
tests/                  Automated tests
```

### How it works

The app copies your presentation into a temporary folder and runs LibreOffice in headless mode
(`soffice --headless --convert-to pdf`) on that copy. It then checks that a valid PDF was produced and
saves it to the folder you chose. Slide previews are rendered from the PDF with PyMuPDF.

</details>

## License

This project is released under the [MIT License](LICENSE).

It relies on third-party software with its own licenses: LibreOffice (MPL 2.0), PySide6 (LGPL v3) and
PyMuPDF (AGPL v3).
