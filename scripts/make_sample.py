"""Create a sample presentation (.pptx) or Word document (.docx) for trying the converter.

Usage:
    .venv\\Scripts\\python scripts\\make_sample.py [output.pptx] [--slides N]
    .venv\\Scripts\\python scripts\\make_sample.py report.docx [--slides N]   # N pages

The .pptx needs python-pptx (installed via requirements-dev.txt); the .docx is
written with the standard library only.
"""

from __future__ import annotations

import argparse
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

UNICODE_LINE = "Unicode check: café • naïve • Ünïcödé • বাংলা"


def make_sample(path: Path, slides: int = 5) -> Path:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)  # 16:9

    title = prs.slides.add_slide(prs.slide_layouts[0])
    title.shapes.title.text = "Sample Presentation"
    title.placeholders[1].text = "Generated for testing the PowerPoint to PDF Converter"

    for i in range(2, slides + 1):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = f"Slide {i}: Ordered content"
        body = slide.placeholders[1].text_frame
        body.text = f"This is slide number {i} of {slides}."
        for line in ("Slide order must be preserved in the PDF", UNICODE_LINE,
                     "Shapes and colours are rendered by LibreOffice"):
            para = body.add_paragraph()
            para.text = line
            para.level = 1
        box = slide.shapes.add_textbox(Inches(10.3), Inches(6.2), Inches(2.6), Inches(0.8))
        run = box.text_frame.paragraphs[0].add_run()
        run.text = f"#{i}"
        run.font.size = Pt(40)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0xC4, 0x3E, 0x1C)

    path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(path)
    return path


# --------------------------------------------------------------------- .docx
_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml"
    ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Target="word/document.xml"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"/>
</Relationships>"""


def _para(text: str, size_half_points: int = 24, bold: bool = False, page_break_before: bool = False) -> str:
    ppr = "<w:pPr><w:pageBreakBefore/></w:pPr>" if page_break_before else ""
    rpr = f"<w:rPr>{'<w:b/>' if bold else ''}<w:sz w:val=\"{size_half_points}\"/></w:rPr>"
    return f'<w:p>{ppr}<w:r>{rpr}<w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'


def make_sample_docx(path: Path, pages: int = 3) -> Path:
    """Write a minimal Word document with ``pages`` pages, each headed "Page N: ..."."""
    body = []
    for i in range(1, pages + 1):
        body.append(_para(f"Page {i}: Sample Word document", 36, bold=True, page_break_before=i > 1))
        body.append(_para(f"This is page {i} of {pages}. Page order must be preserved in the PDF."))
        body.append(_para(UNICODE_LINE))
    document = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="{_W}"><w:body>'
        + "".join(body)
        + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>'  # A4 portrait
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES)
        zf.writestr("_rels/.rels", _RELS)
        zf.writestr("word/document.xml", document)
    return path


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("output", nargs="?", default="sample.pptx", help="ends in .pptx or .docx")
    parser.add_argument("--slides", type=int, default=5, help="number of slides (or pages for .docx)")
    args = parser.parse_args()
    out, count = Path(args.output), max(1, args.slides)
    made = make_sample_docx(out, count) if out.suffix.lower() == ".docx" else make_sample(out, count)
    print(f"Wrote {made}")


if __name__ == "__main__":
    main()
