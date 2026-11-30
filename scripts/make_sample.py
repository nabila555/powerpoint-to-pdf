"""Create a sample presentation for trying the converter.

Usage:  .venv\\Scripts\\python scripts\\make_sample.py [output.pptx] [--slides N]
Requires python-pptx (installed via requirements-dev.txt).
"""

from __future__ import annotations

import argparse
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt


def make_sample(path: Path, slides: int = 5) -> Path:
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
        for line in ("Slide order must be preserved in the PDF", "Unicode check: café • naïve • Ünïcödé • বাংলা",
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


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", nargs="?", default="sample.pptx")
    parser.add_argument("--slides", type=int, default=5)
    args = parser.parse_args()
    print(f"Wrote {make_sample(Path(args.output), max(1, args.slides))}")


if __name__ == "__main__":
    main()
