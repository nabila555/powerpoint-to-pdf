"""Render assets/icons/app.svg to app.png and a multi-size app.ico.

Run:  .venv\\Scripts\\python scripts\\make_icon.py
Requires PySide6 (QtSvg) and Pillow (installed via requirements-dev.txt).
"""

from __future__ import annotations

import io
import sys
from pathlib import Path

from PIL import Image
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, Qt
from PySide6.QtGui import QGuiApplication, QImage, QPainter
from PySide6.QtSvg import QSvgRenderer

ICON_DIR = Path(__file__).resolve().parent.parent / "assets" / "icons"
SIZES = (16, 24, 32, 48, 64, 128, 256)


def render(renderer: QSvgRenderer, size: int) -> Image.Image:
    img = QImage(size, size, QImage.Format.Format_ARGB32)
    img.fill(Qt.GlobalColor.transparent)
    painter = QPainter(img)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
    renderer.render(painter)
    painter.end()
    data = QByteArray()
    buf = QBuffer(data)
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    return Image.open(io.BytesIO(bytes(data))).convert("RGBA")


def main() -> int:
    app = QGuiApplication.instance() or QGuiApplication(sys.argv[:1])  # noqa: F841 (needed for fonts)
    renderer = QSvgRenderer(str(ICON_DIR / "app.svg"))
    if not renderer.isValid():
        print("app.svg could not be parsed", file=sys.stderr)
        return 1
    big = render(renderer, 256)
    big.save(ICON_DIR / "app.png")
    images = [render(renderer, s) for s in SIZES]
    images[-1].save(ICON_DIR / "app.ico", sizes=[(s, s) for s in SIZES], append_images=images[:-1])
    print(f"Wrote {ICON_DIR / 'app.png'} and {ICON_DIR / 'app.ico'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
