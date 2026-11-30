"""Locating bundled assets both from source and from a PyInstaller build."""

from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtGui import QIcon


def base_dir() -> Path:
    """Project root when running from source; the bundle dir when frozen."""
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
    return Path(__file__).resolve().parent.parent


def asset_path(*parts: str) -> Path:
    return base_dir().joinpath("assets", *parts)


def app_icon() -> QIcon:
    icon = QIcon()
    for name in ("app.ico", "app.png", "app.svg"):
        path = asset_path("icons", name)
        if path.is_file():
            icon.addFile(str(path))
    return icon


def human_size(num_bytes: int) -> str:
    size = float(num_bytes)
    for unit in ("bytes", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{int(size)} {unit}" if unit == "bytes" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} GB"
