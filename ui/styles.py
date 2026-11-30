"""Windows 11 (Fluent-inspired) light and dark themes as Qt style sheets."""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication


@dataclass(frozen=True)
class Theme:
    name: str
    window: str
    surface: str
    surface_alt: str
    surface_hover: str
    border: str
    border_strong: str
    text: str
    text_secondary: str
    text_disabled: str
    accent: str
    accent_hover: str
    accent_pressed: str
    accent_text: str
    accent_soft: str
    success: str
    success_bg: str
    error: str
    error_bg: str
    warning: str
    warning_bg: str
    info_bg: str
    selection: str


LIGHT = Theme(
    name="light",
    window="#F3F3F3",
    surface="#FFFFFF",
    surface_alt="#F9F9F9",
    surface_hover="#F0F0F0",
    border="#E5E5E5",
    border_strong="#C9C9C9",
    text="#1B1B1B",
    text_secondary="#5F5F5F",
    text_disabled="#A0A0A0",
    accent="#C43E1C",
    accent_hover="#AD3618",
    accent_pressed="#932E14",
    accent_text="#FFFFFF",
    accent_soft="#FBEAE5",
    success="#0F7B0F",
    success_bg="#DFF6DD",
    error="#C42B1C",
    error_bg="#FDE7E9",
    warning="#9D5D00",
    warning_bg="#FFF4CE",
    info_bg="#E8F1FB",
    selection="#F6D3C8",
)

DARK = Theme(
    name="dark",
    window="#202020",
    surface="#2B2B2B",
    surface_alt="#272727",
    surface_hover="#353535",
    border="#3A3A3A",
    border_strong="#505050",
    text="#FFFFFF",
    text_secondary="#C8C8C8",
    text_disabled="#6E6E6E",
    accent="#FF7A4D",
    accent_hover="#FF8F68",
    accent_pressed="#E86A40",
    accent_text="#1B1B1B",
    accent_soft="#3D2A23",
    success="#6CCB5F",
    success_bg="#393D1B",
    error="#FF99A4",
    error_bg="#442726",
    warning="#FCE100",
    warning_bg="#433519",
    info_bg="#1F2F3F",
    selection="#5A3426",
)

THEMES = {"light": LIGHT, "dark": DARK}

FONT_FAMILY = '"Segoe UI Variable Text", "Segoe UI", "Helvetica Neue", Arial, sans-serif'


def build_stylesheet(t: Theme) -> str:
    return f"""
* {{
    font-family: {FONT_FAMILY};
    font-size: 10pt;
    color: {t.text};
}}
QMainWindow, QWidget#Root {{ background: {t.window}; }}
QToolTip {{
    background: {t.surface}; color: {t.text}; border: 1px solid {t.border_strong};
    padding: 4px 8px; border-radius: 4px;
}}

/* ---- header ---------------------------------------------------------- */
QLabel#AppTitle {{ font-size: 17pt; font-weight: 600; }}
QLabel#AppSubtitle {{ color: {t.text_secondary}; }}
QLabel#StatusPill {{
    border-radius: 11px; padding: 3px 12px; font-size: 9pt; font-weight: 600;
}}
QLabel#StatusPill[state="ok"] {{ background: {t.success_bg}; color: {t.success}; }}
QLabel#StatusPill[state="missing"] {{ background: {t.error_bg}; color: {t.error}; }}

/* ---- cards ----------------------------------------------------------- */
QFrame#Card {{
    background: {t.surface}; border: 1px solid {t.border}; border-radius: 8px;
}}
QLabel#CardTitle {{ font-size: 11pt; font-weight: 600; }}
QLabel#Muted, QLabel#FieldLabel {{ color: {t.text_secondary}; }}
QLabel#FieldLabel {{ font-size: 9pt; font-weight: 600; }}
QLabel#ValueLabel {{ font-weight: 600; }}

/* ---- LibreOffice banner ---------------------------------------------- */
QFrame#Banner {{
    background: {t.warning_bg}; border: 1px solid {t.border}; border-radius: 8px;
}}
QLabel#BannerTitle {{ font-weight: 700; color: {t.text}; }}
QLabel#BannerText {{ color: {t.text}; }}

/* ---- drop zone ------------------------------------------------------- */
QFrame#DropZone {{
    background: {t.surface_alt}; border: 2px dashed {t.border_strong}; border-radius: 10px;
}}
QFrame#DropZone:hover {{ border-color: {t.accent}; }}
QFrame#DropZone[dragActive="true"] {{
    background: {t.accent_soft}; border: 2px dashed {t.accent};
}}
QFrame#DropZone[dragInvalid="true"] {{
    background: {t.error_bg}; border: 2px dashed {t.error};
}}
QLabel#DropIcon {{ font-size: 30pt; color: {t.accent}; }}
QLabel#DropTitle {{ font-size: 12pt; font-weight: 600; }}
QLabel#DropHint {{ color: {t.text_secondary}; }}

/* ---- buttons --------------------------------------------------------- */
QPushButton {{
    background: {t.surface}; border: 1px solid {t.border_strong}; border-radius: 5px;
    padding: 7px 14px; min-height: 18px;
}}
QPushButton:hover {{ background: {t.surface_hover}; }}
QPushButton:pressed {{ background: {t.border}; }}
QPushButton:disabled {{ color: {t.text_disabled}; background: {t.surface_alt}; border-color: {t.border}; }}
QPushButton:focus {{ outline: none; border: 1px solid {t.accent}; }}
QPushButton#Primary {{
    background: {t.accent}; color: {t.accent_text}; border: 1px solid {t.accent}; font-weight: 600;
    padding: 9px 18px;
}}
QPushButton#Primary:hover {{ background: {t.accent_hover}; border-color: {t.accent_hover}; }}
QPushButton#Primary:pressed {{ background: {t.accent_pressed}; }}
QPushButton#Primary:disabled {{ background: {t.border}; border-color: {t.border}; color: {t.text_disabled}; }}
QPushButton#Subtle {{ background: transparent; border: 1px solid transparent; }}
QPushButton#Subtle:hover {{ background: {t.surface_hover}; border-color: {t.border}; }}
QPushButton#NavButton {{ font-size: 13pt; padding: 4px 14px; min-width: 24px; }}

/* ---- inputs ---------------------------------------------------------- */
QLineEdit {{
    background: {t.surface}; border: 1px solid {t.border_strong}; border-bottom: 2px solid {t.border_strong};
    border-radius: 5px; padding: 6px 8px; selection-background-color: {t.selection};
    selection-color: {t.text};
}}
QLineEdit:focus {{ border-bottom: 2px solid {t.accent}; }}
QLineEdit:disabled {{ color: {t.text_disabled}; background: {t.surface_alt}; }}

/* ---- progress -------------------------------------------------------- */
QProgressBar {{
    background: {t.border}; border: none; border-radius: 3px; height: 6px; max-height: 6px;
    text-align: center; color: transparent;
}}
QProgressBar::chunk {{ background: {t.accent}; border-radius: 3px; }}

/* ---- preview --------------------------------------------------------- */
QLabel#SlideView {{
    background: {t.surface_alt}; border: 1px solid {t.border}; border-radius: 6px;
}}
QLabel#SlideCounter {{ font-weight: 600; min-width: 110px; }}
QListWidget#Thumbnails {{
    background: {t.surface_alt}; border: 1px solid {t.border}; border-radius: 6px; padding: 6px;
    outline: none;
}}
QListWidget#Thumbnails::item {{
    border: 2px solid transparent; border-radius: 6px; padding: 4px; margin: 2px; color: {t.text_secondary};
}}
QListWidget#Thumbnails::item:hover {{ background: {t.surface_hover}; }}
QListWidget#Thumbnails::item:selected {{
    border: 2px solid {t.accent}; background: {t.accent_soft}; color: {t.text};
}}

/* ---- toast ----------------------------------------------------------- */
QFrame#Toast {{
    border-radius: 8px; border: 1px solid {t.border_strong}; background: {t.surface};
}}
QFrame#Toast[kind="success"] {{ background: {t.success_bg}; border-color: {t.success}; }}
QFrame#Toast[kind="error"] {{ background: {t.error_bg}; border-color: {t.error}; }}
QFrame#Toast[kind="info"] {{ background: {t.info_bg}; }}
QLabel#ToastIcon {{ font-size: 14pt; font-weight: 700; }}
QFrame#Toast[kind="success"] QLabel#ToastIcon {{ color: {t.success}; }}
QFrame#Toast[kind="error"] QLabel#ToastIcon {{ color: {t.error}; }}
QLabel#ToastTitle {{ font-weight: 700; }}

/* ---- scrollbars (thin, Fluent-like) ----------------------------------- */
QScrollBar:horizontal {{ height: 8px; background: transparent; margin: 0; }}
QScrollBar:vertical {{ width: 8px; background: transparent; margin: 0; }}
QScrollBar::handle {{ background: {t.border_strong}; border-radius: 4px; min-width: 24px; min-height: 24px; }}
QScrollBar::handle:hover {{ background: {t.text_disabled}; }}
QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}

QSplitter::handle {{ background: transparent; }}
QMessageBox {{ background: {t.surface}; }}
"""


def apply_theme(app: QApplication, theme: Theme) -> None:
    """Apply palette + stylesheet so native dialogs match the theme as well."""
    pal = QPalette()
    pal.setColor(QPalette.ColorRole.Window, QColor(theme.window))
    pal.setColor(QPalette.ColorRole.WindowText, QColor(theme.text))
    pal.setColor(QPalette.ColorRole.Base, QColor(theme.surface))
    pal.setColor(QPalette.ColorRole.AlternateBase, QColor(theme.surface_alt))
    pal.setColor(QPalette.ColorRole.Text, QColor(theme.text))
    pal.setColor(QPalette.ColorRole.Button, QColor(theme.surface))
    pal.setColor(QPalette.ColorRole.ButtonText, QColor(theme.text))
    pal.setColor(QPalette.ColorRole.ToolTipBase, QColor(theme.surface))
    pal.setColor(QPalette.ColorRole.ToolTipText, QColor(theme.text))
    pal.setColor(QPalette.ColorRole.Highlight, QColor(theme.accent))
    pal.setColor(QPalette.ColorRole.HighlightedText, QColor(theme.accent_text))
    pal.setColor(QPalette.ColorRole.Link, QColor(theme.accent))
    pal.setColor(QPalette.ColorRole.PlaceholderText, QColor(theme.text_disabled))
    for role in (QPalette.ColorRole.Text, QPalette.ColorRole.ButtonText, QPalette.ColorRole.WindowText):
        pal.setColor(QPalette.ColorGroup.Disabled, role, QColor(theme.text_disabled))
    app.setPalette(pal)
    app.setStyleSheet(build_stylesheet(theme))
