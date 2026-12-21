"""The Qt style sheet of the desktop application, built from a token set (#695).

Plain text, no Qt: a test reads it without PySide6. Every colour comes from the tokens; none is written here.
The object names (``nav``, ``card``, ``title`` ...) are what the pages set with ``setObjectName``.
"""
from __future__ import annotations

from .tokens import Tokens


def font_family(tokens: Tokens) -> str:
    """The font list as a style-sheet value."""
    return ", ".join(f"'{name}'" for name in tokens.font_families)


def build_stylesheet(t: Tokens) -> str:
    return f"""
QMainWindow, QWidget#page {{ background: {t.window_bg}; }}
QWidget {{ font-family: {font_family(t)}; font-size: 10pt; color: {t.text}; }}
QWidget#sidebar {{ background: {t.nav_bg}; }}
QListWidget#nav {{ background: {t.nav_bg}; border: none; margin: 0; padding: 0; outline: 0; }}
QListWidget#nav::item {{ background: {t.nav_bg}; color: {t.nav_text}; padding: 10px 18px;
    border-left: 3px solid {t.nav_bg}; }}
QListWidget#nav::item:selected {{ background: {t.nav_selected_bg}; color: {t.nav_selected_text};
    border-left: 3px solid {t.nav_selected_text}; font-weight: 700; }}
QListWidget#nav::item:hover {{ background: {t.nav_hover_bg}; }}
QLabel#brand {{ background: {t.nav_bg}; color: {t.nav_selected_text}; font-size: 15pt; font-weight: 600;
    padding: 18px 18px 6px 18px; }}
QLabel#brandsub {{ background: {t.nav_bg}; color: {t.nav_heading_text}; font-size: 8.5pt;
    padding: 0 18px 12px 18px; }}
QLabel#title {{ font-size: 18pt; font-weight: 700; color: {t.header_bg}; }}
QLabel#subtitle, QLabel#note, QLabel#kpilabel {{ color: {t.text_muted}; }}
QLabel#note, QLabel#kpilabel {{ font-size: 9pt; }}
QLabel#section {{ background: {t.header_bg}; color: {t.header_text}; font-size: 10.5pt; font-weight: 700;
    padding: 7px 12px; border-radius: 4px; }}
QLabel#kpi {{ font-size: 18pt; font-weight: 600; color: {t.header_bg}; }}
QLabel#badge {{ background: {t.accent_soft}; color: {t.accent_text}; border-radius: 9px; padding: 2px 10px;
    font-size: 8.5pt; }}
QLabel#planned {{ background: {t.accent_soft}; color: {t.accent_text}; border-radius: 9px; padding: 2px 10px;
    font-size: 8.5pt; font-weight: 700; }}
QLabel#warn {{ background: {t.warn_bg}; color: {t.warn_text}; border: 1px solid {t.warn_border};
    border-radius: 6px; padding: 8px 10px; }}
QLabel#error {{ background: {t.error_bg}; color: {t.error_text}; border: 1px solid {t.error_border};
    border-radius: 6px; padding: 8px 10px; font-weight: 600; }}
QLabel#ok {{ background: {t.ok_bg}; color: {t.ok_text}; border-radius: 9px; padding: 2px 10px; font-size: 8.5pt; }}
QTabWidget::pane {{ background: {t.card_bg}; border: 1px solid {t.border}; border-radius: 6px; }}
QScrollArea, QScrollArea > QWidget > QWidget {{ background: transparent; border: none; }}
QLineEdit[invalid="true"], QComboBox[invalid="true"] {{ border: 2px solid {t.error_border}; }}
QFrame#card {{ background: {t.card_bg}; border: 1px solid {t.border}; border-radius: 6px; }}
QTableView, QTreeWidget, QListWidget#log {{ background: {t.card_bg}; border: 1px solid {t.border};
    border-radius: 6px; gridline-color: {t.border}; selection-background-color: {t.selection_bg};
    selection-color: {t.text}; alternate-background-color: {t.row_alt_bg}; }}
QTableView::item {{ padding: 4px 10px; }}
QCalendarWidget QTableView {{ border: none; border-radius: 0; }}
QCalendarWidget QTableView::item {{ padding: 0; }}
QHeaderView::section {{ background: {t.header_bg}; color: {t.header_text}; border: none; padding: 7px;
    font-weight: 700; }}
QPushButton {{ background: {t.card_bg}; border: 1px solid {t.header_bg}; color: {t.header_bg};
    border-radius: 14px; padding: 6px 16px; font-weight: 700; }}
QPushButton:hover {{ background: {t.accent_soft}; }}
QPushButton:focus {{ border: 2px solid {t.accent}; }}
QPushButton#primary {{ background: {t.header_bg}; color: {t.header_text}; }}
QPushButton#primary:hover {{ background: {t.accent_text}; }}
QPushButton:disabled {{ color: {t.disabled_text}; border-color: {t.disabled_text}; background: {t.disabled_bg}; }}
QLineEdit, QComboBox, QDateEdit, QSpinBox {{ background: {t.card_bg}; border: 1px solid {t.text_muted};
    border-radius: 4px; padding: 1px 8px; }}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus, QSpinBox:focus {{ border: 2px solid {t.accent}; }}
QProgressBar {{ background: {t.disabled_bg}; border: none; border-radius: 4px; height: 8px; text-align: center; }}
QProgressBar::chunk {{ background: {t.accent}; border-radius: 4px; }}
QStatusBar {{ background: {t.card_bg}; border-top: 1px solid {t.border}; color: {t.text_muted}; }}
QScrollArea {{ background: {t.window_bg}; border: none; }}
"""
