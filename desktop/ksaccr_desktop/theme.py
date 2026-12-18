"""Apply a theme to the running application, at start and whenever the user chooses another (#944).

The style sheet does most of the work; the palette paints what a style sheet does not reach (the calendar
popup of a date field, menus, message boxes, tooltips, scroll bars). Light keeps the platform's own style and
palette, so it looks as before; Dark uses Qt's Fusion style, which follows the palette on every platform, with
a palette built from the Dark tokens. No colour is written here: each comes from the token set.
"""
from __future__ import annotations

from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication, QStyleFactory

from .stylesheet import build_stylesheet
from .tokens import LIGHT, Tokens

NATIVE_STYLE = "ksaccr_native_style"    # application property: the style Qt started with


def palette(tokens: Tokens) -> QPalette:
    """The palette of a token set: window, fields, text, buttons, selection, tooltips, links, disabled text."""
    result = QPalette()
    roles = {
        QPalette.ColorRole.Window: tokens.window_bg, QPalette.ColorRole.WindowText: tokens.text,
        QPalette.ColorRole.Base: tokens.card_bg, QPalette.ColorRole.AlternateBase: tokens.row_alt_bg,
        QPalette.ColorRole.Text: tokens.text, QPalette.ColorRole.PlaceholderText: tokens.text_muted,
        QPalette.ColorRole.Button: tokens.card_bg, QPalette.ColorRole.ButtonText: tokens.text,
        QPalette.ColorRole.Highlight: tokens.selection_bg, QPalette.ColorRole.HighlightedText: tokens.text,
        QPalette.ColorRole.ToolTipBase: tokens.card_bg, QPalette.ColorRole.ToolTipText: tokens.text,
        QPalette.ColorRole.Link: tokens.accent_text, QPalette.ColorRole.BrightText: tokens.error_text,
        QPalette.ColorRole.Light: tokens.border, QPalette.ColorRole.Midlight: tokens.border,
        QPalette.ColorRole.Mid: tokens.border, QPalette.ColorRole.Dark: tokens.nav_bg,
        QPalette.ColorRole.Shadow: tokens.window_bg,
    }
    for role, colour in roles.items():
        result.setColor(role, QColor(colour))
    for role in (QPalette.ColorRole.Text, QPalette.ColorRole.WindowText, QPalette.ColorRole.ButtonText):
        result.setColor(QPalette.ColorGroup.Disabled, role, QColor(tokens.disabled_text))
    return result


def apply_theme(app: QApplication, tokens: Tokens) -> None:
    """Style the whole application with a token set, at once: every open window and dialog follows."""
    native = app.property(NATIVE_STYLE)
    if not native:
        native = app.style().name()
        app.setProperty(NATIVE_STYLE, native)
    if tokens.name == LIGHT.name:
        style = QStyleFactory.create(str(native))
        if style is not None and app.style().name() != native:
            app.setStyle(style)
        app.setPalette(app.style().standardPalette())
    else:
        if app.style().name().lower() != "fusion":
            fusion = QStyleFactory.create("Fusion")
            if fusion is not None:
                app.setStyle(fusion)
        app.setPalette(palette(tokens))
    app.setStyleSheet(build_stylesheet(tokens))
