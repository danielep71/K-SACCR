"""The style tokens of the desktop application (#695).

One named set of colours and the font, shared with the workbook where the two meet: the header colour is
the workbook's ``header_fill`` and the first font is its ``font``, both from ``docs/workbook/sheet-style.json``
(a test keeps them equal). No colour is written anywhere else: ``stylesheet.build_stylesheet`` builds the Qt
style sheet from a token set, and the pages carry no colour of their own. Each theme is one set in ``THEMES``:
``LIGHT``, the style of #897, and ``DARK`` (#944), a black window with light text, very dark grey cards, tables
and inputs whose edges stay visible, and blues that read on black in place of the navy. Only Light carries the
workbook's colour; the Dark header colour is a light blue, so its header text is dark.

``CONTRAST_PAIRS`` lists the text and background pairs that must keep a contrast of at least 4.5:1
(WCAG 2.1, 1.4.3); a test checks every set. A disabled control is exempt, as in WCAG.
"""
from __future__ import annotations

from dataclasses import dataclass, fields


@dataclass(frozen=True)
class Tokens:
    name: str
    font_families: tuple[str, ...]
    window_bg: str          # window and page background
    card_bg: str            # cards, tables, inputs
    border: str
    text: str
    text_muted: str
    header_bg: str          # table headers, section bars, primary buttons: the workbook's header fill
    header_text: str
    accent: str             # selection bar, progress, focus: a shape, never text
    accent_text: str        # accent as text on the window or on accent_soft
    accent_soft: str
    selection_bg: str
    row_alt_bg: str
    nav_bg: str             # sidebar
    nav_text: str
    nav_heading_text: str
    nav_hover_bg: str
    nav_selected_bg: str
    nav_selected_text: str
    warn_bg: str
    warn_text: str
    warn_border: str
    error_bg: str
    error_text: str
    error_border: str
    ok_bg: str
    ok_text: str
    disabled_text: str
    disabled_bg: str

    def colors(self) -> dict[str, str]:
        """Every colour of the set, by token name."""
        return {f.name: v for f in fields(self) if isinstance(v := getattr(self, f.name), str) and v.startswith("#")}


LIGHT = Tokens(
    name="Light",
    font_families=("Aptos", "Segoe UI", "Carlito", "DejaVu Sans"),
    window_bg="#F4F6FA", card_bg="#FFFFFF", border="#DCE3EE",
    text="#1B2430", text_muted="#5B6B82",
    header_bg="#1F3864", header_text="#FFFFFF",
    accent="#1F6FEB", accent_text="#1858C0", accent_soft="#E7F0FF",
    selection_bg="#DCE9FF", row_alt_bg="#F5F8FC",
    nav_bg="#0B2545", nav_text="#B8C7DD", nav_heading_text="#8FA6C8",
    nav_hover_bg="#102E55", nav_selected_bg="#1858C0", nav_selected_text="#FFFFFF",
    warn_bg="#FFF4E5", warn_text="#8A5300", warn_border="#F3D19E",
    error_bg="#FDECEC", error_text="#9B1C1C", error_border="#F5B5B5",
    ok_bg="#E8F5EC", ok_text="#1E6B3A",
    disabled_text="#6B7A90", disabled_bg="#E6EBF2")

DARK = Tokens(
    name="Dark",
    font_families=LIGHT.font_families,
    window_bg="#000000", card_bg="#141414", border="#646C7C",
    text="#E8ECF2", text_muted="#A9B4C4",
    header_bg="#8AB4F8", header_text="#0B1A30",
    accent="#4C8DFF", accent_text="#7FB0FF", accent_soft="#0F2A4D",
    selection_bg="#1E3A66", row_alt_bg="#1B1B1B",
    nav_bg="#0A0A0A", nav_text="#B8C7DD", nav_heading_text="#8FA6C8",
    nav_hover_bg="#1A2333", nav_selected_bg="#1F4FA0", nav_selected_text="#FFFFFF",
    warn_bg="#2E2210", warn_text="#FFC97A", warn_border="#8A6424",
    error_bg="#3A1414", error_text="#FF9C9C", error_border="#B54848",
    ok_bg="#0F2E1A", ok_text="#8EE0A8",
    disabled_text="#7D8796", disabled_bg="#1C1F24")

THEMES: dict[str, Tokens] = {LIGHT.name: LIGHT, DARK.name: DARK}
DEFAULT_THEME = LIGHT.name

# (foreground token, background token): each pair is text on its background and must reach 4.5:1.
CONTRAST_PAIRS: tuple[tuple[str, str], ...] = (
    ("text", "window_bg"), ("text", "card_bg"), ("text", "selection_bg"), ("text", "row_alt_bg"),
    ("text_muted", "window_bg"), ("text_muted", "card_bg"),
    ("header_text", "header_bg"), ("header_bg", "window_bg"), ("header_bg", "card_bg"),
    ("accent_text", "window_bg"), ("accent_text", "card_bg"), ("accent_text", "accent_soft"),
    ("nav_text", "nav_bg"), ("nav_heading_text", "nav_bg"), ("nav_text", "nav_hover_bg"),
    ("nav_selected_text", "nav_selected_bg"), ("header_text", "accent_text"),
    ("warn_text", "warn_bg"), ("error_text", "error_bg"), ("ok_text", "ok_bg"),
)
MIN_CONTRAST = 4.5


def _linear(channel: int) -> float:
    value = channel / 255
    return value / 12.92 if value <= 0.03928 else ((value + 0.055) / 1.055) ** 2.4


def luminance(color: str) -> float:
    """Relative luminance of ``#RRGGBB`` (WCAG 2.1)."""
    r, g, b = (int(color[i:i + 2], 16) for i in (1, 3, 5))
    return 0.2126 * _linear(r) + 0.7152 * _linear(g) + 0.0722 * _linear(b)


def contrast(first: str, second: str) -> float:
    """Contrast ratio of two ``#RRGGBB`` colours, 1 to 21."""
    high, low = sorted((luminance(first), luminance(second)), reverse=True)
    return (high + 0.05) / (low + 0.05)


def weak_pairs(tokens: Tokens) -> list[tuple[str, str, float]]:
    """The pairs of ``CONTRAST_PAIRS`` below ``MIN_CONTRAST`` in this set, with their ratio."""
    found = []
    for foreground, background in CONTRAST_PAIRS:
        ratio = contrast(getattr(tokens, foreground), getattr(tokens, background))
        if ratio < MIN_CONTRAST:
            found.append((foreground, background, round(ratio, 2)))
    return found
