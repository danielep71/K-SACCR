"""Names and scale factors of the demonstration screenshots (#695).

Plain Python, so that importing it needs neither Qt nor Excel. ``python -m ksaccr_desktop --screenshots
FOLDER --scale 1.5`` saves one PNG per page at that scale, to show how the application looks on a high-DPI
screen; the scale is applied as Qt's ``QT_SCALE_FACTOR``, which must be set before the application starts.
"""
from __future__ import annotations

SCALE_MIN, SCALE_MAX = 1.0, 4.0


def parse_scale(text: str) -> float:
    """The scale factor written as ``1``, ``1.5`` or ``200%``; ValueError when it is not one of 1 to 4."""
    cleaned = text.strip()
    try:
        value = float(cleaned[:-1]) / 100 if cleaned.endswith("%") else float(cleaned)
    except ValueError:
        raise ValueError(f"The scale {text!r} is not a number, such as 1, 1.5 or 200%.") from None
    if not SCALE_MIN <= value <= SCALE_MAX:
        raise ValueError(f"The scale {text!r} must be between {SCALE_MIN:g} and {SCALE_MAX:g}.")
    return value


def shot_name(number: int, section: str, scale: float = 1.0) -> str:
    """The file of a page: ``01-dashboard.png``; at another scale ``01-dashboard@1.5x.png``."""
    base = f"{number:02d}-{section.lower().replace(' ', '-')}"
    return f"{base}.png" if scale == 1.0 else f"{base}@{scale:g}x.png"
