"""Names and scale factors of the demonstration screenshots (#695).

Plain Python, so that importing it needs neither Qt nor Excel. ``python -m ksaccr_desktop --screenshots
FOLDER --scale 1.5`` saves one PNG per page at that scale, to show how the application looks on a high-DPI
screen. The scale replaces the display's own, so the same command gives the same pictures on a screen set to
100 % or to 150 % in Windows; Qt reads it from the environment when the application starts (``scale_environment``).
Each file is named after the pixel ratio the window actually had, whatever was asked.
"""
from __future__ import annotations

SCALE_MIN, SCALE_MAX = 1.0, 4.0
SCREENS = 8  # QT_SCREEN_SCALE_FACTORS lists one factor per screen, in order; eight cover any desk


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


def scale_environment(scale: float) -> dict[str, str]:
    """The Qt variables that run the window at ``scale`` exactly, whatever the display is set to.

    ``QT_SCALE_FACTOR`` alone multiplies the display's own ratio: 1.5 on a screen set to 150 % gives 2.25.
    ``QT_SCREEN_SCALE_FACTORS`` replaces that ratio instead, but Qt ignores a factor of 1 there, so the screens
    are given 2 and the global factor halves it: 2 x 0.75 = 1.5, 2 x 0.5 = 1.
    """
    return {"QT_SCREEN_SCALE_FACTORS": ";".join(["2"] * SCREENS), "QT_SCALE_FACTOR": f"{scale / 2:g}"}
