"""The user's settings of the desktop application: where they live, how they are read and checked (#950).

Qt-free and Excel-free. The file is versioned JSON (``"version": 1``) in the user's application-data folder,
outside the repository. The template's value applies to anything not saved; an unknown or invalid entry is
ignored with a short note and never raises. The choices (currencies, regimes, year conventions, calendars) come
from the template extract ``desktop/preview/demo_params.json``, which a test keeps equal to the workbook template.
"""
from __future__ import annotations

import datetime as dt
import json
import os
import re
import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

SETTINGS_VERSION = 1
SETTINGS_NAME = "settings.json"
APP_FOLDER = "K-SACCR"
TEMPLATE = Path(__file__).resolve().parents[1] / "preview" / "demo_params.json"

MACRO_TRUST_CENTER = "TRUST_CENTER"
MACRO_SESSION_LOW = "SESSION_LOW"
MACRO_MODES = (MACRO_TRUST_CENTER, MACRO_SESSION_LOW)
THEMES = ("Light", "Dark")    # the token sets of ksaccr_desktop.tokens (#944); Light first
AMOUNT_UNITS = ("Units", "Thousands", "Millions")
REGIMES = ("CRR", "BCBS")
DAYCOUNTS = ("ACTUAL",)
YEAR_CONVENTIONS = ("366", "365", "364", "360", "252", "250", "ACTUAL")
CALENDARS = ("NONE", "TABLE", "TARGET", "TARGET+TABLE", "WEEKENDS", "WEEKENDS+TABLE")
WEEKEND_DEFAULT = 96     # Saturday and Sunday: Monday is 1, Sunday 64
CURRENCY_FALLBACK = ("EUR", "USD", "GBP", "CHF", "JPY")
INPUT_FILES = (("NettingSets", "netting-sets.csv"), ("Trades", "trades.csv"),
               ("Counterparties", "counterparties.csv"))
REQUIRED_INPUTS = ("NettingSets", "Trades")


@dataclass
class ApplicationSettings:
    workbook: str = ""                      # the engine workbook (.xlsm); empty until the user chooses one
    macro_security: str = MACRO_TRUST_CENTER
    data_folder: str = ""                   # runs and evidence; empty means the default folder
    input_folder: str = ""                  # the portfolio folder (#697); empty means data folder/portfolio
    theme: str = THEMES[0]
    amount_units: str = AMOUNT_UNITS[0]


@dataclass
class RunSettings:
    as_of: str = "2026-09-30"
    reporting_ccy: str = "EUR"
    regime: str = "CRR"
    daycount: str = "ACTUAL"
    year_convention: str = "365"
    calendar: str = "TABLE"
    weekend_mask: int = WEEKEND_DEFAULT


@dataclass
class Settings:
    application: ApplicationSettings = field(default_factory=ApplicationSettings)
    run: RunSettings = field(default_factory=RunSettings)


def settings_dir(environ: dict[str, str] | None = None, platform: str | None = None) -> Path:
    """The user's K-SACCR application-data folder: ``%APPDATA%\\K-SACCR`` on Windows."""
    env = os.environ if environ is None else environ
    if (platform or sys.platform).startswith("win") and env.get("APPDATA"):
        return Path(env["APPDATA"]) / APP_FOLDER
    return Path(env.get("XDG_CONFIG_HOME") or Path.home() / ".config") / APP_FOLDER


def default_data_dir(environ: dict[str, str] | None = None, platform: str | None = None) -> Path:
    """Where runs and evidence go when the user chose no data folder."""
    env = os.environ if environ is None else environ
    if (platform or sys.platform).startswith("win") and env.get("LOCALAPPDATA"):
        return Path(env["LOCALAPPDATA"]) / APP_FOLDER
    return Path(env.get("XDG_DATA_HOME") or Path.home() / ".local" / "share") / APP_FOLDER


def settings_path(environ: dict[str, str] | None = None, platform: str | None = None) -> Path:
    return settings_dir(environ, platform) / SETTINGS_NAME


def template_params(path: Path = TEMPLATE) -> dict[str, Any]:
    """The template extract, or an empty dictionary when it cannot be read."""
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def currency_choices(params: dict[str, Any] | None = None) -> tuple[str, ...]:
    """The reporting currencies of the template, the euro first; a short list when the extract is missing."""
    data = template_params() if params is None else params
    codes = [str(row["code"]) for row in data.get("fx_table", []) if isinstance(row, dict) and row.get("code")]
    return tuple(codes) if codes else CURRENCY_FALLBACK


def is_iso_date(text: Any) -> bool:
    if not isinstance(text, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        return False
    try:
        dt.date.fromisoformat(text)
    except ValueError:
        return False
    return True


def _choice(value: Any, allowed: tuple[str, ...], name: str, notes: list[str], default: str) -> str:
    text = str(value) if isinstance(value, (str, int)) and not isinstance(value, bool) else ""
    if text in allowed:
        return text
    notes.append(f"{name}: {value!r} is not one of {', '.join(allowed)}; {default} is used.")
    return default


def clean_settings(data: Any, currencies: tuple[str, ...] | None = None) -> tuple[Settings, list[str]]:
    """The settings of a saved file, each entry checked; the default for any that is missing or invalid."""
    notes: list[str] = []
    result = Settings()
    if not isinstance(data, dict):
        return result, ["The settings file is not a JSON object; the template's values are used."]
    if data.get("version") != SETTINGS_VERSION:
        notes.append(f"The settings file is of version {data.get('version')!r}, not {SETTINGS_VERSION}; "
                     "the template's values are used.")
        return result, notes
    allowed_ccy = currencies if currencies is not None else currency_choices()
    app_raw, run_raw = data.get("application", {}), data.get("run", {})
    if not isinstance(app_raw, dict):
        notes.append("application: not an object; the defaults are used.")
        app_raw = {}
    if not isinstance(run_raw, dict):
        notes.append("run: not an object; the defaults are used.")
        run_raw = {}
    app, run = result.application, result.run
    for name in ("workbook", "data_folder", "input_folder"):
        value = app_raw.get(name, "")
        if isinstance(value, str) and "\x00" not in value:
            setattr(app, name, value.strip())
        elif name in app_raw:
            notes.append(f"{name}: not a text; it is left empty.")
    app.macro_security = _choice(app_raw.get("macro_security", app.macro_security), MACRO_MODES,
                                 "macro_security", notes, app.macro_security)
    # A saved "Follow Windows", or any other unknown theme, opens in Light (#944).
    app.theme = _choice(app_raw.get("theme", app.theme), THEMES, "theme", notes, app.theme)
    app.amount_units = _choice(app_raw.get("amount_units", app.amount_units), AMOUNT_UNITS,
                               "amount_units", notes, app.amount_units)
    as_of = run_raw.get("as_of", run.as_of)
    if is_iso_date(as_of):
        run.as_of = as_of
    else:
        notes.append(f"as_of: {as_of!r} is not a date yyyy-mm-dd; {run.as_of} is used.")
    run.reporting_ccy = _choice(run_raw.get("reporting_ccy", run.reporting_ccy), allowed_ccy,
                                "reporting_ccy", notes, run.reporting_ccy)
    run.regime = _choice(run_raw.get("regime", run.regime), REGIMES, "regime", notes, run.regime)
    run.daycount = _choice(run_raw.get("daycount", run.daycount), DAYCOUNTS, "daycount", notes, run.daycount)
    run.year_convention = _choice(run_raw.get("year_convention", run.year_convention), YEAR_CONVENTIONS,
                                  "year_convention", notes, run.year_convention)
    run.calendar = _choice(run_raw.get("calendar", run.calendar), CALENDARS, "calendar", notes, run.calendar)
    mask = run_raw.get("weekend_mask", run.weekend_mask)
    if isinstance(mask, int) and not isinstance(mask, bool) and 0 < mask < 127:
        run.weekend_mask = mask
    else:
        notes.append(f"weekend_mask: {mask!r} is not a number from 1 to 126; {run.weekend_mask} is used.")
    return result, notes


def load_settings(path: Path, currencies: tuple[str, ...] | None = None) -> tuple[Settings, list[str]]:
    """Read the saved settings; a missing file is not a problem, an unreadable one is a note."""
    try:
        text = Path(path).read_text(encoding="utf-8")
    except FileNotFoundError:
        return Settings(), []
    except UnicodeDecodeError:
        return Settings(), ["The settings file is not valid UTF-8 text; the template's values are used."]
    except OSError as error:
        return Settings(), [f"The settings file could not be read ({error.strerror or error}); "
                            "the template's values are used."]
    try:
        data = json.loads(text)
    except ValueError:
        return Settings(), ["The settings file is not valid JSON; the template's values are used."]
    return clean_settings(data, currencies)


def save_settings(path: Path, settings: Settings) -> None:
    """Write the settings, through a temporary file so that an interrupted write leaves the old file."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    document = {"version": SETTINGS_VERSION, "application": asdict(settings.application),
                "run": asdict(settings.run)}
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(json.dumps(document, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    os.replace(temporary, path)


def check_workbook(path: str) -> str:
    """Why the engine workbook cannot be used, or an empty text when it can."""
    if not path:
        return "No engine workbook is chosen."
    file = Path(path)
    if file.suffix.lower() != ".xlsm":
        return "The engine workbook must be a macro-enabled .xlsm file."
    if not file.is_file():
        return f"The engine workbook was not found: {path}"
    return ""


def find_inputs(folder: str) -> tuple[dict[str, Path], str]:
    """The input CSV files of a folder by their contract names, and why they cannot be used, if they cannot."""
    if not folder:
        return {}, "No input folder is chosen."
    root = Path(folder)
    if not root.is_dir():
        return {}, f"The input folder was not found: {folder}"
    found = {kind: root / name for kind, name in INPUT_FILES if (root / name).is_file()}
    missing = [dict(INPUT_FILES)[kind] for kind in REQUIRED_INPUTS if kind not in found]
    if missing:
        return found, "The input folder lacks " + " and ".join(missing) + "."
    return found, ""


def request_settings(run: RunSettings) -> dict[str, Any]:
    """The run settings as the engine contract names them: the workbook's parameter codes."""
    year: Any = "ACTUAL" if run.year_convention == "ACTUAL" else int(run.year_convention)
    return {"AsOfDate": dt.date.fromisoformat(run.as_of), "ReportingCcy": run.reporting_ccy, "Regime": run.regime,
            "DaycountConvention": run.daycount, "YearConvention": year, "Calendar": run.calendar,
            "WeekendMask": run.weekend_mask}
