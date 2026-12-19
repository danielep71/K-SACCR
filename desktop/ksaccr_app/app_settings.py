"""The user's settings of the desktop application: where they live, how they are read and checked (#950).

Qt-free and Excel-free. The file is versioned JSON (``"version": 1``) in the user's application-data folder,
outside the repository. The template's value applies to anything not saved; an unknown or invalid entry is
ignored with a short note and never raises. The choices (currencies, regimes, year conventions, calendars) come
from the template extract ``desktop/preview/demo_params.json``, which a test keeps equal to the workbook template.

Three tables were added within version 1, each optional, so that a file written before them still loads: the
closing days (``holidays``), the supervisory parameters that differ from the regulatory values (``parameters``,
which make a run WHAT-IF), and the FX rates (``fx``). A table that was never edited is ``None`` and the engine
workbook keeps its own; the supervisory parameters are the template's regulatory values unless overridden. A fourth,
the supervisory factors that differ from the regulatory table (``factors``, by key, #1003), was added the same way:
they make a run WHAT-IF like a parameter.
"""
from __future__ import annotations

import datetime as dt
import json
import math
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
# The levels of the internal limits as the template's Params has them (#837): utilisation, 0.8 is 80%. They are an
# internal policy, not a regulatory parameter, so they are run settings and never make a run WHAT-IF (#1014).
LIMIT_DEFAULTS = (0.8, 1.0, 1.2)
LIMIT_NAMES = ("limit_early_warning", "limit_breach", "limit_escalation")
CURRENCY_FALLBACK = ("EUR", "USD", "GBP", "CHF", "JPY")
INPUT_FILES = (("NettingSets", "netting-sets.csv"), ("Trades", "trades.csv"),
               ("Counterparties", "counterparties.csv"))
REQUIRED_INPUTS = ("NettingSets", "Trades")
HOLIDAY_LIMIT = 100      # the rows of the workbook's Holiday_Table (ksaccr_engine.excel_engine.HOLIDAY_ROWS)
FX_LIMIT = 200           # the currencies the engine reads from FX_Table (ksaccr_engine.excel_engine.FX_ROWS)
# The sources a user can name for their FX rates (#1003): the two of the workbook's Download prices and Manual,
# as CORE_Config names them; any other text is kept as typed. They describe the rates, they never change one.
FX_SOURCES = ("Manual", "ECB reference rate", "Closing price")
WHAT_IF, REGULATORY = "WHAT-IF", "REGULATORY"
# Parameters that the engine treats as conventions, not compared with the regulatory set
# (CORE_Engine.ClassifyRun): a different value is sent to the engine but does not make a run WHAT-IF.
CONVENTIONS = ("IRBucketOffset",)
# The values of a supervisory-factor row that can be changed (#1003), with the range the engine workbook accepts
# (CORE_Engine.LoadSFTable, SF-RANGE): the factor and the correlation from 0 to 1, the option volatility from 0 to 5.
FACTOR_FIELDS = (("factor", 0.0, 1.0), ("correlation", 0.0, 1.0), ("option_volatility", 0.0, 5.0))
FACTOR_NAMES = {"factor": "factor", "correlation": "correlation", "option_volatility": "option volatility"}


@dataclass
class ApplicationSettings:
    workbook: str = ""                      # the engine workbook (.xlsm); empty until the user chooses one
    macro_security: str = MACRO_TRUST_CENTER
    data_folder: str = ""                   # runs and evidence; empty means the default folder
    portfolio_file: str = ""                # the portfolio's SQLite file (#865); empty means data folder/portfolio.sqlite
    input_folder: str = ""                  # the CSV folder of the portfolio before #865, read once into the file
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
    limit_early_warning: float = LIMIT_DEFAULTS[0]
    limit_breach: float = LIMIT_DEFAULTS[1]
    limit_escalation: float = LIMIT_DEFAULTS[2]


@dataclass
class ClosingDay:
    date: str                               # yyyy-mm-dd
    description: str = ""


@dataclass
class FxSettings:
    """The FX table the user edited: units of each currency per one unit of ``base``, the reporting currency they
    were quoted against. A run on another reporting currency rebases them (``request_fx``). ``added`` names the
    currencies beyond the template's, code to description; ``source`` and ``price_date`` (yyyy-mm-dd, or empty) say
    where the rates come from (#1003)."""

    base: str = "EUR"
    rates: dict[str, float] = field(default_factory=dict)
    added: dict[str, str] = field(default_factory=dict)
    source: str = FX_SOURCES[0]
    price_date: str = ""


@dataclass
class Settings:
    application: ApplicationSettings = field(default_factory=ApplicationSettings)
    run: RunSettings = field(default_factory=RunSettings)
    holidays: list[ClosingDay] | None = None    # None: the engine workbook's own table of closing days
    parameters: dict[str, Any] = field(default_factory=dict)   # supervisory values off the regulatory set
    factors: dict[str, dict[str, float]] = field(default_factory=dict)   # factor values off the table, by key
    fx: FxSettings | None = None                # None: the engine workbook's own FX table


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


def template_parameters(params: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """The supervisory parameters of the template (code, description, value, reference), its regulatory set."""
    data = template_params() if params is None else params
    return [row for row in data.get("parameters", []) if isinstance(row, dict) and row.get("code")]


def template_factors(params: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """The supervisory-factor table of the template, one row per key."""
    data = template_params() if params is None else params
    return [row for row in data.get("sf_table", []) if isinstance(row, dict) and row.get("key")]


def template_fx(params: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """The FX table of the template: code, description and units per one unit of its reporting currency."""
    data = template_params() if params is None else params
    return [row for row in data.get("fx_table", []) if isinstance(row, dict) and row.get("code")]


def template_holidays(params: dict[str, Any] | None = None) -> list[ClosingDay]:
    """The closing days of the template's table, sorted."""
    data = template_params() if params is None else params
    days = [ClosingDay(str(row.get("date")), str(row.get("description") or "")) for row in data.get("holidays", [])
            if isinstance(row, dict) and is_iso_date(row.get("date"))]
    return sorted(days, key=lambda day: day.date)


def parameter_value(text: Any, regulatory: Any) -> Any:
    """A supervisory parameter typed or saved, in the type of its regulatory value: TRUE or FALSE for a flag, a
    whole number where the regulatory value is one and the text is, else a number. Raises ValueError, with the
    reason in words, for anything else."""
    if isinstance(regulatory, bool):
        word = str(text).strip().upper() if not isinstance(text, bool) else ("TRUE" if text else "FALSE")
        if word in ("TRUE", "FALSE"):
            return word == "TRUE"
        raise ValueError("must be TRUE or FALSE")
    if isinstance(text, bool):
        raise ValueError("must be a number")
    try:
        number = float(str(text).strip().replace(",", "."))
    except ValueError:
        raise ValueError("must be a number") from None
    if not math.isfinite(number):
        raise ValueError("must be a finite number")
    if isinstance(regulatory, int) and number.is_integer():
        return int(number)
    return number


def same_value(value: Any, regulatory: Any) -> bool:
    """A parameter value equal to its regulatory value, within a relative 1e-12 for numbers."""
    if isinstance(regulatory, bool) or isinstance(value, bool):
        return value is regulatory
    try:
        return math.isclose(float(value), float(regulatory), rel_tol=1e-12, abs_tol=1e-15)
    except (TypeError, ValueError):
        return False


def factor_value(text: Any, name: str) -> float:
    """A factor value typed or saved: a number within the range the engine workbook accepts for ``name``. Raises
    ValueError, with the reason in words, for anything else."""
    low, high = next((low, high) for field_name, low, high in FACTOR_FIELDS if field_name == name)
    if isinstance(text, bool):
        raise ValueError("must be a number")
    try:
        number = float(str(text).strip().replace(",", "."))
    except ValueError:
        raise ValueError("must be a number") from None
    if not math.isfinite(number) or not low <= number <= high:
        raise ValueError(f"must be a number from {low:g} to {high:g}")
    return number


def deviations(settings: Settings) -> dict[str, Any]:
    """The overrides that make a run WHAT-IF: every one but the conventions, as the workbook compares them."""
    return {code: value for code, value in settings.parameters.items() if code not in CONVENTIONS}


def factor_deviations(settings: Settings, params: dict[str, Any] | None = None) -> list[tuple[str, str, float, Any]]:
    """The factor values off the regulatory table, in the table's order: key, value name, value, regulatory value."""
    result = []
    for row in template_factors(params):
        for name, _low, _high in FACTOR_FIELDS:
            value = settings.factors.get(str(row["key"]), {}).get(name)
            if value is not None:
                result.append((str(row["key"]), name, value, row.get(name)))
    return result


def parameter_state(settings: Settings) -> str:
    """WHAT-IF when a supervisory parameter or factor differs from the regulatory set, as the workbook calls the
    run."""
    return WHAT_IF if deviations(settings) or any(settings.factors.values()) else REGULATORY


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
    for name in ("workbook", "data_folder", "portfolio_file", "input_folder"):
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
    _clean_limits(run_raw, run, notes)
    result.holidays = clean_holidays(data.get("holidays"), notes)
    result.parameters = clean_parameters(data.get("parameters"), notes)
    result.factors = clean_factors(data.get("factors"), notes)
    result.fx = clean_fx(data.get("fx"), notes, allowed_ccy)
    return result, notes


def clean_holidays(raw: Any, notes: list[str]) -> list[ClosingDay] | None:
    """The saved closing days, sorted and without repeats; None when none were saved."""
    if raw is None:
        return None
    if not isinstance(raw, list):
        notes.append("holidays: not a list; the workbook's own table is used.")
        return None
    days: dict[str, ClosingDay] = {}
    for row in raw:
        date = row.get("date") if isinstance(row, dict) else None
        if not is_iso_date(date):
            notes.append(f"holidays: {date!r} is not a date yyyy-mm-dd; it is left out.")
            continue
        description = row.get("description", "")
        day = str(date)
        days.setdefault(day, ClosingDay(day, description.strip() if isinstance(description, str) else ""))
    ordered = sorted(days.values(), key=lambda day: day.date)
    if len(ordered) > HOLIDAY_LIMIT:
        notes.append(f"holidays: {len(ordered)} days, more than the {HOLIDAY_LIMIT} the workbook holds; "
                     f"the first {HOLIDAY_LIMIT} are kept.")
        ordered = ordered[:HOLIDAY_LIMIT]
    return ordered


def clean_parameters(raw: Any, notes: list[str], params: dict[str, Any] | None = None) -> dict[str, Any]:
    """The saved supervisory values that differ from the template's regulatory ones, by code."""
    if raw is None:
        return {}
    if not isinstance(raw, dict):
        notes.append("parameters: not an object; the regulatory values are used.")
        return {}
    regulatory = {row["code"]: row.get("value") for row in template_parameters(params)}
    result: dict[str, Any] = {}
    for code, text in raw.items():
        if code not in regulatory:
            notes.append(f"parameters: {code!r} is not a supervisory parameter of the template; it is ignored.")
            continue
        try:
            value = parameter_value(text, regulatory[code])
        except ValueError as error:
            notes.append(f"parameters: {code} {text!r} {error}; the regulatory value is used.")
            continue
        if not same_value(value, regulatory[code]):
            result[code] = value
    return result


def clean_factors(raw: Any, notes: list[str], params: dict[str, Any] | None = None) -> dict[str, dict[str, float]]:
    """The saved factor values that differ from the template's regulatory table, by key and value name. A value
    the regulatory row leaves blank (the correlation of a row without one) cannot be set."""
    if raw is None:
        return {}
    if not isinstance(raw, dict):
        notes.append("factors: not an object; the regulatory table is used.")
        return {}
    regulatory = {str(row["key"]): row for row in template_factors(params)}
    names = [name for name, _low, _high in FACTOR_FIELDS]
    result: dict[str, dict[str, float]] = {}
    for key, values in raw.items():
        if key not in regulatory:
            notes.append(f"factors: {key!r} is not a key of the supervisory-factor table; it is ignored.")
            continue
        if not isinstance(values, dict):
            notes.append(f"factors: {key} is not an object; the regulatory values are used.")
            continue
        for name, text in values.items():
            if name not in names or regulatory[key].get(name) is None:
                notes.append(f"factors: {key} has no {name!r} that can be changed; it is ignored.")
                continue
            try:
                value = factor_value(text, name)
            except ValueError as error:
                notes.append(f"factors: {key} {FACTOR_NAMES[name]} {text!r} {error}; the regulatory value is used.")
                continue
            if not same_value(value, regulatory[key][name]):
                result.setdefault(key, {})[name] = value
    return result


def currency_problem(code: str, known: Any) -> str:
    """Why ``code`` cannot be added to an FX table that holds ``known``, or "" when it can: three capital letters,
    as an ISO 4217 code and the CSV contract's currency are, not already in the table."""
    if not re.fullmatch(r"[A-Z]{3}", code):
        return f"{code!r} is not a currency code of three capital letters (ISO 4217)."
    if code in known:
        return f"{code} is already in the FX table."
    return ""


def clean_fx(raw: Any, notes: list[str], currencies: tuple[str, ...], params: dict[str, Any] | None = None
             ) -> FxSettings | None:
    """The saved FX table: the template's currencies and the ones the user added, each rate greater than zero, the
    base at 1, with the source and the price date of the rates."""
    if raw is None:
        return None
    if not isinstance(raw, dict) or not isinstance(raw.get("rates"), dict):
        notes.append("fx: not an object with rates; the workbook's own FX table is used.")
        return None
    base = raw.get("base")
    if base not in currencies:
        notes.append(f"fx: the base currency {base!r} is not a reporting currency; the workbook's own FX table "
                     "is used.")
        return None
    known = {row["code"] for row in template_fx(params)} or set(currencies)
    added: dict[str, str] = {}
    raw_added = raw.get("added", {})
    if not isinstance(raw_added, dict):
        notes.append("fx: the added currencies are not an object; they are ignored.")
        raw_added = {}
    for code, description in raw_added.items():
        problem = currency_problem(str(code), known | set(added))
        if problem:
            notes.append(f"fx: {problem} It is not added.")
            continue
        if len(known) + len(added) >= FX_LIMIT:
            notes.append(f"fx: {code} is beyond the {FX_LIMIT} currencies the engine reads; it is not added.")
            continue
        added[str(code)] = description.strip() if isinstance(description, str) else ""
    known |= set(added)
    rates: dict[str, float] = {}
    for code, value in raw["rates"].items():
        if code not in known:
            notes.append(f"fx: {code!r} is not a currency of the FX table; it is ignored.")
            continue
        rate = value if isinstance(value, (int, float)) and not isinstance(value, bool) else float("nan")
        if not (math.isfinite(rate) and rate > 0):
            notes.append(f"fx: the rate of {code} {value!r} is not a number greater than zero; it is ignored.")
            continue
        rates[code] = float(rate)
    rates[base] = 1.0
    for code in [code for code in added if code not in rates]:
        notes.append(f"fx: the added currency {code} has no rate; it is not added.")
        del added[code]
    source = raw.get("source", FX_SOURCES[0])
    if not isinstance(source, str) or not source.strip():
        if "source" in raw:
            notes.append(f"fx: the source {source!r} is not a text; {FX_SOURCES[0]} is used.")
        source = FX_SOURCES[0]
    price_date = raw.get("price_date", "")
    if price_date != "" and not is_iso_date(price_date):
        notes.append(f"fx: the price date {price_date!r} is not a date yyyy-mm-dd; it is left empty.")
        price_date = ""
    return FxSettings(base, rates, added, source.strip(), str(price_date))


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
                "run": asdict(settings.run),
                "holidays": None if settings.holidays is None else [asdict(day) for day in settings.holidays],
                "parameters": dict(settings.parameters),
                "factors": {key: dict(values) for key, values in settings.factors.items() if values},
                "fx": None if settings.fx is None else asdict(settings.fx)}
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


def limit_problem(levels: tuple[float, ...]) -> str:
    """Why three limit levels would leave the workbook without limit statuses (PRM-LIMITS), or "" when they are fine."""
    if any(level <= 0 for level in levels):
        return "Each limit level must be above zero."
    if not levels[0] < levels[1] < levels[2]:
        return "The limit levels must increase: early warning, then breach, then escalation."
    return ""


def _clean_limits(run_raw: dict[str, Any], run: RunSettings, notes: list[str]) -> None:
    """The three limit levels of a saved file: numbers above zero that increase, or the template's three."""
    values = [run_raw.get(name, getattr(run, name)) for name in LIMIT_NAMES]
    if not all(isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)
               for value in values):
        notes.append("limit levels: not numbers; the template's 80%, 100% and 120% are used.")
        return
    problem = limit_problem(tuple(float(value) for value in values))
    if problem:
        notes.append(f"limit levels: {problem} The template's 80%, 100% and 120% are used.")
        return
    for name, value in zip(LIMIT_NAMES, values):
        setattr(run, name, float(value))


def request_settings(run: RunSettings) -> dict[str, Any]:
    """The run settings as the engine contract names them: the workbook's parameter codes."""
    year: Any = "ACTUAL" if run.year_convention == "ACTUAL" else int(run.year_convention)
    return {"AsOfDate": dt.date.fromisoformat(run.as_of), "ReportingCcy": run.reporting_ccy, "Regime": run.regime,
            "DaycountConvention": run.daycount, "YearConvention": year, "Calendar": run.calendar,
            "WeekendMask": run.weekend_mask, "LimitEarlyWarning": run.limit_early_warning,
            "LimitBreach": run.limit_breach, "LimitEscalation": run.limit_escalation}


def request_holidays(settings: Settings) -> list[dt.date] | None:
    """The closing days for the engine, or None to keep the engine workbook's own table."""
    if settings.holidays is None:
        return None
    return [dt.date.fromisoformat(day.date) for day in settings.holidays]


def request_overrides(settings: Settings, params: dict[str, Any] | None = None) -> dict[str, Any]:
    """Every supervisory parameter the page shows, by the workbook's codes: the regulatory value, or the user's.

    The whole set is sent, not only the user's changes, so that the run uses what the page shows even when the
    engine workbook's Params sheet holds other values; Restore regulatory values therefore restores them there too.
    """
    values = {str(row["code"]): row.get("value") for row in template_parameters(params)}
    values.update(settings.parameters)
    return values


def request_factors(settings: Settings, params: dict[str, Any] | None = None
                    ) -> list[tuple[str, float | None, float | None, float | None]]:
    """Every row of the supervisory-factor table the page shows, by key: factor, correlation and option volatility,
    the regulatory value or the user's; None where the regulatory row leaves the value blank, so that the engine
    keeps its cell. The whole table is sent, as the parameters are, so that Restore regulatory values restores the
    engine workbook's table too."""
    rows = []
    for row in template_factors(params):
        key = str(row["key"])
        values = [settings.factors.get(key, {}).get(name, row.get(name)) for name, _low, _high in FACTOR_FIELDS]
        factor, correlation, volatility = (None if value is None else float(value) for value in values)
        rows.append((key, factor, correlation, volatility))
    return rows


def request_fx_details(settings: Settings) -> tuple[dict[str, str], str, dt.date | None]:
    """What goes with the user's rates (#1003): the description of each added currency, the source of the rates and
    their price date; empty when the run keeps the engine workbook's own table."""
    if request_fx(settings) is None or settings.fx is None:
        return {}, "", None
    day = dt.date.fromisoformat(settings.fx.price_date) if is_iso_date(settings.fx.price_date) else None
    return dict(settings.fx.added), settings.fx.source, day


def request_fx(settings: Settings) -> list[tuple[str, float]] | None:
    """The FX rates for the engine, per one unit of the run's reporting currency, or None to keep the engine
    workbook's own table. Rates quoted against another currency are rebased: units of X per one unit of the new
    currency are the units of X per base over the units of the new currency per base."""
    if settings.fx is None:
        return None
    currency = settings.run.reporting_ccy
    divisor = settings.fx.rates.get(currency)
    if not divisor:
        return None
    return [(code, 1.0 if code == currency else rate / divisor) for code, rate in sorted(settings.fx.rates.items())]
