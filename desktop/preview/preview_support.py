"""Start-up support of the desktop preview, with no dependency on PySide6 (#861).

The launcher Start-Desktop-Preview.cmd runs the preview's script with
``--check`` before it starts the preview: the check imports PySide6 and
looks for the demo data, and its exit code tells the launcher what is
missing. An error while the preview starts is written to a log in the temporary
folder, since the preview runs without a console.
"""
from __future__ import annotations

import copy
import csv
import importlib
import io
import json
import os
import sys
import tempfile
import traceback
from collections.abc import Callable
from datetime import date, datetime, timedelta
from pathlib import Path
from types import ModuleType
from typing import Any

# The exit codes of --check; Start-Desktop-Preview.cmd maps each to its message.
EXIT_OK = 0
EXIT_NO_PYSIDE6 = 2
EXIT_NO_DATA = 3
EXAMPLES = range(1, 6)
LOG_NAME = "K-SACCR_desktop_preview.log"
# The parameters of the workbook template, which tools/preview_params.py writes (#871).
PARAMS_FILE = Path("desktop") / "preview" / "demo_params.json"
# The user's own settings of the Settings pages, kept between starts in the user's application-data
# folder (on Windows %APPDATA%\\K-SACCR), outside the checkout (#871). The template's value applies to
# anything not saved.
SETTINGS_NAME = "preview_settings.json"
SETTINGS_VERSION = 1
SETTINGS_SECTIONS = ("run_settings", "parameters", "supervisory_factors", "fx", "closing_days", "application")
FX_SOURCES = ("Closing price", "ECB reference rate")
THEMES = ("Light", "Dark", "Follow Windows")
AMOUNT_UNITS = ("Units", "Thousands", "Millions")
OVERRIDABLE_FACTORS = ("factor", "correlation", "option_volatility")
# The Bank holidays choices of Run Settings (#877, #884): which closing days count, under neutral names.
# With the named calendar chosen beside the table of closing days they make the workbook's code of Params
# Calendar (#721), which the saved settings hold: NONE, TABLE, TARGET, TARGET+TABLE, WEEKENDS or
# WEEKENDS+TABLE (calendar_code, split_calendar_code).
NO_HOLIDAYS = "NO HOLIDAYS"
BANK_HOLIDAYS = (NO_HOLIDAYS, "TABLE", "CALENDAR", "CALENDAR+TABLE")
# The Bank holidays choices that read the table of closing days, and those that read the named calendar.
READS_TABLE = frozenset({"TABLE", "CALENDAR+TABLE"})
READS_CALENDAR = frozenset({"CALENDAR", "CALENDAR+TABLE"})
# The named calendars: TARGET, the EUR payment system's, and WEEKENDS, which closes on Saturday and Sunday
# only (#884).
WEEKENDS = "WEEKENDS"
CALENDARS = ("TARGET", WEEKENDS)
# The weekend mask (#892), Params WeekendMask: a bit per day, Monday 1 to Sunday 64, as K-PRICING's
# KPR_Cal_IsWeekend; 96 is Saturday and Sunday. 127 would close every day.
WEEKEND_DEFAULT = 96
WEEKEND_BITS = tuple(1 << day for day in range(7))
DAY_NAMES = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
CALENDAR_YEARS = 50
WEEKDAYS = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
# The Python reference of the workbook's TARGET rule (#721), which the preview reads, not repeats.
CALENDAR_MODULE = Path("tools") / "business_calendar.py"
# The CSV file of the table of closing days (#882), in the repository's convention (docs/csv/CSV_CONTRACT.md):
# `;` between fields, UTF-8 (written with a byte-order mark, so that Excel opens it), one header line.
CLOSING_DAYS_HEADER = ("date", "description")
CLOSING_DAYS_MAX_BYTES = 1_000_000
CLOSING_DAYS_MAX_PROBLEMS = 10
# Text that starts like a formula is refused, as the CSV contract does (CSV-FORMULA).
FORMULA_START = ("=", "+", "-", "@", "\t", "\r")


def demo_files(root: Path) -> list[Path]:
    """The files the preview shows: the five CRE99 examples and the template's parameters (#871)."""
    files: list[Path] = []
    for n in EXAMPLES:
        files.append(root / "tests" / "fixtures" / f"cre99-example-{n}.json")
        files.append(root / "tests" / "expected" / f"cre99-example-{n}.bcbs.json")
    files.append(root / PARAMS_FILE)
    files.append(root / CALENDAR_MODULE)
    return files


def _qt_import() -> ModuleType:
    """The Qt-free diagnosis of a failed PySide6 import, shared with the application (#1012).

    It is found next to this file, in the checkout's ``desktop`` folder, never under the ``root`` that ``check``
    is given to choose the demo data.
    """
    folder = str(Path(__file__).resolve().parents[1])
    if folder not in sys.path:
        sys.path.insert(0, folder)
    return importlib.import_module("ksaccr_app.qt_import")


def check(root: Path, importer: Callable[[str], ModuleType] = importlib.import_module) -> tuple[int, str]:
    """The exit code of --check and the text that says why: PySide6 first, then the demo data.

    A PySide6 that cannot be imported is told as the application tells it (#1012): the Python in use, the
    exception, what was found of the package and the next step, from ``ksaccr_app/qt_import.py``.
    """
    qt_import = _qt_import()
    problem = qt_import.diagnose(importer)
    if problem is not None:
        return EXIT_NO_PYSIDE6, qt_import.report(problem)
    missing = [str(path) for path in demo_files(root) if not path.is_file()]
    if missing:
        return EXIT_NO_DATA, "demo data missing: " + ", ".join(missing)
    return EXIT_OK, "ready"


def log_path() -> Path:
    return Path(tempfile.gettempdir()) / LOG_NAME


def log_error(context: str, error: BaseException) -> Path:
    """Append an error and its traceback to the log in the temporary folder, and return its path."""
    path = log_path()
    stamp = datetime.now().isoformat(timespec="seconds")
    lines = traceback.format_exception(type(error), error, error.__traceback__)
    with path.open("a", encoding="utf-8") as handle:
        handle.write(f"{stamp} {context} (process {os.getpid()})\n{''.join(lines)}\n")
    return path


def duplicate_closing_day(dates: list[str], row: int, new: str) -> str | None:
    """The message that refuses ``new`` as the date of ``row`` when another row holds it, else None.

    ``dates`` are the ISO dates of the closing-days table, one per row; ``row`` is
    -1 for a day being added. Two rows never hold the same date (owner, #871).
    """
    if any(day == new for index, day in enumerate(dates) if index != row):
        return f"{new} is already a closing day: each date can appear once."
    return None


def next_closing_day(dates: list[str], start: str) -> str:
    """The date of a new closing day: the first weekday not in the table, from the day after the last
    date of the table, or from ``start`` (the reporting date) when the table is empty."""
    taken = set(dates)
    day = date.fromisoformat(max(dates)) + timedelta(days=1) if dates else date.fromisoformat(start)
    while day.isoformat() in taken or day.weekday() >= 5:
        day += timedelta(days=1)
    return day.isoformat()


def clean_closing_days(days: object) -> list[dict[str, str]]:
    """The closing days sorted by date, each ``{"date": "yyyy-mm-dd", "description": text}``.

    Raises ValueError when the list is not a list of such entries, a date is not a valid ISO
    date, or two entries share a date.
    """
    if not isinstance(days, list):
        raise ValueError("the closing days are not a list")
    clean: dict[str, str] = {}
    for entry in days:
        if not isinstance(entry, dict) or not isinstance(entry.get("date"), str):
            raise ValueError(f"not a closing day: {entry!r}")
        text = entry["date"]
        try:
            if date.fromisoformat(text).isoformat() != text:
                raise ValueError
        except ValueError:
            raise ValueError(f"not a yyyy-mm-dd date: {text!r}") from None
        if text in clean:
            raise ValueError(f"{text} appears twice")
        description = entry.get("description", "")
        clean[text] = description if isinstance(description, str) else str(description)
    return [{"date": day, "description": clean[day]} for day in sorted(clean)]


def _number(text: object) -> bool:
    try:
        float(str(text).strip())
    except ValueError:
        return False
    return str(text).strip() != ""


def _iso(text: object) -> bool:
    try:
        return isinstance(text, str) and date.fromisoformat(text).isoformat() == text
    except ValueError:
        return False


def _fx_rates(rates: object, notes: list[str]) -> list[dict[str, str]] | None:
    if not isinstance(rates, list):
        notes.append("fx.rates is not a list")
        return None
    clean: list[dict[str, str]] = []
    for entry in rates:
        code = entry.get("code") if isinstance(entry, dict) else None
        units = entry.get("units_per_reporting_ccy", "") if isinstance(entry, dict) else None
        if (not isinstance(code, str) or not code.strip() or code in {row["code"] for row in clean}
                or not (units in ("", None) or _number(units))):
            notes.append(f"FX rate {entry!r} ignored")
            continue
        assert isinstance(entry, dict)
        clean.append({"code": code.strip(), "description": str(entry.get("description", "")),
                      "units_per_reporting_ccy": "" if units is None else str(units)})
    return clean


def clean_settings(data: object, template: dict[str, Any]) -> tuple[dict[str, Any], list[str]]:
    """The valid part of a user's settings, and a note for each entry ignored.

    ``template`` is the workbook template's parameters (demo_params.json): it names the run
    settings and their allowed values, the regulatory parameters and the supervisory factors a
    saved value may override. Anything unknown or invalid is left out, so the template's value
    applies to it; nothing here raises.
    """
    notes: list[str] = []
    if not isinstance(data, dict):
        return {}, ["the file is not a JSON object"]
    if data.get("version") != SETTINGS_VERSION:
        return {}, [f"version {data.get('version')!r} is not {SETTINGS_VERSION}"]
    clean: dict[str, Any] = {}
    for section in data:
        if section not in SETTINGS_SECTIONS and section != "version":
            notes.append(f"unknown entry {section!r} ignored")

    fx = data.get("fx")
    if fx is not None:
        if not isinstance(fx, dict):
            notes.append("fx is not an object")
        else:
            value: dict[str, Any] = {}
            for key, item in fx.items():
                if key == "source" and item in FX_SOURCES:
                    value[key] = item
                elif key == "price_date" and _iso(item):
                    value[key] = item
                elif key == "rates":
                    rates = _fx_rates(item, notes)
                    if rates is not None:
                        value[key] = rates
                else:
                    notes.append(f"fx.{key} = {item!r} ignored")
            if value:
                clean["fx"] = value

    run = data.get("run_settings")
    if run is not None:
        known = {item["code"]: item for item in template["run_settings"]}
        currencies = {row["code"] for row in template.get("currencies", [])}
        value = {}
        for code, item in (run.items() if isinstance(run, dict) else []):
            spec = known.get(code)
            if spec is None or not isinstance(item, str):
                ok = False
            elif code == "AsOfDate":
                ok = _iso(item)
            elif code == "ReportingCcy":
                ok = item in currencies  # the currency list of the Lists sheet (#875), not the FX table
            elif code == "WeekendMask":
                # A whole number, Monday 1 to Sunday 64 (#892), written as one: "0000011", Excel's form, is not 11.
                ok = item.isdigit() and str(int(item)) == item and 1 <= int(item) <= 126
            else:
                ok = item in spec.get("choices", [item])
            if ok:
                value[code] = item
            else:
                notes.append(f"run setting {code} = {item!r} ignored")
        if not isinstance(run, dict):
            notes.append("run_settings is not an object")
        if value:
            clean["run_settings"] = value

    parameters = data.get("parameters")
    if parameters is not None:
        regulatory = {item["code"]: item["value"] for item in template["parameters"]}
        value = {}
        for code, item in (parameters.items() if isinstance(parameters, dict) else []):
            if code in regulatory and (_number(item) if not isinstance(regulatory[code], bool)
                                       else str(item).upper() in ("TRUE", "FALSE")):
                value[code] = str(item).strip()
            else:
                notes.append(f"parameter {code} = {item!r} ignored")
        if not isinstance(parameters, dict):
            notes.append("parameters is not an object")
        if value:
            clean["parameters"] = value

    factors = data.get("supervisory_factors")
    if factors is not None:
        keys = {entry["key"]: entry for entry in template["sf_table"]}
        value = {}
        for key, fields in (factors.items() if isinstance(factors, dict) else []):
            for name, item in (fields.items() if isinstance(fields, dict) else [(None, fields)]):
                if (key in keys and name in OVERRIDABLE_FACTORS and keys[key][name] is not None
                        and _number(item)):
                    value.setdefault(key, {})[name] = str(item).strip()
                else:
                    notes.append(f"supervisory factor {key} {name} = {item!r} ignored")
        if not isinstance(factors, dict):
            notes.append("supervisory_factors is not an object")
        if value:
            clean["supervisory_factors"] = value

    if "closing_days" in data:
        try:
            clean["closing_days"] = clean_closing_days(data["closing_days"])
        except ValueError as error:
            notes.append(f"closing days ignored ({error})")

    application = data.get("application")
    if application is not None:
        allowed = {"theme": THEMES, "units": AMOUNT_UNITS}
        value = {}
        for key, item in (application.items() if isinstance(application, dict) else []):
            if (key in allowed and item in allowed[key]) or (key == "data_folder" and isinstance(item, str)
                                                             and item.strip()):
                value[key] = item
            else:
                notes.append(f"application.{key} = {item!r} ignored")
        if not isinstance(application, dict):
            notes.append("application is not an object")
        if value:
            clean["application"] = value
    return clean, notes


def load_settings(path: Path, template: dict[str, Any]) -> tuple[dict[str, Any], list[str]]:
    """The user's saved settings in ``path`` and the notes on what was ignored; never raises.

    A missing file gives no settings and no note: every value is the template's.
    """
    if not path.exists():
        return {}, []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as error:
        return {}, [f"the file could not be read ({error})"]
    return clean_settings(data, template)


def save_settings(path: Path, settings: dict[str, Any]) -> None:
    """Write the user's settings to ``path`` (version, then the sections), replacing the file at once.

    The closing days are checked first (ValueError when two share a date or one is not a date).
    """
    data: dict[str, Any] = {"version": SETTINGS_VERSION}
    for section in SETTINGS_SECTIONS:
        if section in settings:
            data[section] = settings[section]
    if "closing_days" in data:
        data["closing_days"] = clean_closing_days(data["closing_days"])
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    os.replace(temporary, path)


def apply_settings(template: dict[str, Any], settings: dict[str, Any]) -> dict[str, Any]:
    """The template's parameters with the user's run settings, FX and closing days in place.

    The regulatory parameters and supervisory factors stay the template's: a saved override is
    shown over them, so that the page can tell the run WHAT-IF.
    """
    merged = copy.deepcopy(template)
    for item in merged["run_settings"]:
        if item["code"] in settings.get("run_settings", {}):
            item["value"] = settings["run_settings"][item["code"]]
    fx = settings.get("fx", {})
    if "source" in fx:
        merged["fx_source"] = fx["source"]
    if "price_date" in fx:
        merged["fx_price_date"] = fx["price_date"]
    if "rates" in fx:
        merged["fx_table"] = copy.deepcopy(fx["rates"])
    if "closing_days" in settings:
        merged["holidays"] = copy.deepcopy(settings["closing_days"])
    return merged


def business_calendar(root: Path | None = None) -> ModuleType:
    """The Python reference of the TARGET calendar, tools/business_calendar.py of the checkout (#721)."""
    folder = str((root or Path(__file__).resolve().parents[2]) / CALENDAR_MODULE.parent)
    if folder not in sys.path:
        sys.path.insert(0, folder)
    return importlib.import_module("business_calendar")


def _target_names(module: ModuleType, year: int) -> dict[date, str]:
    """The name of each TARGET closing day of a year."""
    easter = module.easter_sunday(year)
    return {date(year, 1, 1): "New Year's Day", easter - timedelta(days=2): "Good Friday",
            easter + timedelta(days=1): "Easter Monday", date(year, 5, 1): "Labour Day",
            date(year, 12, 25): "Christmas Day", date(year, 12, 26): "26 December",
            date(year, 12, 31): "New Year's Eve"}


def calendar_code(bank_holidays: str, calendar: str) -> str:
    """The workbook's code of Params Calendar for a Bank holidays choice and a named calendar (#884):
    NO HOLIDAYS is NONE and TABLE is TABLE, whatever the calendar; CALENDAR is the calendar's name and
    CALENDAR+TABLE its name with +TABLE."""
    if bank_holidays not in BANK_HOLIDAYS or calendar not in CALENDARS:
        raise ValueError(f"unknown bank holidays {bank_holidays!r} or calendar {calendar!r}")
    if bank_holidays == NO_HOLIDAYS:
        return "NONE"
    if bank_holidays == "TABLE":
        return "TABLE"
    return calendar + ("+TABLE" if bank_holidays == "CALENDAR+TABLE" else "")


def split_calendar_code(code: str) -> tuple[str, str]:
    """The Bank holidays choice and the named calendar of a code of Params Calendar (#884); TARGET is the
    calendar of a code that names none (NONE, TABLE)."""
    if code == "NONE":
        return NO_HOLIDAYS, CALENDARS[0]
    if code == "TABLE":
        return "TABLE", CALENDARS[0]
    calendar, plus, table = code.partition("+")
    if calendar not in CALENDARS or (plus and table != "TABLE"):
        raise ValueError(f"unknown calendar code {code!r}")
    return ("CALENDAR+TABLE" if plus else "CALENDAR"), calendar


def calendar_span(start: str, years: int = CALENDAR_YEARS) -> tuple[date, date]:
    """The first and last day of the Calendar panel: the reporting date and the same day years later."""
    first = date.fromisoformat(start)
    return first, first.replace(year=first.year + years, day=min(first.day, 28) if first.month == 2 else first.day)


def is_weekend(day: date, weekend: int = WEEKEND_DEFAULT) -> bool:
    """Whether a day is in the weekend mask (#892)."""
    return bool(weekend >> day.weekday() & 1)


def weekend_names(weekend: int = WEEKEND_DEFAULT) -> str:
    """The days of a weekend mask, as Params shows them: "Saturday, Sunday" (#892)."""
    return ", ".join(name for name, bit in zip(DAY_NAMES, WEEKEND_BITS) if weekend & bit)


def weekend_days(start: str, years: int = CALENDAR_YEARS, weekend: int = WEEKEND_DEFAULT) -> int:
    """The days of the weekend mask from the reporting date to the same day years later (#884, #892)."""
    first, last = calendar_span(start, years)
    module = business_calendar()
    open_days = module.weekdays_through(last, weekend) - module.weekdays_through(first - timedelta(1), weekend)
    return (last - first).days + 1 - open_days


def calendar_days(start: str, calendar: str = "TARGET", years: int = CALENDAR_YEARS,
                  weekend: int = WEEKEND_DEFAULT) -> list[dict[str, Any]]:
    """The closing days of a named calendar from the reporting date start (yyyy-mm-dd) to the same day
    years later (#877): date, name, weekday and whether it falls on a day of the weekend mask, by the rule of
    tools/business_calendar.py. Years before the calendar opened give no day. WEEKENDS lists the days of the
    weekend mask, in the same form, none of them marked (#884, #892): they are its closing days."""
    if calendar not in CALENDARS:
        raise ValueError(f"unknown calendar {calendar!r}")
    first, last = calendar_span(start, years)
    if calendar == WEEKENDS:
        closed = [first + timedelta(n) for n in range((last - first).days + 1)
                  if is_weekend(first + timedelta(n), weekend)]
        return [{"date": day.isoformat(), "description": DAY_NAMES[day.weekday()],
                 "weekday": WEEKDAYS[day.weekday()], "weekend": False} for day in closed]
    module = business_calendar()
    days: list[dict[str, Any]] = []
    for year in range(first.year, last.year + 1):
        try:
            closed = module.target_holidays(year)
        except module.CalendarError:
            continue
        names = _target_names(module, year)
        for day in sorted(closed):
            if first <= day <= last:
                days.append({"date": day.isoformat(), "description": names.get(day, "Closing day"),
                             "weekday": WEEKDAYS[day.weekday()], "weekend": is_weekend(day, weekend)})
    return days


def calendar_closes(day: str, calendar: str = "TARGET", weekend: int = WEEKEND_DEFAULT) -> bool:
    """Whether the named calendar closes a day (yyyy-mm-dd): a day of the weekend mask on either calendar,
    and a TARGET holiday on TARGET (#884, #892); False for a date TARGET does not cover."""
    module = business_calendar()
    try:
        moment = date.fromisoformat(day)
        if is_weekend(moment, weekend):
            return True
        if calendar == WEEKENDS:
            return False
        return moment in module.target_holidays(moment.year)
    except (ValueError, module.CalendarError):
        return False


def fx_pair(reporting: str, code: str) -> str:
    """The pair label of a row of the FX table (#887): the reporting currency over the row's code, as
    column F of Params shows it (EUR/USD); blank for a row with no code."""
    code = code.strip().upper()
    return f"{reporting}/{code}" if code else ""


def year_convention_note(choice: str, description: str) -> str:
    """The note under Days of the year (#885): with ACTUAL it names the convention, ACT/ACT ISDA, as the note
    beside YearConvention on Params does; otherwise the template's description."""
    if choice.strip().upper() == "ACTUAL":
        return ("ACT/ACT ISDA convention: each calendar year by its own days, counted on the bank holidays "
                "(365 or 366 with NO HOLIDAYS or an empty TABLE)")
    return description


def fx_code(pair: str) -> str:
    """The currency code of a pair typed on the FX Rates page (#887): the part after the slash (EUR/USD gives
    USD), or the whole text when there is none, in upper case; blank for a blank pair."""
    return pair.rsplit("/", 1)[-1].strip().upper()


def fx_rate_header(source: str) -> str:
    """The name of the rate column of the FX Rates page (#887, owner 2026-12-01): Fixing for the ECB reference
    rates, Closing for closing prices."""
    return "Fixing" if source == "ECB reference rate" else "Closing"


def merge_closing_days(table: list[dict[str, str]], extra: list[dict[str, Any]]) -> list[dict[str, str]]:
    """The table of closing days with the extra days added (#877): sorted, each date once, a date already
    in the table keeping its own description."""
    merged = {day["date"]: day["description"] for day in extra}
    merged.update({day["date"]: day["description"] for day in table})
    return [{"date": key, "description": merged[key]} for key in sorted(merged)]


def closing_days_csv(days: list[dict[str, str]]) -> bytes:
    """The table of closing days as a CSV file (#882): a byte-order mark, the header, one line per day in
    date order.

    Raises ValueError when the days are not valid (see ``clean_closing_days``) or a description starts like
    a formula, so that the file always imports back.
    """
    # The description as the import reads it, spaces around it removed (Codex on #883): the check and the
    # file see the same text, so a file written here always imports back.
    clean = [{"date": day["date"], "description": day["description"].strip()} for day in clean_closing_days(days)]
    formulas = [day["date"] for day in clean if day["description"].startswith(FORMULA_START)]
    if formulas:
        raise ValueError("the description of " + ", ".join(formulas) + " starts like a formula "
                         "(=, +, -, @): change it before exporting")
    buffer = io.StringIO()
    writer = csv.writer(buffer, delimiter=";", lineterminator="\r\n")
    writer.writerow(CLOSING_DAYS_HEADER)
    writer.writerows([day["date"], day["description"]] for day in clean)
    return ("\ufeff" + buffer.getvalue()).encode("utf-8")


def _closing_day_problem(row: list[str], line: int, seen: dict[str, int]) -> str | None:
    """Why a line of a closing-days CSV file is refused (#882), or None when it is a closing day."""
    if len(row) != len(CLOSING_DAYS_HEADER):
        return f"line {line}: 2 fields expected, {len(row)} found"
    day, description = row[0].strip(), row[1].strip()
    if not _iso(day):
        return f"line {line}: {day!r} is not a yyyy-mm-dd date"
    if day in seen:
        return f"line {line}: {day} appears twice (first on line {seen[day]})"
    if description.startswith(FORMULA_START):
        return f"line {line}: the description starts like a formula"
    return None


def read_closing_days_csv(data: bytes) -> list[dict[str, str]]:
    """The closing days of a CSV file (#882), sorted by date; the whole file or nothing.

    Raises ValueError, with the line of each problem (the first ten), when the file is too large, not
    UTF-8, holds a NUL character, has another header or delimiter, a line with another number of fields,
    a date that is not ``yyyy-mm-dd``, a date twice, or text that starts like a formula. Empty lines are
    ignored.
    """
    if len(data) > CLOSING_DAYS_MAX_BYTES:
        raise ValueError(f"the file is larger than {CLOSING_DAYS_MAX_BYTES:,} bytes")
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        raise ValueError("the file is not UTF-8 text") from None
    if "\x00" in text:
        raise ValueError("the file contains a NUL character")
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=";", strict=True)
    problems: list[str] = []
    header: list[str] | None = None
    seen: dict[str, int] = {}
    days: list[dict[str, str]] = []
    try:
        for row in reader:
            line = reader.line_num
            if not any(field.strip() for field in row):
                continue
            if header is None:
                header = [field.strip().lower() for field in row]
                if len(header) == 1 and ("," in header[0] or "\t" in header[0]):
                    raise ValueError(f"line {line}: the fields are not separated by ';'")
                if tuple(header) != CLOSING_DAYS_HEADER:
                    raise ValueError(f"line {line}: the header is not 'date;description'")
                continue
            problem = _closing_day_problem(row, line, seen)
            if problem:
                problems.append(problem)
            else:
                seen[row[0].strip()] = line
                days.append({"date": row[0].strip(), "description": row[1].strip()})
    except csv.Error as error:
        raise ValueError(f"line {reader.line_num}: {error}") from None
    if header is None:
        raise ValueError("the file is empty: no 'date;description' header")
    if problems:
        more = len(problems) - CLOSING_DAYS_MAX_PROBLEMS
        shown = problems[:CLOSING_DAYS_MAX_PROBLEMS] + ([f"... and {more} more"] if more > 0 else [])
        raise ValueError("\n".join(shown))
    return sorted(days, key=lambda entry: entry["date"])
