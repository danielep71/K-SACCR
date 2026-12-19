"""Copy the Settings tables to Excel and paste them back (#1003).

Qt-free. A table is copied as tab-separated text with its header row, as Excel copies a range, so that it can be
pasted into a sheet, edited there and pasted back. A paste is read with or without that header: with it, the
columns are found by their names; without it, a row is either the key and its value(s) or a whole row in the
table's own order. Every pasted value goes through the check a typed one does, and a paste is taken whole or not
at all: the first problem is returned in words and nothing changes.
"""
from __future__ import annotations

import csv
import io
from dataclasses import dataclass
from typing import Any, Callable, Sequence

from . import app_settings as cfg

PARAMETER_HEADERS = ("Code", "Description", "Value", "Reference")
FACTOR_HEADERS = ("Key", "Class", "Category", "Factor", "Correlation", "Option vol", "Commodity set", "Regimes",
                  "Reference")
FACTOR_VALUES = (("Factor", "factor"), ("Correlation", "correlation"), ("Option vol", "option_volatility"))
DAY_HEADERS = ("Date", "Description")
FX_HEADERS = ("Currency pair", "Description", "Rate")


class PasteError(ValueError):
    """Why a paste was refused, in words; nothing was changed."""


@dataclass(frozen=True)
class Layout:
    """Where the key and the values are in the pasted rows."""

    key: int
    values: dict[str, int]


def to_tsv(headers: Sequence[str], rows: Sequence[Sequence[Any]]) -> str:
    """The rows as Excel copies a range: one line per row, cells separated by tabs, the header first. A tab or a line
    break inside a cell becomes a space, so that every cell stays one cell; a cell with a quote is put in quotes,
    its own quotes doubled, as Excel writes it, so that a paste reads it back unchanged."""
    def cell(value: Any) -> str:
        text = "" if value is None else str(value)
        return " ".join(text.replace("\t", " ").splitlines())

    out = io.StringIO()
    writer = csv.writer(out, delimiter="\t", lineterminator="\r\n", quoting=csv.QUOTE_MINIMAL)
    writer.writerows([cell(value) for value in row] for row in [list(headers), *rows])
    return out.getvalue()


def parse_tsv(text: str) -> list[list[str]]:
    """The rows of a paste, each cell stripped; blank rows left out. Cells Excel put in quotes are read as Excel
    wrote them."""
    reader = csv.reader(io.StringIO(text.replace("\r\n", "\n").replace("\r", "\n")), delimiter="\t")
    rows = [[cell.strip() for cell in row] for row in reader]
    return [row for row in rows if any(row)]


def _layout(rows: list[list[str]], headers: Sequence[str], short: Sequence[str],
            header_match: Callable[[str, str], bool] | None = None) -> tuple[list[list[str]], Layout]:
    """Take off a header row and say where the key and the values are.

    With a header (its first cell names the table's first column), each wanted column is found by its name.
    Without one, a row of ``1 + len(short)`` cells is the key and the ``short`` values; a longer row is a whole row
    in the order of ``headers``.
    """
    if not rows:
        raise PasteError("The clipboard holds no rows to paste.")
    def same(found: str, wanted: str) -> bool:
        return (header_match or (lambda a, b: a.casefold() == b.casefold()))(found, wanted)

    first = rows[0]
    if first and same(first[0], headers[0]):
        values: dict[str, int] = {}
        for name in short:
            index = next((i for i, cell in enumerate(first) if same(cell, name)), None)
            if index is None:
                raise PasteError(f"The pasted header has no {name} column; nothing is pasted.")
            values[name] = index
        return rows[1:], Layout(0, values)
    width = max(len(row) for row in rows)
    if width <= 1 + len(short):
        return rows, Layout(0, {name: 1 + i for i, name in enumerate(short)})
    return rows, Layout(0, {name: list(headers).index(name) for name in short})


def _cell(row: list[str], index: int) -> str:
    return row[index] if index < len(row) else ""


# -- the closing days ------------------------------------------------------------------------------------------------
def days_tsv(days: Sequence[cfg.ClosingDay]) -> str:
    return to_tsv(DAY_HEADERS, [(day.date, day.description) for day in days])


def paste_days(days: Sequence[cfg.ClosingDay], text: str) -> tuple[list[cfg.ClosingDay], str]:
    """The closing days with the pasted ones added, as Add closing day adds them; a day already in the table takes
    the pasted description. Raises PasteError for a date that is not yyyy-mm-dd, a day pasted twice, or more days
    than the workbook holds."""
    rows, layout = _layout(parse_tsv(text), DAY_HEADERS, ("Description",))
    if not rows:
        raise PasteError("The clipboard holds no closing days below its header.")
    result = {day.date: cfg.ClosingDay(day.date, day.description) for day in days}
    pasted: set[str] = set()
    for number, row in enumerate(rows, 1):
        date = _cell(row, layout.key)
        if not cfg.is_iso_date(date):
            raise PasteError(f"Row {number}: {date!r} is not a date yyyy-mm-dd (format the cells as yyyy-mm-dd in "
                             "Excel before copying); nothing is pasted.")
        if date in pasted:
            raise PasteError(f"Row {number}: {date} is pasted twice; nothing is pasted.")
        pasted.add(date)
        result[date] = cfg.ClosingDay(date, _cell(row, layout.values["Description"]))
    if len(result) > cfg.HOLIDAY_LIMIT:
        raise PasteError(f"The table would hold {len(result)} closing days, more than the {cfg.HOLIDAY_LIMIT} the "
                         "workbook holds; nothing is pasted.")
    return sorted(result.values(), key=lambda day: day.date), f"{len(rows)} closing day(s) pasted."


# -- the supervisory parameters --------------------------------------------------------------------------------------
def parameters_tsv(settings: cfg.Settings, params: dict[str, Any] | None = None) -> str:
    rows = [(row["code"], row.get("description") or "", _shown(settings.parameters.get(row["code"], row.get("value"))),
             row.get("reference") or "") for row in cfg.template_parameters(params)]
    return to_tsv(PARAMETER_HEADERS, rows)


def paste_parameters(settings: cfg.Settings, text: str, params: dict[str, Any] | None = None) -> str:
    """Take the pasted parameter values, by code. Raises PasteError, changing nothing, for an unknown code, a code
    pasted twice or a value a typed one could not be."""
    regulatory = {str(row["code"]): row.get("value") for row in cfg.template_parameters(params)}
    rows, layout = _layout(parse_tsv(text), PARAMETER_HEADERS, ("Value",))
    if not rows:
        raise PasteError("The clipboard holds no parameters below its header.")
    taken: dict[str, Any] = {}
    for number, row in enumerate(rows, 1):
        code = _cell(row, layout.key)
        if code not in regulatory:
            raise PasteError(f"Row {number}: {code!r} is not a supervisory parameter; nothing is pasted.")
        if code in taken:
            raise PasteError(f"Row {number}: {code} is pasted twice; nothing is pasted.")
        text_value = _cell(row, layout.values["Value"])
        try:
            taken[code] = cfg.parameter_value(text_value, regulatory[code])
        except ValueError as error:
            raise PasteError(f"Row {number}: {code} {text_value!r} {error}; nothing is pasted.") from None
    for code, value in taken.items():
        if cfg.same_value(value, regulatory[code]):
            settings.parameters.pop(code, None)
        else:
            settings.parameters[code] = value
    return f"{len(taken)} parameter value(s) pasted."


# -- the supervisory factors -----------------------------------------------------------------------------------------
def factors_tsv(settings: cfg.Settings, params: dict[str, Any] | None = None) -> str:
    keys = ("key", "asset_class", "category", "factor", "correlation", "option_volatility", "commodity_hedging_set",
            "regimes", "reference")
    rows = []
    for row in cfg.template_factors(params):
        own = settings.factors.get(str(row["key"]), {})
        rows.append([_shown(own.get(key, row.get(key))) for key in keys])
    return to_tsv(FACTOR_HEADERS, rows)


def paste_factors(settings: cfg.Settings, text: str, params: dict[str, Any] | None = None) -> str:
    """Take the pasted factor, correlation and option volatility, by key. A value the regulatory row leaves blank
    must stay blank. Raises PasteError, changing nothing, for an unknown key, a key pasted twice or a value a typed
    one could not be."""
    regulatory = {str(row["key"]): row for row in cfg.template_factors(params)}
    rows, layout = _layout(parse_tsv(text), FACTOR_HEADERS, tuple(header for header, _name in FACTOR_VALUES))
    if not rows:
        raise PasteError("The clipboard holds no factor rows below its header.")
    taken: dict[str, dict[str, float]] = {}
    for number, row in enumerate(rows, 1):
        key = _cell(row, layout.key).upper()
        if key not in regulatory:
            raise PasteError(f"Row {number}: {key!r} is not a key of the supervisory-factor table; nothing is pasted.")
        if key in taken:
            raise PasteError(f"Row {number}: {key} is pasted twice; nothing is pasted.")
        values: dict[str, float] = {}
        for header, name in FACTOR_VALUES:
            text_value = _cell(row, layout.values[header])
            label = cfg.FACTOR_NAMES[name]
            if regulatory[key].get(name) is None:
                if text_value:
                    raise PasteError(f"Row {number}: {key} has no {label}; {text_value!r} cannot be pasted there, "
                                     "nothing is pasted.")
                continue
            try:
                values[name] = cfg.factor_value(text_value, name)
            except ValueError as error:
                raise PasteError(f"Row {number}: {key} {label} {text_value!r} {error}; nothing is pasted.") from None
        taken[key] = values
    for key, values in taken.items():
        own = settings.factors.setdefault(key, {})
        for name, value in values.items():
            if cfg.same_value(value, regulatory[key][name]):
                own.pop(name, None)
            else:
                own[name] = value
        if not own:
            settings.factors.pop(key, None)
    return f"{len(taken)} factor row(s) pasted."


# -- the FX rates ----------------------------------------------------------------------------------------------------
def fx_tsv(currency: str, rows: Sequence[tuple[str, str, float | None]]) -> str:
    """The FX table as the page shows it: pair, description and units per one unit of ``currency``."""
    headers = (FX_HEADERS[0], FX_HEADERS[1], f"Units per 1 {currency}")
    return to_tsv(headers, [(f"{currency}/{code}", description, "" if rate is None else f"{rate:.10g}")
                            for code, description, rate in rows])


def paste_fx(currency: str, rates: dict[str, float], text: str) -> tuple[dict[str, float], str]:
    """The rates with the pasted ones, per one unit of ``currency``, by currency or pair. A currency not in the table
    is added with Add currency, not by a paste; the rate of ``currency`` itself stays 1. Raises PasteError, changing
    nothing, for any of these, a rate a typed one could not be, or a header quoted per another currency."""
    def match(found: str, wanted: str) -> bool:
        if wanted == "Rate":
            return found.casefold() == "rate" or found.casefold().startswith("units per 1 ")
        return found.casefold() == wanted.casefold()

    parsed = parse_tsv(text)
    rows, layout = _layout(parsed, FX_HEADERS, ("Rate",), match)
    if layout.values and rows is not parsed:
        header = parsed[0][layout.values["Rate"]]
        quoted = header[len("units per 1 "):].strip().upper() if header.casefold().startswith("units per 1 ") else ""
        if quoted and quoted != currency:
            raise PasteError(f"The pasted rates are per 1 {quoted}, the table's per 1 {currency}; change the reporting "
                             "currency or requote them. Nothing is pasted.")
    if not rows:
        raise PasteError("The clipboard holds no rates below its header.")
    result = dict(rates)
    pasted: set[str] = set()
    for number, row in enumerate(rows, 1):
        key = _cell(row, layout.key).upper()
        base, _slash, code = key.rpartition("/")
        if base and base != currency:
            raise PasteError(f"Row {number}: {key} is not quoted per 1 {currency}; nothing is pasted.")
        if code not in rates:
            raise PasteError(f"Row {number}: {code!r} is not in the FX table; add a currency with Add currency. "
                             "Nothing is pasted.")
        if code in pasted:
            raise PasteError(f"Row {number}: {code} is pasted twice; nothing is pasted.")
        pasted.add(code)
        text_value = _cell(row, layout.values["Rate"])
        try:
            rate = float(text_value.replace(",", "."))
        except ValueError:
            raise PasteError(f"Row {number}: {code} {text_value!r} is not a number; nothing is pasted.") from None
        if not rate > 0 or rate == float("inf"):
            raise PasteError(f"Row {number}: the rate of {code} must be a number greater than zero; nothing is "
                             "pasted.")
        if code == currency and rate != 1.0:
            raise PasteError(f"Row {number}: the rate of the reporting currency {currency} is 1; nothing is pasted.")
        result[code] = rate
    return result, f"{len(pasted)} rate(s) pasted."


def _shown(value: Any) -> str:
    """A value as the pages show it: TRUE or FALSE, a number without a trailing .0, blank for none."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)
