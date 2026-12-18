"""The parts of the engine workbook as the pages show them (#1014): text for each cell, nothing recomputed.

``ksaccr_engine.workbook_views`` says where each part comes from; this module writes its cells as text for a
page, by the part's formats: an amount in the units the user chose, a share as a percentage, a count as a whole
number, the rest as the workbook gave it. The figures stay the engine's; only how they are written changes, as
on the Dashboard. It needs no Qt, so it is tested without PySide6.
"""
from __future__ import annotations

from typing import Any, Mapping, Sequence

from ksaccr_engine import workbook_views as views
from ksaccr_engine.contract import RunResult

UNIT_DIVISORS = {"Units": 1.0, "Thousands": 1_000.0, "Millions": 1_000_000.0}

# The pages and the parts each shows, tab by tab (docs/desktop/WORKBOOK_COVERAGE.md).
REPORT_TABS = tuple((name, tuple(p.key for p in parts)) for name, parts in views.REPORT_VIEWS)
LIMIT_KEYS = tuple(p.key for p in views.LIMITS)
RECONCILIATION_TABS = (
    ("Netting sets", ("reconciliation_info", "reconciliation_tiles", "reconciliation")),
    ("Trade legs", ("trade_reconciliation_info", "trade_reconciliation_tiles", "trade_reconciliation")),
    ("Summary", ("recon_summary_netting_sets", "recon_summary_trades", "recon_summary_note")),
    ("Bank figures", ("bank_netting_sets_settings", "bank_netting_sets", "bank_trades_settings", "bank_trades")),
)
COREP_TABS = tuple((p.title, (p.key,)) for p in views.COREP)
BASEL_KEYS = tuple(p.key for p in views.BASEL_VS_CRR)


def _number(value: Any) -> float | None:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    return float(value)


def cell(part: views.Part, header: str, value: Any, units: str = "Units",
         row: Mapping[str, Any] | None = None) -> str:
    """One cell as text: a number by the part's format of its column (or of its row, in a table by row), anything
    else as the workbook wrote it."""
    if views.blank(value):
        return ""
    number = _number(value)
    if number is None:
        return str(value)
    kind = part.format_in(row or {}, header)
    if kind == views.FORMAT_AMOUNT:
        return f"{number / UNIT_DIVISORS.get(units, 1.0):,.2f}"
    if kind == views.FORMAT_PERCENT:
        return f"{number:.1%}"
    if kind == views.FORMAT_COUNT:
        return f"{number:,.0f}"
    if number.is_integer() and abs(number) < 1e15:
        return f"{number:,.0f}" if abs(number) >= 10_000 else str(int(number))
    return f"{number:,.6g}" if abs(number) < 1 else f"{number:,.2f}"


def text_rows(part: views.Part, rows: Sequence[Mapping[str, Any]], units: str = "Units") -> list[dict[str, str]]:
    """The rows of a part as text, in the order and with the headers the workbook gave."""
    return [{header: cell(part, header, value, units, row) for header, value in row.items()} for row in rows]


def has_amounts(part: views.Part) -> bool:
    """Whether a part has amounts, which are shown in the units the user chose."""
    return bool(part.row_amounts) or part.dated == views.FORMAT_AMOUNT or \
        any(kind == views.FORMAT_AMOUNT for _, kind in part.formats)


def part_title(part: views.Part, units: str = "Units") -> str:
    """The title of a part, with the units of its amounts when they are not shown in units."""
    return part.title if units == "Units" or not has_amounts(part) else f"{part.title} ({units.lower()})"


def units_note(units: str) -> str:
    """The note of a page whose amounts are scaled: the workbook's own lines give its units, not the page's."""
    if units == "Units":
        return ""
    return (f"Amounts are shown in {units.lower()}: the workbook's figures divided by "
            f"{UNIT_DIVISORS.get(units, 1.0):,.0f}. The lines the workbook wrote give its own units.")


def part_rows(result: RunResult | None, key: str) -> list[dict[str, Any]] | None:
    """A part of a run's result; None when the engine did not supply it (an older workbook, the demo engine)."""
    if result is None:
        return None
    return result.tables.get(key)


def netting_set_ids(result: RunResult | None) -> list[str]:
    """The netting sets of a run, in the engine's order, for the choice of the Netting set view."""
    if result is None:
        return []
    return [str(row.get("NettingSetID")) for row in result.tables.get("netting_sets", [])
            if not views.blank(row.get("NettingSetID"))]


def netting_set_row(result: RunResult | None, netting_set_id: str) -> dict[str, Any] | None:
    """The row of the Results sheet of one netting set, as the engine wrote it."""
    if result is None:
        return None
    for row in result.tables.get("netting_sets", []):
        if str(row.get("NettingSetID")) == netting_set_id:
            return dict(row)
    return None
