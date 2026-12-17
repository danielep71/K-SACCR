"""The parts of the engine workbook the window shows besides the result tables (#1014).

The Excel adapter reads them after a run and adds them to the run's tables; the pages of the window lay them
out. Every value is the one the workbook wrote: a part is read from fixed cells of a sheet (the Reports views,
the summaries, the COREP templates) or as a table found by its first header (Limits, the reconciliations,
Basel_vs_CRR), and nothing is computed from it. Nothing here imports Excel or Qt.

docs/desktop/WORKBOOK_COVERAGE.md lists the sheets and the owner's decisions.
"""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from typing import Any, Mapping, Sequence

# How a part is read.
KIND_TABLE = "table"      # a fixed area whose first row holds the headers
KIND_ROWS = "rows"        # a fixed area without a header row; the headers are given (None leaves a column out)
KIND_PAIRS = "pairs"      # a fixed area of label and value cells side by side, read as rows Item / Value
KIND_LINES = "lines"      # a fixed area of text lines (an info line, a note), read as rows Line
KIND_FOUND = "found"      # a table found by its first header, as the result tables are
KIND_COREP = "corep"      # a COREP template: header row, code row, then rows of code, item and values

# How a page shows a column: by its header, in the part's ``formats``.
FORMAT_DATE, FORMAT_PERCENT, FORMAT_AMOUNT, FORMAT_COUNT = "date", "percent", "amount", "count"
_ISO_DATE = re.compile(r"\d{4}-\d{2}-\d{2}")

_EXCEL_EPOCH = dt.date(1899, 12, 30)


@dataclass(frozen=True)
class Part:
    """One part of a sheet: the table key in the run's result, where it is and how it is read."""

    key: str
    title: str
    sheet: str
    address: str = ""                       # the area, for every kind but ``found``
    kind: str = KIND_TABLE
    first_header: str = ""                  # ``found``: the header that starts the table
    headers: tuple[str | None, ...] = ()    # ``rows``: the header of each column, None to leave it out
    formats: tuple[tuple[str, str], ...] = ()
    dated: str = ""                         # the format of a column whose header is a date (read_grid)
    row_amounts: tuple[str, ...] = ()       # a table by row: the rows, by their first cell, whose figures are amounts

    def format_of(self, header: str) -> str:
        found = dict(self.formats).get(header, "")
        if not found and self.dated and _ISO_DATE.fullmatch(header):
            return self.dated
        return found

    def format_in(self, row: Mapping[str, Any], header: str) -> str:
        """The format of a cell: its column's, else, in a table by row, amount in a row of ``row_amounts``."""
        found = self.format_of(header)
        if found or not self.row_amounts or not row:
            return found
        label = next(iter(row))
        return FORMAT_AMOUNT if header != label and text(row[label]) in self.row_amounts else ""


_AMOUNTS = ("EAD", "RC", "PFE", "Previous EAD", "Change", "Limit", "Headroom", "Current", "Previous")
_SHARES = ("Share", "Share of EAD", "Cumulative share", "Change %", "Utilisation")


def _formats(*dates: str, counts: Sequence[str] = ()) -> tuple[tuple[str, str], ...]:
    pairs = [(h, FORMAT_AMOUNT) for h in _AMOUNTS] + [(h, FORMAT_PERCENT) for h in _SHARES]
    pairs += [(h, FORMAT_DATE) for h in dates] + [(h, FORMAT_COUNT) for h in counts]
    return tuple(pairs)


# The five views of the Reports sheet (docs/workbook/REPORTS.md). The Netting set view is chosen by two cells
# of the workbook, so the window builds it from the Results row instead (no part here).
REPORT_VIEWS: tuple[tuple[str, tuple[Part, ...]], ...] = (
    ("Overview", (
        Part("report_overview_info", "Run", "Reports", "D7", KIND_LINES),
        Part("report_overview_figures", "Change against the previous period", "Reports", "K17:O20",
             formats=_formats(), dated=FORMAT_AMOUNT),     # the current and previous columns, headed by their date
        Part("report_overview_note", "Note", "Reports", "K21", KIND_LINES),
        Part("report_overview_history", "History of the totals", "Reports", "K24:O34",
             formats=_formats("Reference date")),
        Part("report_overview_concentration", "Exposure concentration", "Reports", "K37:O41",
             formats=_formats(counts=("Count",))),
    )),
    ("Counterparty type", (
        Part("report_counterparty_type_info", "Run", "Reports", "P7", KIND_LINES),
        Part("report_counterparty_type", "Exposure by counterparty type", "Reports", "P24:W32",
             formats=_formats(), dated=FORMAT_AMOUNT),    # the previous EAD, headed by its date
        Part("report_counterparty_type_note", "Notes", "Reports", "P33:P34", KIND_LINES),
    )),
    ("Top 10", (
        Part("report_top10_info", "Run", "Reports", "AB7", KIND_LINES),
        Part("report_top10_ranking", "Top 10 counterparties by EAD", "Reports", "AB24:AK34",
             formats=_formats(counts=("Rank", "Previous rank")), dated=FORMAT_AMOUNT),  # as above
        Part("report_top10_summary", "Summary", "Reports", "AC35:AG38", KIND_ROWS,
             headers=("Line", None, None, "EAD", "Share"), formats=_formats()),
        Part("report_top10_note", "Notes", "Reports", "AB40:AB41", KIND_LINES),
    )),
    ("Limits", (
        Part("report_limits_info", "Run", "Reports", "AN7", KIND_LINES),
        Part("report_limits_summary", "Counterparties by status", "Reports", "AO17:AQ23",
             formats=_formats(counts=("Number",))),
        Part("report_limits_ranking", "The most critical counterparties", "Reports", "AN24:AV34",
             formats=_formats(counts=("Rank",))),
    )),
)

LIMITS: tuple[Part, ...] = (
    Part("limits_info", "Run", "Limits", "C4", KIND_LINES),
    # One column per status, a row of counts (Number) and a row of EAD
    Part("limits_summary", "Summary", "Limits", "C6:L8", row_amounts=("EAD",)),
    Part("limits", "Counterparties against their limit", "Limits", kind=KIND_FOUND, first_header="Counterparty ID",
         formats=_formats(counts=("Netting sets", "VALID"))),
)

# ReconSummary: one row per measure; its counts are counts, and its sums and differences amounts in the rows of a
# measure that is an amount (not Multiplier, M, durations, deltas or maturity factors).
_RECON_COUNTS = tuple((h, FORMAT_COUNT) for h in ("Rows shown", "Match", "Difference", "Other results",
                                                   "Row of the largest"))
_RECON_AMOUNTS = ("EAD", "RC", "PFE", "AddOn aggregate", "AddOn IR", "AddOn FX", "AddOn CR", "AddOn EQ", "AddOn CO",
                  "AddOn OT", "Notional", "MtM", "Adjusted notional d", "Effective notional unmargined",
                  "Effective notional margined", "Stand-alone add-on")

RECONCILIATION: tuple[Part, ...] = (
    Part("bank_netting_sets_settings", "Bank netting sets: scale and tolerances", "BankNettingSets", "C4:D6",
         KIND_PAIRS),
    Part("bank_netting_sets", "Bank netting sets", "BankNettingSets", kind=KIND_FOUND, first_header="NettingSetID"),
    Part("bank_trades_settings", "Bank trades: scale and tolerances", "BankTrades", "C4:D6", KIND_PAIRS),
    Part("bank_trades", "Bank trades", "BankTrades", kind=KIND_FOUND, first_header="TradeID"),
    Part("reconciliation_info", "Netting sets", "Reconciliation", "C4", KIND_LINES),
    Part("reconciliation_tiles", "Netting sets: counts", "Reconciliation", "Q1:Z5", KIND_PAIRS),
    Part("reconciliation", "Netting sets", "Reconciliation", kind=KIND_FOUND, first_header="NettingSetID"),
    Part("trade_reconciliation_info", "Trade legs", "TradeReconciliation", "C4", KIND_LINES),
    Part("trade_reconciliation_tiles", "Trade legs: counts", "TradeReconciliation", "Q1:Z5", KIND_PAIRS),
    Part("trade_reconciliation", "Trade legs", "TradeReconciliation", kind=KIND_FOUND, first_header="TradeID"),
    Part("recon_summary_netting_sets", "Summary: netting sets", "ReconSummary", "C7:L18", formats=_RECON_COUNTS,
         row_amounts=_RECON_AMOUNTS),
    Part("recon_summary_trades", "Summary: trade legs", "ReconSummary", "C21:L32", formats=_RECON_COUNTS,
         row_amounts=_RECON_AMOUNTS),
    Part("recon_summary_note", "Notes", "ReconSummary", "C34:C35", KIND_LINES),
)

# The COREP C 34 templates (docs/corep/C34.md): from the header row 9 to the last cell of the template's name.
COREP: tuple[Part, ...] = (
    Part("corep_c3402a_all", "C 34.02.a (0001)", "C_34.02.a(0001)", "C3:AC13", KIND_COREP),
    Part("corep_c3402a_noccp", "C 34.02.a (0002)", "C_34.02.a(0002)", "C3:AC13", KIND_COREP),
    Part("corep_c3402b_all", "C 34.02.b (0001)", "C_34.02.b(0001)", "C3:W21", KIND_COREP),
    Part("corep_c3402b_noccp", "C 34.02.b (0002)", "C_34.02.b(0002)", "C3:W21", KIND_COREP),
    Part("corep_c3403_saccr", "C 34.03 (0001)", "C_34.03(0001)", "C3:K44", KIND_COREP),
    Part("corep_c3403_simple", "C 34.03 (0002)", "C_34.03(0002)", "C3:K44", KIND_COREP),
    Part("corep_c3406", "C 34.06", "C_34.06", "C3:R30", KIND_COREP),
    Part("corep_c3410", "C 34.10", "C_34.10", "C3:F30", KIND_COREP),
)
COREP_LINES = 5           # rows 3 to 7: the template's name, title, status, axis and the note on white cells
COREP_HEADER = 6          # row 9, counted from row 3: the column names, then row 10 their codes

BASEL_VS_CRR: tuple[Part, ...] = (
    Part("basel_vs_crr", "Basel and EU CRR side by side", "Basel_vs_CRR", kind=KIND_FOUND, first_header="#"),
)

ALL_PARTS: tuple[Part, ...] = (tuple(p for _, parts in REPORT_VIEWS for p in parts) + LIMITS + RECONCILIATION
                               + COREP + BASEL_VS_CRR)
PARTS_BY_KEY = {part.key: part for part in ALL_PARTS}


def blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def text(value: Any) -> str:
    """A cell as text: a whole number without its decimal point, the rest as Python writes it."""
    if blank(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def serial_date(value: Any) -> Any:
    """A date serial number of Excel as its ISO date; any other value as it is."""
    if isinstance(value, (int, float)) and not isinstance(value, bool) and 1 <= value < 2958466:
        return (_EXCEL_EPOCH + dt.timedelta(days=int(value))).isoformat()
    return value


def _unique(headers: Sequence[str]) -> list[str]:
    seen: dict[str, int] = {}
    names = []
    for index, header in enumerate(headers):
        name = header or f"Column {index + 1}"
        if name in seen:
            seen[name] += 1
            name = f"{name} ({seen[name]})"
        else:
            seen[name] = 1
        names.append(name)
    return names


def _rows(headers: Sequence[str | None], body: Sequence[Sequence[Any]], part: Part) -> list[dict[str, Any]]:
    """Rows keyed by header; a column without header or value and a row without value are left out."""
    width = len(headers)
    lines = [list(row) + [None] * (width - len(row)) for row in body]
    keep = [i for i, h in enumerate(headers)
            if h is not None and (h != "" or any(not blank(line[i]) for line in lines))]
    names = _unique([str(headers[i]) for i in keep])
    dates = {name for name in names if part.format_of(name) == FORMAT_DATE}
    rows = []
    for line in lines:
        if all(blank(line[i]) for i in keep):
            continue
        rows.append({name: serial_date(line[i]) if name in dates else line[i] for name, i in zip(names, keep)})
    return rows


def read_grid(part: Part, grid: Sequence[Sequence[Any]]) -> list[dict[str, Any]]:
    """The rows of a fixed area as the workbook holds it (``grid`` from its top-left cell)."""
    if part.kind == KIND_LINES:
        return [{"Line": text(cell)} for row in grid for cell in row if not blank(cell)]
    if part.kind == KIND_PAIRS:
        rows = []
        for row in grid:
            for index in range(0, len(row) - 1, 2):
                if not blank(row[index]):
                    rows.append({"Item": text(row[index]), "Value": row[index + 1]})
        return rows
    if part.kind == KIND_ROWS:
        return _rows(part.headers, grid, part)
    if part.kind == KIND_COREP:
        return read_corep(grid)
    if not grid:
        return []
    # A header that is a number is a date the workbook shows as one (the Overview's current and previous dates).
    headers = [serial_date(cell) if isinstance(cell, (int, float)) and not isinstance(cell, bool) else text(cell)
               for cell in grid[0]]
    return _rows([str(h) for h in headers], grid[1:], part)


def read_found(part: Part, headers: Sequence[str], body: Sequence[Sequence[Any]]) -> list[dict[str, Any]]:
    """The rows of a table found by its first header, keyed by the workbook's headers."""
    return _rows([text(h) for h in headers], body, part)


def read_corep(grid: Sequence[Sequence[Any]]) -> list[dict[str, Any]]:
    """A COREP template as rows: the lines above it (``Line``), then one row per template row.

    A template row is keyed by the two headers of the template (``Row`` and ``Item``; ``Rank`` and
    ``Counterparty`` in C 34.06) and, for each column, ``<code> <name>``; the cells keep
    the workbook's values, a grey cell stays empty. The first rows carry ``Line`` only, so a page can show them
    above the table.
    """
    lines = [{"Line": text(row[0])} for row in grid[:COREP_LINES] if row and not blank(row[0])]
    if len(grid) <= COREP_HEADER + 1:
        return lines
    names, codes = grid[COREP_HEADER], grid[COREP_HEADER + 1]
    headers = [text(names[0]) or "Row", text(names[1]) or "Item"] + [f"{text(code)} {text(name)}".strip() for name, code in zip(names[2:], codes[2:])]
    rows = []
    for row in grid[COREP_HEADER + 2:]:
        if blank(row[0]) if row else True:
            continue
        cells = list(row) + [None] * (len(headers) - len(row))
        rows.append({header: (text(cells[i]) if i < 2 else cells[i]) for i, header in enumerate(headers)})
    return lines + rows


def corep_parts(rows: Sequence[dict[str, Any]]) -> tuple[list[str], list[dict[str, Any]]]:
    """The lines above a COREP template and its rows, as ``read_corep`` wrote them."""
    lines = [str(r["Line"]) for r in rows if set(r) == {"Line"}]
    return lines, [r for r in rows if set(r) != {"Line"}]
