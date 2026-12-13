"""The data of the dashboard of a run, read from the engine's result (#698).

Nothing here calculates an SA-CCR quantity. Every RC, PFE, EAD and add-on is a value the engine put in
its tables; this module reads them by column header, sorts, filters and, where it says so, sums a column
(ADR-001, section 2). A column the engine did not supply is shown as missing (``None``), never filled in.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Iterable, Mapping, Sequence

from ksaccr_engine.contract import RunResult

# Column headers of the workbook's Results sheet that the dashboard reads.
COL_ID, COL_COUNTERPARTY, COL_REGIME, COL_MARGINED, COL_STATUS = (
    "NettingSetID", "Counterparty", "Regime", "Margined", "Status")
COL_RC, COL_PFE, COL_EAD = "RC", "PFE", "EAD"
ADDON_COLUMNS = (("IR", "AddOn IR"), ("FX", "AddOn FX"), ("CR", "AddOn CR"), ("EQ", "AddOn EQ"),
                 ("CO", "AddOn CO"), ("OT", "AddOn OT"))
SEVERITIES = ("ERROR", "WARNING", "INFO")


def number(value: Any) -> float | None:
    """A table value as a number: ``None`` when it is blank or not a number (a bool is not one)."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).strip().replace(",", ""))
    except ValueError:
        return None


@dataclass(frozen=True)
class Figures:
    """RC, PFE and EAD of a line, as the engine supplied them."""

    rc: float | None
    pfe: float | None
    ead: float | None


@dataclass(frozen=True)
class TotalLine:
    """A total line of the engine (for example ``TOTAL CRR``), as supplied."""

    label: str
    figures: Figures


@dataclass(frozen=True)
class NettingSetLine:
    """One netting set of the results."""

    netting_set_id: str
    counterparty: str
    regime: str
    margined: str
    status: str
    figures: Figures
    addons: Mapping[str, float | None]


@dataclass(frozen=True)
class AddOnShare:
    """The sum of one asset class's add-on column over the netting sets of one regime, a sum of supplied values.

    Amounts of different regimes are never added: CRR and BCBS are alternative views of the same portfolio
    (docs/workbook/DASHBOARD.md, Regimes apart).
    """

    asset_class: str
    total: float
    regime: str = ""


# The order of the regimes, as on the workbook's Dashboard: CRR, then BCBS, then any other in name order.
REGIME_ORDER = ("CRR", "BCBS")


def _regime_key(regime: str) -> tuple[int, str]:
    upper = regime.upper()
    return (REGIME_ORDER.index(upper), "") if upper in REGIME_ORDER else (len(REGIME_ORDER), upper)


@dataclass(frozen=True)
class Diagnostics:
    """What the Checks table of the engine says: a count per severity and the lines themselves."""

    counts: Mapping[str, int]
    lines: Sequence[Mapping[str, Any]]


@dataclass(frozen=True)
class Provenance:
    """What the figures come from: the run, the engine and its version, the inputs and the settings."""

    run_id: str
    engine: str
    engine_version: str
    host: str
    started: str
    finished: str
    settings: Mapping[str, str] = field(default_factory=dict)
    inputs_fingerprint: str = ""


@dataclass(frozen=True)
class Dashboard:
    """Everything the dashboard shows, ready for a screen."""

    provenance: Provenance
    totals: Sequence[TotalLine]
    netting_sets: Sequence[NettingSetLine]
    addon_shares: Sequence[AddOnShare]
    status_counts: Mapping[str, int]
    diagnostics: Diagnostics
    missing_columns: Sequence[str]
    # The parameter set the run used, as the engine read it back (Code, Description, Value, Reference); empty when
    # the engine did not supply it.
    parameters: Sequence[Mapping[str, Any]] = ()

    def addon_rows(self) -> list[dict[str, Any]]:
        """The add-on shares as table rows, one per regime and asset class, CRR first; never across regimes."""
        return [{"Regime": share.regime or "-", "Asset class": share.asset_class, "Add-on (sum)": share.total}
                for share in self.addon_shares]

    def status_rows(self) -> list[dict[str, Any]]:
        """How many netting sets have each status, in the order the engine first gave each status."""
        return [{"Status": status or "-", "Netting sets": count} for status, count in self.status_counts.items()]

    def top(self, count: int = 10) -> list[NettingSetLine]:
        """The ``count`` netting sets with the largest EAD; one without an EAD comes last."""
        return sorted(self.netting_sets, key=lambda n: (n.figures.ead is None, -(n.figures.ead or 0.0)))[:count]


def _figures(row: Mapping[str, Any]) -> Figures:
    return Figures(number(row.get(COL_RC)), number(row.get(COL_PFE)), number(row.get(COL_EAD)))


def _text(value: Any) -> str:
    return "" if value is None else str(value)


def build_dashboard(result: RunResult, settings: Mapping[str, str] | None = None,
                    fingerprint: str = "") -> Dashboard:
    """Read the dashboard out of a result. ``settings`` and ``fingerprint`` come from the run's record."""
    rows = result.tables.get("netting_sets", [])
    seen = {key for row in rows for key in row}
    wanted = (COL_ID, COL_RC, COL_PFE, COL_EAD, COL_STATUS)
    missing = [name for name in wanted if rows and name not in seen]
    netting_sets = [
        NettingSetLine(
            netting_set_id=_text(row.get(COL_ID)), counterparty=_text(row.get(COL_COUNTERPARTY)),
            regime=_text(row.get(COL_REGIME)), margined=_text(row.get(COL_MARGINED)),
            status=_text(row.get(COL_STATUS)), figures=_figures(row),
            addons={asset_class: number(row.get(column)) for asset_class, column in ADDON_COLUMNS})
        for row in rows]
    totals = [TotalLine(_text(row.get(COL_ID)), _figures(row)) for row in result.tables.get("totals", [])]
    shares = []
    for regime in sorted({n.regime for n in netting_sets}, key=_regime_key):
        for asset_class, _ in ADDON_COLUMNS:
            supplied = [n.addons[asset_class] for n in netting_sets if n.regime == regime]
            values = [value for value in supplied if value is not None]
            if values:
                shares.append(AddOnShare(asset_class, sum(values), regime))
    status_counts: dict[str, int] = {}
    for line in netting_sets:
        status_counts[line.status] = status_counts.get(line.status, 0) + 1
    checks = result.tables.get("checks", [])
    counts = {severity: 0 for severity in SEVERITIES}
    for row in checks:
        severity = _text(row.get("Severity")).upper()
        counts[severity] = counts.get(severity, 0) + 1
    engine = result.engine
    provenance = Provenance(
        run_id=result.run_id, engine=engine.engine, engine_version=engine.version, host=engine.host,
        started=result.started.isoformat(timespec="seconds"), finished=result.finished.isoformat(timespec="seconds"),
        settings=dict(settings or {}), inputs_fingerprint=fingerprint)
    return Dashboard(provenance, totals, netting_sets, shares, status_counts,
                     Diagnostics(counts, [dict(row) for row in checks]), missing,
                     [dict(row) for row in result.tables.get("parameters", [])])


@dataclass(frozen=True)
class Trace:
    """The calculation breakdown of one netting set: its lines in each table, as the engine supplied them."""

    netting_set_id: str
    hedging_sets: Sequence[Mapping[str, Any]]
    buckets: Sequence[Mapping[str, Any]]
    trades: Sequence[Mapping[str, Any]]


def _same(left: Any, right: str) -> bool:
    return _text(left).strip().casefold() == right.strip().casefold()


def trace_netting_set(result: RunResult, netting_set_id: str) -> Trace:
    """The hedging sets, buckets and trades of one netting set, for drill-down."""
    def pick(table: str) -> list[Mapping[str, Any]]:
        return [dict(row) for row in result.tables.get(table, []) if _same(row.get(COL_ID), netting_set_id)]

    return Trace(netting_set_id, pick("hedging_sets"), pick("buckets"), pick("trades"))


def trace_trade(result: RunResult, trade_id: str) -> Mapping[str, Any] | None:
    """The line of one trade, or ``None``: the way back from a result line to its input line."""
    for row in result.tables.get("trades", []):
        if _same(row.get("TradeID"), trade_id):
            return dict(row)
    return None


def column_total(rows: Iterable[Mapping[str, Any]], column: str) -> float | None:
    """The sum of a column over some rows, or ``None`` when no row has a number there."""
    values = [v for v in (number(row.get(column)) for row in rows) if v is not None]
    return sum(values) if values else None
