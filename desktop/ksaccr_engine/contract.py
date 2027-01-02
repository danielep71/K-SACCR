"""Version 1 of the engine contract of the desktop application (docs/desktop/ARCHITECTURE.md, #694).

Both engines, the Excel/VBA workbook (#696) and a standalone Python engine (designed, not built), take a
``RunRequest`` and return a ``RunResult``. Nothing here depends on Excel, Qt or the calculation.
"""
from __future__ import annotations

import datetime as dt
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Mapping, Protocol, Sequence

CONTRACT_VERSION = 1

# The input files of the CSV contract (docs/csv/CSV_CONTRACT.md, version 7), by kind; the
# RunHistory and ResultsHistory files of the recorded runs are not among them.
INPUT_KINDS = ("NettingSets", "Trades", "Counterparties", "BankNettingSets", "BankTrades")
# The files of the recorded runs (CSV contract version 7, #832 and #1011), given to an engine so that its report
# views compare the run with the recorded ones (#1014); added within version 1, optional.
HISTORY_KINDS = ("RunHistory", "ResultsHistory")

# Result statuses.
STATUS_OK = "OK"
STATUS_STOPPED = "STOPPED"

# Error codes, stable across engines.
ENGINE_UNAVAILABLE = "ENGINE-UNAVAILABLE"
ENGINE_TIMEOUT = "ENGINE-TIMEOUT"
INPUT_REJECTED = "INPUT-REJECTED"
RUN_STOPPED = "RUN-STOPPED"
ENGINE_FAILED = "ENGINE-FAILED"
RUN_CANCELLED = "RUN-CANCELLED"     # added within version 1 (#698): the user cancelled the run
ERROR_CODES = (ENGINE_UNAVAILABLE, ENGINE_TIMEOUT, INPUT_REJECTED, RUN_STOPPED, ENGINE_FAILED, RUN_CANCELLED)

# The steps of a run an engine reports, in order; an engine may report fewer.
STEPS = ("Preparing the run", "Starting the engine", "Opening the engine workbook", "Applying the settings",
         "Loading the inputs", "Calculating", "Reading the results", "Closing the engine")


class EngineError(Exception):
    """An engine failure with a stable code, a message for the user and the engine's own detail."""

    def __init__(self, code: str, message: str, detail: str = "") -> None:
        if code not in ERROR_CODES:
            raise ValueError(f"unknown engine error code {code!r}")
        super().__init__(f"{code}: {message}")
        self.code = code
        self.message = message
        self.detail = detail


@dataclass(frozen=True)
class FxRate:
    """Units of ``currency`` for one unit of the reporting currency, as the workbook's FX table holds it.
    ``description`` names a currency the engine's table does not hold yet (added within version 1, #1003)."""

    currency: str
    rate: float
    description: str = ""


@dataclass(frozen=True)
class SupervisoryFactor:
    """One row of the workbook's supervisory-factor table (``SF_Table``), by its key: the supervisory factor, the
    correlation and the supervisory option volatility. A value of None leaves the engine's own cell as it is, as for
    the blank correlation of a row that has none. Added within version 1 (#1003)."""

    key: str
    factor: float | None = None
    correlation: float | None = None
    option_volatility: float | None = None


@dataclass(frozen=True)
class RunRequest:
    """One run: the input files, the run settings and the optional FX and holiday tables.

    ``inputs`` maps a kind of INPUT_KINDS to a CSV file. ``settings`` maps a parameter code of the
    workbook's Params sheet (``AsOfDate``, ``ReportingCcy``, ``Regime``, ``Calendar`` ...) to its value;
    ``parameter_overrides`` does the same for supervisory parameters that differ from the regulatory
    defaults. ``fx_rates`` and ``holidays`` are left as the engine has them when None. ``history`` maps a kind of
    HISTORY_KINDS to a file of the recorded runs; without it the engine holds the runs its workbook holds.
    ``fx_source`` and ``fx_price_date`` say where the user's ``fx_rates`` come from (added within version 1,
    #1003): an engine keeps them with the run; neither changes a rate. A currency of ``fx_rates`` that the engine's
    table does not hold is added to it, within the rows the engine reads (#1003).
    ``factors`` gives values of the supervisory-factor table by key (added within version 1, #1003); None leaves the
    engine's table as it is, and a row it does not name keeps its values. A key the engine's table does not hold is
    refused, never added.
    """

    run_id: str
    inputs: Mapping[str, Path]
    settings: Mapping[str, Any] = field(default_factory=dict)
    parameter_overrides: Mapping[str, Any] = field(default_factory=dict)
    fx_rates: Sequence[FxRate] | None = None
    holidays: Sequence[dt.date] | None = None
    contract_version: int = CONTRACT_VERSION
    history: Mapping[str, Path] = field(default_factory=dict)
    factors: Sequence[SupervisoryFactor] | None = None
    fx_source: str = ""
    fx_price_date: dt.date | None = None


@dataclass(frozen=True)
class EngineVersion:
    """What ran: the engine's name and its version, and the host it ran on."""

    engine: str
    version: str
    host: str = ""


@dataclass(frozen=True)
class Availability:
    """Whether an engine can run here, and why not."""

    available: bool
    reason: str = ""


@dataclass
class RunResult:
    """The outcome of a run.

    ``summary`` holds the fields of the workbook's result line. ``tables`` holds the named tables
    (``netting_sets``, ``totals``, ``hedging_sets``, ``buckets``, ``trades``, ``checks``, and ``parameters``,
    the parameter set the run used), each a list of rows keyed by the column headers of the workbook's sheet.
    An engine may add the parts of its workbook the window shows (``ksaccr_engine.workbook_views``) and the
    records of the run as a recorded run would hold them (``run_history`` and ``results_history``, keyed by the
    fields of the CSV contract's files), with ``summary["record"]`` saying whether the workbook would record it.
    """

    run_id: str
    engine: EngineVersion
    status: str
    summary: dict[str, str]
    tables: dict[str, list[dict[str, Any]]]
    evidence: Path | None
    started: dt.datetime
    finished: dt.datetime
    contract_version: int = CONTRACT_VERSION

    @property
    def duration_s(self) -> float:
        return (self.finished - self.started).total_seconds()


@dataclass(frozen=True)
class RunProgress:
    """One step of a run: its 1-based position among ``total`` steps and its name."""

    step: int
    total: int
    message: str


ProgressCallback = Callable[[RunProgress], None]


class CancelToken:
    """What the application hands an engine to be able to cancel a run from another thread.

    ``cancel()`` is idempotent. An engine calls ``subscribe`` with the action that stops its work
    (the Excel adapter ends its Excel process); the action runs at once when the token is already
    cancelled, and ``unsubscribe`` removes it when the run ends.
    """

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._cancelled = False
        self._actions: list[Callable[[], None]] = []

    @property
    def cancelled(self) -> bool:
        return self._cancelled

    def cancel(self) -> None:
        with self._lock:
            if self._cancelled:
                return
            self._cancelled = True
            actions = list(self._actions)
        for action in actions:
            action()

    def subscribe(self, action: Callable[[], None]) -> None:
        with self._lock:
            self._actions.append(action)
            now = self._cancelled
        if now:
            action()

    def unsubscribe(self, action: Callable[[], None]) -> None:
        with self._lock:
            if action in self._actions:
                self._actions.remove(action)


class Engine(Protocol):
    """What the application programs against; nothing outside an adapter knows which engine runs."""

    name: str

    def version(self) -> EngineVersion: ...

    def check_available(self) -> Availability: ...

    def run(self, request: RunRequest, *, timeout_s: float, cancel: CancelToken | None = None,
            progress: ProgressCallback | None = None) -> RunResult: ...
