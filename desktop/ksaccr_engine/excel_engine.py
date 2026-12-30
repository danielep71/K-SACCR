"""The Excel/VBA engine of the desktop application (#696, docs/desktop/ARCHITECTURE.md section 4).

It runs a copy of the certified workbook in a dedicated, invisible Excel instance, through the
workbook's silent entry points, and reads the results back by the header names of the output
sheets. It never opens or changes the user's own workbook or any other workbook, and it never
changes a security setting: the macros run only when the Trust Center allows them, or, when the user
chose ``SESSION_LOW`` explicitly, in that one Excel session.

Everything that touches COM sits behind ``ExcelHost``, so the whole flow is tested without Excel
(tools/test_desktop_engine.py); ``excel_com.ComExcelFactory`` is the real host.
"""
from __future__ import annotations

import csv
import datetime as dt
import hashlib
import json
import math
import os
import shutil
import threading
import uuid
from pathlib import Path
from typing import Any, Callable, Mapping, Protocol, Sequence

from . import workbook_views as views
from .contract import (
    CONTRACT_VERSION,
    ENGINE_FAILED,
    ENGINE_TIMEOUT,
    ENGINE_UNAVAILABLE,
    HISTORY_KINDS,
    INPUT_KINDS,
    INPUT_REJECTED,
    RUN_CANCELLED,
    RUN_STOPPED,
    STATUS_OK,
    STEPS,
    Availability,
    CancelToken,
    EngineError,
    EngineVersion,
    FxRate,
    ProgressCallback,
    RunProgress,
    RunRequest,
    RunResult,
    SupervisoryFactor,
)

ENGINE_NAME = "excel-vba"

MACRO_TRUST_CENTER = "TRUST_CENTER"   # follow the Trust Center: the default, no bypass
MACRO_SESSION_LOW = "SESSION_LOW"     # explicit opt-in: macros on in this Excel session only
MACRO_MODES = (MACRO_TRUST_CENTER, MACRO_SESSION_LOW)

# The parameter codes of the workbook's Params sheet (CORE_Config PRM_*); a drift test keeps them equal.
PARAMETER_CODES = (
    "AsOfDate", "ReportingCcy", "Alpha", "MultiplierFloor", "BusinessDaysPerYear", "MinMaturityBD",
    "SDFloorBD", "MPORFloorBilateral", "MPORFloorCleared", "MPORFloorLarge", "BasisFactor",
    "VolatilityFactor", "IRCorrBucket12", "IRCorrBucket23", "IRCorrBucket13", "IRBucketOffset", "Regime",
    "LambdaThresholdIR", "LambdaThresholdCO", "DaycountConvention", "YearConvention", "Calendar",
    "WeekendMask", "LimitEarlyWarning", "LimitBreach", "LimitEscalation")

# The silent entry points the adapter calls (M_Main), and the names that locate the workbook's tables.
MACRO_PROBE = "M_Main.ResultsStatus"
MACRO_IMPORT = "M_Main.ImportCsv_Silent"
MACRO_IMPORT_BANK = "M_Main.ImportBankCsv_Silent"
MACRO_VALIDATE = "M_Main.ValidateStaging_Silent"
MACRO_COMMIT = "M_Main.CommitStaging_Silent"
MACRO_RUN = "M_Main.RunSACCR_Silent"
MACRO_EVIDENCE = "M_Main.ExportEvidence_Silent"
MACRO_REBASE_FX = "M_Main.RebaseFxTable_Silent"
# The recorded runs (#832, #1011): loaded before the run, so that the report views compare with them, and the
# run's own records read after it, as Record run would write them (#1014).
MACRO_IMPORT_HISTORY = {"RunHistory": "M_Main.ImportRunHistory_Silent",
                        "ResultsHistory": "M_Main.ImportResultsHistory_Silent"}
MACRO_EXPORT_HISTORY = {"RunHistory": "M_Main.ExportRunHistory_Silent",
                        "ResultsHistory": "M_Main.ExportResultsHistory_Silent"}
MACRO_RECORD = "M_Main.RecordRun_Silent"
HISTORY_TABLES = {"RunHistory": "run_history", "ResultsHistory": "results_history"}
STAGED_KINDS = ("NettingSets", "Trades")          # loaded to a staging sheet, then validated and committed
DIRECT_KINDS = ("Counterparties", "BankNettingSets", "BankTrades")   # loaded straight to their sheet
REQUIRED_NAMES = ("Params_Code", "Params_Value", "FX_Table", "Holiday_Table", "SF_Table")
FX_TABLE, HOLIDAY_TABLE, SF_TABLE = "FX_Table", "Holiday_Table", "SF_Table"
HOLIDAY_ROWS = 100       # Holiday_Table holds 100 dates below its header
FX_ROWS = 200            # the most currencies read from FX_Table
# The supervisory-factor table (#1003): from its header SF_Key, the key in the first column and the three values in
# the fourth to sixth (factor, correlation, option volatility), down to the first blank key, as
# CORE_Engine.LoadSFTable reads it. The ranges are the ones it accepts: a value outside them would stop the run.
SF_ROWS = 100            # the most factor rows read below the header
SF_VALUE_COLUMN = 3      # the factor; the correlation and the option volatility follow
SF_RANGES = (("factor", 0.0, 1.0), ("correlation", 0.0, 1.0), ("option_volatility", 0.0, 5.0))

# The output sheets read back: (table, sheet, first header). Columns are read by their header names.
OUTPUT_TABLES = (
    ("netting_sets", "Results", "NettingSetID"),
    ("hedging_sets", "HedgingSets", "NettingSetID"),
    ("buckets", "Buckets", "NettingSetID"),
    ("trades", "TradeCalc", "TradeID"),
    ("checks", "Checks", "Severity"),
)
REQUIRED_HEADERS = {
    "Results": ("NettingSetID", "RC", "PFE", "EAD", "Status"),
    "HedgingSets": ("NettingSetID", "Asset class", "Hedging set"),
    "Buckets": ("NettingSetID", "Asset class", "Hedging set"),
    "TradeCalc": ("TradeID", "NettingSetID", "Status"),
    "Checks": ("Severity", "Code", "Message"),
}
# The parameter list of the Params sheet, read back after the run as the parameter set it used (#698): from its
# header cell Params_Code, four columns (Code, Description, Value, Reference), down to the first row without a
# code. The sheet holds other tables below it, so the list is read as a block, not as the sheet's used range.
PARAMS_HEADER = "Params_Code"
PARAMS_COLUMNS = 4
PARAMS_ROWS = 60         # the most parameter rows read below the header
PARAMS_REQUIRED = ("Code", "Value")
# The parameters whose value is a date: Value2 gives its serial number, the record keeps it as ISO text.
DATE_PARAMETERS = ("AsOfDate",)
TOTAL_LABELS = ("TOTAL", "TOTAL CRR", "TOTAL BCBS")

_EXCEL_EPOCH = dt.date(1899, 12, 30)


class HostError(Exception):
    """A failure of the Excel host. ``kind`` is ``macros-disabled``, ``killed`` or ``other``."""

    def __init__(self, kind: str, message: str) -> None:
        super().__init__(message)
        self.kind = kind


class ExcelHost(Protocol):
    """One dedicated Excel instance. The real one is excel_com.ComExcelHost."""

    def start(self, macro_security: str) -> None: ...

    @property
    def pid(self) -> int | None: ...

    def version_text(self) -> str: ...

    def open_workbook(self, path: Path) -> None: ...

    def run_auto_open(self) -> None:
        """Run the workbook's Auto_Open, as Excel does for a user: it protects the sheets for the user
        interface only, so that the macros may write them. Opening through automation does not run it."""
        ...

    def run_macro(self, name: str, *args: Any) -> str: ...

    def has_name(self, name: str) -> bool: ...

    def set_name_value(self, name: str, value: Any) -> None: ...

    def set_events(self, enabled: bool) -> None:
        """Turn the workbook's event handlers on or off (``Application.EnableEvents``)."""
        ...

    def read_block(self, name: str, row_offset: int, rows: int, columns: int) -> list[list[Any]]:
        """Cells of a named range, counted from its top-left (header) cell: offset 1 is the first data row."""
        ...

    def write_block(self, name: str, row_offset: int, column_offset: int, rows: Sequence[Sequence[Any]]) -> None: ...

    def read_table(self, sheet: str, first_header: str) -> tuple[list[str], list[list[Any]]]: ...

    def read_range(self, sheet: str, address: str) -> list[list[Any]]:
        """The values of an area of a sheet (``C4:D6``), row by row, as Value2 gives them (#1014)."""
        ...

    def close(self) -> None: ...


class ExcelHostFactory(Protocol):
    def availability(self) -> Availability: ...

    def create(self) -> ExcelHost: ...


class ProcessTools(Protocol):
    """What the adapter needs from the operating system to leave no Excel behind."""

    def alive(self, pid: int) -> bool: ...

    def is_excel(self, pid: int) -> bool: ...

    def wait_exit(self, pid: int, timeout_s: float) -> bool: ...

    def created(self, pid: int) -> float | None:
        """When the process started, in seconds since the epoch; ``None`` when it cannot be read."""
        ...

    def kill(self, pid: int) -> None: ...


class PidRegistry:
    """The Excel processes this application started, recorded so that a crash does not strand them.

    Each entry keeps the process's creation time. Only a recorded process that still runs, is still an
    Excel and has the same creation time is ended, so a process id that the system reused after a crash or
    a restart, even by another Excel of the user, is never touched. An entry without a creation time is
    forgotten, never ended.

    Each entry also names the application process that started the Excel, with its creation time. While
    that application still runs, its Excel is not stale: it is kept, and never ended, so that a second
    instance of the application, or a second engine of the same one, never stops a run in progress.
    """

    # Two readings of the same creation time agree to the tick; this leaves room for rounding only.
    SAME_START_S = 0.01

    def __init__(self, path: Path, tools: ProcessTools) -> None:
        self._path = path
        self._tools = tools

    def _read(self) -> dict[str, Any]:
        try:
            data = json.loads(self._path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}
        return {str(k): v for k, v in data.items()} if isinstance(data, dict) else {}

    def _write(self, data: Mapping[str, Any]) -> None:
        self._path.parent.mkdir(parents=True, exist_ok=True)
        temporary = self._path.with_suffix(".tmp")
        temporary.write_text(json.dumps(dict(data), indent=2) + "\n", encoding="utf-8")
        temporary.replace(self._path)

    def add(self, pid: int) -> None:
        data = self._read()
        owner = os.getpid()
        data[str(pid)] = {"recorded": dt.datetime.now().isoformat(timespec="seconds"),
                          "created": self._tools.created(pid),
                          "owner": owner, "owner_created": self._tools.created(owner)}
        self._write(data)

    def remove(self, pid: int) -> None:
        data = self._read()
        if data.pop(str(pid), None) is not None:
            self._write(data)

    def clean_stale(self) -> list[int]:
        """End the recorded Excel processes still running, and forget the others. Returns those ended."""
        ended: list[int] = []
        remaining: dict[str, Any] = {}
        for key, entry in self._read().items():
            try:
                pid = int(key)
            except ValueError:
                continue
            if self._owner_alive(entry):
                remaining[key] = entry
            elif self._same_process(pid, entry):
                try:
                    self._tools.kill(pid)
                    ended.append(pid)
                except OSError:
                    remaining[key] = entry
        self._write(remaining)
        return ended

    def _owner_alive(self, entry: Any) -> bool:
        """Whether the application that started the Excel still runs: then the Excel is in use, not stale.

        The owner counts as running when its process id is alive and its creation time, where both readings
        exist, is the one recorded; an entry with no owner (an older format) has none.
        """
        owner = entry.get("owner") if isinstance(entry, dict) else None
        if not isinstance(owner, int) or isinstance(owner, bool) or not self._tools.alive(owner):
            return False
        recorded = entry.get("owner_created")
        started = self._tools.created(owner)
        if not isinstance(recorded, (int, float)) or started is None:
            return True     # alive, and no creation time to tell a reused id: keep the Excel, on the safe side
        return abs(started - recorded) <= self.SAME_START_S

    def _same_process(self, pid: int, entry: Any) -> bool:
        """Whether ``pid`` is still the Excel that was recorded: running, an Excel, started when it was."""
        recorded = entry.get("created") if isinstance(entry, dict) else None
        if not isinstance(recorded, (int, float)) or not (self._tools.alive(pid) and self._tools.is_excel(pid)):
            return False
        started = self._tools.created(pid)
        return started is not None and abs(started - recorded) <= self.SAME_START_S


def parse_result_line(line: str) -> dict[str, str]:
    """Split a result line of the silent entry points, ``RESULT=OK; key=value; ...``, into a dict."""
    fields: dict[str, str] = {}
    for part in str(line).split("; "):
        key, separator, value = part.partition("=")
        if separator:
            fields[key.strip()] = value.strip()
    return fields


def _history_key(row: Mapping[str, Any]) -> tuple[str, str]:
    """The key of a recorded run: its reference date and regime, as the contract compares them."""
    return str(row.get("reference_date", "")).strip(), str(row.get("regime", "")).strip().upper()


def read_contract_csv(path: Path) -> list[dict[str, str]]:
    """The records of a file of the CSV contract as the workbook writes it (UTF-8, ``;``), by its header."""
    with path.open(encoding="utf-8-sig", newline="") as handle:
        return [dict(row) for row in csv.DictReader(handle, delimiter=";")]


def _serial(value: dt.date) -> float:
    return float((value - _EXCEL_EPOCH).days)


def _cell_value(value: Any) -> Any:
    """A Python value as Excel takes it: a date as its serial number, a bool and a number as they are."""
    if isinstance(value, dt.datetime):
        return _serial(value.date()) + (value - dt.datetime.combine(value.date(), dt.time())).total_seconds() / 86400
    if isinstance(value, dt.date):
        return _serial(value)
    return value


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


class ExcelVBAEngine:
    """The Engine of the Excel/VBA workbook (docs/desktop/ARCHITECTURE.md section 3)."""

    name = ENGINE_NAME

    def __init__(self, workbook: Path, work_dir: Path, factory: ExcelHostFactory, tools: ProcessTools, *,
                 macro_security: str = MACRO_TRUST_CENTER, evidence_dir: Path | None = None,
                 keep_run_folder: bool = False, exit_wait_s: float = 30.0,
                 clock: Callable[[], dt.datetime] = dt.datetime.now) -> None:
        if macro_security not in MACRO_MODES:
            raise ValueError(f"macro_security must be one of {MACRO_MODES}")
        self._workbook = Path(workbook)
        self._work_dir = Path(work_dir)
        self._factory = factory
        self._tools = tools
        self._macro_security = macro_security
        self._evidence_dir = Path(evidence_dir) if evidence_dir else None
        self._keep = keep_run_folder
        self._exit_wait_s = exit_wait_s
        self._clock = clock
        self._registry = PidRegistry(self._work_dir / "excel-processes.json", tools)

    # -- the contract -------------------------------------------------------------------------
    def version(self) -> EngineVersion:
        if self._workbook.suffix.lower() != ".xlsm" or not self._workbook.is_file():
            return EngineVersion(ENGINE_NAME, "workbook not found")
        return EngineVersion(ENGINE_NAME, f"{self._workbook.name} sha256:{_sha256(self._workbook)[:16]}")

    def check_available(self) -> Availability:
        if not self._workbook.is_file():
            return Availability(False, f"The engine workbook was not found: {self._workbook}")
        if self._workbook.suffix.lower() != ".xlsm":
            return Availability(False, "The engine workbook must be a macro-enabled .xlsm file.")
        return self._factory.availability()

    def clean_stale_processes(self) -> list[int]:
        """Call at application start: end Excel processes a previous session left running."""
        return self._registry.clean_stale()

    def run(self, request: RunRequest, *, timeout_s: float, cancel: CancelToken | None = None,
            progress: ProgressCallback | None = None) -> RunResult:
        started = self._clock()

        def report(step: str) -> None:
            if progress is not None:
                progress(RunProgress(STEPS.index(step) + 1, len(STEPS), step))

        report("Preparing the run")
        self._validate(request)
        available = self.check_available()
        if not available.available:
            raise EngineError(ENGINE_UNAVAILABLE, available.reason)
        if cancel is not None and cancel.cancelled:
            raise EngineError(RUN_CANCELLED, "The run was cancelled before it started.")
        run_dir = self._work_dir / "runs" / f"{request.run_id}-{uuid.uuid4().hex[:8]}"
        run_dir.mkdir(parents=True)
        host: ExcelHost | None = None
        timed_out = threading.Event()
        stopped = threading.Event()
        timer: threading.Timer | None = None
        on_cancel: Callable[[], None] | None = None
        try:
            workbook = run_dir / "engine" / self._workbook.name
            workbook.parent.mkdir()
            shutil.copy2(self._workbook, workbook)
            inputs = self._copy_inputs(request, run_dir)
            history = self._copy_history(request, run_dir)
            report("Starting the engine")
            host = self._factory.create()
            host.start(self._macro_security)
            if host.pid is not None:
                self._registry.add(host.pid)
            timer = threading.Timer(timeout_s, self._on_timeout, args=(host, timed_out))
            timer.daemon = True
            timer.start()
            if cancel is not None:
                on_cancel = self._cancel_action(host, stopped)
                cancel.subscribe(on_cancel)
            report("Opening the engine workbook")
            host.open_workbook(workbook)
            self._probe(host)
            host.run_auto_open()
            # The settings come first: the staging checks read them (the reporting currency, the FX table).
            report("Applying the settings")
            self._apply_settings(host, request)
            report("Loading the inputs")
            self._load_inputs(host, inputs)
            self._load_history(host, history)
            report("Calculating")
            line = host.run_macro(MACRO_RUN)
            summary = parse_result_line(line)
            report("Reading the results")
            tables = self._read_tables(host)
            if summary.get("RESULT") != STATUS_OK:
                raise EngineError(RUN_STOPPED, "The engine stopped: the inputs could not be loaded.",
                                  self._first_findings(tables))
            evidence = self._export_evidence(host, request, run_dir)
            summary["record"], records = self._read_records(host, run_dir)
            tables.update(records)
            summary["macro_security"] = self._macro_security
            return RunResult(
                run_id=request.run_id, engine=EngineVersion(ENGINE_NAME, self.version().version,
                                                            host.version_text()),
                status=STATUS_OK, summary=summary, tables=self._split_totals(tables), evidence=evidence,
                started=started, finished=self._clock(), contract_version=CONTRACT_VERSION)
        except EngineError:
            if stopped.is_set():
                raise EngineError(RUN_CANCELLED, "The run was cancelled.") from None
            if timed_out.is_set():
                raise EngineError(ENGINE_TIMEOUT, f"The run exceeded {timeout_s:g} s and was stopped.") from None
            raise
        except HostError as exc:
            raise self._translate(exc, timed_out, timeout_s, stopped) from None
        except OSError as exc:
            raise EngineError(ENGINE_FAILED, "A file of the run could not be written or read.", str(exc)) from exc
        except Exception as exc:    # COM raises many kinds of error; none may escape unclassified
            raise self._translate(HostError("other", str(exc)), timed_out, timeout_s, stopped) from exc
        finally:
            self._finish_run(host, run_dir, timer, cancel, on_cancel, report)

    def _finish_run(self, host: ExcelHost | None, run_dir: Path, timer: threading.Timer | None,
                    cancel: CancelToken | None, on_cancel: Callable[[], None] | None,
                    report: Callable[[str], None]) -> None:
        """The cleanup of every run, whatever its outcome: stop the timer, close Excel, remove the run folder."""
        if timer is not None:
            timer.cancel()
        if cancel is not None and on_cancel is not None:
            cancel.unsubscribe(on_cancel)
        try:
            report("Closing the engine")
        except Exception:    # a caller's progress callback never stops the cleanup
            pass
        self._close(host)
        if not self._keep:
            shutil.rmtree(run_dir, ignore_errors=True)

    # -- steps --------------------------------------------------------------------------------
    def _validate(self, request: RunRequest) -> None:
        if request.contract_version != CONTRACT_VERSION:
            raise EngineError(INPUT_REJECTED, f"Contract version {request.contract_version} is not supported.")
        if not request.run_id or any(ch in request.run_id for ch in '\\/:*?"<>|'):
            raise EngineError(INPUT_REJECTED, "The run identifier is empty or not usable in a file name.")
        self._validate_files(request.inputs, INPUT_KINDS, "input")
        self._validate_files(request.history, HISTORY_KINDS, "history")
        for kind in ("NettingSets", "Trades"):
            if kind not in request.inputs:
                raise EngineError(INPUT_REJECTED, f"The {kind} file is required.")
        for group, values in (("settings", request.settings), ("parameter_overrides", request.parameter_overrides)):
            for code in values:
                if code not in PARAMETER_CODES:
                    raise EngineError(INPUT_REJECTED, f"{code!r} in {group} is not a parameter code of the workbook.")
        if request.holidays is not None and len(request.holidays) > HOLIDAY_ROWS:
            raise EngineError(INPUT_REJECTED, f"At most {HOLIDAY_ROWS} holidays fit the workbook's table.")
        if request.fx_rates is not None:
            self._validate_fx(request.fx_rates)
        if request.factors is not None:
            self._validate_factors(request.factors)

    @staticmethod
    def _validate_files(files: Mapping[str, Path], kinds: Sequence[str], label: str) -> None:
        # Each file of a kind the workbook knows, and present.
        for kind, path in files.items():
            if kind not in kinds:
                raise EngineError(INPUT_REJECTED, f"Unknown {label} kind {kind!r}.")
            if not Path(path).is_file():
                raise EngineError(INPUT_REJECTED, f"The {kind} file was not found.", str(path))

    @staticmethod
    def _validate_fx(rates: Sequence[FxRate]) -> None:
        # Refused before Excel starts: a code that is not three letters, a code given twice, a rate that is not a
        # number greater than zero.
        seen: set[str] = set()
        for rate in rates:
            code = str(rate.currency or "").strip().upper()
            if not (len(code) == 3 and code.isascii() and code.isalpha()):
                raise EngineError(INPUT_REJECTED, f"The currency {code!r} is not a three-letter code.")
            if code in seen:
                raise EngineError(INPUT_REJECTED, f"The currency {code} is given twice.")
            seen.add(code)
            if isinstance(rate.rate, bool) or not isinstance(rate.rate, (int, float)) \
                    or not math.isfinite(rate.rate) or not rate.rate > 0:
                raise EngineError(INPUT_REJECTED, f"The rate of {code} must be greater than zero.")

    @staticmethod
    def _validate_factors(factors: Sequence[SupervisoryFactor]) -> None:
        # Refused before Excel starts: a key named twice, or a value the workbook would stop the run on.
        seen: set[str] = set()
        for row in factors:
            key = str(row.key or "").strip().upper()
            if not key:
                raise EngineError(INPUT_REJECTED, "A supervisory-factor row has no key.")
            if key in seen:
                raise EngineError(INPUT_REJECTED, f"The supervisory-factor key {key} is given twice.")
            seen.add(key)
            for name, low, high in SF_RANGES:
                value = getattr(row, name)
                if value is None:
                    continue
                if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value) \
                        or not low <= value <= high:
                    raise EngineError(INPUT_REJECTED, f"The {name.replace('_', ' ')} of {key} must be a number from "
                                      f"{low:g} to {high:g}; {value!r} was given.")

    def _copy_inputs(self, request: RunRequest, run_dir: Path) -> dict[str, Path]:
        folder = run_dir / "inputs"
        folder.mkdir()
        copies: dict[str, Path] = {}
        for kind, path in request.inputs.items():
            target = folder / f"{kind}.csv"
            shutil.copy2(path, target)
            copies[kind] = target
        return copies

    @staticmethod
    def _copy_history(request: RunRequest, run_dir: Path) -> dict[str, Path]:
        folder = run_dir / "history"
        folder.mkdir()
        copies: dict[str, Path] = {}
        for kind, path in request.history.items():
            copies[kind] = folder / f"{kind}.csv"
            shutil.copy2(path, copies[kind])
        return copies

    def _load_history(self, host: ExcelHost, history: Mapping[str, Path]) -> None:
        """Load the recorded runs into the engine's copy, replacing those it holds (a file holds one record at
        least: the workbook refuses an empty one)."""
        for kind in HISTORY_KINDS:
            if kind in history:
                self._expect(host.run_macro(MACRO_IMPORT_HISTORY[kind], str(history[kind]), True), "LOADED",
                             f"The {kind} file was not accepted.")

    def _read_records(self, host: ExcelHost, run_dir: Path) -> tuple[str, dict[str, list[dict[str, Any]]]]:
        """The records the workbook's Record run writes for this run, read after the views so that they do not
        change them: the recorded runs are written out before and after the record, and the RunHistory rows that
        are new or changed (their ``recorded_at`` always is) name the reference dates and regimes the record
        wrote. Every row of those keys, in both files, is the run's: a run recorded again with the same inputs
        writes detail rows equal to the earlier ones, which are the run's all the same. Returns the record's
        result line (``RECORDED`` or ``REFUSED`` with the reason) and the rows by table, keyed by the fields of
        the CSV contract's files."""
        folder = run_dir / "records"
        folder.mkdir()
        before = {kind: self._export_history(host, kind, folder / f"{kind}-before.csv") for kind in HISTORY_KINDS}
        line = host.run_macro(MACRO_RECORD, True)
        if parse_result_line(line).get("RESULT") != "RECORDED":
            return str(line), {}
        after = {kind: self._export_history(host, kind, folder / f"{kind}-after.csv") for kind in HISTORY_KINDS}
        earlier = {tuple(row.items()) for row in before["RunHistory"]}
        recorded = {_history_key(row) for row in after["RunHistory"] if tuple(row.items()) not in earlier}
        if not recorded:
            # A record within the same second as the earlier one: the line names the date it wrote
            date = parse_result_line(line).get("date", "")
            recorded = {_history_key(row) for row in after["RunHistory"] if row.get("reference_date") == date}
        tables = {HISTORY_TABLES[kind]: [row for row in after[kind] if _history_key(row) in recorded]
                  for kind in HISTORY_KINDS}
        return str(line), tables

    @staticmethod
    def _export_history(host: ExcelHost, kind: str, path: Path) -> list[dict[str, str]]:
        """The rows of a history sheet as its file of the CSV contract holds them; none when it is empty."""
        line = host.run_macro(MACRO_EXPORT_HISTORY[kind], str(path))
        if parse_result_line(line).get("RESULT") != "OK" or not path.is_file():
            return []
        return read_contract_csv(path)

    def _probe(self, host: ExcelHost) -> None:
        for name in REQUIRED_NAMES:
            if not host.has_name(name):
                raise EngineError(ENGINE_UNAVAILABLE, "The workbook is not a K-SACCR engine workbook.",
                                  f"the name {name} is missing")
        host.run_macro(MACRO_PROBE)    # raises HostError('macros-disabled') when macros cannot run

    def _load_inputs(self, host: ExcelHost, inputs: Mapping[str, Path]) -> None:
        for kind in DIRECT_KINDS:
            if kind in inputs:
                self._expect(host.run_macro(MACRO_IMPORT_BANK, kind, str(inputs[kind]), True), "LOADED",
                             f"The {kind} file was not accepted.")
        for kind in STAGED_KINDS:
            self._expect(host.run_macro(MACRO_IMPORT, kind, str(inputs[kind]), True), "LOADED",
                         f"The {kind} file was not accepted.")
        self._expect(host.run_macro(MACRO_VALIDATE), "VALID", "The inputs are not valid.")
        self._expect(host.run_macro(MACRO_COMMIT), "COMMITTED", "The inputs could not be committed.")

    @staticmethod
    def _expect(line: str, wanted: str, message: str, code: str = INPUT_REJECTED) -> None:
        fields = parse_result_line(line)
        if fields.get("RESULT") != wanted:
            raise EngineError(code, message, str(line))

    def _apply_settings(self, host: ExcelHost, request: RunRequest) -> None:
        # The workbook's events are off while the settings are written: a new reporting currency would
        # otherwise ask, in a message box nobody sees, whether to rebase the FX table, and the invisible
        # Excel would wait for an answer until the timeout. A request with its own rates brings them for the new
        # currency; without them, the workbook's table is rebased on it silently afterwards, as the question
        # would have offered.
        host.set_events(False)
        try:
            for values in (request.settings, request.parameter_overrides):
                for code, value in values.items():
                    host.set_name_value(code, _cell_value(value))
            if request.fx_rates is not None:
                self._write_fx(host, request.fx_rates)
            if request.factors is not None:
                self._write_factors(host, request.factors)
            if request.holidays is not None:
                rows = [[_cell_value(day), None] for day in sorted(set(request.holidays))]
                rows += [[None, None] for _ in range(HOLIDAY_ROWS - len(rows))]
                host.write_block(HOLIDAY_TABLE, 1, 0, rows)
        finally:
            host.set_events(True)
        currency = request.settings.get("ReportingCcy")
        if currency is not None and request.fx_rates is None:
            self._rebase_fx(host, str(currency))

    @staticmethod
    def _rebase_fx(host: ExcelHost, currency: str) -> None:
        # The workbook's own FX table is expressed per unit of its reporting currency; a new one makes it
        # wrong, and the run would stop on the rate of the new currency, which must be 1.
        line = host.run_macro(MACRO_REBASE_FX, currency.strip().upper())
        fields = parse_result_line(line)
        if fields.get("RESULT") not in ("REBASED", "UNCHANGED"):
            raise EngineError(INPUT_REJECTED, f"The FX table could not be rebased on {currency.strip().upper()}: "
                              f"{fields.get('reason', 'no reason given')}.", str(line))

    @staticmethod
    def _write_fx(host: ExcelHost, rates: Sequence[FxRate]) -> None:
        # The FX table keeps its currencies and its layout: a rate is written beside its code, and a currency the
        # table does not hold is added below its last row (code, description, rate), as a user adds one on Params,
        # within the FX_ROWS rows the engine reads (#1003); beyond them it is refused, never written where the
        # engine would not see it.
        block = host.read_block(FX_TABLE, 1, FX_ROWS, 3)
        count = 0
        while count < len(block) and block[count] and str(block[count][0] or "").strip():
            count += 1
        by_code = {str(block[i][0]).strip().upper(): i for i in range(count)}
        values = [[block[i][2]] for i in range(count)]
        added: list[list[Any]] = []
        for rate in rates:
            code = rate.currency.strip().upper()
            if code in by_code:
                values[by_code[code]][0] = rate.rate
                continue
            if count + len(added) >= FX_ROWS:
                raise EngineError(INPUT_REJECTED, f"The currency {code} cannot be added: the workbook's FX table "
                                  f"holds at most {FX_ROWS} currencies.")
            by_code[code] = -1
            added.append([code, rate.description.strip() or None, rate.rate])
        if values:
            host.write_block(FX_TABLE, 1, 2, values)
        if added:
            host.write_block(FX_TABLE, 1 + count, 0, added)

    @staticmethod
    def _write_factors(host: ExcelHost, factors: Sequence[SupervisoryFactor]) -> None:
        # The table keeps its rows and its layout: the three values are written beside their key, on every row of
        # the key (the workbook accepts a key listed twice only with the same values), a value of None leaves its
        # cell as it is, and a key the table does not hold is refused rather than added.
        block = host.read_block(SF_TABLE, 1, SF_ROWS, SF_VALUE_COLUMN + len(SF_RANGES))
        count = 0
        while count < len(block) and block[count] and str(block[count][0] or "").strip():
            count += 1
        by_key: dict[str, list[int]] = {}
        for index in range(count):
            by_key.setdefault(str(block[index][0]).strip().upper(), []).append(index)
        values = [list(block[index][SF_VALUE_COLUMN:SF_VALUE_COLUMN + len(SF_RANGES)]) for index in range(count)]
        for row in factors:
            key = row.key.strip().upper()
            if key not in by_key:
                raise EngineError(INPUT_REJECTED, f"The supervisory-factor key {key} is not in the workbook's "
                                  "factor table.")
            for column, (name, _low, _high) in enumerate(SF_RANGES):
                value = getattr(row, name)
                if value is not None:
                    for index in by_key[key]:
                        values[index][column] = float(value)
        if values:
            host.write_block(SF_TABLE, 1, SF_VALUE_COLUMN, values)

    def _read_tables(self, host: ExcelHost) -> dict[str, list[dict[str, Any]]]:
        tables: dict[str, list[dict[str, Any]]] = {}
        for table, sheet, first in OUTPUT_TABLES:
            headers, rows = host.read_table(sheet, first)
            missing = [h for h in REQUIRED_HEADERS[sheet] if h not in headers]
            if missing:
                raise EngineError(ENGINE_FAILED, f"The sheet {sheet} of the workbook lacks the column(s) "
                                  f"{', '.join(missing)}: the workbook does not match this adapter.")
            tables[table] = [dict(zip(headers, row)) for row in rows]
        tables["parameters"] = self._read_parameters(host)
        tables.update(self._read_views(host))
        return tables

    @staticmethod
    def _read_views(host: ExcelHost) -> dict[str, list[dict[str, Any]]]:
        """The parts of the workbook the window shows besides the result tables (workbook_views, #1014): the
        Reports views, Limits, the reconciliation, the COREP templates and Basel_vs_CRR, as the run left them.
        A part the workbook cannot give (a sheet an older workbook lacks) is left out, and its page says so;
        a closed or killed Excel still ends the run."""
        tables: dict[str, list[dict[str, Any]]] = {}
        for part in views.ALL_PARTS:
            try:
                if part.kind == views.KIND_FOUND:
                    headers, rows = host.read_table(part.sheet, part.first_header)
                    if not headers:
                        continue
                    tables[part.key] = views.read_found(part, headers, rows)
                else:
                    tables[part.key] = views.read_grid(part, host.read_range(part.sheet, part.address))
            except HostError as exc:
                if exc.kind != "other":
                    raise
        return tables

    @staticmethod
    def _read_parameters(host: ExcelHost) -> list[dict[str, Any]]:
        """The parameter list of the Params sheet as the run left it, keyed by its headers; a date parameter's
        serial number becomes its ISO date. Nothing is interpreted: the values are the workbook's."""
        block = host.read_block(PARAMS_HEADER, 0, PARAMS_ROWS + 1, PARAMS_COLUMNS)
        headers = [str(cell).strip() if cell is not None else "" for cell in (block[0] if block else [])]
        missing = [h for h in PARAMS_REQUIRED if h not in headers]
        if missing:
            raise EngineError(ENGINE_FAILED, f"The parameter list of the workbook lacks the column(s) "
                              f"{', '.join(missing)}: the workbook does not match this adapter.")
        rows = []
        for line in block[1:]:
            row = {header: value for header, value in zip(headers, line) if header}
            if str(row.get("Code") or "").strip() == "":
                break
            value = row.get("Value")
            if str(row["Code"]).strip() in DATE_PARAMETERS and isinstance(value, (int, float)) \
                    and not isinstance(value, bool):
                row["Value"] = (_EXCEL_EPOCH + dt.timedelta(days=int(value))).isoformat()
            rows.append(row)
        return rows

    @staticmethod
    def _split_totals(tables: dict[str, list[dict[str, Any]]]) -> dict[str, list[dict[str, Any]]]:
        rows = tables["netting_sets"]
        tables["totals"] = [r for r in rows if str(r.get("NettingSetID", "")).strip() in TOTAL_LABELS]
        tables["netting_sets"] = [r for r in rows if str(r.get("NettingSetID", "")).strip() not in TOTAL_LABELS]
        return tables

    @staticmethod
    def _first_findings(tables: Mapping[str, list[dict[str, Any]]], limit: int = 5) -> str:
        lines = [f"{r.get('Severity')} {r.get('Code')}: {r.get('Message')}" for r in tables.get("checks", [])]
        return "\n".join(lines[:limit])

    def _export_evidence(self, host: ExcelHost, request: RunRequest, run_dir: Path) -> Path | None:
        if self._evidence_dir is None:
            return None
        self._evidence_dir.mkdir(parents=True, exist_ok=True)
        inside = run_dir / "evidence.csv"
        self._expect(host.run_macro(MACRO_EVIDENCE, str(inside)), "OK", "The evidence could not be written.",
                     ENGINE_FAILED)
        target = self._evidence_dir / f"{request.run_id}-evidence.csv"
        shutil.copy2(inside, target)
        return target

    # -- failure and cleanup --------------------------------------------------------------------
    def _on_timeout(self, host: ExcelHost, flag: threading.Event) -> None:
        flag.set()
        if host.pid is not None:
            try:
                self._tools.kill(host.pid)
            except OSError:
                pass

    def _cancel_action(self, host: ExcelHost, flag: threading.Event) -> Callable[[], None]:
        """What a cancel does: note it, then end this run's Excel (the call that blocks fails)."""
        def act() -> None:
            flag.set()
            if host.pid is not None:
                try:
                    self._tools.kill(host.pid)
                except OSError:
                    pass
        return act

    @staticmethod
    def _translate(exc: HostError, timed_out: threading.Event, timeout_s: float,
                   stopped: threading.Event | None = None) -> EngineError:
        if stopped is not None and stopped.is_set():
            return EngineError(RUN_CANCELLED, "The run was cancelled.", str(exc))
        if timed_out.is_set():
            return EngineError(ENGINE_TIMEOUT, f"The run exceeded {timeout_s:g} s and was stopped.", str(exc))
        if exc.kind == "macros-disabled":
            return EngineError(
                ENGINE_UNAVAILABLE,
                "Excel did not run the workbook's macros (Excel may call this a warning about Excel 4.0 "
                "or XLM macros: it means the same, that macros are disabled). Put the engine workbook in "
                "a trusted location of Excel, or let your administrator allow its macros; the application "
                "does not change security settings.", str(exc))
        return EngineError(ENGINE_FAILED, "Excel stopped the run with an error.", str(exc))

    def _end_quietly(self, pid: int) -> None:
        try:
            self._tools.kill(pid)
        except OSError:
            pass

    def _close(self, host: ExcelHost | None) -> None:
        """Close the copy without saving, quit Excel and check that its process has ended."""
        if host is None:
            return
        pid = host.pid
        # A close that blocks in COM (an Excel that stopped answering) is bounded too: the watchdog ends this
        # run's process after the exit wait, and the blocked call then fails.
        watchdog: threading.Timer | None = None
        if pid is not None:
            watchdog = threading.Timer(self._exit_wait_s, self._end_quietly, args=(pid,))
            watchdog.daemon = True
            watchdog.start()
        try:
            host.close()
        except Exception:    # nothing may stop the cleanup below
            pass
        finally:
            if watchdog is not None:
                watchdog.cancel()
        if pid is None:
            return
        if not self._tools.wait_exit(pid, self._exit_wait_s):
            try:
                self._tools.kill(pid)
            except OSError:
                return
            self._tools.wait_exit(pid, 5.0)
        if not self._tools.alive(pid):
            self._registry.remove(pid)
