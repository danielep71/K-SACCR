"""Start, follow and cancel a run, and keep what it was (#698).

The engine call blocks, so ``RunService`` runs it on a worker thread and reports through one callback.
The callback is called on the worker thread: a screen forwards it to its own thread (a Qt signal). One run
at a time: the engine drives one Excel, so a second ``start`` raises ``RunBusy``.

The record of a run states what the run was, so that a result can be traced: the engine and its version,
the settings, the fingerprint of every input file and the checks. It holds no portfolio values apart from
the engine's own tables, which are kept in the result.
"""
from __future__ import annotations

import dataclasses
import datetime as dt
import hashlib
import shutil
import tempfile
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Mapping

from ksaccr_engine.contract import (
    ENGINE_FAILED,
    RUN_CANCELLED,
    CancelToken,
    Engine,
    EngineError,
    EngineVersion,
    RunProgress,
    RunRequest,
    RunResult,
)

STATE_RUNNING = "RUNNING"
STATE_DONE = "DONE"
STATE_FAILED = "FAILED"
STATE_CANCELLED = "CANCELLED"
FINAL_STATES = (STATE_DONE, STATE_FAILED, STATE_CANCELLED)


class RunBusy(RuntimeError):
    """A run is already in progress."""


@dataclass(frozen=True)
class InputSnapshot:
    """One input file as the run read it: name, size and SHA-256 of its bytes."""

    kind: str
    name: str
    size: int
    sha256: str


@dataclass
class RunRecord:
    """What a run was and how it ended; JSON-ready through ``run_export``."""

    run_id: str
    state: str
    started: dt.datetime
    engine_name: str
    settings: dict[str, str]
    parameter_overrides: dict[str, str]
    inputs: list[InputSnapshot]
    fingerprint: str
    finished: dt.datetime | None = None
    # The FX rates and the holidays the request gave the engine; None when it kept the workbook's own table,
    # an empty list when it gave an empty one.
    fx_rates: list[dict[str, Any]] | None = None
    holidays: list[str] | None = None
    # The supervisory-factor rows the request gave the engine (#1003), keyed by the fields of the contract's
    # SupervisoryFactor; None when it kept the workbook's own table.
    factors: list[dict[str, Any]] | None = None
    # Where the user's FX rates come from (#1003): the source named and the price date (ISO), empty without them.
    fx_source: str = ""
    fx_price_date: str = ""
    engine: EngineVersion | None = None
    summary: dict[str, str] = field(default_factory=dict)
    checks: list[dict[str, Any]] = field(default_factory=list)
    evidence: str = ""
    error_code: str = ""
    error_message: str = ""
    error_detail: str = ""

    @property
    def duration_s(self) -> float | None:
        return None if self.finished is None else (self.finished - self.started).total_seconds()


@dataclass(frozen=True)
class RunEvent:
    """What the callback receives: a ``progress`` step, or the ``finished`` run with its final record."""

    kind: str
    progress: RunProgress | None = None
    record: RunRecord | None = None


def _text(value: Any) -> str:
    return value.isoformat() if isinstance(value, (dt.date, dt.datetime)) else str(value)


def snapshot_inputs(inputs: Mapping[str, Path]) -> list[InputSnapshot]:
    """Name, size and SHA-256 of every input file, in the order of the kinds."""
    snapshots = []
    for kind in sorted(inputs):
        data = Path(inputs[kind]).read_bytes()
        snapshots.append(InputSnapshot(kind, Path(inputs[kind]).name, len(data), hashlib.sha256(data).hexdigest()))
    return snapshots


def stage_inputs(inputs: Mapping[str, Path], folder: Path) -> tuple[list[InputSnapshot], dict[str, Path]]:
    """Copy every input file into ``folder`` and describe the copies: the engine then reads the very bytes
    the record names, even when the user's file changes during the run. Each file is read once, and the
    copy and its SHA-256 are made from that one read."""
    snapshots, copies = [], {}
    for kind in sorted(inputs):
        source = Path(inputs[kind])
        data = source.read_bytes()
        copy = folder / kind / source.name
        copy.parent.mkdir(parents=True, exist_ok=True)
        copy.write_bytes(data)
        copies[kind] = copy
        snapshots.append(InputSnapshot(kind, source.name, len(data), hashlib.sha256(data).hexdigest()))
    return snapshots, copies


def fingerprint(snapshots: list[InputSnapshot]) -> str:
    """One short identifier of the set of input files: the same files give the same fingerprint."""
    text = "\n".join(f"{s.kind}={s.sha256}" for s in sorted(snapshots, key=lambda s: s.kind))
    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:16]


class RunHandle:
    """A started run: cancel it, wait for it, and read its record and result."""

    def __init__(self, record: RunRecord, token: CancelToken) -> None:
        self.record = record
        self.result: RunResult | None = None
        self._token = token
        self._done = threading.Event()

    @property
    def state(self) -> str:
        return self.record.state

    def cancel(self) -> None:
        """Ask the engine to stop; the run ends with the state CANCELLED."""
        self._token.cancel()

    def wait(self, timeout: float | None = None) -> bool:
        """True when the run has ended, False when ``timeout`` seconds passed first."""
        return self._done.wait(timeout)


class RunService:
    """Runs one engine, one run at a time."""

    def __init__(self, engine: Engine, clock: Callable[[], dt.datetime] = dt.datetime.now) -> None:
        self._engine = engine
        self._clock = clock
        self._lock = threading.Lock()
        self._active: RunHandle | None = None

    @property
    def active(self) -> RunHandle | None:
        return self._active

    def start(self, request: RunRequest, *, timeout_s: float,
              on_event: Callable[[RunEvent], None] | None = None) -> RunHandle:
        """Start a run on a worker thread. Raises ``RunBusy`` when one is in progress."""
        with self._lock:
            if self._active is not None and self._active.state not in FINAL_STATES:
                raise RunBusy("A run is already in progress.")
            staged = Path(tempfile.mkdtemp(prefix="ksaccr-inputs-"))
            try:
                snapshots, copies = stage_inputs(request.inputs, staged)
            except BaseException:
                shutil.rmtree(staged, ignore_errors=True)
                raise
            request = dataclasses.replace(request, inputs=copies)
            record = RunRecord(
                run_id=request.run_id, state=STATE_RUNNING, started=self._clock(), engine_name=self._engine.name,
                settings={k: _text(v) for k, v in request.settings.items()},
                parameter_overrides={k: _text(v) for k, v in request.parameter_overrides.items()},
                inputs=snapshots, fingerprint=fingerprint(snapshots),
                fx_rates=None if request.fx_rates is None else [
                    {"currency": rate.currency, "rate": rate.rate, **({"description": rate.description}
                                                                      if rate.description else {})}
                    for rate in request.fx_rates],
                fx_source=request.fx_source if request.fx_rates is not None else "",
                fx_price_date=request.fx_price_date.isoformat()
                if request.fx_rates is not None and request.fx_price_date is not None else "",
                holidays=None if request.holidays is None else [day.isoformat() for day in sorted(request.holidays)],
                factors=None if request.factors is None else [dataclasses.asdict(row) for row in request.factors])
            handle = RunHandle(record, CancelToken())
            self._active = handle
        threading.Thread(target=self._work, args=(handle, request, timeout_s, on_event, staged),
                         name=f"ksaccr-run-{request.run_id}").start()
        return handle

    def _work(self, handle: RunHandle, request: RunRequest, timeout_s: float,
              on_event: Callable[[RunEvent], None] | None, staged: Path | None = None) -> None:
        record = handle.record

        def emit(event: RunEvent) -> None:
            if on_event is not None:
                try:
                    on_event(event)
                except Exception:    # a screen's failure must not break the run or its cleanup
                    pass

        try:
            result = self._engine.run(request, timeout_s=timeout_s, cancel=handle._token,
                                      progress=lambda p: emit(RunEvent("progress", progress=p)))
            handle.result = result
            record.engine, record.summary = result.engine, dict(result.summary)
            record.checks = list(result.tables.get("checks", []))
            record.evidence = str(result.evidence) if result.evidence else ""
            record.started, record.finished, record.state = result.started, result.finished, STATE_DONE
        except EngineError as exc:
            record.state = STATE_CANCELLED if exc.code == RUN_CANCELLED else STATE_FAILED
            record.error_code, record.error_message, record.error_detail = exc.code, exc.message, exc.detail
            record.finished = self._clock()
        except Exception as exc:    # an adapter must raise EngineError; anything else is still reported
            record.state, record.error_code = STATE_FAILED, ENGINE_FAILED
            record.error_message, record.error_detail = "The run failed unexpectedly.", f"{type(exc).__name__}: {exc}"
            record.finished = self._clock()
        finally:
            if staged is not None:
                shutil.rmtree(staged, ignore_errors=True)
            handle._done.set()
            emit(RunEvent("finished", record=record))
