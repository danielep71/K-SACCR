"""The real-Excel check of the Excel/VBA engine, run by a person on Windows with Excel (#696).

The automatic tests (tools/test_desktop_engine.py) use a fake Excel and say nothing about Excel
itself. This script runs the adapter against a real engine workbook with synthetic fixtures, and
records what happened, so that the record can be attached to the candidate commit:

1. a run: the tables come back, the run folder is gone, and no Excel process is left;
2. the same run again: the same results (repeatable);
3. a rejected input file: INPUT-REJECTED, and no Excel left;
4. a timeout of one second: ENGINE-TIMEOUT, the Excel it started is ended, and no Excel left;
5. a normal run after the timeout (recovery).

Usage, from the repository root, in the application's Python environment::

    python -m ksaccr_engine.live_check --workbook C:\\path\\SACCR.xlsm --work-dir C:\\path\\out

(run with ``desktop`` on the module path, for example ``cd desktop`` first). Exit code: 0 all steps
pass, 1 a step failed, 2 the engine is unavailable here. It never changes a security setting.
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import subprocess
import sys
from collections.abc import Callable
from pathlib import Path
from typing import Any

from .contract import EngineError, RunRequest
from .excel_com import ComExcelFactory
from .excel_engine import MACRO_MODES, MACRO_TRUST_CENTER, ExcelVBAEngine

FIXTURES = Path(__file__).resolve().parent / "live_fixtures"    # synthetic, valid for the template's factor table


def excel_pids() -> set[int]:
    """The process ids of every running Excel, from ``tasklist``."""
    output = subprocess.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"],
                            capture_output=True, text=True, check=False).stdout
    pids: set[int] = set()
    for row in csv.reader(io.StringIO(output)):
        if len(row) > 1 and row[1].isdigit():
            pids.add(int(row[1]))
    return pids


def describe(exc: BaseException) -> str:
    """An error with everything it carries: the engine's detail and the error that caused it."""
    text = f"{type(exc).__name__}: {exc}"
    detail = getattr(exc, "detail", "")
    if detail:
        text += f" | detail: {detail}"
    if exc.__cause__ is not None:
        text += f" | cause: {type(exc.__cause__).__name__}: {exc.__cause__}"
    return text


def _request(run_id: str, trades: Path) -> RunRequest:
    return RunRequest(
        run_id=run_id,
        inputs={"NettingSets": FIXTURES / "netting-sets.csv", "Trades": trades,
                "Counterparties": FIXTURES / "counterparties.csv"},
        settings={"AsOfDate": dt.date(2026, 9, 30), "ReportingCcy": "EUR", "Regime": "CRR"})


def _digest(result: Any) -> str:
    """What must repeat from run to run: the summary without the host fields, and every table but for its run times."""
    summary = {k: v for k, v in result.summary.items() if k not in ("macro_security",)}
    # The history records carry the time each run was recorded (#1014), which two runs never share.
    tables = {name: [{k: v for k, v in row.items() if k != "recorded_at"} for row in rows]
              for name, rows in result.tables.items()}
    return json.dumps({"summary": summary, "tables": tables}, sort_keys=True, default=str)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Run the Excel/VBA engine against a real workbook.")
    parser.add_argument("--workbook", required=True, type=Path, help="the engine workbook (.xlsm)")
    parser.add_argument("--work-dir", required=True, type=Path, help="where runs and the record go")
    parser.add_argument("--macro-security", choices=MACRO_MODES, default=MACRO_TRUST_CENTER)
    parser.add_argument("--timeout", type=float, default=600.0, help="seconds allowed to a normal run")
    args = parser.parse_args(argv)

    # Asked before the Windows process tools are made: they need Windows themselves.
    excel = ComExcelFactory()
    usable = excel.availability()
    if not usable.available:
        print(f"UNAVAILABLE: {usable.reason}")
        return 2
    from .win_process import WinProcessTools

    engine = ExcelVBAEngine(args.workbook, args.work_dir, excel, WinProcessTools(),
                            macro_security=args.macro_security, evidence_dir=args.work_dir / "evidence")
    available = engine.check_available()
    if not available.available:
        print(f"UNAVAILABLE: {available.reason}")
        return 2
    engine.clean_stale_processes()
    steps: list[dict[str, Any]] = []
    digests: list[str] = []

    def step(name: str, action: Callable[[], str]) -> None:
        before = excel_pids()
        started = dt.datetime.now()
        try:
            detail, ok = action(), True
        except Exception as exc:    # the record must show any failure, whatever its kind
            detail, ok = describe(exc), False
        left = sorted(excel_pids() - before)
        if left:
            ok, detail = False, f"{detail} | Excel left running: {left}"
        steps.append({"step": name, "pass": ok, "detail": detail,
                      "seconds": round((dt.datetime.now() - started).total_seconds(), 1)})
        print(f"{'PASS' if ok else 'FAIL'}  {name}: {detail}")

    def normal(run_id: str) -> str:
        result = engine.run(_request(run_id, FIXTURES / "trades.csv"), timeout_s=args.timeout)
        digests.append(_digest(result))
        rows = {name: len(table) for name, table in result.tables.items()}
        return f"{result.engine.host}; tables {rows}; total_ead_crr={result.summary.get('total_ead_crr')}"

    def repeat() -> str:
        detail = normal("live-2")
        if len(digests) < 2 or digests[0] != digests[-1]:
            raise AssertionError("the second run gave other results than the first")
        return f"{detail}; the results equal the first run's"

    def rejected() -> str:
        broken = args.work_dir / "broken-trades.csv"
        broken.parent.mkdir(parents=True, exist_ok=True)
        broken.write_text("not;a;trades;file\n1;2;3;4\n", encoding="utf-8")
        try:
            engine.run(_request("live-rejected", broken), timeout_s=args.timeout)
        except EngineError as exc:
            if exc.code != "INPUT-REJECTED":
                raise
            return f"{exc.code}"
        raise AssertionError("a broken Trades file was accepted")

    def timeout() -> str:
        try:
            engine.run(_request("live-timeout", FIXTURES / "trades.csv"), timeout_s=1.0)
        except EngineError as exc:
            if exc.code != "ENGINE-TIMEOUT":
                raise
            return f"{exc.code}"
        raise AssertionError("a one-second run finished: use a larger fixture or a slower machine")

    step("run", lambda: normal("live-1"))
    step("run again, same results", repeat)
    step("rejected input file", rejected)
    step("timeout ends Excel", timeout)
    step("run after the timeout", lambda: normal("live-3"))

    passed = all(s["pass"] for s in steps)
    record = {"workbook": str(args.workbook), "version": engine.version().version,
              "macro_security": args.macro_security, "date": dt.datetime.now().isoformat(timespec="seconds"),
              "result": "PASS" if passed else "FAIL", "steps": steps}
    args.work_dir.mkdir(parents=True, exist_ok=True)
    (args.work_dir / "live-check.json").write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"{record['result']}: record in {args.work_dir / 'live-check.json'}")
    return 0 if passed else 1


if __name__ == "__main__":
    sys.exit(main())
