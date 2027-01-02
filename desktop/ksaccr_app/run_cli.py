"""Run the Excel/VBA engine from a terminal and watch the steps (#698), without the window.

Usage, from the ``desktop`` folder, in the application's Python environment::

    python -m ksaccr_app.run_cli --workbook C:\\path\\SACCR.xlsm --work-dir C:\\path\\out

It runs the synthetic portfolio of ``ksaccr_engine/live_fixtures`` unless ``--inputs`` names a folder
with ``netting-sets.csv``, ``trades.csv`` and ``counterparties.csv``. It prints every step as it
happens, writes ``run.json`` and ``report.html`` to the work folder, and cancels on Ctrl+C.
Exit code: 0 done, 1 failed, 2 cancelled, 3 the engine is unavailable.
"""
from __future__ import annotations

import argparse
import datetime as dt
import importlib
import sys
from pathlib import Path

from ksaccr_engine.contract import RunRequest
from ksaccr_engine.excel_engine import MACRO_MODES, MACRO_TRUST_CENTER, ExcelVBAEngine

from .dashboard import Figures, build_dashboard
from .run_export import export_json, export_report
from .run_service import STATE_CANCELLED, STATE_DONE, RunEvent, RunHandle, RunService

FIXTURES = Path(__file__).resolve().parents[1] / "ksaccr_engine" / "live_fixtures"


def _figures(figures: Figures) -> str:
    def one(label: str, value: float | None) -> str:
        return f"{label} " + ("n/a" if value is None else f"{value:,.2f}")

    return "  ".join((one("RC", figures.rc), one("PFE", figures.pfe), one("EAD", figures.ead)))


def show_dashboard(handle: RunHandle) -> None:
    """Print the dashboard of a finished run: the engine's totals and its largest netting sets."""
    if handle.result is None:
        return
    board = build_dashboard(handle.result, handle.record.settings, handle.record.fingerprint)
    print(f"Engine {board.provenance.engine} {board.provenance.engine_version} ({board.provenance.host})")
    for total in board.totals:
        print(f"  {total.label}: {_figures(total.figures)}")
    for line in board.top(5):
        print(f"  {line.netting_set_id} [{line.regime or '-'}, {line.status}]: {_figures(line.figures)}")
    counts = board.diagnostics.counts
    print("  Checks: " + ", ".join(f"{k} {v}" for k, v in counts.items()))
    if board.missing_columns:
        print("  Missing from the engine's result: " + ", ".join(board.missing_columns))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Run the Excel/VBA engine and show its progress.")
    parser.add_argument("--workbook", required=True, type=Path, help="the engine workbook (.xlsm)")
    parser.add_argument("--work-dir", required=True, type=Path, help="where runs, run.json and report.html go")
    parser.add_argument("--inputs", type=Path, default=FIXTURES, help="folder with the three CSV files")
    parser.add_argument("--as-of", default="2026-09-30", help="reporting date, yyyy-mm-dd")
    parser.add_argument("--macro-security", choices=MACRO_MODES, default=MACRO_TRUST_CENTER)
    parser.add_argument("--timeout", type=float, default=600.0)
    args = parser.parse_args(argv)

    from ksaccr_engine.excel_com import ComExcelFactory
    # Asked before the Windows process tools are made: they need Windows themselves.
    excel = ComExcelFactory()
    usable = excel.availability()
    if not usable.available:
        print(f"UNAVAILABLE: {usable.reason}")
        return 3
    # Imported by name: the Windows process tools use ctypes' Windows API and stay out of the type check.
    win_process = importlib.import_module("ksaccr_engine.win_process")

    engine = ExcelVBAEngine(args.workbook, args.work_dir, excel, win_process.WinProcessTools(),
                            macro_security=args.macro_security, evidence_dir=args.work_dir / "evidence")
    available = engine.check_available()
    if not available.available:
        print(f"UNAVAILABLE: {available.reason}")
        return 3
    engine.clean_stale_processes()
    request = RunRequest(
        run_id=dt.datetime.now().strftime("run-%Y%m%d-%H%M%S"),
        inputs={"NettingSets": args.inputs / "netting-sets.csv", "Trades": args.inputs / "trades.csv",
                "Counterparties": args.inputs / "counterparties.csv"},
        settings={"AsOfDate": dt.date.fromisoformat(args.as_of), "ReportingCcy": "EUR", "Regime": "CRR"})

    def show(event: RunEvent) -> None:
        if event.progress is not None:
            p = event.progress
            print(f"[{p.step}/{p.total}] {p.message}", flush=True)

    handle = RunService(engine).start(request, timeout_s=args.timeout, on_event=show)
    try:
        while not handle.wait(0.5):
            pass
    except KeyboardInterrupt:
        print("Cancelling the run...", flush=True)
        handle.cancel()
        handle.wait()
    record = handle.record
    export_json(record, handle.result, args.work_dir / "run.json")
    export_report(record, handle.result, args.work_dir / "report.html")
    print(f"{record.state}: {record.error_code} {record.error_message}".rstrip()
          if record.state != STATE_DONE else f"DONE in {record.duration_s:.1f} s, "
          f"total_ead_crr={record.summary.get('total_ead_crr')}")
    if record.error_detail:
        print(f"detail: {record.error_detail}")
    show_dashboard(handle)
    print(f"Record: {args.work_dir / 'run.json'}; report: {args.work_dir / 'report.html'}")
    return 0 if record.state == STATE_DONE else 2 if record.state == STATE_CANCELLED else 1


if __name__ == "__main__":
    sys.exit(main())
