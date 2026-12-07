"""Tests of the desktop application's run service and exports (#698). No Excel and no Qt."""
from __future__ import annotations

import datetime as dt
import json
import sys
import tempfile
import threading
import unittest
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))
sys.path.insert(0, str(ROOT / "tools"))

from ksaccr_app import run_export  # noqa: E402
from ksaccr_app.run_service import (  # noqa: E402
    STATE_CANCELLED,
    STATE_DONE,
    STATE_FAILED,
    RunBusy,
    RunEvent,
    RunService,
    fingerprint,
    snapshot_inputs,
)
from ksaccr_engine.contract import (  # noqa: E402
    STEPS,
    Availability,
    CancelToken,
    EngineError,
    EngineVersion,
    ProgressCallback,
    RunProgress,
    RunRequest,
    RunResult,
)
from ksaccr_engine.excel_engine import ExcelVBAEngine  # noqa: E402
from test_desktop_engine import FakeFactory, FakeHost, FakeProcesses  # noqa: E402

NOW = dt.datetime(2026, 12, 7, 10, 0, 0)


class ScriptedEngine:
    """An engine whose run is a function of the test."""

    name = "scripted"

    def __init__(self, behaviour: Any) -> None:
        self.behaviour = behaviour
        self.started = threading.Event()

    def version(self) -> EngineVersion:
        return EngineVersion("scripted", "1")

    def check_available(self) -> Availability:
        return Availability(True)

    def run(self, request: RunRequest, *, timeout_s: float, cancel: CancelToken | None = None,
            progress: ProgressCallback | None = None) -> RunResult:
        self.started.set()
        if progress is not None:
            progress(RunProgress(1, 2, "one"))
        return self.behaviour(request, cancel)    # type: ignore[no-any-return]


def ok_result(request: RunRequest, _cancel: CancelToken | None) -> RunResult:
    return RunResult(
        run_id=request.run_id, engine=EngineVersion("scripted", "1", "host"), status="OK",
        summary={"RESULT": "OK", "total_ead_crr": "123.5"},
        tables={"netting_sets": [{"NettingSetID": "NS1", "RC": 10.0, "PFE": 20.0, "EAD": 42.0,
                                  "AsOf": dt.date(2026, 9, 30)}],
                "totals": [{"NettingSetID": "TOTAL CRR", "EAD": 42.0}],
                "checks": [{"Severity": "WARNING", "Code": "<script>alert(1)</script>", "Message": "a & b"}]},
        evidence=None, started=NOW, finished=NOW + dt.timedelta(seconds=3))


class Base(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.tmp = Path(self._tmp.name)
        self.inputs = {}
        for kind, text in (("NettingSets", "a;b\n1;2\n"), ("Trades", "c;d\n3;4\n")):
            self.inputs[kind] = self.tmp / f"{kind}.csv"
            self.inputs[kind].write_text(text, encoding="utf-8")

    def request(self, run_id: str = "r1") -> RunRequest:
        return RunRequest(run_id=run_id, inputs=dict(self.inputs),
                          settings={"AsOfDate": dt.date(2026, 9, 30), "Regime": "CRR"})


class RunServiceTest(Base):
    def test_a_run_reports_progress_then_its_final_record(self) -> None:
        events: list[RunEvent] = []
        service = RunService(ScriptedEngine(ok_result), clock=lambda: NOW)
        handle = service.start(self.request(), timeout_s=30, on_event=events.append)
        self.assertTrue(handle.wait(5))
        self.assertEqual([e.kind for e in events], ["progress", "finished"])
        record = handle.record
        self.assertEqual(record.state, STATE_DONE)
        self.assertEqual(record.settings, {"AsOfDate": "2026-09-30", "Regime": "CRR"})
        self.assertEqual(record.engine, EngineVersion("scripted", "1", "host"))
        self.assertEqual([c["Severity"] for c in record.checks], ["WARNING"])
        self.assertEqual(record.duration_s, 3.0)
        self.assertIs(events[-1].record, record)

    def test_the_record_names_each_input_by_its_hash(self) -> None:
        snaps = snapshot_inputs(self.inputs)
        self.assertEqual([s.kind for s in snaps], ["NettingSets", "Trades"])
        self.assertEqual(snaps[0].size, len("a;b\n1;2\n"))
        self.assertEqual(len(snaps[0].sha256), 64)
        first = fingerprint(snaps)
        self.assertEqual(first, fingerprint(list(reversed(snaps))))
        self.inputs["Trades"].write_text("c;d\n3;5\n", encoding="utf-8")
        self.assertNotEqual(first, fingerprint(snapshot_inputs(self.inputs)))

    def test_a_second_run_is_refused_while_one_runs(self) -> None:
        release = threading.Event()

        def slow(request: RunRequest, cancel: CancelToken | None) -> RunResult:
            release.wait(5)
            return ok_result(request, cancel)

        engine = ScriptedEngine(slow)
        service = RunService(engine)
        first = service.start(self.request("a"), timeout_s=30)
        self.assertTrue(engine.started.wait(5))
        with self.assertRaises(RunBusy):
            service.start(self.request("b"), timeout_s=30)
        release.set()
        self.assertTrue(first.wait(5))
        second = service.start(self.request("b"), timeout_s=30)
        self.assertTrue(second.wait(5))
        self.assertEqual(second.state, STATE_DONE)

    def test_cancel_ends_the_run_as_cancelled(self) -> None:
        def waits(_request: RunRequest, cancel: CancelToken | None) -> RunResult:
            assert cancel is not None
            gate = threading.Event()
            cancel.subscribe(gate.set)
            gate.wait(5)
            raise EngineError("RUN-CANCELLED", "The run was cancelled.")

        engine = ScriptedEngine(waits)
        handle = RunService(engine).start(self.request(), timeout_s=30)
        self.assertTrue(engine.started.wait(5))
        handle.cancel()
        self.assertTrue(handle.wait(5))
        self.assertEqual(handle.state, STATE_CANCELLED)
        self.assertEqual(handle.record.error_code, "RUN-CANCELLED")
        self.assertIsNone(handle.result)

    def test_an_engine_error_is_kept_with_its_code_and_detail(self) -> None:
        def fails(_request: RunRequest, _cancel: CancelToken | None) -> RunResult:
            raise EngineError("RUN-STOPPED", "The engine stopped.", "CSV-X|Trades!A1")

        handle = RunService(ScriptedEngine(fails)).start(self.request(), timeout_s=30)
        self.assertTrue(handle.wait(5))
        self.assertEqual(handle.state, STATE_FAILED)
        self.assertEqual((handle.record.error_code, handle.record.error_detail), ("RUN-STOPPED", "CSV-X|Trades!A1"))

    def test_an_unexpected_exception_is_reported_not_lost(self) -> None:
        def breaks(_request: RunRequest, _cancel: CancelToken | None) -> RunResult:
            raise KeyError("boom")

        handle = RunService(ScriptedEngine(breaks)).start(self.request(), timeout_s=30)
        self.assertTrue(handle.wait(5))
        self.assertEqual((handle.state, handle.record.error_code), (STATE_FAILED, "ENGINE-FAILED"))
        self.assertIn("KeyError", handle.record.error_detail)

    def test_a_failing_callback_does_not_break_the_run(self) -> None:
        def bad(_event: RunEvent) -> None:
            raise RuntimeError("screen closed")

        handle = RunService(ScriptedEngine(ok_result)).start(self.request(), timeout_s=30, on_event=bad)
        self.assertTrue(handle.wait(5))
        self.assertEqual(handle.state, STATE_DONE)

    def test_with_the_excel_engine_and_a_fake_excel_end_to_end(self) -> None:
        workbook = self.tmp / "SACCR.xlsm"
        workbook.write_bytes(b"workbook")
        processes = FakeProcesses()
        engine = ExcelVBAEngine(workbook, self.tmp / "work", FakeFactory(FakeHost(processes)), processes,
                                exit_wait_s=0.01)
        steps: list[str] = []
        handle = RunService(engine).start(
            self.request(), timeout_s=30,
            on_event=lambda e: steps.append(e.progress.message) if e.progress else None)
        self.assertTrue(handle.wait(10))
        self.assertEqual(handle.state, STATE_DONE)
        self.assertEqual(steps, list(STEPS))
        self.assertEqual(handle.record.engine_name, "excel-vba")
        self.assertEqual(processes.running, {})


class ExportTest(Base):
    def done(self) -> tuple[Any, RunResult]:
        service = RunService(ScriptedEngine(ok_result), clock=lambda: NOW)
        handle = service.start(self.request(), timeout_s=30)
        self.assertTrue(handle.wait(5))
        assert handle.result is not None
        return handle.record, handle.result

    def test_the_json_round_trips_to_the_engines_tables(self) -> None:
        record, result = self.done()
        path = run_export.export_json(record, result, self.tmp / "out" / "run.json")
        loaded = run_export.load_json(path)
        self.assertEqual(loaded["tables"]["netting_sets"],
                         [{"NettingSetID": "NS1", "RC": 10.0, "PFE": 20.0, "EAD": 42.0, "AsOf": "2026-09-30"}])
        self.assertEqual(loaded["run"]["run_id"], "r1")
        self.assertEqual(loaded["run"]["fingerprint"], record.fingerprint)
        self.assertEqual(loaded["run"]["engine"]["version"], "1")
        self.assertEqual([i["kind"] for i in loaded["run"]["inputs"]], ["NettingSets", "Trades"])
        self.assertEqual(loaded["contract_version"], 1)

    def test_a_failed_run_exports_its_record_without_tables(self) -> None:
        def fails(_request: RunRequest, _cancel: CancelToken | None) -> RunResult:
            raise EngineError("INPUT-REJECTED", "Rejected.", "x")

        handle = RunService(ScriptedEngine(fails)).start(self.request(), timeout_s=30)
        handle.wait(5)
        loaded = run_export.load_json(run_export.export_json(handle.record, None, self.tmp / "f.json"))
        self.assertEqual(loaded["tables"], {})
        self.assertEqual(loaded["run"]["error_code"], "INPUT-REJECTED")

    def test_load_refuses_other_files_and_newer_formats(self) -> None:
        other = self.tmp / "o.json"
        other.write_text(json.dumps({"hello": 1}), encoding="utf-8")
        with self.assertRaises(ValueError):
            run_export.load_json(other)
        newer = self.tmp / "n.json"
        newer.write_text(json.dumps({"format": "ksaccr-run", "format_version": 99}), encoding="utf-8")
        with self.assertRaises(ValueError):
            run_export.load_json(newer)

    def test_the_report_escapes_values_and_names_the_run(self) -> None:
        record, result = self.done()
        text = run_export.export_report(record, result, self.tmp / "r.html").read_text(encoding="utf-8")
        self.assertNotIn("<script>", text)
        self.assertIn("&lt;script&gt;", text)
        self.assertIn("a &amp; b", text)
        self.assertIn(record.fingerprint, text)
        self.assertIn("NS1", text)
        self.assertNotIn("http", text)
        self.assertIn("recalculates nothing", text)

    def test_the_report_of_a_failed_run_says_why(self) -> None:
        def fails(_request: RunRequest, _cancel: CancelToken | None) -> RunResult:
            raise EngineError("ENGINE-UNAVAILABLE", "No Excel here.", "detail text")

        handle = RunService(ScriptedEngine(fails)).start(self.request(), timeout_s=30)
        handle.wait(5)
        text = run_export.export_report(handle.record, None, self.tmp / "r.html").read_text(encoding="utf-8")
        self.assertIn("Why the run did not finish", text)
        self.assertIn("ENGINE-UNAVAILABLE", text)
        self.assertIn("No Excel here.", text)


if __name__ == "__main__":
    unittest.main()
