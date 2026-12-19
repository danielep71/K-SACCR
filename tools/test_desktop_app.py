"""Tests of the desktop application's run service and exports (#698). No Excel and no Qt."""
from __future__ import annotations

import contextlib
import dataclasses
import datetime as dt
import hashlib
import io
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

from ksaccr_app import dashboard, run_cli, run_export  # noqa: E402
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
    FxRate,
    ProgressCallback,
    RunProgress,
    RunRequest,
    RunResult,
    SupervisoryFactor,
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

    def test_the_engine_reads_the_very_bytes_the_record_names(self) -> None:
        # A file replaced after the run started changes neither what the engine reads nor its record (#956).
        read: dict[str, bytes] = {}

        def reads(request: RunRequest, cancel: CancelToken | None) -> RunResult:
            self.inputs["Trades"].write_text("c;d\n3;999\n", encoding="utf-8")   # the user saves a new version
            read.update({kind: Path(path).read_bytes() for kind, path in request.inputs.items()})
            return ok_result(request, cancel)

        handle = RunService(ScriptedEngine(reads)).start(self.request(), timeout_s=30)
        self.assertTrue(handle.wait(5))
        by_kind = {s.kind: s for s in handle.record.inputs}
        for kind, data in read.items():
            self.assertEqual(by_kind[kind].sha256, hashlib.sha256(data).hexdigest(), kind)
        self.assertEqual(read["Trades"], b"c;d\n3;4\n")
        self.assertEqual(by_kind["Trades"].name, "Trades.csv")

    def test_the_fx_rates_and_holidays_of_the_request_are_recorded_and_exported(self) -> None:
        request = dataclasses.replace(self.request(), fx_rates=[FxRate("USD", 1.17)],
                                      holidays=[dt.date(2026, 12, 25), dt.date(2026, 1, 1)])
        handle = RunService(ScriptedEngine(ok_result)).start(request, timeout_s=30)
        self.assertTrue(handle.wait(5))
        record = handle.record
        self.assertEqual(record.fx_rates, [{"currency": "USD", "rate": 1.17}])
        self.assertEqual(record.holidays, ["2026-01-01", "2026-12-25"])
        again, _ = run_export.load_run(run_export.export_json(record, handle.result, self.tmp / "r.json"))
        self.assertEqual((again.fx_rates, again.holidays), (record.fx_rates, record.holidays))
        text = run_export.export_report(record, handle.result, self.tmp / "r.html").read_text(encoding="utf-8")
        self.assertIn("USD 1.17", text)
        self.assertIn("2026-12-25", text)
        # None (the workbook's own table) and an empty table are told apart.
        empty = dataclasses.replace(self.request("r2"), holidays=[])
        handle = RunService(ScriptedEngine(ok_result)).start(empty, timeout_s=30)
        self.assertTrue(handle.wait(5))
        self.assertEqual((handle.record.fx_rates, handle.record.holidays), (None, []))
        again, _ = run_export.load_run(run_export.export_json(handle.record, handle.result, self.tmp / "e.json"))
        self.assertEqual((again.fx_rates, again.holidays), (None, []))
        self.assertEqual(run_export.request_tables(again), [("FX rates of the request", "the workbook's own table"),
                                                            ("Source of the request's FX rates", "the workbook's own"),
                                                            ("Holidays of the request", "an empty table"),
                                                            ("Supervisory factors of the request",
                                                             "the workbook's own table")])

    def test_the_source_and_the_added_currencies_of_the_fx_rates_are_recorded_and_exported(self) -> None:
        # #1003: the source and price date the user gave travel with the rates; an added currency keeps its name
        request = dataclasses.replace(self.request(), fx_rates=[FxRate("USD", 1.17), FxRate("NOK", 11.5, "Krone")],
                                      fx_source="ECB reference rate", fx_price_date=dt.date(2026, 9, 30))
        handle = RunService(ScriptedEngine(ok_result)).start(request, timeout_s=30)
        self.assertTrue(handle.wait(5))
        record = handle.record
        self.assertEqual(record.fx_rates, [{"currency": "USD", "rate": 1.17},
                                           {"currency": "NOK", "rate": 11.5, "description": "Krone"}])
        self.assertEqual((record.fx_source, record.fx_price_date), ("ECB reference rate", "2026-09-30"))
        again, _ = run_export.load_run(run_export.export_json(record, handle.result, self.tmp / "s.json"))
        self.assertEqual((again.fx_rates, again.fx_source, again.fx_price_date),
                         (record.fx_rates, record.fx_source, record.fx_price_date))
        self.assertIn(("Source of the request's FX rates", "ECB reference rate of 2026-09-30"),
                      run_export.request_tables(again))
        # Without rates of its own the run names no source, whatever the request says
        bare = dataclasses.replace(self.request("r3"), fx_source="Manual", fx_price_date=dt.date(2026, 9, 30))
        handle = RunService(ScriptedEngine(ok_result)).start(bare, timeout_s=30)
        self.assertTrue(handle.wait(5))
        self.assertEqual((handle.record.fx_source, handle.record.fx_price_date), ("", ""))

    def test_the_supervisory_factors_of_the_request_are_recorded_and_exported(self) -> None:
        # #1003: the factor rows sent go into the record, the JSON file and the report, a value left as the
        # workbook has it shown as a dash.
        request = dataclasses.replace(self.request(), factors=[SupervisoryFactor("IR", 0.006, None, 0.5),
                                                               SupervisoryFactor("CR_AAA", 0.0038, 0.4, 1.0)])
        handle = RunService(ScriptedEngine(ok_result)).start(request, timeout_s=30)
        self.assertTrue(handle.wait(5))
        record = handle.record
        self.assertEqual(record.factors, [
            {"key": "IR", "factor": 0.006, "correlation": None, "option_volatility": 0.5},
            {"key": "CR_AAA", "factor": 0.0038, "correlation": 0.4, "option_volatility": 1.0}])
        again, _ = run_export.load_run(run_export.export_json(record, handle.result, self.tmp / "f.json"))
        self.assertEqual(again.factors, record.factors)
        self.assertIn(("Supervisory factors of the request", "IR 0.006/-/0.5; CR_AAA 0.0038/0.4/1.0"),
                      run_export.request_tables(again))
        text = run_export.export_report(record, handle.result, self.tmp / "f.html").read_text(encoding="utf-8")
        self.assertIn("CR_AAA 0.0038/0.4/1.0", text)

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

    def test_a_saved_run_opens_with_the_same_dashboard_and_record(self) -> None:
        # Display parity: the dashboard of the run opened from its file is the dashboard of the run itself.
        engine = ScriptedEngine(lambda request, _c: dataclasses.replace(sample_result(), run_id=request.run_id))
        service = RunService(engine, clock=lambda: NOW)
        handle = service.start(self.request(), timeout_s=30)
        self.assertTrue(handle.wait(5))
        record, result = handle.record, handle.result
        assert result is not None
        path = run_export.export_json(record, result, self.tmp / "run.json")
        loaded_record, loaded_result = run_export.load_run(path)
        assert loaded_result is not None
        self.assertEqual(run_export.record_dict(loaded_record), run_export.record_dict(record))
        self.assertEqual(dashboard.build_dashboard(loaded_result, loaded_record.settings, loaded_record.fingerprint),
                         dashboard.build_dashboard(result, record.settings, record.fingerprint))
        self.assertEqual(loaded_result.status, result.status)
        self.assertEqual(dashboard.trace_netting_set(loaded_result, "NS-A"),
                         dashboard.trace_netting_set(result, "NS-A"))

    def test_a_saved_failed_run_opens_as_its_record_alone(self) -> None:
        def fails(_request: RunRequest, _cancel: CancelToken | None) -> RunResult:
            raise EngineError("INPUT-REJECTED", "Rejected.", "x")

        handle = RunService(ScriptedEngine(fails)).start(self.request(), timeout_s=30)
        handle.wait(5)
        record, result = run_export.load_run(run_export.export_json(handle.record, None, self.tmp / "f.json"))
        self.assertIsNone(result)
        self.assertEqual(record.error_code, "INPUT-REJECTED")
        self.assertEqual(record.state, handle.record.state)

    def test_open_refuses_broken_files_in_words(self) -> None:
        cases = {"list.json": "[]", "incomplete.json": json.dumps({"format": "ksaccr-run", "format_version": 1}),
                 "nostart.json": json.dumps({"format": "ksaccr-run", "format_version": 1,
                                             "run": {"run_id": "r", "state": "DONE", "started": ""}})}
        good_run = {"run_id": "r", "state": "DONE", "started": "2026-09-30T10:00:00",
                    "engine": {"engine": "e", "version": "1", "host": ""}}
        for name, tables in (("number.json", {"netting_sets": 42}), ("nullrow.json", {"netting_sets": [None]}),
                             ("pairs.json", {"netting_sets": [[["a", 1]]]}), ("text.json", {"netting_sets": ["ab"]})):
            cases[name] = json.dumps({"format": "ksaccr-run", "format_version": 1, "run": good_run, "tables": tables})
        for name, text in cases.items():
            (self.tmp / name).write_text(text, encoding="utf-8")
            with self.assertRaises(ValueError, msg=name):
                run_export.load_run(self.tmp / name)
        (self.tmp / "bytes.json").write_bytes(b"\xff\xfe{")
        with self.assertRaises(ValueError):
            run_export.load_run(self.tmp / "bytes.json")

    def test_load_refuses_other_files_and_newer_formats(self) -> None:
        other = self.tmp / "o.json"
        other.write_text(json.dumps({"hello": 1}), encoding="utf-8")
        with self.assertRaises(ValueError):
            run_export.load_json(other)
        newer = self.tmp / "n.json"
        newer.write_text(json.dumps({"format": "ksaccr-run", "format_version": 99}), encoding="utf-8")
        with self.assertRaises(ValueError):
            run_export.load_json(newer)

    def test_the_report_shows_the_parameters_and_the_breakdowns(self) -> None:
        record, _ = self.done()
        result = sample_result()
        rows = result.tables["netting_sets"]
        rows.append(dict(rows[0], NettingSetID="NS-D", Regime="BCBS", **{"AddOn IR": 100.0, "AddOn FX": None}))
        result.tables["parameters"] = [{"Code": "AsOfDate", "Description": "Reporting date", "Value": "2026-09-30",
                                        "Reference": None}]
        text = run_export.export_report(record, result, self.tmp / "r.html").read_text(encoding="utf-8")
        for heading in ("Parameters the run used", "Netting sets by status", "Add-on by asset class, per regime"):
            self.assertIn(f"<h2>{heading}</h2>", text)
        self.assertIn("<td>AsOfDate</td><td>2026-09-30</td>", text)
        # Each regime keeps its own add-on line: 95 for CRR, 100 for BCBS, never 195.
        self.assertIn('<td>CRR</td><td>IR</td><td class="n">95.00</td>', text)
        self.assertIn('<td>BCBS</td><td>IR</td><td class="n">100.00</td>', text)
        self.assertNotIn("195.00", text)
        self.assertIn('<td>VALID</td><td class="n">3</td>', text)
        # Without the table the report says so.
        bare = run_export.export_report(record, sample_result(), self.tmp / "b.html").read_text(encoding="utf-8")
        self.assertIn("The engine did not supply the parameter set of the run.", bare)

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


def sample_result() -> RunResult:
    def ns(name: str, rc: Any, pfe: Any, ead: Any, status: str = "VALID", **addons: Any) -> dict[str, Any]:
        row: dict[str, Any] = {"NettingSetID": name, "Counterparty": "CP-" + name, "Regime": "CRR",
                               "Margined": "N", "RC": rc, "PFE": pfe, "EAD": ead, "Status": status}
        row.update({f"AddOn {k}": v for k, v in addons.items()})
        return row

    return RunResult(
        run_id="d1", engine=EngineVersion("scripted", "9", "Excel 16"), status="OK", summary={"RESULT": "OK"},
        tables={
            "netting_sets": [ns("NS-A", 10.0, 30.0, 56.0, IR=25.0, FX=5.0),
                             ns("NS-B", 0.0, 100.0, 140.0, IR=70.0, CO=30.0),
                             ns("NS-C", None, None, None, "INCOMPLETE")],
            "totals": [{"NettingSetID": "TOTAL CRR", "RC": 10.0, "PFE": 130.0, "EAD": 196.0}],
            "hedging_sets": [{"NettingSetID": "NS-A", "Asset class": "IR"},
                             {"NettingSetID": "NS-B", "Asset class": "IR"}],
            "buckets": [{"NettingSetID": "ns-a", "Asset class": "IR"}],
            "trades": [{"TradeID": "T-1", "NettingSetID": "NS-A"}, {"TradeID": "T-2", "NettingSetID": "NS-B"}],
            "checks": [{"Severity": "warning", "Code": "W1"}, {"Severity": "ERROR", "Code": "E1"},
                       {"Severity": "WARNING", "Code": "W2"}]},
        evidence=None, started=NOW, finished=NOW + dt.timedelta(seconds=2))


class DashboardTest(unittest.TestCase):
    def test_the_figures_are_the_engines_own(self) -> None:
        board = dashboard.build_dashboard(sample_result(), {"Regime": "CRR"}, "abc")
        by_id = {n.netting_set_id: n for n in board.netting_sets}
        self.assertEqual(by_id["NS-A"].figures, dashboard.Figures(10.0, 30.0, 56.0))
        # The engine's EAD is shown as supplied, not rebuilt from RC and PFE.
        self.assertEqual(by_id["NS-B"].figures.ead, 140.0)
        self.assertEqual(board.totals, [dashboard.TotalLine("TOTAL CRR", dashboard.Figures(10.0, 130.0, 196.0))])
        self.assertEqual(board.provenance.engine_version, "9")
        self.assertEqual((board.provenance.settings, board.provenance.inputs_fingerprint),
                         ({"Regime": "CRR"}, "abc"))

    def test_a_missing_figure_stays_missing_and_no_total_is_invented(self) -> None:
        result = sample_result()
        result.tables["totals"] = []
        board = dashboard.build_dashboard(result)
        self.assertEqual(board.totals, [])
        incomplete = [n for n in board.netting_sets if n.status == "INCOMPLETE"][0]
        self.assertEqual(incomplete.figures, dashboard.Figures(None, None, None))

    def test_top_orders_by_ead_and_puts_a_missing_ead_last(self) -> None:
        board = dashboard.build_dashboard(sample_result())
        self.assertEqual([n.netting_set_id for n in board.top()], ["NS-B", "NS-A", "NS-C"])
        self.assertEqual([n.netting_set_id for n in board.top(1)], ["NS-B"])

    def test_addon_shares_sum_only_what_was_supplied(self) -> None:
        shares = {s.asset_class: s.total for s in dashboard.build_dashboard(sample_result()).addon_shares}
        self.assertEqual(shares, {"IR": 95.0, "FX": 5.0, "CO": 30.0})

    def test_addon_shares_never_add_two_regimes(self) -> None:
        # CRR and BCBS are alternative views of one portfolio: each regime has its own shares, CRR first (#956).
        result = sample_result()
        rows = result.tables["netting_sets"]
        rows.append(dict(rows[0], NettingSetID="NS-A", Regime="BCBS", **{"AddOn IR": 100.0, "AddOn FX": None}))
        shares = [(s.regime, s.asset_class, s.total) for s in dashboard.build_dashboard(result).addon_shares]
        self.assertEqual(shares, [("CRR", "IR", 95.0), ("CRR", "FX", 5.0), ("CRR", "CO", 30.0),
                                  ("BCBS", "IR", 100.0)])

    def test_breakdown_rows_and_parameters_are_the_engines_own(self) -> None:
        result = sample_result()
        result.tables["parameters"] = [{"Code": "Alpha", "Description": "Alpha", "Value": 1.4, "Reference": "x"}]
        board = dashboard.build_dashboard(result)
        self.assertEqual(board.addon_rows(), [{"Regime": "CRR", "Asset class": "IR", "Add-on (sum)": 95.0},
                                              {"Regime": "CRR", "Asset class": "FX", "Add-on (sum)": 5.0},
                                              {"Regime": "CRR", "Asset class": "CO", "Add-on (sum)": 30.0}])
        self.assertEqual(board.status_rows(), [{"Status": "VALID", "Netting sets": 2},
                                               {"Status": "INCOMPLETE", "Netting sets": 1}])
        self.assertEqual(list(board.parameters), result.tables["parameters"])
        # A result without the table (an older run file) has no parameters, rather than invented ones.
        self.assertEqual(list(dashboard.build_dashboard(sample_result()).parameters), [])

    def test_status_and_check_counts(self) -> None:
        board = dashboard.build_dashboard(sample_result())
        self.assertEqual(board.status_counts, {"VALID": 2, "INCOMPLETE": 1})
        self.assertEqual(dict(board.diagnostics.counts), {"ERROR": 1, "WARNING": 2, "INFO": 0})
        self.assertEqual(len(board.diagnostics.lines), 3)

    def test_a_column_the_engine_did_not_supply_is_reported(self) -> None:
        result = sample_result()
        for row in result.tables["netting_sets"]:
            row.pop("PFE")
        board = dashboard.build_dashboard(result)
        self.assertEqual(board.missing_columns, ["PFE"])
        self.assertIsNone(board.netting_sets[0].figures.pfe)

    def test_an_empty_result_gives_an_empty_dashboard(self) -> None:
        result = sample_result()
        result.tables = {}
        board = dashboard.build_dashboard(result)
        self.assertEqual((board.netting_sets, board.totals, board.missing_columns), ([], [], []))

    def test_trace_follows_a_netting_set_and_a_trade_back(self) -> None:
        result = sample_result()
        trace = dashboard.trace_netting_set(result, "ns-a")
        self.assertEqual((len(trace.hedging_sets), len(trace.buckets), len(trace.trades)), (1, 1, 1))
        self.assertEqual(dashboard.trace_netting_set(result, "NS-X").trades, [])
        self.assertEqual(dashboard.trace_trade(result, "t-2"), {"TradeID": "T-2", "NettingSetID": "NS-B"})
        self.assertIsNone(dashboard.trace_trade(result, "T-9"))

    def test_the_terminal_view_shows_totals_top_netting_sets_and_checks(self) -> None:
        handle = RunService(ScriptedEngine(lambda r, c: sample_result())).start(
            RunRequest("v1", {}, {"Regime": "CRR"}), timeout_s=30)
        self.assertTrue(handle.wait(5))
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            run_cli.show_dashboard(handle)
        text = out.getvalue()
        self.assertIn("TOTAL CRR: RC 10.00  PFE 130.00  EAD 196.00", text)
        self.assertLess(text.index("NS-B"), text.index("NS-A"))
        self.assertIn("NS-C [CRR, INCOMPLETE]: RC n/a  PFE n/a  EAD n/a", text)
        self.assertIn("Checks: ERROR 1, WARNING 2, INFO 0", text)

    def test_number_reads_only_numbers(self) -> None:
        self.assertEqual(dashboard.number("1,234.5"), 1234.5)
        self.assertEqual(dashboard.number(3), 3.0)
        for value in (None, "", "n/a", True):
            self.assertIsNone(dashboard.number(value))
        self.assertEqual(dashboard.column_total([{"x": 1}, {"x": None}, {"x": "2"}], "x"), 3.0)
        self.assertIsNone(dashboard.column_total([{"x": None}], "x"))

    def test_the_dashboard_reads_a_result_of_the_excel_engine(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            workbook = folder / "SACCR.xlsm"
            workbook.write_bytes(b"workbook")
            for kind in ("NettingSets", "Trades"):
                (folder / f"{kind}.csv").write_text("a;b\n1;2\n", encoding="utf-8")
            processes = FakeProcesses()
            engine = ExcelVBAEngine(workbook, folder / "work", FakeFactory(FakeHost(processes)), processes,
                                    exit_wait_s=0.01)
            result = engine.run(RunRequest("e1", {"NettingSets": folder / "NettingSets.csv",
                                                  "Trades": folder / "Trades.csv"}), timeout_s=30)
        board = dashboard.build_dashboard(result)
        self.assertEqual(board.totals[0].label, "TOTAL CRR")
        self.assertEqual(board.netting_sets[0].figures, dashboard.Figures(10.0, 20.0, 42.0))
        self.assertEqual(board.missing_columns, [])


if __name__ == "__main__":
    unittest.main()
