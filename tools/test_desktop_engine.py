"""The Excel/VBA engine adapter of the desktop application, tested with a fake Excel host (#696).

Excel is not available here, and the adapter must be tested without it: ``FakeHost`` plays the
workbook's silent entry points and its output sheets. These tests are the MOCKED tests of the
acceptance criteria; the real Excel runs are a separate record (docs/desktop/ENGINE.md). Three
drift tests tie the adapter to the workbook source, so that a renamed parameter, entry point or
name fails here and not on a user's machine.
"""
from __future__ import annotations

import contextlib
import datetime as dt
import hashlib
import importlib
import io
import json
import os
import platform
import re
import sys
import tempfile
import threading
import time
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from typing import Any, Sequence

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))

from ksaccr_engine import contract, excel_engine  # noqa: E402
from ksaccr_engine.contract import (  # noqa: E402
    STEPS,
    CancelToken,
    EngineError,
    FxRate,
    RunProgress,
    RunRequest,
    SupervisoryFactor,
)
from ksaccr_engine.excel_engine import (  # noqa: E402
    ExcelVBAEngine,
    HostError,
    PidRegistry,
    parse_result_line,
)

CONFIG = ROOT / "src" / "core" / "CORE_Config.bas"
M_MAIN = ROOT / "src" / "workbook" / "M_Main.bas"
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"

NS_HEADERS = ["NettingSetID", "Counterparty", "RC", "PFE", "EAD", "Status"]
CHECK_HEADERS = ["Severity", "Sheet", "Code", "Message"]


class FakeProcesses:
    """The operating system as the adapter sees it: which processes run, and which are Excel."""

    def __init__(self) -> None:
        self.running: dict[int, bool] = {}     # pid -> is Excel
        self.started: dict[int, float] = {}    # pid -> creation time, when it differs from the default
        self.killed: list[int] = []
        self.exits_on_wait = True

    def alive(self, pid: int) -> bool:
        return pid in self.running

    def is_excel(self, pid: int) -> bool:
        return self.running.get(pid, False)

    def wait_exit(self, pid: int, timeout_s: float) -> bool:
        return pid not in self.running or self.exits_on_wait

    def created(self, pid: int) -> float | None:
        return self.started.get(pid, 1000.0 + pid) if pid in self.running else None

    def kill(self, pid: int) -> None:
        self.killed.append(pid)
        self.running.pop(pid, None)


HISTORY_HEADERS = {
    "RunHistory": "reference_date;regime;ead;rc;pfe;netting_sets;trade_legs;input_fingerprint;recorded_at",
    "ResultsHistory": "reference_date;regime;netting_set;counterparty;report_category;intragroup;margined;rc;pfe;"
                      "ead;addon_ir;addon_fx;addon_cr;addon_eq;addon_co;addon_ot;input_fingerprint"}
HISTORY_EARLIER = {
    "RunHistory": "2026-06-30;CRR;40;10;20;1;2;0A1B;2026-07-01 09:00:00",
    "ResultsHistory": "2026-06-30;CRR;NS1;CP1;BANK;N;N;10;20;40;20;0;0;0;0;0;0A1B"}
HISTORY_RECORDED = {
    "RunHistory": "2026-09-30;CRR;42;10;20;1;2;7F00;2026-10-01 09:00:00",
    "ResultsHistory": "2026-09-30;CRR;NS1;CP1;BANK;N;N;10;20;42;20;0;0;0;0;0;7F00"}


class FakeHost:
    """A workbook that answers the silent entry points; ``script`` overrides any answer."""

    def __init__(self, processes: FakeProcesses, script: dict[str, Any] | None = None) -> None:
        self.processes = processes
        self.script = script or {}
        self.calls: list[tuple[str, tuple[Any, ...]]] = []
        self.values: dict[str, Any] = {}
        self.blocks: dict[str, list[list[Any]]] = {
            "FX_Table": [["EUR", "Euro", 1.0], ["USD", "US dollar", 1.1], ["GBP", "Pound", 0.85], [None, None, None]],
            # The supervisory-factor table below its header SF_Key: key, class, category, factor, correlation, option
            # volatility; IR has no correlation, and CR_AAA is listed twice with the same values, as the workbook
            # accepts.
            "SF_Table": [["IR", "IR", None, 0.005, None, 0.5], ["CR_AAA", "CR", "AAA", 0.0038, 0.5, 1.0],
                         ["EQ_SINGLE", "EQ", "SINGLE", 0.32, 0.5, 1.2], ["CR_AAA", "CR", "AAA", 0.0038, 0.5, 1.0],
                         [None, None, None, None, None, None]],
            # The parameter list from its header cell, then the first row without a code, then another table.
            "Params_Code": [["Code", "Description", "Value", "Reference"],
                            ["AsOfDate", "Reporting date", 46295.0, None],
                            ["ReportingCcy", "Reporting currency", "EUR", None],
                            ["Alpha", "Alpha multiplier", 1.4, "CRE52.1"],
                            [None, None, None, None],
                            ["SF_Key", "Asset class", "Category", "Supervisory factor"]]}
        self.written: list[tuple[str, int, int, list[list[Any]]]] = []
        self.pid = 4242
        self.closed = False
        self.macro_security = ""
        self.opened: Path | None = None
        self.names = set(excel_engine.REQUIRED_NAMES)
        self.release = threading.Event()
        # The recorded runs of the engine's copy, as lines of their files: one earlier run of each.
        self.history: dict[str, list[str]] = {kind: [line] for kind, line in HISTORY_EARLIER.items()}

    def start(self, macro_security: str) -> None:
        self.macro_security = macro_security
        self.processes.running[self.pid] = True

    def version_text(self) -> str:
        return "Excel 16.0 build 1"

    def open_workbook(self, path: Path) -> None:
        self.opened = path
        self.calls.append(("open", (path.name,)))

    def run_auto_open(self) -> None:
        self.calls.append(("auto_open", ()))

    def run_macro(self, name: str, *args: Any) -> str:
        self.calls.append((name, args))
        if name in self.script:
            answer = self.script[name]
            if isinstance(answer, Exception):
                raise answer
            if callable(answer):
                return str(answer(*args))
            return str(answer)
        answer = {
            "M_Main.ResultsStatus": "NONE",
            "M_Main.ImportCsv_Silent": "RESULT=LOADED; records=2; file=x",
            "M_Main.ImportBankCsv_Silent": "RESULT=LOADED; records=2; file=x",
            "M_Main.ValidateStaging_Silent": "RESULT=VALID; errors=0; nettingsets=1; trades=2",
            "M_Main.CommitStaging_Silent": "RESULT=COMMITTED; nettingsets=1; trades=2",
            "M_Main.RunSACCR_Silent": "RESULT=OK; operation=run; errors=0; warnings=1; total_ead_crr=123.5",
            "M_Main.ExportEvidence_Silent": self._evidence,
            "M_Main.RebaseFxTable_Silent": lambda code: f"RESULT=UNCHANGED; currency={code}",
            "M_Main.ImportRunHistory_Silent": "RESULT=LOADED; records=1; file=x",
            "M_Main.ImportResultsHistory_Silent": "RESULT=LOADED; records=1; file=x",
            "M_Main.RecordRun_Silent": self._record,
            "M_Main.ExportRunHistory_Silent": lambda path: self._export("RunHistory", path),
            "M_Main.ExportResultsHistory_Silent": lambda path: self._export("ResultsHistory", path),
        }[name]
        return str(answer(*args)) if callable(answer) else str(answer)

    def _record(self, replace: bool) -> str:
        # As the workbook: the rows of the run's reference date and regime are replaced
        for kind, line in HISTORY_RECORDED.items():
            self.history[kind] = [row for row in self.history[kind] if not row.startswith("2026-09-30;CRR;")]
            self.history[kind].append(line)
        return "RESULT=RECORDED; rows=1; detail=1; replaced=0; date=2026-09-30"

    def _export(self, kind: str, path: str) -> str:
        if not self.history[kind]:
            return "RESULT=REFUSED; reason=" + kind + " holds no row"
        Path(path).write_text("\n".join([HISTORY_HEADERS[kind]] + self.history[kind]) + "\n", encoding="utf-8")
        return f"RESULT=OK; records={len(self.history[kind])}; file={path}"

    def _evidence(self, path: str) -> str:
        Path(path).write_text("evidence\n", encoding="utf-8")
        return "RESULT=OK; lines=1; file=" + path

    def has_name(self, name: str) -> bool:
        return name in self.names

    def set_name_value(self, name: str, value: Any) -> None:
        self.calls.append(("set", (name, value)))
        self.values[name] = value

    def set_events(self, enabled: bool) -> None:
        self.calls.append(("events", (enabled,)))

    def read_block(self, name: str, row_offset: int, rows: int, columns: int) -> list[list[Any]]:
        block = [list(r) for r in self.blocks[name]]
        block += [[None] * columns for _ in range(max(rows - len(block), 0))]
        return [r[:columns] for r in block[:rows]]

    def write_block(self, name: str, row_offset: int, column_offset: int, rows: Sequence[Sequence[Any]]) -> None:
        self.calls.append(("write", (name, row_offset, column_offset)))
        self.written.append((name, row_offset, column_offset, [list(r) for r in rows]))

    def read_table(self, sheet: str, first_header: str) -> tuple[list[str], list[list[Any]]]:
        scripted: dict[str, tuple[list[str], list[list[Any]]]] = self.script.get("tables", {})
        if sheet in scripted:
            return scripted[sheet]
        tables: dict[str, tuple[list[str], list[list[Any]]]] = {
            "Results": (NS_HEADERS + ["Margined", "Regime"], [
                ["NS1", "CP1", 10.0, 20.0, 42.0, "VALID", "N", "CRR"],
                ["TOTAL CRR", None, 10.0, 20.0, 42.0, None, None, None]]),
            "HedgingSets": (["NettingSetID", "Asset class", "Hedging set"], [["NS1", "IR", "EUR"]]),
            "Buckets": (["NettingSetID", "Asset class", "Hedging set"], [["NS1", "IR", "EUR"]]),
            "TradeCalc": (["TradeID", "NettingSetID", "Status"], [["T1", "NS1", "OK"], ["T2", "NS1", "OK"]]),
            "Checks": (CHECK_HEADERS, [["WARNING", "Trades", "TRD-X", "a warning"]]),
        }
        return tables.get(sheet, ([], []))

    def read_range(self, sheet: str, address: str) -> list[list[Any]]:
        """A scripted area (``ranges``: (sheet, address) -> rows or an exception), blank cells otherwise."""
        answer = self.script.get("ranges", {}).get((sheet, address))
        if isinstance(answer, Exception):
            raise answer
        return [list(r) for r in answer] if answer is not None else [[None]]

    def close(self) -> None:
        self.closed = True
        if self.processes.exits_on_wait:
            self.processes.running.pop(self.pid, None)


class FakeFactory:
    def __init__(self, host: FakeHost, available: contract.Availability | None = None) -> None:
        self.host = host
        self._available = available or contract.Availability(True)
        self.created = 0

    def availability(self) -> contract.Availability:
        return self._available

    def create(self) -> FakeHost:
        self.created += 1
        return self.host


class EngineTest(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.tmp = Path(self._tmp.name)
        self.workbook = self.tmp / "SACCR.xlsm"
        self.workbook.write_bytes(b"workbook")
        self.inputs = {}
        for kind in ("NettingSets", "Trades"):
            self.inputs[kind] = self.tmp / f"{kind}.csv"
            self.inputs[kind].write_text("a,b\n1,2\n", encoding="utf-8")
        self.processes = FakeProcesses()

    def engine(self, host: FakeHost | None = None, **options: Any) -> tuple[ExcelVBAEngine, FakeHost]:
        host = host or FakeHost(self.processes)
        options.setdefault("exit_wait_s", 0.01)
        engine = ExcelVBAEngine(self.workbook, self.tmp / "work", FakeFactory(host), self.processes, **options)
        return engine, host

    def request(self, **changes: Any) -> RunRequest:
        values: dict[str, Any] = {"run_id": "r1", "inputs": dict(self.inputs)}
        values.update(changes)
        return RunRequest(**values)

    def macro_names(self, host: FakeHost) -> list[str]:
        return [name for name, _ in host.calls if name.startswith("M_Main.")]


class DriftTest(unittest.TestCase):
    def test_parameter_codes_equal_the_workbooks(self) -> None:
        text = CONFIG.read_text(encoding="cp1252")
        codes = re.findall(r'Public Const PRM_(?!CODE_HEADER|VALUE_HEADER)[A-Z0-9_]+\s+As String = "([A-Za-z0-9]+)"', text)
        self.assertEqual(sorted(codes), sorted(excel_engine.PARAMETER_CODES))

    def test_entry_points_exist_and_are_public_functions(self) -> None:
        text = M_MAIN.read_text(encoding="cp1252")
        for macro in (excel_engine.MACRO_PROBE, excel_engine.MACRO_IMPORT, excel_engine.MACRO_IMPORT_BANK,
                      excel_engine.MACRO_VALIDATE, excel_engine.MACRO_COMMIT, excel_engine.MACRO_RUN,
                      excel_engine.MACRO_EVIDENCE):
            module, _, function = macro.partition(".")
            self.assertEqual(module, "M_Main")
            self.assertRegex(text, rf"(?m)^Public Function {function}\b", macro)

    def test_auto_open_exists_for_the_adapter_to_call(self) -> None:
        self.assertRegex(M_MAIN.read_text(encoding="cp1252"), r"(?m)^Public Sub Auto_Open\(\)")
        from ksaccr_engine import excel_com
        self.assertEqual(excel_com.AUTO_OPEN_MACRO, "M_Main.Auto_Open")

    def test_import_kinds_are_the_workbooks(self) -> None:
        text = M_MAIN.read_text(encoding="cp1252")
        for kind in excel_engine.DIRECT_KINDS + excel_engine.STAGED_KINDS:
            self.assertIn(f'Case "{kind}"', text, kind)
        self.assertEqual(set(excel_engine.DIRECT_KINDS + excel_engine.STAGED_KINDS), set(contract.INPUT_KINDS))

    def test_template_has_the_names_and_the_headers(self) -> None:
        with zipfile.ZipFile(TEMPLATE) as archive:
            workbook = archive.read("xl/workbook.xml").decode("utf-8")
            strings = archive.read("xl/sharedStrings.xml").decode("utf-8")
        defined = set(re.findall(r'<definedName name="([^"]+)"', workbook))
        for name in excel_engine.REQUIRED_NAMES + excel_engine.PARAMETER_CODES:
            self.assertIn(name, defined, name)
        for sheet, headers in excel_engine.REQUIRED_HEADERS.items():
            for header in headers:
                self.assertRegex(strings, rf"<t[^>]*>{re.escape(header)}</t>", f"{sheet}: {header}")

    def test_no_qt_or_com_import_at_module_level(self) -> None:
        for module in ("contract.py", "excel_engine.py"):
            text = (ROOT / "desktop" / "ksaccr_engine" / module).read_text(encoding="utf-8")
            self.assertNotRegex(text, r"(?m)^(?:import|from) (?:PySide6|win32|pythoncom|pywintypes)", module)


class ComHostTest(unittest.TestCase):
    """The parts of the real host that need neither Windows nor Excel."""

    def test_it_says_why_it_cannot_run_here(self) -> None:
        from ksaccr_engine import excel_com
        if platform.system() != "Windows":
            availability = excel_com.ComExcelFactory().availability()
            self.assertFalse(availability.available)
            self.assertIn("Windows", availability.reason)

    def test_com_errors_are_classified(self) -> None:
        from ksaccr_engine import excel_com

        class FakeComError(Exception):
            def __init__(self, text: str, hresult: int) -> None:
                super().__init__(text)
                self.hresult = hresult

        disabled = excel_com._classify(FakeComError(
            "Cannot run the macro 'x'. The macro may not be available in this workbook or all macros "
            "may be disabled.", -2147352567))
        self.assertEqual(disabled.kind, "macros-disabled")
        xlm = excel_com._classify(FakeComError(
            "Excel 4.0 (XLM) macros have been disabled due to your security settings.", -2147352567))
        self.assertEqual(xlm.kind, "macros-disabled")
        self.assertEqual(excel_com._classify(FakeComError("RPC server is unavailable", -2147023174)).kind, "killed")
        self.assertEqual(excel_com._classify(FakeComError("other", -1)).kind, "other")

    def test_one_cell_and_many_cells_read_alike(self) -> None:
        from ksaccr_engine import excel_com
        self.assertEqual(excel_com._as_rows(5.0, 1, 1), [[5.0]])
        self.assertEqual(excel_com._as_rows(((1, 2), (3, 4)), 2, 2), [[1, 2], [3, 4]])


class CommandLineTest(unittest.TestCase):
    """The two commands that run the real Excel, as far as they go without it."""

    @unittest.skipIf(platform.system() == "Windows", "the engine may be available here")
    def test_without_windows_each_command_returns_its_unavailable_code(self) -> None:
        from ksaccr_app import run_cli
        live_check = importlib.import_module("ksaccr_engine.live_check")
        for main, code in ((run_cli.main, 3), (live_check.main, 2)):
            with tempfile.TemporaryDirectory() as folder, contextlib.redirect_stdout(io.StringIO()) as output:
                self.assertEqual(main(["--workbook", "none.xlsm", "--work-dir", folder]), code)
            self.assertIn("UNAVAILABLE: ", output.getvalue())

    def test_the_results_of_two_runs_differ_in_their_record_time_only(self) -> None:
        live_check = importlib.import_module("ksaccr_engine.live_check")

        def digest(recorded_at: str, ead: float) -> str:
            return str(live_check._digest(SimpleNamespace(summary={"RESULT": "OK", "macro_security": "any"}, tables={
                "Results": [{"EAD": ead}], "run_history": [{"reference_date": "2026-09-30", "recorded_at": recorded_at}]})))

        self.assertEqual(digest("2026-09-30T10:00:00", 1.0), digest("2026-09-30T10:05:00", 1.0))
        self.assertNotEqual(digest("2026-09-30T10:00:00", 1.0), digest("2026-09-30T10:00:00", 2.0))


@unittest.skipUnless(platform.system() == "Windows" and os.environ.get("KSACCR_ENGINE_WORKBOOK"),
                     "real Excel run: needs Windows, Excel and KSACCR_ENGINE_WORKBOOK (docs/desktop/ENGINE.md)")
class LiveExcelTest(unittest.TestCase):
    """The only test that starts a real Excel; the record of a run is kept with the candidate."""

    def test_real_excel_runs_and_leaves_nothing_behind(self) -> None:
        live_check = importlib.import_module("ksaccr_engine.live_check")    # Windows only: not type-checked
        with tempfile.TemporaryDirectory() as folder:
            code = live_check.main(["--workbook", os.environ["KSACCR_ENGINE_WORKBOOK"], "--work-dir", folder])
        self.assertEqual(code, 0)


class LiveFixtureTest(unittest.TestCase):
    """The synthetic portfolio of the real-Excel check is valid for the template's factor table."""

    def test_fixtures_pass_the_contract_and_the_context(self) -> None:
        sys.path.insert(0, str(ROOT / "tools"))
        import csv_contract as csv  # noqa: PLC0415
        fixtures = ROOT / "desktop" / "ksaccr_engine" / "live_fixtures"
        contract_ = csv.load_contract(ROOT)
        params = json.loads((ROOT / "desktop" / "preview" / "demo_params.json").read_text(encoding="utf-8"))
        records: dict[str, list[tuple[int, dict[str, str]]]] = {}
        for kind, name in (("NettingSets", "netting-sets.csv"), ("Trades", "trades.csv")):
            records[kind], findings = csv.validate_records((fixtures / name).read_bytes(), kind, contract_,
                                                           None, None, True)
            self.assertEqual(findings, [], name)
        _, findings = csv.validate((fixtures / "counterparties.csv").read_bytes(), "Counterparties", contract_)
        self.assertEqual(findings, [])
        sets = {row["netting_set_id"]: row.get("regime_override", "") for _, row in records["NettingSets"]}
        self.assertEqual(csv.check_portfolio(records["Trades"], list(sets), contract_), [])
        context = {"as_of": "2026-09-30", "reporting_currency": "EUR", "regime": "CRR",
                   "currencies": [row["code"] for row in params["fx_table"]],
                   "factors": {row["key"]: "" if row["regimes"] == "BOTH" else row["regimes"]
                               for row in params["sf_table"]}}
        self.assertEqual(csv.check_context(records["Trades"], sets, context, contract_), [])


class CompileTest(unittest.TestCase):
    def test_every_module_of_the_package_compiles(self) -> None:
        for path in sorted((ROOT / "desktop" / "ksaccr_engine").glob("*.py")):
            compile(path.read_text(encoding="utf-8"), str(path), "exec")


class ParseTest(unittest.TestCase):
    def test_result_line(self) -> None:
        fields = parse_result_line("RESULT=OK; operation=run; codes=A,B; file=C:\\x=y.csv")
        self.assertEqual(fields["RESULT"], "OK")
        self.assertEqual(fields["codes"], "A,B")
        self.assertEqual(fields["file"], "C:\\x=y.csv")

    def test_error_code_must_be_known(self) -> None:
        with self.assertRaises(ValueError):
            EngineError("NOPE", "x")


class RunTest(EngineTest):
    def test_the_parameter_set_the_run_used_is_read_back(self) -> None:
        # From the header cell Params_Code down to the first row without a code: the table below is not read,
        # and the reporting date comes back as an ISO date, not as Excel's serial number (#698).
        engine, _ = self.engine()
        result = engine.run(self.request(), timeout_s=30)
        self.assertEqual(result.tables["parameters"], [
            {"Code": "AsOfDate", "Description": "Reporting date", "Value": "2026-09-30", "Reference": None},
            {"Code": "ReportingCcy", "Description": "Reporting currency", "Value": "EUR", "Reference": None},
            {"Code": "Alpha", "Description": "Alpha multiplier", "Value": 1.4, "Reference": "CRE52.1"}])

    def test_a_parameter_list_without_its_headers_is_refused(self) -> None:
        engine, host = self.engine()
        host.blocks["Params_Code"] = [["Key", "Description", "Amount", "Reference"], ["Alpha", "", 1.4, None]]
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30)
        self.assertEqual(caught.exception.code, contract.ENGINE_FAILED)
        self.assertIn("Code, Value", caught.exception.message)
        self.assertTrue(host.closed)

    def test_the_recorded_runs_go_in_before_the_run_and_its_own_records_come_out(self) -> None:
        engine, host = self.engine()
        files = {}
        for kind, line in HISTORY_EARLIER.items():
            files[kind] = self.tmp / f"{kind}.csv"
            files[kind].write_text(HISTORY_HEADERS[kind] + "\n" + line + "\n", encoding="utf-8")
        result = engine.run(self.request(history=files), timeout_s=30)
        names = self.macro_names(host)
        self.assertLess(names.index("M_Main.CommitStaging_Silent"), names.index("M_Main.ImportRunHistory_Silent"))
        self.assertLess(names.index("M_Main.ImportResultsHistory_Silent"), names.index("M_Main.RunSACCR_Silent"))
        self.assertIn(("M_Main.RecordRun_Silent", (True,)), host.calls)
        self.assertTrue(result.summary["record"].startswith("RESULT=RECORDED"))
        # Only the run's own records: the earlier run of the files is left out.
        self.assertEqual([(r["reference_date"], r["ead"]) for r in result.tables["run_history"]], [("2026-09-30", "42")])
        self.assertEqual([r["netting_set"] for r in result.tables["results_history"]], ["NS1"])
        self.assertEqual(result.tables["results_history"][0]["report_category"], "BANK")

    def test_a_run_recorded_again_with_the_same_inputs_keeps_its_detail(self) -> None:
        # Codex on #1031: the detail rows of a run recorded again are equal to the earlier ones, so a diff of the
        # rows alone would return none, and recording that result would drop the run's netting sets
        host = FakeHost(self.processes)
        host.history["RunHistory"].append(HISTORY_RECORDED["RunHistory"].replace("09:00:00", "08:00:00"))
        host.history["ResultsHistory"].append(HISTORY_RECORDED["ResultsHistory"])
        engine, host = self.engine(host)
        result = engine.run(self.request(), timeout_s=30)
        self.assertEqual([row["recorded_at"] for row in result.tables["run_history"]], ["2026-10-01 09:00:00"])
        self.assertEqual([row["netting_set"] for row in result.tables["results_history"]], ["NS1"])

    def test_a_run_the_workbook_will_not_record_has_no_records(self) -> None:
        engine, host = self.engine(FakeHost(self.processes, {"M_Main.RecordRun_Silent": "RESULT=REFUSED; reason=x"}))
        result = engine.run(self.request(), timeout_s=30)
        self.assertEqual(result.summary["record"], "RESULT=REFUSED; reason=x")
        self.assertNotIn("run_history", result.tables)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(history={"Unknown": self.inputs["Trades"]}), timeout_s=30)
        self.assertEqual(caught.exception.code, contract.INPUT_REJECTED)

    def test_happy_path_order_tables_and_cleanup(self) -> None:
        engine, host = self.engine(evidence_dir=self.tmp / "evidence")
        result = engine.run(self.request(settings={"AsOfDate": dt.date(2026, 9, 30), "Regime": "CRR",
                                                   "IRBucketOffset": True}), timeout_s=30)
        self.assertEqual(result.status, "OK")
        self.assertEqual(result.summary["total_ead_crr"], "123.5")
        self.assertEqual(result.summary["macro_security"], "TRUST_CENTER")
        self.assertEqual([r["NettingSetID"] for r in result.tables["netting_sets"]], ["NS1"])
        self.assertEqual([r["NettingSetID"] for r in result.tables["totals"]], ["TOTAL CRR"])
        self.assertEqual(result.tables["netting_sets"][0]["EAD"], 42.0)
        self.assertEqual(len(result.tables["trades"]), 2)
        self.assertEqual(result.engine.engine, "excel-vba")
        self.assertEqual(result.engine.host, "Excel 16.0 build 1")
        # The settings come before the inputs, the inputs before the validation, then run, then evidence.
        order = [name for name, _ in host.calls]
        self.assertLess(order.index("set"), order.index("M_Main.ImportCsv_Silent"))
        # Auto_Open protects the sheets for the user interface only: it runs before anything is written.
        self.assertLess(order.index("M_Main.ResultsStatus"), order.index("auto_open"))
        self.assertLess(order.index("auto_open"), order.index("set"))
        self.assertEqual(self.macro_names(host), [
            "M_Main.ResultsStatus", "M_Main.ImportCsv_Silent", "M_Main.ImportCsv_Silent",
            "M_Main.ValidateStaging_Silent", "M_Main.CommitStaging_Silent", "M_Main.RunSACCR_Silent",
            "M_Main.ExportEvidence_Silent", "M_Main.ExportRunHistory_Silent", "M_Main.ExportResultsHistory_Silent",
            "M_Main.RecordRun_Silent", "M_Main.ExportRunHistory_Silent", "M_Main.ExportResultsHistory_Silent"])
        self.assertEqual(host.values["AsOfDate"], 46295.0)    # 2026-09-30 as an Excel date
        self.assertIs(host.values["IRBucketOffset"], True)
        self.assertTrue(result.evidence and result.evidence.is_file())
        # Cleanup: closed, no process left, nothing recorded, run folder gone.
        self.assertTrue(host.closed)
        self.assertEqual(self.processes.running, {})
        self.assertEqual(engine.clean_stale_processes(), [])
        self.assertEqual(list((self.tmp / "work" / "runs").iterdir()), [])

    def test_the_users_workbook_is_never_opened_or_changed(self) -> None:
        before = hashlib.sha256(self.workbook.read_bytes()).hexdigest()
        engine, host = self.engine()
        engine.run(self.request(), timeout_s=30)
        self.assertEqual(hashlib.sha256(self.workbook.read_bytes()).hexdigest(), before)
        self.assertIsNotNone(host.opened)
        self.assertNotEqual(host.opened, self.workbook)
        self.assertEqual(host.opened.name, "SACCR.xlsm")    # type: ignore[union-attr]

    def test_counterparties_and_bank_files_load_before_the_staged_ones(self) -> None:
        self.inputs["Counterparties"] = self.tmp / "cp.csv"
        self.inputs["Counterparties"].write_text("a\n1\n", encoding="utf-8")
        engine, host = self.engine()
        engine.run(self.request(inputs=self.inputs), timeout_s=30)
        macros = self.macro_names(host)
        self.assertLess(macros.index("M_Main.ImportBankCsv_Silent"), macros.index("M_Main.ImportCsv_Silent"))
        bank = [args for name, args in host.calls if name == "M_Main.ImportBankCsv_Silent"][0]
        self.assertEqual((bank[0], bank[2]), ("Counterparties", True))

    def test_session_low_is_passed_only_when_chosen(self) -> None:
        engine, host = self.engine(macro_security="SESSION_LOW")
        result = engine.run(self.request(), timeout_s=30)
        self.assertEqual(host.macro_security, "SESSION_LOW")
        self.assertEqual(result.summary["macro_security"], "SESSION_LOW")
        engine, host = self.engine()
        engine.run(self.request(), timeout_s=30)
        self.assertEqual(host.macro_security, "TRUST_CENTER")
        with self.assertRaises(ValueError):
            self.engine(macro_security="OFF")

    def test_a_rejected_file_is_input_rejected_and_excel_is_closed(self) -> None:
        host = FakeHost(self.processes, {"M_Main.ImportCsv_Silent": "RESULT=REJECTED; findings=2; first=CSV-X|2|1|a"})
        engine, _ = self.engine(host)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30)
        self.assertEqual(caught.exception.code, "INPUT-REJECTED")
        self.assertIn("CSV-X", caught.exception.detail)
        self.assertTrue(host.closed)
        self.assertEqual(self.processes.running, {})

    def test_invalid_staging_is_input_rejected(self) -> None:
        host = FakeHost(self.processes, {"M_Main.ValidateStaging_Silent": "RESULT=INVALID; errors=3; first=X|A1"})
        engine, _ = self.engine(host)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30)
        self.assertEqual(caught.exception.code, "INPUT-REJECTED")
        self.assertNotIn("M_Main.CommitStaging_Silent", self.macro_names(host))

    def test_a_stopped_run_is_run_stopped_with_the_findings(self) -> None:
        host = FakeHost(self.processes, {"M_Main.RunSACCR_Silent": "RESULT=STOPPED; operation=run; errors=1"})
        engine, _ = self.engine(host)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30)
        self.assertEqual(caught.exception.code, "RUN-STOPPED")
        self.assertIn("TRD-X", caught.exception.detail)

    def test_disabled_macros_are_engine_unavailable_and_nothing_is_bypassed(self) -> None:
        host = FakeHost(self.processes, {"M_Main.ResultsStatus": HostError("macros-disabled", "Cannot run the macro")})
        engine, _ = self.engine(host)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30)
        self.assertEqual(caught.exception.code, "ENGINE-UNAVAILABLE")
        self.assertIn("does not change", caught.exception.message)
        self.assertIn("XLM", caught.exception.message)
        self.assertEqual(host.macro_security, "TRUST_CENTER")
        self.assertTrue(host.closed)

    def test_a_workbook_without_the_names_is_not_an_engine(self) -> None:
        host = FakeHost(self.processes)
        host.names.discard("Params_Code")
        engine, _ = self.engine(host)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30)
        self.assertEqual(caught.exception.code, "ENGINE-UNAVAILABLE")
        self.assertEqual(self.macro_names(host), [])

    def test_missing_output_column_is_engine_failed(self) -> None:
        host = FakeHost(self.processes, {"tables": {"Results": (["NettingSetID", "RC"], [])}})
        engine, _ = self.engine(host)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30)
        self.assertEqual(caught.exception.code, "ENGINE-FAILED")
        self.assertIn("PFE", caught.exception.message)

    def test_an_unexpected_error_is_engine_failed_with_its_text(self) -> None:
        host = FakeHost(self.processes, {"M_Main.RunSACCR_Silent": RuntimeError("boom")})
        engine, _ = self.engine(host)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30)
        self.assertEqual(caught.exception.code, "ENGINE-FAILED")
        self.assertIn("boom", caught.exception.detail)
        self.assertTrue(host.closed)

    def test_timeout_ends_the_excel_process_and_reports_it(self) -> None:
        processes = self.processes
        host = FakeHost(processes)

        def hang(*_args: Any) -> str:
            host.release.wait(5)
            raise HostError("killed", "RPC server unavailable")

        host.script["M_Main.RunSACCR_Silent"] = hang
        original_kill = processes.kill

        def kill(pid: int) -> None:
            original_kill(pid)
            host.release.set()

        processes.kill = kill    # type: ignore[method-assign]
        engine, _ = self.engine(host)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=0.2)
        self.assertEqual(caught.exception.code, "ENGINE-TIMEOUT")
        self.assertIn(4242, processes.killed)
        self.assertEqual(processes.running, {})

    def test_cancel_during_the_run_ends_excel_and_reports_it(self) -> None:
        processes = self.processes
        host = FakeHost(processes)
        token = CancelToken()
        started = threading.Event()

        def hang(*_args: Any) -> str:
            started.set()
            host.release.wait(5)
            raise HostError("killed", "RPC server unavailable")

        host.script["M_Main.RunSACCR_Silent"] = hang
        original_kill = processes.kill

        def kill(pid: int) -> None:
            original_kill(pid)
            host.release.set()

        processes.kill = kill    # type: ignore[method-assign]
        engine, _ = self.engine(host)
        def cancel_when_started() -> None:
            started.wait(5)
            token.cancel()

        threading.Thread(target=cancel_when_started, daemon=True).start()
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30, cancel=token)
        self.assertEqual(caught.exception.code, "RUN-CANCELLED")
        self.assertIn(4242, processes.killed)
        self.assertEqual(processes.running, {})
        self.assertTrue(host.closed)

    def test_a_token_cancelled_before_the_start_runs_nothing(self) -> None:
        token = CancelToken()
        token.cancel()
        engine, host = self.engine()
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30, cancel=token)
        self.assertEqual(caught.exception.code, "RUN-CANCELLED")
        self.assertEqual(host.calls, [])

    def test_a_cancel_after_the_run_changes_nothing(self) -> None:
        token = CancelToken()
        engine, _ = self.engine()
        result = engine.run(self.request(), timeout_s=30, cancel=token)
        token.cancel()
        self.assertEqual(result.status, "OK")
        self.assertEqual(self.processes.killed, [])

    def test_progress_reports_every_step_in_order(self) -> None:
        seen: list[RunProgress] = []
        engine, _ = self.engine()
        engine.run(self.request(), timeout_s=30, progress=seen.append)
        self.assertEqual([p.message for p in seen], list(STEPS))
        self.assertEqual([p.step for p in seen], list(range(1, len(STEPS) + 1)))
        self.assertTrue(all(p.total == len(STEPS) for p in seen))

    def test_a_failed_run_still_reports_the_closing_step(self) -> None:
        seen: list[RunProgress] = []
        host = FakeHost(self.processes, {"M_Main.RunSACCR_Silent": HostError("other", "boom")})
        engine, _ = self.engine(host)
        with self.assertRaises(EngineError):
            engine.run(self.request(), timeout_s=30, progress=seen.append)
        self.assertEqual(seen[-1].message, "Closing the engine")

    def test_events_are_off_while_the_settings_are_written(self) -> None:
        # A new reporting currency must not ask, in the invisible Excel, whether to rebase the FX table (#956).
        engine, host = self.engine()
        engine.run(self.request(settings={"ReportingCcy": "USD"}, fx_rates=[FxRate("USD", 1.0)],
                                holidays=[dt.date(2026, 12, 25)]), timeout_s=30)
        names = [name for name, _ in host.calls]
        first, last = names.index("events"), len(names) - 1 - names[::-1].index("events")
        self.assertEqual((host.calls[first], host.calls[last]), (("events", (False,)), ("events", (True,))))
        writes = [i for i, name in enumerate(names) if name in ("set", "write")]
        self.assertTrue(writes and all(first < i < last for i in writes), host.calls)
        # Turned on again when a write is refused: here a currency added to a full FX table.
        engine, host = self.engine()
        host.blocks["FX_Table"] = [[f"C{i:02d}", "", 1.0] for i in range(excel_engine.FX_ROWS)]
        with self.assertRaises(EngineError):
            engine.run(self.request(fx_rates=[FxRate("JPY", 160.0)]), timeout_s=30)
        self.assertEqual([args for name, args in host.calls if name == "events"], [(False,), (True,)])

    def test_a_new_currency_without_rates_rebases_the_workbook_s_table(self) -> None:
        # With events off, the workbook no longer offers the rebase: the adapter does it, silently (#959).
        engine, host = self.engine(FakeHost(self.processes, {
            "M_Main.RebaseFxTable_Silent": lambda code: f"RESULT=REBASED; currency={code}; divisor=1.16; rates=28"}))
        engine.run(self.request(settings={"ReportingCcy": "usd"}), timeout_s=30)
        names = [name for name, _ in host.calls]
        rebase = names.index("M_Main.RebaseFxTable_Silent")
        self.assertEqual(host.calls[rebase][1], ("USD",))
        self.assertLess(len(names) - 1 - names[::-1].index("events"), rebase)    # after events are on again
        self.assertLess(rebase, names.index("M_Main.ImportCsv_Silent"))           # before the inputs are read
        # A request with its own rates, or without a reporting currency, keeps the table as given.
        engine, host = self.engine()
        engine.run(self.request(settings={"ReportingCcy": "USD"}, fx_rates=[FxRate("USD", 1.0)]), timeout_s=30)
        engine.run(self.request(settings={}), timeout_s=30)
        self.assertNotIn("M_Main.RebaseFxTable_Silent", [name for name, _ in host.calls])
        # A refused rebase stops the run before it starts, with the workbook's reason.
        engine, host = self.engine(FakeHost(self.processes, {
            "M_Main.RebaseFxTable_Silent": "RESULT=REFUSED; reason=the rate of USD is a formula"}))
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(settings={"ReportingCcy": "USD"}), timeout_s=30)
        self.assertEqual(caught.exception.code, contract.INPUT_REJECTED)
        self.assertIn("the rate of USD is a formula", caught.exception.message)
        self.assertNotIn("M_Main.RunSACCR_Silent", [name for name, _ in host.calls])

    def test_a_progress_callback_that_raises_on_closing_does_not_stop_the_cleanup(self) -> None:
        def progress(update: RunProgress) -> None:
            if update.message == "Closing the engine":
                raise RuntimeError("the screen is gone")

        engine, host = self.engine()
        engine.run(self.request(), timeout_s=30, progress=progress)
        self.assertTrue(host.closed)
        self.assertEqual(self.processes.running, {})

    def test_a_close_that_blocks_is_ended_by_the_watchdog(self) -> None:
        processes = self.processes
        host = FakeHost(processes)

        def blocking_close() -> None:
            host.release.wait(5)    # Excel stopped answering: the COM call returns only when its process ends
            host.closed = True

        host.close = blocking_close    # type: ignore[method-assign]
        original_kill = processes.kill

        def kill(pid: int) -> None:
            original_kill(pid)
            host.release.set()

        processes.kill = kill    # type: ignore[method-assign]
        processes.exits_on_wait = False
        engine, _ = self.engine(host, exit_wait_s=0.2)
        started = time.monotonic()
        engine.run(self.request(), timeout_s=30)
        self.assertLess(time.monotonic() - started, 4)
        self.assertIn(host.pid, processes.killed)
        self.assertEqual(processes.running, {})

    def test_a_process_that_does_not_exit_is_ended(self) -> None:
        self.processes.exits_on_wait = False
        engine, host = self.engine()
        engine.run(self.request(), timeout_s=30)
        self.assertEqual(self.processes.killed, [host.pid])
        self.assertEqual(engine.clean_stale_processes(), [])

    def test_rejects_a_bad_request_before_starting_excel(self) -> None:
        engine, host = self.engine()
        cases = [
            self.request(inputs={"Trades": self.inputs["Trades"]}),
            self.request(inputs={**self.inputs, "Other": self.inputs["Trades"]}),
            self.request(inputs={**self.inputs, "Trades": self.tmp / "missing.csv"}),
            self.request(settings={"NotAParameter": 1}),
            self.request(parameter_overrides={"Typo": 1}),
            self.request(run_id="a/b"),
            self.request(contract_version=2),
            self.request(holidays=[dt.date(2026, 1, 1) + dt.timedelta(days=i) for i in range(101)]),
        ]
        for request in cases:
            with self.assertRaises(EngineError) as caught:
                engine.run(request, timeout_s=30)
            self.assertEqual(caught.exception.code, "INPUT-REJECTED")
        self.assertEqual(host.calls, [])

    def test_fx_rates_update_only_the_rate_column(self) -> None:
        engine, host = self.engine()
        engine.run(self.request(fx_rates=[FxRate("usd", 1.25)]), timeout_s=30)
        name, row_offset, column_offset, rows = host.written[0]
        self.assertEqual((name, row_offset, column_offset), ("FX_Table", 1, 2))
        self.assertEqual(rows, [[1.0], [1.25], [0.85]])
        self.assertEqual(len([entry for entry in host.written if entry[0] == "FX_Table"]), 1)

    def test_a_new_currency_is_added_below_the_last_row_of_the_fx_table(self) -> None:
        # #1003: code, description and rate on the first free row, the rates of the others beside their codes
        engine, host = self.engine()
        engine.run(self.request(fx_rates=[FxRate("USD", 1.2), FxRate("jpy", 160.0, " Japanese yen "),
                                          FxRate("NOK", 11.5)]), timeout_s=30)
        written = [entry for entry in host.written if entry[0] == "FX_Table"]
        self.assertEqual([entry[1:3] for entry in written], [(1, 2), (4, 0)])
        self.assertEqual(written[0][3], [[1.0], [1.2], [0.85]])
        self.assertEqual(written[1][3], [["JPY", "Japanese yen", 160.0], ["NOK", None, 11.5]])

    def test_a_currency_beyond_the_rows_the_engine_reads_is_refused(self) -> None:
        engine, host = self.engine()
        host.blocks["FX_Table"] = [[f"C{i:02d}", "", 1.0] for i in range(excel_engine.FX_ROWS - 1)]
        engine.run(self.request(fx_rates=[FxRate("JPY", 160.0)]), timeout_s=30)    # the last row is free
        engine, host = self.engine()
        host.blocks["FX_Table"] = [[f"C{i:02d}", "", 1.0] for i in range(excel_engine.FX_ROWS)]
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(fx_rates=[FxRate("JPY", 160.0)]), timeout_s=30)
        self.assertEqual(caught.exception.code, "INPUT-REJECTED")
        self.assertIn(f"at most {excel_engine.FX_ROWS}", caught.exception.message)
        self.assertEqual([entry for entry in host.written if entry[0] == "FX_Table"], [])

    def test_a_bad_fx_rate_is_refused_before_excel_starts(self) -> None:
        for rates in ([FxRate("USD", 0.0)], [FxRate("USD", float("nan"))], [FxRate("US", 1.0)],
                      [FxRate("U1D", 1.0)], [FxRate("USD", 1.1), FxRate("usd", 1.2)], [FxRate("USD", True)]):
            engine, host = self.engine()
            with self.assertRaises(EngineError) as caught:
                engine.run(self.request(fx_rates=rates), timeout_s=30)
            self.assertEqual(caught.exception.code, "INPUT-REJECTED", rates)
            self.assertEqual(host.calls, [], rates)

    def test_factors_update_only_their_values_beside_their_key(self) -> None:
        # #1003: the factor, correlation and option volatility go beside the key, on every row of a key listed
        # twice; a value of None leaves its cell, and a row not named keeps its values.
        engine, host = self.engine()
        engine.run(self.request(factors=[SupervisoryFactor("ir", 0.006, None, 0.55),
                                         SupervisoryFactor("CR_AAA", 0.004, 0.45, None)]), timeout_s=30)
        written = [entry for entry in host.written if entry[0] == "SF_Table"]
        self.assertEqual(len(written), 1)
        name, row_offset, column_offset, rows = written[0]
        self.assertEqual((name, row_offset, column_offset), ("SF_Table", 1, 3))
        self.assertEqual(rows, [[0.006, None, 0.55], [0.004, 0.45, 1.0], [0.32, 0.5, 1.2], [0.004, 0.45, 1.0]])
        # Written with the workbook's events off, as the other settings are.
        calls = [call for call in host.calls if call[0] in ("events", "write")]
        self.assertEqual(calls[0], ("events", (False,)))
        self.assertEqual(calls[-1], ("events", (True,)))
        # Without factors the table is not touched.
        engine, host = self.engine()
        engine.run(self.request(), timeout_s=30)
        self.assertEqual([entry for entry in host.written if entry[0] == "SF_Table"], [])

    def test_a_factor_key_the_table_does_not_hold_is_refused(self) -> None:
        engine, host = self.engine()
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(factors=[SupervisoryFactor("CO_NEW", 0.2, 0.4, 0.7)]), timeout_s=30)
        self.assertEqual(caught.exception.code, "INPUT-REJECTED")
        self.assertIn("CO_NEW", caught.exception.message)
        self.assertEqual([entry for entry in host.written if entry[0] == "SF_Table"], [])

    def test_a_factor_out_of_the_workbook_s_range_is_refused_before_excel_starts(self) -> None:
        cases = [[SupervisoryFactor("IR", 1.5)], [SupervisoryFactor("IR", -0.1)],
                 [SupervisoryFactor("CR_AAA", None, 1.2)], [SupervisoryFactor("IR", None, None, 5.5)],
                 [SupervisoryFactor("IR", float("nan"))], [SupervisoryFactor("IR", True)],
                 [SupervisoryFactor("", 0.005)], [SupervisoryFactor("IR", 0.005), SupervisoryFactor("ir", 0.006)]]
        for factors in cases:
            engine, host = self.engine()
            with self.assertRaises(EngineError) as caught:
                engine.run(self.request(factors=factors), timeout_s=30)
            self.assertEqual(caught.exception.code, "INPUT-REJECTED", factors)
            self.assertEqual(host.calls, [], factors)
        # The bounds themselves are accepted.
        engine, host = self.engine()
        engine.run(self.request(factors=[SupervisoryFactor("IR", 1.0, None, 5.0),
                                         SupervisoryFactor("CR_AAA", 0.0, 0.0)]), timeout_s=30)
        self.assertEqual([entry[3] for entry in host.written if entry[0] == "SF_Table"],
                         [[[1.0, None, 5.0], [0.0, 0.0, 1.0], [0.32, 0.5, 1.2], [0.0, 0.0, 1.0]]])

    def test_holidays_are_written_sorted_and_padded(self) -> None:
        engine, host = self.engine()
        engine.run(self.request(holidays=[dt.date(2026, 12, 25), dt.date(2026, 1, 1)]), timeout_s=30)
        name, row_offset, column_offset, rows = host.written[0]
        self.assertEqual((name, row_offset, column_offset, len(rows)), ("Holiday_Table", 1, 0, 100))
        self.assertEqual([rows[0][0], rows[1][0], rows[2][0]], [46023.0, 46381.0, None])

    def test_the_engine_is_unavailable_without_a_usable_workbook(self) -> None:
        engine, _ = self.engine()
        self.assertTrue(engine.check_available().available)
        self.assertIn("sha256:", engine.version().version)
        self.workbook.unlink()
        self.assertFalse(engine.check_available().available)
        with self.assertRaises(EngineError) as caught:
            engine.run(self.request(), timeout_s=30)
        self.assertEqual(caught.exception.code, "ENGINE-UNAVAILABLE")
        other = ExcelVBAEngine(self.tmp / "a.xlsx", self.tmp / "work", FakeFactory(FakeHost(self.processes)),
                               self.processes)
        (self.tmp / "a.xlsx").write_bytes(b"x")
        self.assertIn(".xlsm", other.check_available().reason)

    def test_the_host_reason_is_passed_on(self) -> None:
        host = FakeHost(self.processes)
        engine = ExcelVBAEngine(self.workbook, self.tmp / "work",
                                FakeFactory(host, contract.Availability(False, "pywin32 missing")), self.processes)
        self.assertEqual(engine.check_available().reason, "pywin32 missing")


class RegistryTest(unittest.TestCase):
    def test_only_a_running_excel_that_was_recorded_is_ended(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            processes = FakeProcesses()
            processes.running = {10: True, 20: False}     # 10 is Excel, 20 is another program that took a pid
            registry = PidRegistry(Path(folder) / "p.json", processes)
            for pid in (10, 20, 30):                      # 30 is not running any more
                registry.add(pid)
            self.assertEqual(registry.clean_stale(), [10])
            self.assertEqual(processes.killed, [10])
            self.assertIn(20, processes.running)
            self.assertEqual(registry.clean_stale(), [])

    def test_a_reused_process_id_is_never_ended(self) -> None:
        # After a crash or a restart, the id of a recorded Excel can belong to the user's own Excel (#956).
        with tempfile.TemporaryDirectory() as folder:
            processes = FakeProcesses()
            processes.running = {10: True, 11: True}
            path = Path(folder) / "p.json"
            registry = PidRegistry(path, processes)
            registry.add(10)
            registry.add(11)
            processes.started[11] = 99999.0                  # 11 ended; a new Excel took its id
            self.assertEqual(registry.clean_stale(), [10])
            self.assertEqual(processes.killed, [10])
            self.assertIn(11, processes.running)
            # An entry of the earlier format, with no creation time, is forgotten, never ended.
            path.write_text('{"11": "2026-12-07T10:00:00"}', encoding="utf-8")
            self.assertEqual(registry.clean_stale(), [])
            self.assertEqual(processes.killed, [10])
            self.assertEqual(path.read_text(encoding="utf-8").strip(), "{}")

    def test_the_excel_of_a_running_application_is_never_ended(self) -> None:
        # Two instances share the data folder: the second must not end the first one's Excel (#959).
        with tempfile.TemporaryDirectory() as folder:
            processes = FakeProcesses()
            processes.running = {10: True, 11: True, 12: True, 500: False}
            path = Path(folder) / "p.json"
            registry = PidRegistry(path, processes)
            for pid in (10, 11, 12):
                registry.add(pid)
            data = json.loads(path.read_text(encoding="utf-8"))
            self.assertEqual(data["10"]["owner"], os.getpid())
            data["10"]["owner"], data["10"]["owner_created"] = 500, 1500.0       # an instance still running
            data["11"]["owner"], data["11"]["owner_created"] = 501, 1501.0       # an instance that has ended
            data["12"]["owner"], data["12"]["owner_created"] = 500, 777.0        # 500 is now another program
            path.write_text(json.dumps(data), encoding="utf-8")
            self.assertEqual(registry.clean_stale(), [11, 12])
            self.assertIn(10, processes.running)
            self.assertEqual(set(json.loads(path.read_text(encoding="utf-8"))), {"10"})
            # Once its application has ended, its Excel is stale and is ended.
            processes.running.pop(500)
            self.assertEqual(registry.clean_stale(), [10])

    def test_a_damaged_registry_is_treated_as_empty(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "p.json"
            path.write_text("{not json", encoding="utf-8")
            self.assertEqual(PidRegistry(path, FakeProcesses()).clean_stale(), [])


if __name__ == "__main__":
    unittest.main()
