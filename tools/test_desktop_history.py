"""The recorded runs and the pages of the engine workbook in the desktop window (#1014).

``ksaccr_app.history`` keeps the workbook's RunHistory and ResultsHistory as the files of the CSV contract, and
``ksaccr_app.views_display`` writes the parts of the workbook for the pages; both are plain Python and always run.
The window tests (History, Report views, Limits, Reconciliation, COREP, Basel vs CRR) need PySide6 and are skipped
where it is missing, as the shell's are. The engine is a fake: the demonstration engine with the parts and the
records an engine workbook writes.
"""
from __future__ import annotations

import dataclasses
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))
sys.path.insert(0, str(ROOT / "tools"))

import test_desktop_shell as shell_tests  # noqa: E402
from ksaccr_app import history as hs  # noqa: E402
from ksaccr_app import portfolio as pf  # noqa: E402
from ksaccr_app import views_display as vd  # noqa: E402
from ksaccr_desktop import demo  # noqa: E402
from ksaccr_engine import workbook_views as views  # noqa: E402
from ksaccr_engine.contract import RunRequest, RunResult  # noqa: E402

CONTRACT = pf.load_contract()
QT = shell_tests.QT
setUpModule = shell_tests.setUpModule
tearDownModule = shell_tests.tearDownModule


def run_row(date: str, regime: str = "CRR", ead: str = "100") -> dict[str, str]:
    return {"reference_date": date, "regime": regime, "ead": ead, "rc": "40", "pfe": "60", "netting_sets": "1",
            "trade_legs": "2", "input_fingerprint": "0A1B", "recorded_at": f"{date} 09:00:00"}


def detail_row(date: str, netting_set: str = "NS1", regime: str = "CRR", ead: str = "100") -> dict[str, str]:
    return {"reference_date": date, "regime": regime, "netting_set": netting_set, "counterparty": "Fund",
            "report_category": "BANK", "intragroup": "N", "margined": "N", "rc": "40", "pfe": "60", "ead": ead,
            "addon_ir": "60", "addon_fx": "0", "addon_cr": "0", "addon_eq": "0", "addon_co": "0", "addon_ot": "0",
            "input_fingerprint": "0A1B"}


# What an engine workbook adds to the demonstration's tables: a part of each page and the run's records.
WORKBOOK_TABLES: dict[str, list[dict[str, Any]]] = {
    "report_overview_info": [{"Line": "Reference date 2026-09-30   |   CRR netting sets   |   Amounts in EUR"}],
    "report_overview_figures": [{"Measure": "EAD", "Current": 10_528_000.0, "2026-06-30": 9_000_000.0,
                                 "Change": 1_528_000.0, "Change %": 0.1698}],
    "limits": [{"Counterparty ID": "CP1", "Counterparty": "Demo Bank A", "EAD": 6_020_000.0, "Limit": 5_000_000.0,
                "Utilisation": 1.204, "Status": "ESCALATION"}],
    "reconciliation_tiles": [{"Item": "Rows in the table", "Value": 4.0}],
    "corep_c3410": [{"Line": "COREP C_34.10: C_34.10"},
                    {"Row": "0010", "Item": "Exposures to QCCPs", "0010 Exposure value": 1200.0}],
    "basel_vs_crr": [{"#": 1.0, "Area": "EAD and alpha", "Same / different": "Same"}],
    "run_history": [run_row("2026-09-30", ead="6020000")],
    "results_history": [detail_row("2026-09-30", ead="6020000")],
}


class WorkbookEngine(demo.DemoEngine):
    """The demonstration engine with what an engine workbook writes besides the result tables."""

    def __init__(self) -> None:
        super().__init__()
        self.requests: list[RunRequest] = []

    def run(self, request: RunRequest, **options: Any) -> RunResult:
        self.requests.append(request)
        result = super().run(request, **options)
        result.tables.update({name: [dict(row) for row in rows] for name, rows in WORKBOOK_TABLES.items()})
        result.summary["record"] = "RESULT=RECORDED; rows=1; detail=1; replaced=0; date=2026-09-30"
        return result


class HistoryTest(unittest.TestCase):
    """The files of the recorded runs, without Qt."""

    def test_a_record_replaces_the_runs_of_its_date_and_regime_in_both_files(self) -> None:
        history = {"RunHistory": [run_row("2026-06-30"), run_row("2026-09-30", ead="1")],
                   "ResultsHistory": [detail_row("2026-06-30"), detail_row("2026-09-30", "NS9", ead="1")]}
        records = {"run_history": [run_row("2026-09-30", ead="2")], "results_history": [detail_row("2026-09-30")]}
        self.assertEqual(hs.replaced_keys(history, records), ["2026-09-30 CRR"])
        merged = hs.record(history, records)
        self.assertEqual([(r["reference_date"], r["ead"]) for r in merged["RunHistory"]],
                         [("2026-06-30", "100"), ("2026-09-30", "2")])
        self.assertEqual([r["netting_set"] for r in hs.detail_of(merged, "2026-09-30", "crr")], ["NS1"])

    def test_the_files_round_trip_through_a_folder_and_keep_the_contract(self) -> None:
        history = {"RunHistory": [run_row("2026-06-30")], "ResultsHistory": [detail_row("2026-06-30")]}
        with tempfile.TemporaryDirectory() as folder:
            written = hs.write_folder(history, Path(folder), CONTRACT)
            self.assertEqual(sorted(p.name for p in written.values()), ["results-history.csv", "run-history.csv"])
            found, problems = hs.read_folder(Path(folder), CONTRACT)
            self.assertEqual(problems, [])
            self.assertEqual(found, history)
            loaded, problems = hs.load(hs.documents(history, CONTRACT), CONTRACT)
            self.assertEqual((loaded, problems), (history, []))

    def test_a_file_that_breaks_the_contract_or_an_empty_folder_is_refused(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            found, problems = hs.read_folder(Path(folder), CONTRACT)
            self.assertIsNone(found)
            self.assertEqual(problems[0].code, "HISTORY-EMPTY")
            bad = run_row("2026-06-30", ead="much")
            hs.write_folder({"RunHistory": [bad]}, Path(folder), CONTRACT)
            found, problems = hs.read_folder(Path(folder), CONTRACT)
            self.assertIsNone(found)
            self.assertTrue(problems and "run-history.csv" in problems[0].message)
        self.assertEqual(hs.documents({"RunHistory": []}, CONTRACT), {"RunHistory": "", "ResultsHistory": ""})

    def test_an_export_without_detail_removes_an_older_detail_file(self) -> None:
        # Codex on #1031: totals exported over an earlier export with detail must import as they were exported
        with tempfile.TemporaryDirectory() as folder:
            hs.write_folder({"RunHistory": [run_row("2026-06-30")], "ResultsHistory": [detail_row("2026-06-30")]},
                            Path(folder), CONTRACT)
            totals = {"RunHistory": [run_row("2026-09-30")], "ResultsHistory": []}
            written = hs.write_folder(totals, Path(folder), CONTRACT)
            self.assertEqual(list(written), ["RunHistory"])
            self.assertFalse((Path(folder) / "results-history.csv").exists())
            self.assertEqual(hs.read_folder(Path(folder), CONTRACT), (totals, []))

    def test_files_that_do_not_add_up_are_refused_as_the_workbook_refuses_them(self) -> None:
        # Codex on #1031: each file keeps the contract, but the pair must agree as the workbook's import checks it
        good = {"RunHistory": [run_row("2026-06-30"), run_row("2026-09-30")],
                "ResultsHistory": [detail_row("2026-06-30")]}
        self.assertEqual(hs.detail_problem(good), "")    # a run without detail is accepted, as in the workbook
        cases = (
            ([detail_row("2026-03-31")], "no RunHistory row for 2026-03-31 CRR"),
            ([detail_row("2026-06-30", ead="99")], "EAD 99.00 against 100.00"),
            ([detail_row("2026-06-30"), detail_row("2026-06-30", "NS2", ead="0")], "2 rows against 1 netting sets"),
        )
        for detail, message in cases:
            history = {"RunHistory": good["RunHistory"], "ResultsHistory": detail}
            self.assertIn(message, hs.detail_problem(history))
            with tempfile.TemporaryDirectory() as folder:
                hs.write_folder(history, Path(folder), CONTRACT)
                found, problems = hs.read_folder(Path(folder), CONTRACT)
                self.assertIsNone(found)
                self.assertEqual([p.code for p in problems], ["HISTORY-DETAIL-MISMATCH"])
        self.assertTrue(hs._agree(20_000_000.015, 20_000_000.0))   # within 1E-9 of a large total


class DisplayTest(unittest.TestCase):
    """The cells of the parts as the pages write them: the workbook's figures, in the units chosen."""

    def test_amounts_shares_counts_and_text(self) -> None:
        part = views.PARTS_BY_KEY["report_limits_ranking"]
        self.assertEqual(vd.cell(part, "EAD", 6_020_000.0, "Thousands"), "6,020.00")
        self.assertEqual(vd.cell(part, "Utilisation", 1.204), "120.4%")
        self.assertEqual(vd.cell(part, "Rank", 3.0), "3")
        self.assertEqual(vd.cell(part, "Status", "BREACH"), "BREACH")
        self.assertEqual(vd.cell(part, "Status", None), "")
        self.assertEqual(vd.text_rows(part, [{"EAD": 1.5, "Status": "OK"}]), [{"EAD": "1.50", "Status": "OK"}])

    def test_the_overview_columns_headed_by_a_date_are_amounts(self) -> None:
        # Codex on #1031: the current and previous columns are headed by their dates, and are scaled as Change is
        part = views.PARTS_BY_KEY["report_overview_figures"]
        rows = views.read_grid(part, [["", 46295.0, 46203.0, "Change", "Change %"],
                                      ["EAD", 2_000_000.0, 1_000_000.0, 1_000_000.0, 1.0]])
        shown = vd.text_rows(part, rows, "Millions")[0]
        self.assertEqual([shown["2026-09-30"], shown["2026-06-30"], shown["Change"], shown["Change %"]],
                         ["2.00", "1.00", "1.00", "100.0%"])
        self.assertEqual(views.PARTS_BY_KEY["report_overview_history"].format_of("2026-09-30"), "")
        # Codex on #1031: the Counterparty type and Top 10 views head their previous EAD by its date as well
        for key in ("report_counterparty_type", "report_top10_ranking"):
            part = views.PARTS_BY_KEY[key]
            rows = views.read_grid(part, [["EAD", 46203.0, "Change"], [2_000_000.0, 1_000_000.0, 1_000_000.0]])
            self.assertEqual(vd.text_rows(part, rows, "Millions")[0],
                             {"EAD": "2.00", "2026-06-30": "1.00", "Change": "1.00"}, key)

    def test_a_table_by_row_scales_only_its_rows_of_amounts(self) -> None:
        # Codex on #1031: the Limits summary has a row of counts and a row of EAD under one column per status;
        # ReconSummary likewise has a row per measure, of which Multiplier and M are not amounts
        part = views.PARTS_BY_KEY["limits_summary"]
        rows = views.read_grid(part, [["Summary", None, "OK", "BREACH"], ["Number", None, 3.0, 1.0],
                                      ["EAD", None, 2_000_000.0, 500_000.0]])
        self.assertEqual(vd.text_rows(part, rows, "Millions"),
                         [{"Summary": "Number", "OK": "3", "BREACH": "1"},
                          {"Summary": "EAD", "OK": "2.00", "BREACH": "0.50"}])
        part = views.PARTS_BY_KEY["recon_summary_netting_sets"]
        header = ["Measure", "Rows shown", "Sum of bank figures compared", "Row of the largest"]
        rows = views.read_grid(part, [header, ["EAD", 4.0, 3_000_000.0, 12.0], ["Multiplier", 4.0, 3.9, 12.0]])
        self.assertEqual([r["Sum of bank figures compared"] for r in vd.text_rows(part, rows, "Thousands")],
                         ["3,000.00", "3.90"])
        self.assertEqual([r["Rows shown"] for r in vd.text_rows(part, rows, "Thousands")], ["4", "4"])

    def test_scaled_amounts_are_labelled_with_their_units(self) -> None:
        # Codex on #1035: amounts shown in thousands or millions are said to be so, as the workbook's lines are not
        overview = views.PARTS_BY_KEY["report_overview_figures"]
        self.assertEqual(vd.part_title(overview), overview.title)
        self.assertEqual(vd.part_title(overview, "Millions"), f"{overview.title} (millions)")
        self.assertEqual(vd.part_title(views.PARTS_BY_KEY["limits_summary"], "Thousands"), "Summary (thousands)")
        plain = [p for p in views.PARTS_BY_KEY.values() if not vd.has_amounts(p)]
        self.assertTrue(plain)
        self.assertEqual(vd.part_title(plain[0], "Millions"), plain[0].title)
        self.assertEqual(vd.units_note("Units"), "")
        self.assertIn("in millions", vd.units_note("Millions"))
        self.assertIn("1,000,000", vd.units_note("Millions"))

    def test_the_pages_name_only_parts_the_adapter_reads(self) -> None:
        keys = [key for _, tabs in vd.REPORT_TABS for key in tabs] + list(vd.LIMIT_KEYS) + list(vd.BASEL_KEYS)
        keys += [key for _, tabs in vd.RECONCILIATION_TABS + vd.COREP_TABS for key in tabs]
        self.assertEqual(sorted(keys), sorted(views.PARTS_BY_KEY))

    def test_the_netting_set_view_reads_the_results_row(self) -> None:
        result = demo.DemoEngine().run(RunRequest("r", {}), timeout_s=5)
        ids = vd.netting_set_ids(result)
        self.assertEqual(ids[0], "NS-DEMO-1")
        row = vd.netting_set_row(result, "NS-DEMO-1")
        self.assertIsNotNone(row)
        assert row is not None
        self.assertEqual(row["EAD"], 6_020_000.0)
        self.assertIsNone(vd.netting_set_row(result, "nope"))
        self.assertIsNone(vd.part_rows(result, "limits"))


@unittest.skipIf(QT is None, "PySide6 or its system libraries are not available")
class WindowTest(unittest.TestCase):
    app: Any = None

    @classmethod
    def setUpClass(cls) -> None:
        assert QT is not None
        cls.app = QT[0].QApplication.instance() or QT[0].QApplication([])

    def live_window(self, engine: Any) -> tuple[Any, Path]:
        from ksaccr_app import app_settings as cfg

        assert QT is not None
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        folder = Path(tmp.name)
        settings = cfg.Settings()
        settings.application.data_folder = tmp.name
        settings.application.portfolio_file = str(folder / "book.sqlite")
        window = QT[2].MainWindow(None, demo=False, settings=settings, settings_file=folder / "settings.json",
                                  engine_factory=lambda _s: (engine, ""))
        self.addCleanup(window.close)
        window.show()
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        return window, folder

    def run_once(self, window: Any) -> None:
        window.start_run()
        shell_tests.WindowTest.finish(self, window)    # type: ignore[arg-type]
        self.app.processEvents()

    def test_the_pages_show_what_the_engine_workbook_wrote(self) -> None:
        assert QT is not None
        window, _ = self.live_window(WorkbookEngine())
        self.assertEqual(window.views["Limits"].mode, "empty")
        self.run_once(window)
        for name in ("Report views", "Limits", "Reconciliation", "COREP", "Basel vs CRR"):
            self.assertEqual(window.views[name].mode, "content", name)
        reports = window.workbook_pages["Report views"]
        self.assertEqual([reports.views.tabText(i) for i in range(reports.views.count())],
                         ["Overview", "Counterparty type", "Top 10", "Limits", "Netting set"])
        texts = [table.model().index(0, 1).data() for table in
                 reports.views.widget(0).findChildren(QT[0].QTableView)]
        self.assertIn("10,528,000.00", texts)    # the figure of the workbook, in units
        # A part the engine did not write is said to be missing, never filled in.
        labels = [w.text() for w in reports.views.widget(1).findChildren(QT[0].QLabel)]
        self.assertTrue(any("did not supply" in text for text in labels))
        # The Netting set view is the Results row of the netting set chosen.
        view = reports.netting_set
        self.assertEqual(view.choice.currentText(), "NS-DEMO-1")
        limits = window.workbook_pages["Limits"].widget(0).findChildren(QT[0].QTableView)
        self.assertEqual(limits[0].model().index(0, 5).data(), "ESCALATION")
        # Codex on #1035: amounts in millions are said to be so, above the workbook's own line of its units
        reports.views.show_run(reports.views.result, "Millions")
        labels = [w.text() for w in reports.views.widget(0).findChildren(QT[0].QLabel)]
        self.assertIn(vd.units_note("Millions"), labels)
        self.assertTrue(any(text.endswith("(millions)") for text in labels))

    def test_a_corep_template_is_exported_as_the_workbook_wrote_it(self) -> None:
        window, folder = self.live_window(WorkbookEngine())
        self.run_once(window)
        path = window.workbook_pages["COREP"].export_csv("corep_c3410", folder / "c3410.csv")
        self.assertEqual(path.read_text(encoding="utf-8").splitlines(),
                         ["Row,Item,0010 Exposure value", "0010,Exposures to QCCPs,1200.0"])

    def test_a_run_is_recorded_kept_exported_imported_and_given_to_the_next_run(self) -> None:
        engine = WorkbookEngine()
        window, folder = self.live_window(engine)
        page = window.history_page
        self.assertFalse(page.buttons["Record the run shown"].isEnabled())
        self.run_once(window)
        self.assertTrue(page.buttons["Record the run shown"].isEnabled())
        self.assertIn("can be recorded: 2026-09-30 CRR", page.state.text())
        self.assertTrue(window.record_shown_run(confirm=False))
        self.assertEqual(window.store.history().keys(), {"RunHistory", "ResultsHistory"})
        self.assertEqual(page.runs.model().rowCount(), 1)
        self.assertEqual(page.detail.model().rowCount(), 1)
        # The next run is given the recorded runs as the workbook's files.
        self.run_once(window)
        given = engine.requests[-1].history
        self.assertEqual(sorted(given), ["ResultsHistory", "RunHistory"])
        self.assertIn("2026-09-30;CRR;6020000", given["RunHistory"].read_text(encoding="utf-8"))
        # Export, then import into a new portfolio file: the same recorded runs.
        self.assertTrue(window.export_history(folder / "out"))
        other, _ = self.live_window(WorkbookEngine())
        self.assertTrue(other.import_history(folder / "out", confirm=False))
        self.assertEqual(other.history, window.history)
        self.assertFalse(other.import_history(folder / "nothing-here", confirm=False))
        self.assertIn("was not imported", other.history_page.state.text())

    def test_a_run_the_workbook_will_not_record_says_why(self) -> None:
        class Refusing(WorkbookEngine):
            def run(self, request: RunRequest, **options: Any) -> RunResult:
                result = super().run(request, **options)
                del result.tables["run_history"], result.tables["results_history"]
                result.summary["record"] = "RESULT=REFUSED; reason=Results has no TOTAL row"
                return dataclasses.replace(result)

        window, _ = self.live_window(Refusing())
        self.run_once(window)
        self.assertFalse(window.history_page.buttons["Record the run shown"].isEnabled())
        self.assertIn("would not record the run shown: Results has no TOTAL row", window.history_page.state.text())
        self.assertFalse(window.record_shown_run(confirm=False))


if __name__ == "__main__":
    unittest.main()
