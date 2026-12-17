"""The parts of the engine workbook the desktop window shows besides the result tables (#1014).

ksaccr_engine.workbook_views says where each part is: a fixed area of a sheet or a table found by its first
header. These tests hold those places to the workbook template, read areas as Excel gives them, and check that
the Excel adapter adds the parts to the run's tables without failing a run on a part an older workbook lacks.
"""
from __future__ import annotations

import re
import sys
import unittest
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))
sys.path.insert(0, str(ROOT / "tools"))

import test_desktop_engine as engine_tests  # noqa: E402
import test_template_buttons as buttons  # noqa: E402
from ksaccr_engine import contract, excel_engine  # noqa: E402
from ksaccr_engine import workbook_views as views  # noqa: E402

MAIN = buttons.MAIN

# The text the template holds in the top-left cell of each fixed area read as a table or as pairs.
TOP_LEFT = {
    "report_overview_figures": "Measure", "report_overview_history": "Reference date",
    "report_overview_concentration": "Concentration", "report_counterparty_type": "Counterparty type",
    "report_top10_ranking": "Rank", "report_top10_summary": "Top 10", "report_limits_summary": "Status",
    "report_limits_ranking": "Rank", "limits_summary": "Summary", "bank_netting_sets_settings": "Amount scale",
    "bank_trades_settings": "Amount scale", "reconciliation_tiles": "Rows in the table",
    "trade_reconciliation_tiles": "Rows in the table", "recon_summary_netting_sets": "Measure",
    "recon_summary_trades": "Measure",
}
COREP_NAMES = {
    "corep_c3402a_all": "Corep_C3402aAll", "corep_c3402a_noccp": "Corep_C3402aNoCCP",
    "corep_c3402b_all": "Corep_C3402bAll", "corep_c3402b_noccp": "Corep_C3402bNoCCP",
    "corep_c3403_saccr": "Corep_C3403SACCR", "corep_c3403_simple": "Corep_C3403Simple",
    "corep_c3406": "Corep_C3406", "corep_c3410": "Corep_C3410",
}


class TemplateTest(unittest.TestCase):
    """Every part is where the template has it."""

    parts: dict[str, str]
    texts: dict[str, dict[str, str]]
    names: dict[str, str]

    @classmethod
    def setUpClass(cls) -> None:
        with zipfile.ZipFile(buttons.TEMPLATE) as package:
            cls.parts = buttons.sheet_parts(package)
            shared = ElementTree.fromstring(package.read("xl/sharedStrings.xml"))
            strings = ["".join(t.text or "" for t in item.iter(MAIN + "t")) for item in shared.iter(MAIN + "si")]
            cls.texts = {}
            for sheet, part in cls.parts.items():
                cells: dict[str, str] = {}
                for cell in ElementTree.fromstring(package.read(part)).iter(MAIN + "c"):
                    value = cell.find(MAIN + "v")
                    if cell.attrib.get("t") == "s" and value is not None and value.text is not None:
                        cells[cell.attrib["r"]] = strings[int(value.text)]
                    elif cell.attrib.get("t") == "inlineStr":
                        cells[cell.attrib["r"]] = "".join(t.text or "" for t in cell.iter(MAIN + "t"))
                cls.texts[sheet] = cells
            workbook = package.read("xl/workbook.xml").decode("utf-8")
            cls.names = dict(re.findall(r'<definedName name="([^"]+)">([^<]+)</definedName>', workbook))

    def test_every_part_is_on_a_sheet_of_the_template(self) -> None:
        self.assertEqual(len(views.PARTS_BY_KEY), len(views.ALL_PARTS), "a key is used twice")
        for part in views.ALL_PARTS:
            self.assertIn(part.sheet, self.parts, part.key)
            if part.kind == views.KIND_FOUND:
                self.assertIn(part.first_header, self.texts[part.sheet].values(), part.key)
            else:
                self.assertRegex(part.address, r"^[A-Z]+\d+(:[A-Z]+\d+)?$", part.key)

    def test_the_fixed_areas_start_at_their_labels(self) -> None:
        for key, label in TOP_LEFT.items():
            part = views.PARTS_BY_KEY[key]
            self.assertEqual(self.texts[part.sheet].get(part.address.split(":")[0]), label, key)

    def test_the_corep_areas_end_at_the_template_names(self) -> None:
        for key, name in COREP_NAMES.items():
            part = views.PARTS_BY_KEY[key]
            self.assertEqual(part.address.split(":")[0], "C3", key)
            self.assertIn(self.texts[part.sheet].get("C9"), ("Row", "Rank"), key)
            last = self.names[name].split(":")[-1].replace("$", "")
            self.assertEqual(part.address.split(":")[1], last, key)
        self.assertEqual(set(COREP_NAMES), {p.key for p in views.COREP})


class ReadTest(unittest.TestCase):
    """Areas read as Excel's Value2 gives them."""

    def test_a_table_keeps_the_workbook_values_and_shows_dates(self) -> None:
        part = views.PARTS_BY_KEY["report_overview_history"]
        rows = views.read_grid(part, [["Reference date", "EAD", "RC", "PFE", "Source"],
                                      [46295.0, 100.5, 40.0, 60.5, "THIS RUN"],
                                      [None, None, None, None, None]])
        self.assertEqual(rows, [{"Reference date": "2026-09-30", "EAD": 100.5, "RC": 40.0, "PFE": 60.5,
                                 "Source": "THIS RUN"}])
        self.assertEqual(part.format_of("EAD"), views.FORMAT_AMOUNT)

    def test_a_date_header_and_an_empty_column_without_header(self) -> None:
        part = views.PARTS_BY_KEY["report_overview_concentration"]
        rows = views.read_grid(part, [["Concentration", None, "Count", "EAD", "Share"],
                                      ["Top 3", None, 3.0, 90.0, 0.9]])
        self.assertEqual(rows, [{"Concentration": "Top 3", "Count": 3.0, "EAD": 90.0, "Share": 0.9}])
        figures = views.read_grid(views.PARTS_BY_KEY["report_overview_figures"],
                                  [["Measure", 46295.0, 46203.0, "Change", "Change %"], ["EAD", 1.0, 2.0, -1.0, -0.5]])
        self.assertEqual(list(figures[0]), ["Measure", "2026-09-30", "2026-06-30", "Change", "Change %"])

    def test_rows_lines_and_pairs(self) -> None:
        summary = views.read_grid(views.PARTS_BY_KEY["report_top10_summary"],
                                  [["Top 10", None, None, 50.0, 0.5], ["Total", None, None, 100.0, 1.0]])
        self.assertEqual(summary[1], {"Line": "Total", "EAD": 100.0, "Share": 1.0})
        self.assertEqual(views.read_grid(views.PARTS_BY_KEY["report_top10_note"], [["A note"], [None]]),
                         [{"Line": "A note"}])
        pairs = views.read_grid(views.PARTS_BY_KEY["bank_trades_settings"],
                                [["Amount scale", 1.0], ["Absolute tolerance", 1.0], [None, None]])
        self.assertEqual(pairs, [{"Item": "Amount scale", "Value": 1.0}, {"Item": "Absolute tolerance", "Value": 1.0}])
        tiles = views.read_grid(views.PARTS_BY_KEY["reconciliation_tiles"],
                                [["Rows in the table", 4.0, "Figures compared", 3.0, None, None, None, None, None, None]])
        self.assertEqual([t["Item"] for t in tiles], ["Rows in the table", "Figures compared"])

    def test_a_corep_template(self) -> None:
        grid: list[list[Any]] = [["COREP C_34.10: C_34.10", None, None, None], ["C_34.10 - Exposures", None, None, None],
                                 [None] * 4, ["No z axis", None, None, None], ["White cells", None, None, None],
                                 [None] * 4, ["Row", "Item", "Exposure value", "Risk weighted exposure amount"],
                                 [None, None, "0010", "0020"], ["0010", "Exposures to QCCPs", 1200.0, None],
                                 [None] * 4]
        lines, rows = views.corep_parts(views.read_grid(views.PARTS_BY_KEY["corep_c3410"], grid))
        self.assertEqual(lines[0], "COREP C_34.10: C_34.10")
        self.assertEqual(rows, [{"Row": "0010", "Item": "Exposures to QCCPs", "0010 Exposure value": 1200.0,
                                 "0020 Risk weighted exposure amount": None}])


class AdapterTest(unittest.TestCase):
    """The adapter adds the parts to the run's tables."""

    def run_with(self, script: dict[str, Any]) -> Any:
        helper = engine_tests.EngineTest()
        helper.setUp()
        self.addCleanup(helper.doCleanups)
        engine, _ = helper.engine(engine_tests.FakeHost(helper.processes, script))
        return engine.run(helper.request(), timeout_s=60)

    def test_the_parts_come_with_the_result(self) -> None:
        tables = {"Limits": (["Counterparty ID", "Counterparty", "EAD", "Limit", "Status"],
                             [["CP1", "Fund", 42.0, 100.0, "OK"]])}
        ranges = {("Reports", "K17:O20"): [["Measure", "Current", "Previous", "Change", "Change %"],
                                           ["EAD", 42.0, None, None, None]]}
        result = self.run_with({"tables": tables, "ranges": ranges})
        self.assertEqual(result.tables["limits"], [{"Counterparty ID": "CP1", "Counterparty": "Fund", "EAD": 42.0,
                                                    "Limit": 100.0, "Status": "OK"}])
        self.assertEqual(result.tables["report_overview_figures"][0]["Current"], 42.0)
        self.assertNotIn("basel_vs_crr", result.tables)      # the fake workbook has no such sheet

    def test_a_part_the_workbook_lacks_is_left_out_but_a_gone_excel_ends_the_run(self) -> None:
        missing = {("Reports", "K17:O20"): excel_engine.HostError("other", "no such sheet")}
        self.assertNotIn("report_overview_figures", self.run_with({"ranges": missing}).tables)
        gone = {("Reports", "K17:O20"): excel_engine.HostError("killed", "server gone")}
        with self.assertRaises(contract.EngineError):
            self.run_with({"ranges": gone})


if __name__ == "__main__":
    unittest.main()
