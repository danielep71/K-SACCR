"""The Overview of the Reports sheet in the workbook template (#834).

A completed run writes the Overview into workbook names of the Reports sheet, which CORE_Config names: the line under
the title, the current and previous dates, the figures (EAD, RC and PFE by current, previous, change and change %),
the note under them and the history the trend chart reads. The cards link to the figures, the chart reads only the
history and shows no axis labels while it is empty, and the status cell holds the formula of the Dashboard. These
tests hold the template to those constants and M_Main to the life cycle docs/workbook/REPORTS.md gives the view: emptied at the start of every operation, written
after a run that completed, and refreshed after every write of RunHistory.
"""

from __future__ import annotations

import re
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

import test_reports_sheet as reports
import test_template_buttons as buttons

ROOT = Path(__file__).resolve().parents[1]
MAIN_MODULE = ROOT / "src" / "workbook" / "M_Main.bas"
MAIN = buttons.MAIN
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
REL = buttons.REL
RID = buttons.RID
SIZES = {"NM_OV_INFO": (1, 1), "NM_OV_DATES": (1, 2), "NM_OV_FIGURES": (3, 4), "NM_OV_NOTE": (1, 1)}


def cell_reference(text: str) -> tuple[int, int]:
    match = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", text)
    assert match is not None, text
    return reports.column_number(match.group(1)), int(match.group(2))


class ReportsTemplateCase(unittest.TestCase):
    """The template, its workbook names, the cells and drawing of the Reports sheet, and helpers on them; no test."""

    package: zipfile.ZipFile
    names: dict[str, str]
    cells: dict[str, ElementTree.Element]
    strings: list[str]
    drawing: ElementTree.Element
    drawing_part: str

    @classmethod
    def setUpClass(cls) -> None:
        cls.package = zipfile.ZipFile(reports.TEMPLATE)
        parts = buttons.sheet_parts(cls.package)
        sheet = ElementTree.fromstring(cls.package.read(parts[reports.SHEET]))
        cls.cells = {cell.attrib["r"]: cell for cell in sheet.iter(MAIN + "c")}
        cls.drawing_part = buttons.drawing_of(cls.package, parts[reports.SHEET])
        cls.drawing = ElementTree.fromstring(cls.package.read(cls.drawing_part))
        workbook = cls.package.read("xl/workbook.xml").decode("utf-8")
        cls.names = dict(re.findall(r'<definedName name="([^"]+)">([^<]+)</definedName>', workbook))
        shared = ElementTree.fromstring(cls.package.read("xl/sharedStrings.xml"))
        cls.strings = ["".join(text.text or "" for text in item.iter(MAIN + "t")) for item in shared.iter(MAIN + "si")]

    @classmethod
    def tearDownClass(cls) -> None:
        cls.package.close()

    def area(self, constant_name: str) -> tuple[int, int, int, int]:
        """First column, first row, last column and last row of the range a workbook name of CORE_Config holds."""
        reference = self.names[reports.constant(constant_name)]
        match = re.fullmatch(r"Reports!(\$[A-Z]+\$\d+)(?::(\$[A-Z]+\$\d+))?", reference)
        assert match is not None, reference
        first = cell_reference(match.group(1))
        last = cell_reference(match.group(2) or match.group(1))
        return first[0], first[1], last[0], last[1]

    def text(self, reference: str) -> str | None:
        cell = self.cells.get(reference)
        if cell is None:
            return None
        value = cell.find(MAIN + "v")
        if value is None or value.text is None:
            return None
        return self.strings[int(value.text)] if cell.attrib.get("t") == "s" else value.text

    def address(self, column: int, row: int) -> str:
        letters = ""
        while column:
            column, remainder = divmod(column - 1, 26)
            letters = chr(65 + remainder) + letters
        return f"{letters}{row}"


class ReportOverviewTests(ReportsTemplateCase):
    def test_the_names_of_the_view_lie_inside_the_overview_block(self) -> None:
        block = self.names[reports.constant("REPORT_BLOCK_PREFIX") + "Overview"]
        match = re.fullmatch(r"Reports!(\$[A-Z]+\$\d+):(\$[A-Z]+\$\d+)", block)
        assert match is not None, block
        (first, top), (last, bottom) = cell_reference(match.group(1)), cell_reference(match.group(2))
        for name in ("NM_OV_INFO", "NM_OV_DATES", "NM_OV_FIGURES", "NM_OV_NOTE", "NM_OV_HISTORY"):
            with self.subTest(name=name):
                left, upper, right, lower = self.area(name)
                self.assertTrue(first <= left <= right <= last and top <= upper <= lower <= bottom, name)
                if name in SIZES:
                    self.assertEqual((lower - upper + 1, right - left + 1), SIZES[name])
        left, upper, right, lower = self.area("NM_OV_HISTORY")
        self.assertEqual(right - left + 1, 5)
        self.assertGreaterEqual(lower - upper + 1, 2)  # CORE_Reports needs two rows: an earlier period and the run
        self.assertNotIn(reports.constant("NM_OV_RUN"), self.names)  # written by a run only

    def test_the_template_holds_no_figure(self) -> None:
        left, upper, _, _ = self.area("NM_OV_INFO")
        self.assertEqual(self.text(self.address(left, upper)), reports.constant("OV_NO_RESULTS"))
        left, upper, _, _ = self.area("NM_OV_DATES")
        self.assertEqual([self.text(self.address(left, upper)), self.text(self.address(left + 1, upper))],
                         ["Current", "Previous"])
        for name in ("NM_OV_FIGURES", "NM_OV_NOTE", "NM_OV_HISTORY"):
            left, upper, right, lower = self.area(name)
            for row in range(upper, lower + 1):
                for column in range(left, right + 1):
                    with self.subTest(name=name, cell=self.address(column, row)):
                        self.assertIsNone(self.text(self.address(column, row)))

    def test_the_cards_link_to_the_figures(self) -> None:
        left, upper, right, lower = self.area("NM_OV_FIGURES")
        expected = {"Value": left, "Change": left + 2, "Share": left + 3}
        found = 0
        for shape in self.drawing.iter(buttons.XDR + "sp"):
            name = buttons.shape_name(shape)
            match = re.fullmatch(r"rptOverview_Card([1-3])_(Value|Change|Share)", name)
            if match is None:
                continue
            found += 1
            with self.subTest(shape=name):
                column, row = cell_reference(shape.attrib["textlink"])
                self.assertEqual((column, row), (expected[match.group(2)], upper + int(match.group(1)) - 1))
                self.assertLessEqual(row, lower)
                self.assertLessEqual(column, right)
        self.assertEqual(found, 9)

    def test_the_trend_reads_the_first_row_of_the_history_only(self) -> None:
        frames = [frame for frame in self.drawing.iter(buttons.XDR + "graphicFrame")
                  if frame.find(f"{buttons.XDR}nvGraphicFramePr/{buttons.XDR}cNvPr").attrib["name"]  # type: ignore[union-attr]
                  == reports.constant("OV_CHART")]
        self.assertEqual(len(frames), 1)
        chart_id = frames[0].find(f".//{C}chart").attrib[RID]  # type: ignore[union-attr]
        rels_part = self.drawing_part.replace("drawings/", "drawings/_rels/") + ".rels"
        rels = ElementTree.fromstring(self.package.read(rels_part))
        target = next(rel.attrib["Target"] for rel in rels.iter(REL + "Relationship") if rel.attrib["Id"] == chart_id)
        chart = ElementTree.fromstring(self.package.read("xl/charts/" + Path(target).name))
        left, upper, _, _ = self.area("NM_OV_HISTORY")
        series = list(chart.iter(C + "ser"))
        self.assertEqual(len(series), 3)
        for index, item in enumerate(series, start=1):
            with self.subTest(series=index):
                category = item.find(f"{C}cat//{C}f")
                values = item.find(f"{C}val//{C}f")
                assert category is not None and values is not None
                first = self.address(left, upper)
                self.assertEqual(category.text, f"Reports!${first[0]}${upper}:${first[0]}${upper}")
                column = self.address(left + index, upper)[0]
                self.assertEqual(values.text, f"Reports!${column}${upper}:${column}${upper}")
        # The empty template shows no axis labels: the macro shows them when the history holds rows.
        positions = [axis.find(f"{C}tickLblPos") for axis in (*chart.iter(C + "catAx"), *chart.iter(C + "valAx"))]
        self.assertEqual([position.attrib["val"] for position in positions if position is not None], ["none", "none"])

    def test_the_status_cell_holds_the_formula_of_the_dashboard(self) -> None:
        cell = self.cells[reports.constant("OV_STATUS_CELL")]
        formula = cell.find(MAIN + "f")
        assert formula is not None
        self.assertEqual(formula.attrib.get("ref"), reports.constant("OV_STATUS_CELL"))
        self.assertTrue((formula.text or "").startswith("ResultsStatusText(SACCR_RunInputs,"), formula.text)
        dashboard = buttons.sheet_parts(self.package)["Dashboard"]
        self.assertIn(f">{formula.text}</f>", self.package.read(dashboard).decode("utf-8"))

    def test_every_operation_empties_the_view_and_a_completed_run_writes_it(self) -> None:
        main = MAIN_MODULE.read_text(encoding="cp1252")
        self.assertRegex(main, r"\n\s+ClearDashboard\r?\n\s+ClearReportOverview\r?\n")
        # The phase clock of the benchmark (#917) may mark the end of the Dashboard between the two.
        self.assertRegex(main, r"\n\s+WriteDashboard\r?\n(\s+MarkPhase \"dashboard\"\r?\n)?\s+WriteReportOverview\r?\n")
        body = main[main.index("Private Sub WriteHistories("):]
        body = body[:body.index("\nEnd Sub")]
        self.assertGreaterEqual(body.count("RefreshReportOverview"), 2)  # after the write and on the error path
        status = main[main.index("Private Sub RefreshResultsStatus()"):]
        self.assertIn("GetSheet(SH_REPORTS).Range(OV_STATUS_CELL).Calculate", status[:status.index("\nEnd Sub")])


if __name__ == "__main__":
    unittest.main()
