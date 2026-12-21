"""The Counterparty type view of the Reports sheet in the workbook template (#835).

A completed run writes the view into workbook names of the Reports sheet, which CORE_Config names: the line under
the title, the header of the previous EAD, the table of RC, PFE, EAD, share, previous EAD, change and change % by
counterparty type, the note under it and the closing line. The chart Share of EAD and the Overview's chart EAD by
counterparty type read the rows of that table but the intragroup row and the total, also while their columns are
hidden. These tests hold the template to those constants and M_Main to the life cycle docs/workbook/REPORTS.md gives
the view: emptied, written and refreshed with the Overview.
"""

from __future__ import annotations

import re
import unittest
from pathlib import Path
from xml.etree import ElementTree

import test_report_overview as overview
import test_reports_sheet as reports
import test_template_buttons as buttons

C = overview.C
MAIN = buttons.MAIN
ROWS = 8  # CT_ROWS: banks, of which intragroup, NBFI, corporates, CCPs, clearing brokers, not classified, total
LABELS = ["Banks", "of which: intragroup", "NBFI", "Corporates", "CCPs", "Clearing brokers", "Not classified", "Total"]
SIZES = {"NM_CT_INFO": (1, 1), "NM_CT_PREVIOUS": (1, 1), "NM_CT_FIGURES": (ROWS, 7), "NM_CT_NOTE": (1, 1),
         "NM_CT_COVERAGE": (1, 1)}


class ReportCounterpartyTypeTests(overview.ReportsTemplateCase):
    def chart(self, name: str) -> ElementTree.Element:
        frames = [frame for frame in self.drawing.iter(buttons.XDR + "graphicFrame")
                  if frame.find(f"{buttons.XDR}nvGraphicFramePr/{buttons.XDR}cNvPr").attrib["name"]  # type: ignore[union-attr]
                  == name]
        self.assertEqual(len(frames), 1, name)
        chart_id = frames[0].find(f".//{C}chart").attrib[buttons.RID]  # type: ignore[union-attr]
        rels_part = self.drawing_part.replace("drawings/", "drawings/_rels/") + ".rels"
        rels = ElementTree.fromstring(self.package.read(rels_part))
        target = next(rel.attrib["Target"] for rel in rels.iter(buttons.REL + "Relationship")
                      if rel.attrib["Id"] == chart_id)
        return ElementTree.fromstring(self.package.read("xl/charts/" + Path(target).name))

    def union(self, column: int, top: int) -> str:
        """The cells of a column of the table a chart reads: the banks row, then NBFI to not classified."""
        letters = self.address(column, top).rstrip("0123456789")
        return f"(Reports!${letters}${top},Reports!${letters}${top + 2}:${letters}${top + 6})"

    def test_the_names_lie_inside_the_counterparty_type_block(self) -> None:
        block = self.names[reports.constant("REPORT_BLOCK_PREFIX") + "CounterpartyType"]
        match = re.fullmatch(r"Reports!(\$[A-Z]+\$\d+):(\$[A-Z]+\$\d+)", block)
        assert match is not None, block
        (first, top), (last, bottom) = overview.cell_reference(match.group(1)), overview.cell_reference(match.group(2))
        for name, size in SIZES.items():
            with self.subTest(name=name):
                left, upper, right, lower = self.area(name)
                self.assertTrue(first <= left <= right <= last and top <= upper <= lower <= bottom, name)
                self.assertEqual((lower - upper + 1, right - left + 1), size)
        self.assertRegex(reports.config(), rf"Public Const CT_ROWS\s+As Long = {ROWS}\b")
        left, upper, _, _ = self.area("NM_CT_FIGURES")
        self.assertEqual(self.area("NM_CT_PREVIOUS")[:2], (left + 4, upper - 1))  # the header of the previous EAD

    def test_the_labels_its_rows_and_holds_no_figure_in_the_template(self) -> None:
        left, upper, right, lower = self.area("NM_CT_FIGURES")
        self.assertEqual([self.text(self.address(left - 1, row)) for row in range(upper, lower + 1)], LABELS)
        for name in ("NM_CT_FIGURES", "NM_CT_NOTE", "NM_CT_COVERAGE"):
            first_column, first_row, last_column, last_row = self.area(name)
            for row in range(first_row, last_row + 1):
                for column in range(first_column, last_column + 1):
                    with self.subTest(name=name, cell=self.address(column, row)):
                        self.assertIsNone(self.text(self.address(column, row)))
        info = self.area("NM_CT_INFO")
        self.assertEqual(self.text(self.address(info[0], info[1])), reports.constant("OV_NO_RESULTS"))
        previous = self.area("NM_CT_PREVIOUS")
        self.assertEqual(self.text(self.address(previous[0], previous[1])), reports.constant("CT_PREVIOUS_LABEL"))
        self.assertNotIn(reports.constant("NM_OV_RUN"), self.names)

    def test_the_charts_read_the_categories_but_the_intragroup_row_and_the_total(self) -> None:
        left, upper, _, _ = self.area("NM_CT_FIGURES")
        for name, column in (("CT_CHART", left + 3), ("OV_TYPE_CHART", left + 2)):
            with self.subTest(chart=name):
                chart = self.chart(reports.constant(name))
                series = list(chart.iter(C + "ser"))
                self.assertEqual(len(series), 1)
                category = series[0].find(f"{C}cat//{C}f")
                values = series[0].find(f"{C}val//{C}f")
                assert category is not None and values is not None
                self.assertEqual(category.text, self.union(left - 1, upper))
                self.assertEqual(values.text, self.union(column, upper))
                visible = chart.find(f".//{C}plotVisOnly")
                assert visible is not None
                self.assertEqual(visible.attrib["val"], "0")  # the Overview's chart reads hidden columns

    def test_the_overview_chart_labels_its_amounts_in_millions(self) -> None:
        # At bank scale the full amounts on the axis ran into each other (#839): it shows 100M, 200M, ...
        axes = list(self.chart(reports.constant("OV_TYPE_CHART")).iter(C + "valAx"))
        self.assertEqual(len(axes), 1)
        number_format = axes[0].find(C + "numFmt")
        assert number_format is not None
        self.assertEqual(number_format.attrib, {"formatCode": '#,##0,,"M"', "sourceLinked": "0"})

    def test_the_status_cell_holds_the_formula_of_the_dashboard(self) -> None:
        reference = reports.constant("CT_STATUS_CELL")
        formula = self.cells[reference].find(MAIN + "f")
        assert formula is not None
        self.assertEqual(formula.attrib.get("ref"), reference)
        overview_formula = self.cells[reports.constant("OV_STATUS_CELL")].find(MAIN + "f")
        assert overview_formula is not None
        self.assertEqual(formula.text, overview_formula.text)

    def test_the_follows_the_life_cycle_of_the_overview(self) -> None:
        main = overview.MAIN_MODULE.read_text(encoding="cp1252")

        def body(signature: str) -> str:
            text = main[main.index(signature):]
            return text[:text.index("\nEnd Sub")]

        self.assertIn("WriteReportCounterpartyType Sheet, Regime, ReferenceDate", body("Private Sub WriteReportOverview()"))
        self.assertIn("RefreshReportCounterpartyType Sheet,", body("Private Sub RefreshReportOverview()"))
        clear = body("Private Sub ClearReportOverview()")
        for name in ("NM_CT_INFO", "NM_CT_PREVIOUS", "NM_CT_FIGURES", "NM_CT_NOTE", "NM_CT_COVERAGE"):
            self.assertIn(f"Sheet.Range({name})", clear)
        self.assertIn("GetSheet(SH_REPORTS).Range(CT_STATUS_CELL).Calculate", body("Private Sub RefreshResultsStatus()"))


if __name__ == "__main__":
    unittest.main()
