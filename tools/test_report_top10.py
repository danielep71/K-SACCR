"""The Top 10 view of the Reports sheet and the Overview's table Exposure concentration in the workbook template (#836).

A completed run writes the view into workbook names of the Reports sheet, which CORE_Config names: the line under
the title, the ranking of the ten largest counterparties (rank, name, ID, category, EAD, share, cumulative share), the
header of the previous EAD, the previous EAD, rank and change, the summary under the ranking, the note and the closing
line; and the Overview's table Exposure concentration, under the Overview's 16:9 area. The cards link to the summary,
the chart reads the shares of the ranking by rank, and the EAD of the ranking carries a data bar. These tests hold the
template to those constants and M_Main to the life cycle docs/workbook/REPORTS.md gives the view: emptied, written and
refreshed with the Overview.
"""

from __future__ import annotations

import re
import unittest
from xml.etree import ElementTree

import test_report_counterparty_type as counterparty_type
import test_report_overview as overview
import test_reports_sheet as reports
import test_template_buttons as buttons

C = overview.C
MAIN = buttons.MAIN
ROWS = 10  # T10_ROWS
SIZES = {"NM_T10_INFO": (1, 1), "NM_T10_RANKING": (ROWS, 7), "NM_T10_PREVIOUS": (1, 1), "NM_T10_CHANGES": (ROWS, 3),
         "NM_T10_SUMMARY": (4, 2), "NM_T10_NOTE": (1, 1), "NM_T10_COVERAGE": (1, 1)}
HEADERS = ["Rank", "Counterparty", "Counterparty ID", "Category", "EAD", "Share", "Cumulative share"]
SUMMARY = ["Top 10", "Other counterparties", "Netting sets not ranked", "Total"]
LEVELS = ["Largest counterparty", "Top 3", "Top 5", "Top 10"]


def long_constant(name: str) -> int:
    match = re.search(rf"Public Const {name}\s+As Long = (\d+)\b", reports.config())
    assert match is not None, name
    return int(match.group(1))


class ReportTop10Tests(overview.ReportsTemplateCase):

    def chart(self, name: str) -> ElementTree.Element:
        return counterparty_type.ReportCounterpartyTypeTests.chart(self, name)  # type: ignore[arg-type]

    def block(self, view: str) -> tuple[int, int, int, int]:
        reference = self.names[reports.constant("REPORT_BLOCK_PREFIX") + view]
        match = re.fullmatch(r"Reports!(\$[A-Z]+\$\d+):(\$[A-Z]+\$\d+)", reference)
        assert match is not None, reference
        (first, top), (last, bottom) = overview.cell_reference(match.group(1)), overview.cell_reference(match.group(2))
        return first, top, last, bottom

    def test_the_names_lie_inside_the_top10_block(self) -> None:
        first, top, last, bottom = self.block("Top10")
        for name, size in SIZES.items():
            with self.subTest(name=name):
                left, upper, right, lower = self.area(name)
                self.assertTrue(first <= left <= right <= last and top <= upper <= lower <= bottom, name)
                self.assertEqual((lower - upper + 1, right - left + 1), size)
        self.assertEqual(long_constant("T10_ROWS"), ROWS)
        self.assertEqual(long_constant("T10_COLUMNS"), 7)
        self.assertEqual(long_constant("T10_SUMMARY_ROWS"), len(SUMMARY))
        left, upper, right, _ = self.area("NM_T10_RANKING")
        self.assertEqual(self.area("NM_T10_CHANGES")[:2], (right + 1, upper))  # the previous period follows
        self.assertEqual(self.area("NM_T10_PREVIOUS")[:2], (right + 1, upper - 1))  # its header
        self.assertEqual(self.area("NM_T10_SUMMARY")[:2], (left + 4, upper + ROWS))  # EAD and share, under the ten

    def test_the_concentration_table_lies_in_the_overview_under_its_16_9_area(self) -> None:
        first, top, last, bottom = self.block("Overview")
        left, upper, right, lower = self.area("NM_OV_CONCENTRATION")
        self.assertTrue(first <= left <= right <= last and 34 < upper <= lower <= bottom)
        levels = reports.constant("T10_LEVELS").split("|")
        self.assertEqual((lower - upper + 1, right - left + 1), (len(levels), 3))
        self.assertEqual([self.text(self.address(left - 2, row)) for row in range(upper, lower + 1)], LEVELS)
        self.assertEqual(levels, ["1", "3", "5", "10"])
        header = f"{self.address(left - 2, upper - 1)}:{self.address(left - 1, upper - 1)}"
        sheet = self.package.read(buttons.sheet_parts(self.package)[reports.SHEET]).decode("utf-8")
        self.assertIn(f'<mergeCell ref="{header}"/>', sheet)  # Concentration on one line, over two columns

    def test_the_name_id_and_category_columns_are_text(self) -> None:
        # An ID such as 00123 stays text when the ranking is written, and matches the previous period (#1021)
        main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        styles = ElementTree.fromstring(self.package.read("xl/styles.xml")).find(f"{main}cellXfs")
        assert styles is not None
        formats = [item.attrib.get("numFmtId", "0") for item in styles]
        sheet = self.package.read(buttons.sheet_parts(self.package)[reports.SHEET]).decode("utf-8")
        left, upper, _, lower = self.area("NM_T10_RANKING")
        for column in range(left + 1, left + 4):
            for row in range(upper, lower + 1):
                address = self.address(column, row).replace("$", "")
                found = re.search(rf'<c r="{address}" s="(\d+)"', sheet)
                with self.subTest(cell=address):
                    assert found is not None, address
                    self.assertEqual(formats[int(found.group(1))], "49")

    def test_the_labels_its_rows_and_holds_no_figure_in_the_template(self) -> None:
        left, upper, right, _ = self.area("NM_T10_RANKING")
        self.assertEqual([self.text(self.address(column, upper - 1)) for column in range(left, right + 1)], HEADERS)
        summary_left, summary_top, _, summary_bottom = self.area("NM_T10_SUMMARY")
        self.assertEqual([self.text(self.address(summary_left - 3, row)) for row in range(summary_top, summary_bottom + 1)],
                         SUMMARY)
        for name in ("NM_T10_RANKING", "NM_T10_CHANGES", "NM_T10_SUMMARY", "NM_T10_NOTE", "NM_T10_COVERAGE",
                     "NM_OV_CONCENTRATION"):
            first_column, first_row, last_column, last_row = self.area(name)
            for row in range(first_row, last_row + 1):
                for column in range(first_column, last_column + 1):
                    with self.subTest(name=name, cell=self.address(column, row)):
                        self.assertIsNone(self.text(self.address(column, row)))
        info = self.area("NM_T10_INFO")
        self.assertEqual(self.text(self.address(info[0], info[1])), reports.constant("OV_NO_RESULTS"))
        previous = self.area("NM_T10_PREVIOUS")
        self.assertEqual(self.text(self.address(previous[0], previous[1])), reports.constant("T10_PREVIOUS_LABEL"))

    def test_the_cards_link_to_the_summary(self) -> None:
        summary_left, summary_top, _, _ = self.area("NM_T10_SUMMARY")
        expected = {"rptTop10_Card1_Value": (summary_left, summary_top), "rptTop10_Card2_Value": (summary_left + 1, summary_top),
                    "rptTop10_Card3_Value": (summary_left, summary_top + 1)}
        links = {shape.find(f"{buttons.XDR}nvSpPr/{buttons.XDR}cNvPr").attrib["name"]: shape.attrib.get("textlink")  # type: ignore[union-attr]
                 for shape in self.drawing.iter(buttons.XDR + "sp")}
        for name, (column, row) in expected.items():
            with self.subTest(card=name):
                letters = self.address(column, row).rstrip("0123456789")
                self.assertEqual(links.get(name), f"${letters}${row}")

    def test_the_chart_reads_the_shares_by_rank_and_the_ead_has_a_data_bar(self) -> None:
        left, upper, _, lower = self.area("NM_T10_RANKING")

        def column(offset: int) -> str:
            letters = self.address(left + offset, upper).rstrip("0123456789")
            return f"Reports!${letters}${upper}:${letters}${lower}"

        chart = self.chart(reports.constant("T10_CHART"))
        series = list(chart.iter(C + "ser"))
        self.assertEqual(len(series), 2)
        for index, item in enumerate(series):
            with self.subTest(series=index):
                category = item.find(f"{C}cat//{C}f")
                values = item.find(f"{C}val//{C}f")
                assert category is not None and values is not None
                self.assertEqual(category.text, column(0))
                self.assertEqual(values.text, column(5 + index))
        maximum = chart.find(f".//{C}valAx/{C}scaling/{C}max")
        assert maximum is not None
        self.assertEqual(maximum.attrib["val"], "1")
        visible = chart.find(f".//{C}plotVisOnly")
        assert visible is not None
        self.assertEqual(visible.attrib["val"], "0")  # the series stay in SeriesCollection while the block is hidden
        sheet = self.package.read(buttons.sheet_parts(self.package)[reports.SHEET]).decode("utf-8")
        ead = column(4).split("!")[1].replace("$", "")
        self.assertRegex(sheet, rf'<conditionalFormatting sqref="{ead}"><cfRule type="dataBar"')

    def test_the_share_of_ead_stops_at_100_percent(self) -> None:
        chart = self.chart(reports.constant("CT_CHART"))
        maximum = chart.find(f".//{C}valAx/{C}scaling/{C}max")
        assert maximum is not None
        self.assertEqual(maximum.attrib["val"], "1")

    def test_the_status_cell_holds_the_formula_of_the_dashboard(self) -> None:
        reference = reports.constant("T10_STATUS_CELL")
        formula = self.cells[reference].find(MAIN + "f")
        assert formula is not None
        self.assertEqual(formula.attrib.get("ref"), reference)
        overview_formula = self.cells[reports.constant("OV_STATUS_CELL")].find(MAIN + "f")
        assert overview_formula is not None
        self.assertEqual(formula.text, overview_formula.text)

    def test_it_follows_the_life_cycle_of_the_overview(self) -> None:
        main = overview.MAIN_MODULE.read_text(encoding="cp1252")

        def body(signature: str) -> str:
            text = main[main.index(signature):]
            return text[:text.index("\nEnd Sub")]

        self.assertIn("WriteReportTop10 Sheet, Regime, ReferenceDate, Detail, DetailCount",
                      body("Private Sub WriteReportOverview()"))
        self.assertIn("RefreshReportTop10 Sheet,", body("Private Sub RefreshReportOverview()"))
        clear = body("Private Sub ClearReportOverview()")
        for name in ("NM_T10_INFO", "NM_T10_PREVIOUS", "NM_T10_RANKING", "NM_T10_CHANGES", "NM_T10_SUMMARY",
                     "NM_T10_NOTE", "NM_T10_COVERAGE", "NM_OV_CONCENTRATION"):
            self.assertIn(f"Sheet.Range({name})", clear)
        self.assertIn("GetSheet(SH_REPORTS).Range(T10_STATUS_CELL).Calculate", body("Private Sub RefreshResultsStatus()"))
        write = body("Private Sub WriteReportTop10(")
        for name in ("NM_T10_RANKING", "NM_T10_SUMMARY", "NM_OV_CONCENTRATION", "NM_T10_COVERAGE", "NM_T10_INFO"):
            self.assertIn(f"Sheet.Range({name})", write)


if __name__ == "__main__":
    unittest.main()
