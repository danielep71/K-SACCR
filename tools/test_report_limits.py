"""The Limits view of the Reports sheet in the workbook template (#837).

A completed run writes the view into three workbook names of the Reports sheet, which CORE_Config names: the line
under the title, the summary of the statuses (the number of counterparties and their EAD), and the table of the ten
most critical counterparties with a limit (rank, name, ID, category, EAD, limit, utilisation, headroom, status). The
three cards link to the summary, and the status colours the utilisation and the status of each row. These tests hold
the template to those constants and M_Main to the life cycle docs/workbook/REPORTS.md gives the view: emptied,
written with the Overview and refreshed with its status.
"""

from __future__ import annotations

import re
import unittest

import test_report_overview as overview
import test_reports_sheet as reports
import test_template_buttons as buttons

MAIN = buttons.MAIN
ROWS = 10  # LMR_ROWS
SIZES = {"NM_LMR_INFO": (1, 1), "NM_LMR_RANKING": (ROWS, 9), "NM_LMR_SUMMARY": (6, 2)}
HEADERS = ["Rank", "Counterparty", "Counterparty ID", "Category", "EAD", "Limit", "Utilisation", "Headroom", "Status"]
SUMMARY = ["OK", "EARLY WARNING", "BREACH", "ESCALATION", "NO LIMIT", "INCOMPLETE"]


def long_constant(name: str) -> int:
    match = re.search(rf"Public Const {name}\s+As Long = (\d+)\b", reports.config())
    assert match is not None, name
    return int(match.group(1))


class ReportLimitsTests(overview.ReportsTemplateCase):

    def block(self, view: str) -> tuple[int, int, int, int]:
        reference = self.names[reports.constant("REPORT_BLOCK_PREFIX") + view]
        match = re.fullmatch(r"Reports!(\$[A-Z]+\$\d+):(\$[A-Z]+\$\d+)", reference)
        assert match is not None, reference
        (first, top), (last, bottom) = overview.cell_reference(match.group(1)), overview.cell_reference(match.group(2))
        return first, top, last, bottom

    def test_the_names_lie_inside_the_limits_block(self) -> None:
        first, top, last, bottom = self.block("Limits")
        for name, size in SIZES.items():
            with self.subTest(name=name):
                left, upper, right, lower = self.area(name)
                self.assertTrue(first <= left <= right <= last and top <= upper <= lower <= bottom, name)
                self.assertEqual((lower - upper + 1, right - left + 1), size)
        self.assertEqual(long_constant("LMR_ROWS"), ROWS)
        self.assertEqual(long_constant("LMR_COLUMNS"), 9)
        self.assertEqual(long_constant("LMR_SUMMARY_ROWS"), len(SUMMARY))

    def test_the_labels_and_the_headers_and_no_figure_in_the_template(self) -> None:
        left, upper, right, _ = self.area("NM_LMR_RANKING")
        self.assertEqual([self.text(self.address(column, upper - 1)) for column in range(left, right + 1)], HEADERS)
        summary_left, summary_top, _, summary_bottom = self.area("NM_LMR_SUMMARY")
        self.assertEqual([self.text(self.address(summary_left - 1, row)) for row in range(summary_top, summary_bottom + 1)],
                         SUMMARY)
        self.assertEqual([self.text(self.address(summary_left - 1 + offset, summary_top - 1)) for offset in range(3)],
                         ["Status", "Counterparties", "EAD"])
        for name in ("NM_LMR_RANKING", "NM_LMR_SUMMARY"):
            first_column, first_row, last_column, last_row = self.area(name)
            for row in range(first_row, last_row + 1):
                for column in range(first_column, last_column + 1):
                    with self.subTest(name=name, cell=self.address(column, row)):
                        self.assertIsNone(self.text(self.address(column, row)))
        info = self.area("NM_LMR_INFO")
        self.assertEqual(self.text(self.address(info[0], info[1])), reports.constant("OV_NO_RESULTS"))

    def test_the_name_id_and_category_columns_are_text(self) -> None:
        # An ID such as 00123 stays text when the table is written
        sheet = self.package.read(buttons.sheet_parts(self.package)[reports.SHEET]).decode("utf-8")
        styles = self.package.read("xl/styles.xml").decode("utf-8")
        cell_xfs = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", styles, re.S)
        assert cell_xfs is not None
        formats = [re.search(r'numFmtId="(\d+)"', xf).group(1)  # type: ignore[union-attr]
                   for xf in re.findall(r"<xf [^>]*?(?:/>|>.*?</xf>)", cell_xfs.group(1), re.S)]
        left, upper, _, lower = self.area("NM_LMR_RANKING")
        for column in range(left + 1, left + 4):
            for row in range(upper, lower + 1):
                address = self.address(column, row).replace("$", "")
                found = re.search(rf'<c r="{address}" s="(\d+)"', sheet)
                with self.subTest(cell=address):
                    assert found is not None, address
                    self.assertEqual(formats[int(found.group(1))], "49")

    def test_the_cards_link_to_the_summary(self) -> None:
        left, top, _, _ = self.area("NM_LMR_SUMMARY")
        rows = {name: top + index for index, name in enumerate(SUMMARY)}
        expected = {"rptLimits_Card1_Value": rows["ESCALATION"], "rptLimits_Card2_Value": rows["BREACH"],
                    "rptLimits_Card3_Value": rows["EARLY WARNING"]}
        links = {shape.find(f"{buttons.XDR}nvSpPr/{buttons.XDR}cNvPr").attrib["name"]: shape.attrib.get("textlink")  # type: ignore[union-attr]
                 for shape in self.drawing.iter(buttons.XDR + "sp")}
        letters = self.address(left, top).rstrip("0123456789").replace("$", "")
        for name, row in expected.items():
            with self.subTest(card=name):
                self.assertEqual(links.get(name), f"${letters}${row}")
        names = {shape.find(f"{buttons.XDR}nvSpPr/{buttons.XDR}cNvPr").attrib["name"]  # type: ignore[union-attr]
                 for shape in self.drawing.iter(buttons.XDR + "sp")}
        self.assertNotIn("rptLimits_Placeholder", names)

    def test_the_status_colours_the_utilisation_and_the_status_of_a_row(self) -> None:
        sheet = self.package.read(buttons.sheet_parts(self.package)[reports.SHEET]).decode("utf-8")
        left, upper, right, lower = self.area("NM_LMR_RANKING")
        utilisation = self.address(left + 6, upper).replace("$", "")
        status = self.address(right, upper).replace("$", "")
        end = self.address(right, lower).replace("$", "")
        self.assertIn(f'sqref="{utilisation[:-2]}{upper}:{utilisation[:-2]}{lower} {status}:{end}"', sheet)
        for text in ("ESCALATION", "BREACH", "EARLY WARNING"):
            self.assertIn(f'<formula>${status[:-2]}{upper}="{text}"</formula>', sheet)

    def test_the_status_cell_holds_the_formula_of_the_dashboard(self) -> None:
        reference = reports.constant("LMR_STATUS_CELL")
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

        self.assertIn("WriteReportLimits Sheet", body("Private Sub WriteReportOverview()"))
        clear = body("Private Sub ClearReportOverview()")
        for name in ("NM_LMR_INFO", "NM_LMR_RANKING", "NM_LMR_SUMMARY"):
            self.assertIn(f"Sheet.Range({name})", clear)
        self.assertIn("GetSheet(SH_REPORTS).Range(LMR_STATUS_CELL).Calculate", body("Private Sub RefreshResultsStatus()"))
        write = body("Private Sub WriteReportLimits(")
        for name in ("NM_LMR_RANKING", "NM_LMR_SUMMARY", "NM_LMR_INFO"):
            self.assertIn(f"Sheet.Range({name})", write)
        self.assertIn("CORE_Engine.LimitReport()", write)


if __name__ == "__main__":
    unittest.main()
