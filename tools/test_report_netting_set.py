"""The Netting set view of the Reports sheet in the workbook template (#838).

The view is read by formulas from the netting set's row of Results and from ResultsHistory; a run writes only the line
under the title and the regime and reference date of its figures (two cells). A user fills the two selection cells, the
counterparty and the netting set, the only unlocked cells of the protected sheet, each with a drop-down of a dynamic
name on the hidden Lists sheet. The three cards link to the calculation table. These tests hold the template to the
constants of CORE_Config and M_Main to the life cycle docs/workbook/REPORTS.md gives the view: emptied by every
operation but the selection, written with the Overview and refreshed with its status.
"""

from __future__ import annotations

import re
import unittest
from xml.etree import ElementTree

import test_report_overview as overview
import test_reports_sheet as reports
import test_template_buttons as buttons

MAIN = buttons.MAIN
SIZES = {"NM_NV_INFO": (1, 1), "NM_NV_RUN": (1, 2), "NM_NV_COUNTERPARTY": (1, 1), "NM_NV_ID": (1, 1),
         "NM_NV_MARGIN": (1, 1), "NM_NV_MESSAGE": (1, 1), "NM_NV_ADDON": (6, 2), "NM_NV_CAP": (6, 1),
         "NM_NV_PREVIOUS": (5, 4), "NM_NV_PREVIOUS_NOTE": (1, 1), "NM_NV_CALCULATION": (6, 3), "NM_NV_BAND": (1, 1)}
CLASSES = ["Interest rate", "Foreign exchange", "Credit", "Equity", "Commodity", "Other"]
CAP_ITEMS = ["Net market value (V)", "Collateral (C)", "MPOR (business days)", "EAD, margined basis",
             "EAD, unmargined cap", "Cap applies"]
STEPS = ["Replacement cost (RC)", "Aggregate add-on", "Multiplier", "PFE", "Alpha", "EAD"]
SELECTIONS = {"BA9:BC9": "Lists_NSCounterparties", "BE9:BG9": "Lists_NSNettingSets"}


def long_constant(name: str) -> int:
    match = re.search(rf"Public Const {name}\s+As Long = (\d+)\b", reports.config())
    assert match is not None, name
    return int(match.group(1))


class ReportNettingSetTests(overview.ReportsTemplateCase):

    @staticmethod
    def letters(column: int) -> str:
        text = ""
        while column:
            column, remainder = divmod(column - 1, 26)
            text = chr(65 + remainder) + text
        return text + "1"

    def block(self, view: str) -> tuple[int, int, int, int]:
        reference = self.names[reports.constant("REPORT_BLOCK_PREFIX") + view]
        match = re.fullmatch(r"Reports!(\$[A-Z]+\$\d+):(\$[A-Z]+\$\d+)", reference)
        assert match is not None, reference
        (first, top), (last, bottom) = overview.cell_reference(match.group(1)), overview.cell_reference(match.group(2))
        return first, top, last, bottom

    def sheet_xml(self) -> str:
        return self.package.read(buttons.sheet_parts(self.package)[reports.SHEET]).decode("utf-8")

    def test_the_names_lie_inside_the_netting_set_block(self) -> None:
        first, top, last, bottom = self.block("NettingSet")
        for name, size in SIZES.items():
            with self.subTest(name=name):
                left, upper, right, lower = self.area(name)
                self.assertTrue(first <= left <= right <= last and top <= upper <= lower <= bottom, name)
                self.assertEqual((lower - upper + 1, right - left + 1), size)
        self.assertEqual(long_constant("NV_CLASSES"), len(CLASSES))
        self.assertEqual(long_constant("NV_CAP_ROWS"), len(CAP_ITEMS))
        self.assertEqual(long_constant("NV_PERIODS"), 5)
        self.assertEqual(long_constant("NV_STEPS"), len(STEPS))
        self.assertEqual(self.address(*self.area("NM_NV_RUN")[:2]), reports.constant("NV_STATUS_CELL").replace("AZ8", "BJ8"))

    def test_the_labels_and_the_headers(self) -> None:
        left, top, _, _ = self.area("NM_NV_ADDON")
        self.assertEqual([self.text(self.address(left - 2, top + index)) for index in range(len(CLASSES))], CLASSES)
        self.assertEqual([self.text(self.address(left + offset, top - 1)) for offset in range(-2, 2)],
                         ["Asset class", None, "Add-on", "Share"])
        left, top, _, _ = self.area("NM_NV_CAP")
        self.assertEqual([self.text(self.address(left - 3, top + index)) for index in range(len(CAP_ITEMS))], CAP_ITEMS)
        left, top, _, _ = self.area("NM_NV_PREVIOUS")
        self.assertEqual([self.text(self.address(left + offset, top - 1)) for offset in range(4)],
                         ["Reference date", "EAD", "RC", "PFE"])
        left, top, _, _ = self.area("NM_NV_CALCULATION")
        self.assertEqual([self.text(self.address(left - 9, top + index)) for index in range(len(STEPS))], STEPS)
        self.assertEqual([self.text(self.address(left + offset, top - 1)) for offset in range(3)],
                         ["Amount", "Engine", "Difference"])
        for column, row, label in ((52, 16, "Add-on by asset class"), (56, 16, "Margin and cap"),
                                   (60, 16, "Previous periods"), (52, 9, "Counterparty"), (56, 9, "Netting set"),
                                   (52, 24, "Exposure calculation")):
            with self.subTest(label=label):
                self.assertEqual(self.text(self.address(column, row)), label)

    def test_no_figure_is_in_the_template(self) -> None:
        for name in ("NM_NV_ADDON", "NM_NV_CAP", "NM_NV_PREVIOUS", "NM_NV_CALCULATION", "NM_NV_MARGIN", "NM_NV_MESSAGE",
                     "NM_NV_PREVIOUS_NOTE", "NM_NV_BAND", "NM_NV_RUN", "NM_NV_COUNTERPARTY", "NM_NV_ID"):
            first_column, first_row, last_column, last_row = self.area(name)
            for row in range(first_row, last_row + 1):
                for column in range(first_column, last_column + 1):
                    address = self.address(column, row)
                    with self.subTest(name=name, cell=address):
                        self.assertIsNone(self.text(address))
        info = self.area("NM_NV_INFO")
        self.assertEqual(self.text(self.address(info[0], info[1])), reports.constant("OV_NO_RESULTS"))
        # every figure is a formula, but the selections and the two run cells, which a run writes
        for name in ("NM_NV_ADDON", "NM_NV_CAP", "NM_NV_PREVIOUS", "NM_NV_CALCULATION", "NM_NV_MARGIN", "NM_NV_MESSAGE",
                     "NM_NV_PREVIOUS_NOTE", "NM_NV_BAND"):
            first_column, first_row, last_column, last_row = self.area(name)
            for row in range(first_row, last_row + 1):
                for column in range(first_column, last_column + 1):
                    address = self.address(column, row)
                    with self.subTest(name=name, formula=address):
                        self.assertIsNotNone(self.cells[address].find(MAIN + "f"))

    def test_the_two_selections_are_the_only_unlocked_cells_with_a_drop_down(self) -> None:
        styles = ElementTree.fromstring(self.package.read("xl/styles.xml"))
        cell_xfs = styles.find(MAIN + "cellXfs")
        assert cell_xfs is not None
        unlocked = {index for index, xf in enumerate(cell_xfs)
                    if (xf.find(MAIN + "protection") is not None
                        and xf.find(MAIN + "protection").attrib.get("locked") == "0")}  # type: ignore[union-attr]
        found = sorted(address for address, cell in self.cells.items() if int(cell.attrib.get("s", "0")) in unlocked)
        self.assertEqual(found, ["BA9", "BB9", "BC9", "BE9", "BF9", "BG9"])
        merged = re.findall(r'<mergeCell ref="([A-Z]+\d+:[A-Z]+\d+)"', self.sheet_xml())
        for reference in SELECTIONS:
            self.assertIn(reference, merged)
        sheet = self.sheet_xml()
        for reference, name in SELECTIONS.items():
            with self.subTest(selection=reference):
                match = re.search(rf'<dataValidation [^>]*sqref="{reference}"[^>]*><formula1>([^<]+)</formula1>', sheet)
                assert match is not None, reference
                self.assertEqual(match.group(1), name)
                self.assertIn(name, self.names)
                self.assertTrue(self.names[name].startswith("Lists!"), self.names[name])
        self.assertEqual(reports.constant("NM_NV_COUNTERPARTIES"), SELECTIONS["BA9:BC9"])
        self.assertEqual(reports.constant("NM_NV_NETTINGSETS"), SELECTIONS["BE9:BG9"])
        self.assertEqual(self.area("NM_NV_COUNTERPARTY")[:2], overview.cell_reference("$BA$9"))
        self.assertEqual(self.area("NM_NV_ID")[:2], overview.cell_reference("$BE$9"))

    def test_the_cards_link_to_the_calculation(self) -> None:
        left, top, _, _ = self.area("NM_NV_CALCULATION")
        letters = self.address(left + 1, top).rstrip("0123456789")
        expected = {"rptNettingSet_Card1_Value": top, "rptNettingSet_Card2_Value": top + 3,
                    "rptNettingSet_Card3_Value": top + 5}
        links = {shape.find(f"{buttons.XDR}nvSpPr/{buttons.XDR}cNvPr").attrib["name"]: shape.attrib.get("textlink")  # type: ignore[union-attr]
                 for shape in self.drawing.iter(buttons.XDR + "sp")}
        for name, row in expected.items():
            with self.subTest(card=name):
                self.assertEqual(links.get(name), f"${letters}${row}")
        self.assertNotIn("rptNettingSet_Placeholder", links)

    def test_the_status_cell_holds_the_formula_of_the_dashboard(self) -> None:
        reference = reports.constant("NV_STATUS_CELL")
        formula = self.cells[reference].find(MAIN + "f")
        assert formula is not None
        self.assertEqual(formula.attrib.get("ref"), reference)
        overview_formula = self.cells[reports.constant("OV_STATUS_CELL")].find(MAIN + "f")
        assert overview_formula is not None
        self.assertEqual(formula.text, overview_formula.text)

    def test_the_helper_on_lists_reads_results_through_names(self) -> None:
        for name, column in (("Lists_NSResultsId", "C"), ("Lists_NSResultsCounterparty", "D"), ("Lists_NSResultsRegime", "E")):
            with self.subTest(name=name):
                self.assertEqual(self.names[name], f"Results!${column}$7:${column}$10016")
        self.assertEqual(long_constant("NV_RESULTS_ROWS"), 10010)
        self.assertEqual(long_constant("NV_HISTORY_ROWS"), 50000)
        # a shared formula cannot name another sheet, and the header of the currency list stays alone in its row
        parts = buttons.sheet_parts(self.package)
        lists = self.package.read(parts[reports.constant("SH_LISTS")]).decode("utf-8")
        for formula in re.findall(r'<f t="shared" ref="[^"]+" si="\d+">([^<]*)</f>', lists):
            self.assertNotIn("!", formula)

    def test_it_follows_the_life_cycle_of_the_overview(self) -> None:
        main = overview.MAIN_MODULE.read_text(encoding="cp1252")

        def body(signature: str) -> str:
            text = main[main.index(signature):]
            return text[:text.index("\nEnd Sub")]

        self.assertIn("WriteReportNettingSet Sheet, Regime, ReferenceDate", body("Private Sub WriteReportOverview()"))
        clear = body("Private Sub ClearReportOverview()")
        for name in ("NM_NV_INFO", "NM_NV_RUN"):
            self.assertIn(f"Sheet.Range({name})", clear)
        self.assertIn("RecalculateNettingSetView Sheet", clear)
        # a selection is not an output: no operation empties it
        for name in ("NM_NV_COUNTERPARTY", "NM_NV_ID"):
            self.assertNotIn(name, clear)
            self.assertNotIn(name, body("Private Sub WriteReportNettingSet("))
        self.assertIn("GetSheet(SH_REPORTS).Range(NV_STATUS_CELL).Calculate", body("Private Sub RefreshResultsStatus()"))
        write = body("Private Sub WriteReportNettingSet(")
        for name in ("NM_NV_INFO", "NM_NV_RUN"):
            self.assertIn(f"Sheet.Range({name})", write)
        self.assertIn("RecalculateNettingSetView Sheet", write)


if __name__ == "__main__":
    unittest.main()
