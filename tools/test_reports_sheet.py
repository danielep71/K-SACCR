"""The Reports sheet of the workbook template and its navigation routine (#833).

Reports holds five views of the last run on one sheet. Each view has a block of columns under the workbook name
Reports_<View>, a tab of the bar of row 4 and its charts and shapes, named rpt<View>_. M_Main.ApplyReportView shows
one block and hides the other four; the template opens on the first view. These tests hold the template to the
constants of CORE_Config the routine reads, so that the routine, the template and the tests agree on the views, their
columns, their widths and the look of the tabs.
"""

from __future__ import annotations

import re
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

import test_template_buttons as buttons

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
CONFIG = ROOT / "src" / "core" / "CORE_Config.bas"
MAIN_MODULE = ROOT / "src" / "workbook" / "M_Main.bas"
SHEET = "Reports"
XDR, A = buttons.XDR, buttons.A
EMU = 9525
NAV_SHAPES = re.compile(r"^(NavBar|NavBarTop|NavBarHide|NavBarShow|Nav_.+)$")  # the navigation bar of #615
LABELS = {"Overview": "Overview", "CounterpartyType": "Counterparty type", "Top10": "Top 10", "Limits": "Limits",
          "NettingSet": "Netting set"}
EXTENDED_BLOCKS = {"Overview": 41, "Top10": 41}  # the blocks that go on below the 16:9 area, to this row (#836)


def config() -> str:
    return CONFIG.read_text(encoding="cp1252")


def constant(name: str) -> str:
    match = re.search(rf'Public Const {name}\s+As (?:String|Long) = ("([^"]*)"|&H([0-9A-F]+))', config())
    assert match is not None, name
    return match.group(2) if match.group(2) is not None else match.group(3)


def bgr_to_rgb(value: str) -> str:
    """The RRGGBB of a VBA colour literal &HBBGGRR."""
    value = value.rjust(6, "0")
    return (value[4:6] + value[2:4] + value[0:2]).upper()


def column_number(letters: str) -> int:
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


class ReportsSheetTests(unittest.TestCase):
    package: zipfile.ZipFile
    xml: str
    drawing: ElementTree.Element
    names: dict[str, str]
    views: list[str]
    sheet_order: list[str]

    @classmethod
    def setUpClass(cls) -> None:
        cls.package = zipfile.ZipFile(TEMPLATE)
        parts = buttons.sheet_parts(cls.package)
        cls.sheet_order = list(parts)
        cls.xml = cls.package.read(parts[SHEET]).decode("utf-8")
        cls.drawing = ElementTree.fromstring(cls.package.read(buttons.drawing_of(cls.package, parts[SHEET])))
        workbook = cls.package.read("xl/workbook.xml").decode("utf-8")
        cls.names = dict(re.findall(r'<definedName name="([^"]+)">([^<]+)</definedName>', workbook))
        cls.views = constant("REPORT_VIEWS").split("|")

    @classmethod
    def tearDownClass(cls) -> None:
        cls.package.close()

    def block(self, view: str) -> tuple[int, int, int, int]:
        """First column, last column, first row and last row of a view's block."""
        reference = self.names[constant("REPORT_BLOCK_PREFIX") + view]
        match = re.fullmatch(r"Reports!\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)", reference)
        assert match is not None, reference
        return column_number(match.group(1)), column_number(match.group(3)), int(match.group(2)), int(match.group(4))

    def columns(self) -> dict[int, tuple[float, bool]]:
        """Width and hidden state of each column the sheet declares."""
        found: dict[int, tuple[float, bool]] = {}
        for low, high, attributes in re.findall(r'<col min="(\d+)" max="(\d+)"([^>]*)/>', self.xml):
            width = float(re.search(r'width="([\d.]+)"', attributes).group(1))  # type: ignore[union-attr]
            for column in range(int(low), int(high) + 1):
                found[column] = (width, 'hidden="1"' in attributes)
        return found

    def shapes(self) -> dict[str, ElementTree.Element]:
        return {item.attrib["name"]: item for item in self.drawing.iter(XDR + "cNvPr")}

    def test_the_sheet_follows_the_dashboard_as_an_output(self) -> None:
        self.assertEqual(self.sheet_order.index(SHEET), self.sheet_order.index("Dashboard") + 1)
        self.assertIn('codeName="shReports"', self.xml)
        self.assertIn('<tabColor rgb="FF2E75B6"/>', self.xml)
        self.assertIn('<sheetProtection sheet="1" objects="1" scenarios="1"/>', self.xml)
        self.assertRegex(self.xml, r'<pane xSplit="2" ySplit="4" topLeftCell="C5" activePane="bottomRight" state="frozen"/>')
        self.assertIn(f'Public Const SH_REPORTS     As String = "{SHEET}"', config())

    def test_the_views_are_the_five_of_the_bar(self) -> None:
        self.assertEqual(self.views, list(LABELS))
        for view in self.views:
            self.assertIn(constant("REPORT_BLOCK_PREFIX") + view, self.names)

    def test_the_blocks_sit_side_by_side_after_the_bar_column_on_a_16_9_area(self) -> None:
        expected_first = 4  # column C holds the bar and is never hidden
        for view in self.views:
            with self.subTest(view=view):
                first, last, top, bottom = self.block(view)
                self.assertEqual(first, expected_first)
                # Rows 5 to 34 are the 16:9 area; the Overview's table Exposure concentration and the summary of
                # the Top 10 go on below it, to row 41 (#836).
                self.assertEqual((top, bottom), (5, EXTENDED_BLOCKS.get(view, 34)))
                widths = self.columns()
                pixels = sum(int(widths[column][0] * buttons.EXCEL_PX_PER_UNIT) for column in range(first, last + 1))
                self.assertAlmostEqual(pixels / ((34 - top + 1) * 20), 16 / 9, delta=0.15)
                expected_first = last + 1

    def test_the_template_widths_are_the_constants_of_each_view(self) -> None:
        widths = self.columns()
        main = MAIN_MODULE.read_text(encoding="cp1252")
        for view in self.views:
            with self.subTest(view=view):
                first, last, _, _ = self.block(view)
                name = "REPORT_WIDTHS_" + view.upper()
                listed = [float(value) for value in constant(name).split("|")]
                self.assertEqual(listed, [widths[column][0] for column in range(first, last + 1)])
                self.assertRegex(main, rf'Case "{view}"\r?\n\s+ReportViewWidths = {name}\r?\n')

    def test_the_template_opens_on_the_first_view(self) -> None:
        widths = self.columns()
        for column in (1, 2, 3):
            self.assertFalse(widths[column][1], column)
        shapes = self.shapes()
        for index, view in enumerate(self.views):
            with self.subTest(view=view):
                first, last, _, _ = self.block(view)
                self.assertEqual({widths[column][1] for column in range(first, last + 1)}, {index != 0})
                owned = [name for name in shapes if name.startswith(f"{constant('REPORT_SHAPE_PREFIX')}{view}_")]
                self.assertTrue(owned, view)
                for name in owned:
                    self.assertEqual(shapes[name].attrib.get("hidden") == "1", index != 0, name)

    def test_the_shapes_of_the_hidden_blocks_size_with_their_cells(self) -> None:
        # The columns of every view but the first are hidden when the workbook opens, and Excel
        # gives a shape anchored there no width; only a shape that sizes with its cells gets it
        # back when the routine shows the columns (#835).
        prefix = constant("REPORT_SHAPE_PREFIX")
        for anchor in self.drawing.iter(XDR + "twoCellAnchor"):
            names = [item.attrib["name"] for item in anchor.iter(XDR + "cNvPr")]
            for view in self.views[1:]:
                for name in names:
                    if name.startswith(f"{prefix}{view}_"):
                        with self.subTest(shape=name):
                            self.assertEqual(anchor.attrib.get("editAs", "twoCell"), "twoCell", name)

    def test_every_shape_belongs_to_the_bar_a_block_or_the_navigation_bar(self) -> None:
        prefixes = tuple(f"{constant('REPORT_SHAPE_PREFIX')}{view}_" for view in self.views)
        for name in self.shapes():
            with self.subTest(shape=name):
                self.assertTrue(name == constant("REPORT_BAR") or name.startswith(constant("REPORT_TAB_PREFIX"))
                                or name.startswith(prefixes) or NAV_SHAPES.match(name), name)

    def test_the_bar_is_a_group_of_tabs_in_row_4_anchored_on_column_c(self) -> None:
        groups = [anchor for anchor in self.drawing.iter(XDR + "oneCellAnchor")
                  if (found := anchor.find(f"{XDR}grpSp/{XDR}nvGrpSpPr/{XDR}cNvPr")) is not None
                  and found.attrib["name"] == constant("REPORT_BAR")]
        self.assertEqual(len(groups), 1)
        anchor = groups[0]
        # Column C is never hidden, so the bar keeps its place whichever block is shown; Excel cuts an offset
        # wider than its column (#926).
        self.assertEqual(anchor.findtext(f"{XDR}from/{XDR}col"), "2")
        self.assertEqual(anchor.findtext(f"{XDR}from/{XDR}row"), "3")
        lefts = buttons.excel_column_lefts(self.xml)
        self.assertLessEqual(int(anchor.findtext(f"{XDR}from/{XDR}colOff") or "0") // EMU, lefts[3] - lefts[2])
        tabs = list(anchor.iter(XDR + "sp"))
        self.assertEqual([buttons.shape_name(tab) for tab in tabs],
                         [constant("REPORT_TAB_PREFIX") + view for view in self.views])
        active = (bgr_to_rgb(constant("REPORT_TAB_ACTIVE_FILL")), bgr_to_rgb(constant("REPORT_TAB_ACTIVE_TEXT")))
        plain = (bgr_to_rgb(constant("REPORT_TAB_FILL")), bgr_to_rgb(constant("REPORT_TAB_TEXT")))
        edge = None
        for index, (tab, view) in enumerate(zip(tabs, self.views, strict=True)):
            with self.subTest(view=view):
                self.assertEqual(tab.attrib["macro"], f"[0]!ShowReport{view}")
                self.assertEqual("".join(item.text or "" for item in tab.iter(A + "t")), LABELS[view])
                fill = tab.find(f"{XDR}spPr/{A}solidFill/{A}srgbClr")
                ink = tab.find(f".//{A}rPr/{A}solidFill/{A}srgbClr")
                assert fill is not None and ink is not None
                self.assertEqual((fill.attrib["val"], ink.attrib["val"]), active if index == 0 else plain)
                geometry = tab.find(f"{XDR}spPr/{A}prstGeom")
                assert geometry is not None
                self.assertEqual(geometry.attrib["prst"], "rect")  # flat tabs (owner's reference, 2026-12-14)
                position = tab.find(f"{XDR}spPr/{A}xfrm/{A}off")
                size = tab.find(f"{XDR}spPr/{A}xfrm/{A}ext")
                assert position is not None and size is not None
                if edge is not None:
                    self.assertLessEqual(int(position.attrib["x"]) - edge, 4 * EMU)  # side by side
                edge = int(position.attrib["x"]) + int(size.attrib["cx"])

    def test_the_tab_macros_are_public_and_share_one_routine(self) -> None:
        main = MAIN_MODULE.read_text(encoding="cp1252")
        for view in self.views:
            with self.subTest(view=view):
                body = re.search(rf"(?ms)^Public Sub ShowReport{view}\(\).*?^End Sub", main)
                assert body is not None
                self.assertIn(f'ReportViewCommand "{view}"', body.group(0))
        self.assertEqual(len(re.findall(r"(?m)^Private Function ApplyReportView\(", main)), 1)
        # Only the navigation routine changes the columns of the sheet.
        for name in ("ReportViewCommand", "ShowReportView_Silent"):
            body = re.search(rf"(?ms)^(?:Public|Private) (?:Sub|Function) {name}\(.*?^End (?:Sub|Function)", main)
            assert body is not None
            self.assertNotIn(".Hidden", body.group(0), name)

    def test_the_sheet_review_pictures_every_view(self) -> None:
        review = (ROOT / "tools" / "Review-SACCR-Sheets.ps1").read_text(encoding="utf-8")
        listed = re.search(r'\$script:reportViews = @\(([^)]*)\)', review)
        assert listed is not None
        self.assertEqual(re.findall(r'"(\w+)"', listed.group(1)), self.views)
        self.assertIn('if ($name -eq "Reports") {', review)


if __name__ == "__main__":
    unittest.main()
