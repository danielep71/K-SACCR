"""Tests of the buttons and notes of the workbook template and of the Ribbon (#719, #727, #731, #988, #1091).

Every command on a sheet is a rounded-rectangle shape with its macro assigned, in the title row of the sheet,
and the template holds no form control any more. The staging sheets carry a note on D8 that explains
the row of CSV field names (#731). The Ribbon holds Clear outputs as a button of its own, and the help of
the active sheet, whose Help button the sheets no longer carry (#988).
"""

from __future__ import annotations

import re
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
UI = "{http://schemas.microsoft.com/office/2009/07/customui}"
XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

NAVY, BLUE = "1F3864", "DDEBF7"  # BLUE: the light fill of a secondary command, with navy text
HELP_NAME, HELP_MACRO = "btn_Help", "ShowSheetHelp"  # #863, #926; on the Ribbon since #988, on no sheet
CLEAR = (("btn_ClearOutputs", "ClearOutputs", "Clear outputs", BLUE),)
STAGING = (("btn_ImportCsv", "{import}", "Import CSV", NAVY),
           ("btn_ValidateStaging", "ValidateStaging", "Validate staging", NAVY),
           ("btn_CommitImport", "CommitImport", "Commit import", NAVY),
           ("btn_ExportImportSpecification", "ExportImportSpecification", "Export import specifications", BLUE),
           ("btn_ClearStaging", "{clear}", "Clear staging", BLUE))  # #1091
BANK_IMPORT = ("btn_ImportCsv", "{import}", "Import CSV", NAVY)
BANK_TEMPLATE = ("btn_ExportCsvTemplate", "{export}", "Export CSV template", BLUE)
BANK_CLEAR = ("btn_ClearBank", "{clear}", "Clear bank figures", BLUE)  # #815
# Sheet: (name, macro, label, fill) of each shape, in order from the left.
EXPECTED = {
    "Results": CLEAR, "HedgingSets": CLEAR, "Buckets": CLEAR, "TradeCalc": CLEAR, "Checks": CLEAR,
    "Reconciliation": CLEAR, "TradeReconciliation": CLEAR,
    "Params": (("btn_DownloadClosingPrices", "DownloadClosingPrices", "Download prices", BLUE),),
    "FormulaTest": (("btn_RandomizeInputs", "RandomizeFormulaTestInputs", "Randomize inputs", NAVY),
                    ("btn_RestoreDefaults", "RestoreFormulaTestDefaults", "Restore defaults", BLUE)),
    "Import_NettingSets": tuple((a, b.replace("{import}", "ImportNettingSetsCsv").replace("{clear}", "ClearNettingSetsStaging"), c, d)
                                for a, b, c, d in STAGING),
    "Import_Trades": tuple((a, b.replace("{import}", "ImportTradesCsv").replace("{clear}", "ClearTradesStaging"), c, d)
                           for a, b, c, d in STAGING),
    "Counterparties": (("btn_ImportCsv", "ImportCounterpartiesCsv", "Import CSV", NAVY),  # #831
                       ("btn_ExportCsvTemplate", "ExportCounterpartiesCsvTemplate", "Export CSV template", BLUE),
                       ("btn_ClearCounterparties", "ClearCounterparties", "Clear counterparties", BLUE)),
    "BankNettingSets": tuple((a, b.replace("{import}", "ImportBankNettingSetsCsv").replace(
        "{export}", "ExportBankNettingSetsCsvTemplate").replace("{clear}", "ClearBankNettingSets"), c, d)
        for a, b, c, d in (BANK_IMPORT, BANK_TEMPLATE, BANK_CLEAR)),
    "BankTrades": tuple((a, b.replace("{import}", "ImportBankTradesCsv").replace(
        "{export}", "ExportBankTradesCsvTemplate").replace("{clear}", "ClearBankTrades"), c, d)
        for a, b, c, d in (BANK_IMPORT, BANK_TEMPLATE, BANK_CLEAR)),
} | {name: () for name in ("Home", "NettingSets", "Trades", "Dashboard", "Reports", "Limits", "RunHistory", "ResultsHistory",
                               "ReconSummary", "C_34.02.a(0001)", "C_34.02.a(0002)", "C_34.02.b(0001)", "C_34.02.b(0002)", "C_34.03(0001)",
                               "C_34.03(0002)", "C_34.06", "C_34.10", "Calculator", "TestCatalogue", "Basel_vs_CRR", "README")}
# The shapes start no further than this right of the left edge of column C, and clear of the title (Params
# is the exception: its Download prices button sits beside the FX table).
NOTES = ("Import_NettingSets", "Import_Trades")  # the sheets with a note on D8 (#731)
HEADER_NOTES = ("NettingSets", "Trades")  # the sheets with a note on every header (#756)
# The COREP sheets: a note on every cell K-SACCR does not fill, with the reason (#666).
COREP_NOTES = ("C_34.02.a(0001)", "C_34.02.a(0002)", "C_34.02.b(0001)", "C_34.02.b(0002)", "C_34.03(0002)", "C_34.06",
               "C_34.10")
LATEST_START_PX = 480
EMU = 9525
GAP_PX = 8
EXCEL_PX_PER_UNIT = 8  # the column metrics Excel draws the template with: Aptos 11, 8 px a width unit


def sheet_parts(package: zipfile.ZipFile) -> dict[str, str]:
    """The part name of every sheet of the workbook, by sheet name."""
    workbook = ElementTree.fromstring(package.read("xl/workbook.xml"))
    relationships = {item.attrib["Id"]: item.attrib["Target"]
                     for item in ElementTree.fromstring(package.read("xl/_rels/workbook.xml.rels")).iter(REL + "Relationship")}
    return {item.attrib["name"]: "xl/" + relationships[item.attrib[RID]].lstrip("/").removeprefix("xl/")
            for item in workbook.iter(MAIN + "sheet")}


def drawing_of(package: zipfile.ZipFile, part: str) -> str:
    rels = package.read(part.replace("worksheets/", "worksheets/_rels/") + ".rels").decode("utf-8")
    match = re.search(r'Type="[^"]*/drawing" Target="\.\./drawings/(drawing\d+\.xml)"', rels)
    assert match is not None, part
    return "xl/drawings/" + match.group(1)


def anchor_column(anchor: ElementTree.Element) -> int:
    return int(anchor.findtext(f"{XDR}from/{XDR}col") or "0")


def shape_name(shape: ElementTree.Element) -> str:
    properties = shape.find(f"{XDR}nvSpPr/{XDR}cNvPr")
    return properties.attrib.get("name", "") if properties is not None else ""


def excel_column_lefts(sheet: str, count: int = 60) -> list[int]:
    """The left edge in pixels of columns 1 to count (index 0 is column A), as Excel draws them at 100% zoom."""
    match = re.search(r'<sheetFormatPr[^>]*defaultColWidth="([\d.]+)"', sheet)
    default = int(float(match.group(1)) * EXCEL_PX_PER_UNIT) if match else 72
    widths: dict[int, int] = {}
    for low, high, attributes in re.findall(r'<col min="(\d+)" max="(\d+)"([^>]*)/>', sheet):
        width = re.search(r'width="([\d.]+)"', attributes)
        pixels = 0 if 'hidden="1"' in attributes or width is None else int(float(width.group(1)) * EXCEL_PX_PER_UNIT)
        for column in range(int(low), int(high) + 1):
            widths[column] = pixels
    lefts = [0]
    for column in range(1, count):
        lefts.append(lefts[-1] + widths.get(column, default))
    return lefts


def column_widths(sheet: str) -> dict[int, int]:
    out: dict[int, int] = {}
    for low, high, width in re.findall(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', sheet):
        for column in range(int(low), int(high) + 1):
            out[column] = int(float(width) * 7 + 5)
    return out


class ShapeButtonTests(unittest.TestCase):
    def setUp(self) -> None:
        self.package = zipfile.ZipFile(TEMPLATE)
        self.addCleanup(self.package.close)
        self.parts = sheet_parts(self.package)

    def shapes(self, name: str) -> list[ElementTree.Element]:
        drawing = ElementTree.fromstring(self.package.read(drawing_of(self.package, self.parts[name])))
        return [item for item in drawing.iter(XDR + "sp") if shape_name(item).startswith("btn_")]

    def test_the_template_has_no_form_control(self) -> None:
        names = self.package.namelist()
        self.assertEqual([item for item in names if "ctrlProp" in item], [])
        self.assertNotIn("ctrlProp", self.package.read("[Content_Types].xml").decode("utf-8"))
        # The only VML left holds the notes of #731, #756 and #666: no object of it is a control.
        for item in (item for item in names if item.endswith(".vml")):
            vml = self.package.read(item).decode("utf-8")
            self.assertEqual(set(re.findall(r'ObjectType="(\w+)"', vml)), {"Note"}, item)
        for name, part in self.parts.items():
            sheet = self.package.read(part).decode("utf-8")
            self.assertNotIn("<controls>", sheet, name)
            if name not in NOTES + HEADER_NOTES + COREP_NOTES:
                self.assertNotIn("legacyDrawing", sheet, name)
            if name in ("Lists", "Cover"):  # the hidden sheet of the drop-down lists (#863) and the Cover (#1038)
                # have no drawing
                self.assertNotIn("<drawing ", sheet)
                continue
            drawing = self.package.read(drawing_of(self.package, part)).decode("utf-8")
            self.assertNotRegex(drawing, r'name="Button \d+"', name)

    def test_the_staging_sheets_explain_their_field_name_row_in_a_note(self) -> None:
        strings = [re.sub("<[^>]+>", "", item) for item in
                   re.findall(r"<si>(.*?)</si>", self.package.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
        for name in NOTES:
            part = self.parts[name]
            sheet = self.package.read(part).decode("utf-8")
            rels = self.package.read(part.replace("worksheets/", "worksheets/_rels/") + ".rels").decode("utf-8")
            self.assertRegex(rels, r'Type="[^"]*/comments" Target="\.\./comments\d+\.xml"', name)
            self.assertRegex(rels, r'Type="[^"]*/vmlDrawing" Target="\.\./drawings/vmlDrawing\d+\.vml"', name)
            self.assertIn("<legacyDrawing ", sheet, name)
            comments = ElementTree.fromstring(self.package.read(
                "xl/" + re.search(r'Target="\.\./(comments\d+\.xml)"', rels).group(1)))  # type: ignore[union-attr]
            notes = list(comments.iter(MAIN + "comment"))
            self.assertEqual([note.attrib["ref"] for note in notes], ["D8"], name)
            text = "".join(item.text or "" for item in notes[0].iter(MAIN + "t"))
            self.assertTrue(text.startswith("CSV field names."), name)
            self.assertIn("The workbook does not read this row", text, name)
            # D8 is the first CSV field name of the sheet, on the row above the header of the table.
            cell = re.search(r'<c r="D8"[^>]*t="s"[^>]*><v>(\d+)</v>', sheet)
            self.assertIsNotNone(cell, name)
            self.assertRegex(strings[int(cell.group(1))], r"^[a-z_]+$", name)  # type: ignore[union-attr]
            self.assertRegex(sheet, r'<row r="9"[^>]*>', name)

    def test_every_sheet_has_its_shapes_with_their_macros(self) -> None:
        for name, expected in EXPECTED.items():
            found = self.shapes(name)
            self.assertEqual(len(found), len(expected), name)
            for shape, (button, macro, label, fill) in zip(found, expected, strict=True):
                self.assertEqual(shape.attrib["macro"], f"[0]!{macro}", (name, button))
                self.assertEqual(shape_name(shape), button)
                geometry = shape.find(f"{XDR}spPr/{A}prstGeom")
                assert geometry is not None
                self.assertEqual(geometry.attrib["prst"], "roundRect", (name, button))
                color = shape.find(f"{XDR}spPr/{A}solidFill/{A}srgbClr")
                assert color is not None
                self.assertEqual(color.attrib["val"], fill, (name, button))
                self.assertEqual("".join(item.text or "" for item in shape.iter(A + "t")), label, (name, button))

    def test_the_price_button_sits_beside_the_fx_table_and_clear_of_the_stamp_and_the_closing_days_title(self) -> None:
        # Not in the title row's text: the button is at the FX table, left of the date stamp in G59.
        strings = [re.sub("<[^>]+>", "", item) for item in
                   re.findall(r"<si>(.*?)</si>", self.package.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
        sheet = self.package.read(self.parts["Params"]).decode("utf-8")
        title = next(int(row) for row, index in re.findall(r'<c r="C(\d+)"[^>]*t="s"[^>]*><v>(\d+)</v>', sheet)
                     if strings[int(index)] == "FX rates")
        drawing = ElementTree.fromstring(self.package.read(drawing_of(self.package, self.parts["Params"])))
        groups = [anchor for anchor in drawing.iter(XDR + "oneCellAnchor")
                  if anchor.find(f"{XDR}grpSp/{XDR}nvGrpSpPr/{XDR}cNvPr") is not None
                  and anchor.find(f"{XDR}grpSp/{XDR}nvGrpSpPr/{XDR}cNvPr").attrib["name"] == "btn_Group"]  # type: ignore[union-attr]
        self.assertEqual(len(groups), 1)
        group = groups[0]
        first = int(group.findtext(f"{XDR}from/{XDR}row") or "0") + 1  # the sheet row where the shapes start
        self.assertIn(first, (title - 1, title))
        self.assertEqual(group.find(XDR + "clientData").attrib.get("fLocksWithSheet", "1"), "1")  # type: ignore[union-attr]  # 1 is the default
        widths = column_widths(sheet)
        origin = sum(widths.get(index, 64) for index in range(1, anchor_column(group) + 1)) + \
            int(group.findtext(f"{XDR}from/{XDR}colOff") or "0") // EMU
        edges = {}
        for shape in group.iter(XDR + "sp"):
            position = shape.find(f"{XDR}spPr/{A}xfrm/{A}off")
            size = shape.find(f"{XDR}spPr/{A}xfrm/{A}ext")
            assert position is not None and size is not None
            left = origin + int(position.attrib["x"]) // EMU
            edges[shape_name(shape)] = (left, left + int(size.attrib["cx"]) // EMU)
        self.assertEqual(list(edges), ["btn_DownloadClosingPrices"])
        left, right = edges["btn_DownloadClosingPrices"]
        column_e = (sum(widths.get(index, 64) for index in range(1, 5)), sum(widths.get(index, 64) for index in range(1, 6)))
        column_g = sum(widths.get(index, 64) for index in range(1, 7))
        self.assertTrue(column_e[0] <= left < column_e[1], (edges, column_e))  # the button starts in column E, beside the table
        self.assertLessEqual(right, column_g + 2)  # and ends before the date stamp in column G

    def test_shapes_sit_in_the_title_row_left_of_the_old_buttons_and_clear_of_the_title(self) -> None:
        strings = [re.sub("<[^>]+>", "", item) for item in
                   re.findall(r"<si>(.*?)</si>", self.package.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
        for name in (sheet for sheet in EXPECTED if sheet != "Params" and EXPECTED[sheet]):
            sheet = self.package.read(self.parts[name]).decode("utf-8")
            title = strings[int(re.search(r'<c r="C2"[^>]*t="s"[^>]*><v>(\d+)</v>', sheet).group(1))]  # type: ignore[union-attr]
            widths = column_widths(sheet)
            drawing = ElementTree.fromstring(self.package.read(drawing_of(self.package, self.parts[name])))
            groups = [anchor for anchor in drawing.iter(XDR + "oneCellAnchor")
                      if anchor.find(f"{XDR}grpSp/{XDR}nvGrpSpPr/{XDR}cNvPr") is not None
                      and anchor.find(f"{XDR}grpSp/{XDR}nvGrpSpPr/{XDR}cNvPr").attrib["name"] == "btn_Group"]  # type: ignore[union-attr]
            self.assertEqual(len(groups), 1, name)
            anchor = groups[0]
            self.assertEqual(anchor.findtext(f"{XDR}from/{XDR}row"), "1", name)
            column = int(anchor.findtext(f"{XDR}from/{XDR}col") or "0")
            offset = int(anchor.findtext(f"{XDR}from/{XDR}colOff") or "0") // EMU
            # #926: Excel cuts an offset wider than its column to the next column's edge, which put the Help
            # button of TestCatalogue on the title.
            lefts = excel_column_lefts(sheet)
            self.assertLessEqual(offset, lefts[column + 1] - lefts[column], f"{name}: offset wider than its column")
            start = sum(widths.get(index, 64) for index in range(3, column + 1)) + offset
            # They start after the frozen columns: a group across the freeze would be cut when the sheet scrolls.
            frozen = int(re.search(r'<pane xSplit="(\d+)"', sheet).group(1))  # type: ignore[union-attr]
            self.assertGreaterEqual(column, frozen, f"{name}: the shapes start in a frozen column")
            self.assertGreaterEqual(start, 12 * len(title) - 17, f"{name}: the shapes cover the title")
            self.assertLessEqual(start, LATEST_START_PX, name)
            # Inside the group the shapes follow one another with the same gap, whatever the column widths.
            edge = None
            for shape in anchor.iter(XDR + "sp"):
                position = shape.find(f"{XDR}spPr/{A}xfrm/{A}off")
                size = shape.find(f"{XDR}spPr/{A}xfrm/{A}ext")
                assert position is not None and size is not None
                left = int(position.attrib["x"]) // EMU
                if edge is not None:
                    self.assertEqual(left - edge, GAP_PX, name)
                edge = left + int(size.attrib["cx"]) // EMU

    def test_no_sheet_has_a_help_button(self) -> None:
        # #988: the help of the active sheet is on the Ribbon (Sheet help); no shape of any sheet runs it.
        for name, part in self.parts.items():
            if name in ("Lists", "Cover"):  # no drawing (#863, #1038)
                continue
            drawing = self.package.read(drawing_of(self.package, part)).decode("utf-8")
            with self.subTest(sheet=name):
                self.assertNotIn(f'name="{HELP_NAME}"', drawing)
                self.assertNotIn(f"!{HELP_MACRO}", drawing)

    def test_shape_identifiers_are_unique_in_each_drawing(self) -> None:
        for name in EXPECTED:
            drawing = self.package.read(drawing_of(self.package, self.parts[name])).decode("utf-8")
            ids = re.findall(r'<xdr:cNvPr id="(\d+)"', drawing)
            self.assertEqual(len(ids), len(set(ids)), name)

    def test_the_macros_exist_and_are_public(self) -> None:
        source = "".join(path.read_text(encoding="cp1252") for path in (ROOT / "src" / "workbook").glob("*.bas"))
        for expected in EXPECTED.values():
            for _, macro, _, _ in expected:
                self.assertRegex(source, rf"(?m)^Public Sub {macro}\(\)", macro)


class RibbonButtonTests(unittest.TestCase):
    def test_clear_outputs_is_a_button_of_the_calculation_group(self) -> None:
        tree = ElementTree.parse(ROOT / "src" / "workbook" / "customUI14.xml").getroot()
        parents = {child: parent for parent in tree.iter() for child in parent}
        buttons = [item for item in tree.iter(UI + "button") if item.attrib["id"] == "ksClearOutputs"]
        self.assertEqual(len(buttons), 1)
        parent = parents[buttons[0]]
        self.assertEqual(parent.tag, UI + "group")
        self.assertEqual(parent.attrib["id"], "ksGrpCalculation")
        self.assertEqual(buttons[0].attrib["onAction"], "RibbonAction")

    def test_the_ribbon_maps_the_button_to_the_macro(self) -> None:
        source = (ROOT / "src" / "workbook" / "M_Ribbon.bas").read_text(encoding="utf-8")
        self.assertRegex(source, r'Case "ksClearOutputs"\s+RibbonMacro = "ClearOutputs"')

    def test_sheet_help_is_a_button_of_the_help_group(self) -> None:
        # #988: the help of the active sheet, which the sheets' Help buttons ran until then.
        tree = ElementTree.parse(ROOT / "src" / "workbook" / "customUI14.xml").getroot()
        parents = {child: parent for parent in tree.iter() for child in parent}
        buttons = [item for item in tree.iter(UI + "button") if item.attrib["id"] == "ksHelp"]
        self.assertEqual(len(buttons), 1)
        self.assertEqual(parents[buttons[0]].attrib["id"], "ksGrpHelp")
        self.assertEqual(buttons[0].attrib["onAction"], "RibbonAction")
        source = (ROOT / "src" / "workbook" / "M_Ribbon.bas").read_text(encoding="cp1252")
        self.assertRegex(source, rf'Case "ksHelp"\s+RibbonMacro = "{HELP_MACRO}"')


if __name__ == "__main__":
    unittest.main()
