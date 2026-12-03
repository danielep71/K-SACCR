"""Tests of the template's XML attribute types and the uniqueness of its macros (#856)."""
import io
import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path

import check_template_types as gate
from check_workbook_protection import TEMPLATE, sheet_parts

ROOT = Path(__file__).resolve().parents[1]
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def sheet(data: str = "", head: str = "") -> bytes:
    return f'<worksheet xmlns="{MAIN}">{head}<sheetData>{data}</sheetData></worksheet>'.encode()


class TypeTests(unittest.TestCase):
    def test_repository_passes(self) -> None:
        report = gate.run_check(ROOT)
        self.assertEqual(report["status"], "pass", report["findings"])
        self.assertGreater(report["macros"], 20)

    def test_a_row_height_in_custom_height_is_refused_with_sheet_row_and_attribute(self) -> None:
        # The edit of #855: the height 76.5 written into customHeight, a boolean.
        findings = gate.type_findings("README", sheet('<row r="8" ht="76.5" customHeight="76.5"/>'))
        self.assertEqual(findings, ['README: row 8: attribute customHeight="76.5" of <row> is not a boolean'])

    def test_wrong_numbers_references_and_cell_types_are_refused(self) -> None:
        data = ('<row r="3" ht="tall"><c r="A3" s="x" t="number"/><c r="3A"/></row>')
        head = ('<cols><col min="1" max="2" width="12,5" customWidth="yes"/></cols>')
        tail = '<mergeCells><mergeCell ref="A1:"/></mergeCells>'
        xml = f'<worksheet xmlns="{MAIN}">{head}<sheetData>{data}</sheetData>{tail}</worksheet>'.encode()
        findings = gate.type_findings("Params", xml)
        self.assertIn('Params: row 3: attribute ht="tall" of <row> is not a number', findings)
        self.assertIn('Params: c A3: attribute s="x" of <c> is not an unsigned integer', findings)
        self.assertIn('Params: c A3: attribute t="number" of <c> is not a cell type', findings)
        self.assertIn('Params: c 3A: attribute r="3A" of <c> is not a cell reference', findings)
        self.assertIn('Params: columns 1 to 2: attribute width="12,5" of <col> is not a number', findings)
        self.assertIn('Params: columns 1 to 2: attribute customWidth="yes" of <col> is not a boolean', findings)
        self.assertIn('Params: mergeCell A1:: attribute ref="A1:" of <mergeCell> is not a range', findings)
        self.assertEqual(len(findings), 7)

    def test_the_schema_values_pass(self) -> None:
        head = ('<sheetViews><sheetView showGridLines="0" tabSelected="true" zoomScale="100" workbookViewId="0">'
                '<pane ySplit="5" topLeftCell="A6" state="frozen"/><selection activeCell="C6" sqref="C6 D7:E8"/>'
                '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15" customHeight="1"/>'
                '<cols><col min="1" max="16384" width="9.140625" style="3" customWidth="1"/></cols>')
        data = '<row r="1" ht="30.75" customHeight="1" s="2" customFormat="1"><c r="XFD1" t="s"/></row>'
        tail = ('<sheetProtection sheet="1" formatColumns="0" spinCount="100000"/>'
                '<mergeCells><mergeCell ref="$A$1:B2"/></mergeCells>'
                '<dataValidations><dataValidation allowBlank="1" sqref="E6:E40 G1"/></dataValidations>')
        xml = f'<worksheet xmlns="{MAIN}">{head}<sheetData>{data}</sheetData>{tail}</worksheet>'.encode()
        self.assertEqual(gate.type_findings("S", xml), [])

    def test_a_column_beyond_xfd_is_refused(self) -> None:
        self.assertFalse(gate.fits(gate.CELL, "XFE1"))
        self.assertFalse(gate.fits(gate.RANGE, "A1:XFE2"))
        self.assertTrue(gate.fits(gate.RANGE, "A:B"))
        self.assertTrue(gate.fits(gate.RANGE, "3:5"))

    def test_a_template_copy_with_the_855_edit_fails_the_gate(self) -> None:
        # The whole gate on a copy of the template whose README row 8 carries customHeight="76.5".
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            modules = [path.relative_to(ROOT) for pattern in gate.MODULE_GLOBS for path in ROOT.glob(pattern)]
            for relative in [Path(gate.RIBBON), *modules]:
                (root / relative).parent.mkdir(parents=True, exist_ok=True)
                shutil.copy(ROOT / relative, root / relative)
            (root / TEMPLATE).parent.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(ROOT / TEMPLATE) as source:
                part = sheet_parts(source)["README"]
                buffer = io.BytesIO()
                with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as target:
                    for item in source.infolist():
                        data = source.read(item.filename)
                        if item.filename == part:
                            text = data.decode("utf-8")
                            start = text.index('<row r="8"')
                            end = text.index(">", start)
                            row = text[start:end]
                            edited = (row.replace('customHeight="1"', 'customHeight="76.5"')
                                      if 'customHeight="1"' in row else row + ' customHeight="76.5"')
                            data = (text[:start] + edited + text[end:]).encode("utf-8")
                        target.writestr(item, data)
            (root / TEMPLATE).write_bytes(buffer.getvalue())
            report = gate.run_check(root)
        self.assertEqual(report["status"], "fail")
        self.assertEqual(report["findings"], ['README: row 8: attribute customHeight="76.5" of <row> is not a boolean'])


class MacroTests(unittest.TestCase):
    DRAWINGS = [("xl/drawings/drawing1.xml", '<xdr:sp macro="[0]!ClearCounterparties"/><xdr:sp macro=""/>'),
                ("xl/drawings/drawing2.xml", "<xdr:sp macro=\"'K-SACCR.xlsm'!M_Main.ShowSheetHelp\"/>")]
    RIBBON_XML = '<button id="b" onAction="RibbonAction" getEnabled="RibbonGetEnabled"/><customUI onLoad="RibbonOnLoad"/>'

    def macros(self, *names: str) -> dict[str, str]:
        """The macros of the drawings and Ribbon of these tests, limited to the names a test is about."""
        return {name: where for name, where in gate.macro_names(self.DRAWINGS, self.RIBBON_XML).items()
                if name in names}

    def test_buttons_and_ribbon_callbacks_are_the_macros(self) -> None:
        macros = gate.macro_names(self.DRAWINGS, self.RIBBON_XML)
        self.assertEqual(sorted(macros), ["ClearCounterparties", "RibbonAction", "RibbonGetEnabled", "RibbonOnLoad",
                                          "ShowSheetHelp"])
        self.assertEqual(macros["ClearCounterparties"], "a button of xl/drawings/drawing1.xml")

    def test_a_test_helper_named_like_a_button_macro_is_refused(self) -> None:
        # The helper of #855: a private test procedure named like the macro of the Counterparties button.
        modules = {"src/workbook/M_Main.bas": "Public Sub ClearCounterparties()\r\nEnd Sub\r\n",
                   "tests/modules/TEST_Import.bas": "Private Sub clearcounterparties()\r\nEnd Sub\r\n"}
        findings = gate.macro_findings(self.macros("ClearCounterparties"), modules)
        self.assertEqual(len(findings), 1)
        self.assertIn("macro ClearCounterparties, run by a button of xl/drawings/drawing1.xml", findings[0])
        self.assertIn("src/workbook/M_Main.bas (Public), tests/modules/TEST_Import.bas (Private)", findings[0])

    def test_a_ribbon_callback_defined_twice_is_refused_and_other_duplicates_are_not(self) -> None:
        modules = {"src/workbook/M_Ribbon.bas": "Public Sub RibbonAction(control As IRibbonControl)\r\nEnd Sub\r\n"
                                                "Private Function RowCount() As Long\r\nEnd Function\r\n",
                   "tests/modules/TEST_Kit.bas": "Sub RibbonAction()\r\nEnd Sub\r\n"
                                                 "Private Function RowCount() As Long\r\nEnd Function\r\n"}
        findings = gate.macro_findings(self.macros("RibbonAction"), modules)
        self.assertEqual(len(findings), 1)
        self.assertIn("macro RibbonAction, run by the Ribbon", findings[0])

    def test_a_macro_without_a_procedure_is_refused(self) -> None:
        # Codex on #901: a Ribbon callback renamed in the VBA but not in customUI14.xml.
        findings = gate.macro_findings({"RibbonGetLabel": "the Ribbon (src/workbook/customUI14.xml)"}, {})
        self.assertEqual(findings, ["macro RibbonGetLabel, run by the Ribbon (src/workbook/customUI14.xml), is "
                                    "defined by no procedure of the standard modules: Excel cannot run it"])

    def test_a_comment_is_not_a_procedure(self) -> None:
        modules = {"a.bas": "Public Sub ShowSheetHelp()\r\nEnd Sub\r\n",
                   "b.bas": "' Sub ShowSheetHelp() is in M_Main\r\n"}
        self.assertEqual(gate.macro_findings(self.macros("ShowSheetHelp"), modules), [])


if __name__ == "__main__":
    unittest.main()
