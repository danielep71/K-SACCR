"""The Help buttons of the workbook template and their texts (#863).

Every Help button runs M_Main.ShowSheetHelp, which shows the text M_Main.SheetHelpText gives for the sheet's code
name in a message box. A message box shows about 1,024 characters: each text stays within HELP_LIMIT, and every
sheet with a Help button has a text.
"""

from __future__ import annotations

import re
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
MAIN_MODULE = ROOT / "src" / "workbook" / "M_Main.bas"
HELP_LIMIT = 1000
LINE_FEEDS = {"vbLf": "\n", "vbCrLf": "\r\n", "vbNewLine": "\r\n"}


def help_texts() -> dict[str, str]:
    """The text of each Case of SheetHelpText, by code name, as VBA builds it."""
    source = MAIN_MODULE.read_text(encoding="cp1252")
    body = re.search(r"Private Function SheetHelpText\(.*?End Function", source, re.S)
    assert body is not None, "M_Main has no SheetHelpText"
    texts: dict[str, str] = {}
    for name, block in re.findall(r'Case "(\w+)"\r?\n(.*?)(?=\r?\n\s*Case |\r?\n\s*End Select)', body.group(0), re.S):
        statement = re.sub(r"\s*_\r?\n\s*", " ", block)
        text = ""
        for line in statement.splitlines():
            expression = line.split("=", 1)[1] if "=" in line else ""
            for token in re.findall(r'"(?:[^"]|"")*"|vbLf|vbCrLf|vbNewLine', expression):
                text += LINE_FEEDS.get(token) or token[1:-1].replace('""', '"')
        texts[name] = text
    return texts


def help_buttons() -> dict[str, str]:
    """The macro of the Help button of each sheet that has one, by the sheet's code name."""
    package = zipfile.ZipFile(TEMPLATE)
    found: dict[str, str] = {}
    for part in (n for n in package.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)):
        sheet = package.read(part).decode("utf-8")
        code_name = re.search(r'<sheetPr codeName="(\w+)"', sheet)
        rels_part = part.replace("worksheets/", "worksheets/_rels/") + ".rels"
        if code_name is None or rels_part not in package.namelist():
            continue
        target = re.search(r'Target="\.\./drawings/(drawing\d+\.xml)"', package.read(rels_part).decode("utf-8"))
        if target is None:
            continue
        drawing = package.read("xl/drawings/" + target.group(1)).decode("utf-8")
        button = re.search(r'<xdr:sp macro="([^"]*)"[^>]*><xdr:nvSpPr><xdr:cNvPr id="\d+" name="btn_Help"', drawing)
        if button is not None:
            found[code_name.group(1)] = button.group(1)
    return found


class SheetHelpTests(unittest.TestCase):
    def test_every_help_button_runs_show_sheet_help(self) -> None:
        buttons = help_buttons()
        self.assertIn("shCounterparties", buttons)
        for code_name, macro in buttons.items():
            self.assertEqual(macro, "[0]!ShowSheetHelp", code_name)

    def test_every_visible_sheet_has_a_help_button_and_a_text(self) -> None:
        # Part B of #863: every sheet but the hidden Lists, whose drop-down lists nobody reads on screen.
        package = zipfile.ZipFile(TEMPLATE)
        code_names = set()
        for part in (n for n in package.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)):
            match = re.search(r'<sheetPr codeName="(\w+)"', package.read(part).decode("utf-8"))
            if match is not None:
                code_names.add(match.group(1))
        self.assertEqual(code_names - set(help_buttons()), {"shLists"})
        self.assertEqual(set(help_texts()), code_names - {"shLists"})

    def test_every_sheet_with_a_help_button_has_a_text(self) -> None:
        texts = help_texts()
        for code_name in help_buttons():
            self.assertTrue(texts.get(code_name, "").strip(), code_name)

    def test_every_text_fits_a_message_box(self) -> None:
        for code_name, text in help_texts().items():
            self.assertLessEqual(len(text), HELP_LIMIT, code_name)
            self.assertNotIn("  ", text.replace("\n", ""), code_name)

    def test_the_parser_reads_the_counterparties_text(self) -> None:
        text = help_texts()["shCounterparties"]
        self.assertTrue(text.startswith("One row per counterparty."))
        self.assertIn("\n- Country: an ISO 3166-1 alpha-2 code from the list.", text)

    def test_show_sheet_help_is_public_and_parameterless(self) -> None:
        source = MAIN_MODULE.read_text(encoding="cp1252")
        self.assertRegex(source, r"\nPublic Sub ShowSheetHelp\(\)\r?\n")


if __name__ == "__main__":
    unittest.main()
