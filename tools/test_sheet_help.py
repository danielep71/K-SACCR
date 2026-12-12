"""The sheet help of the workbook and its texts (#863, #988).

Sheet help, on the Help group of the Ribbon (#988), runs M_Main.ShowSheetHelp, which shows the text
M_Main.SheetHelpText gives for the code name of the active sheet in a message box; until #988 every sheet carried
a Help button for it. A message box shows about 1,024 characters: each text stays within HELP_LIMIT, and every
visible sheet has a text.
"""

from __future__ import annotations

import re
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
MAIN_MODULE = ROOT / "src" / "workbook" / "M_Main.bas"
RIBBON_MODULE = ROOT / "src" / "workbook" / "M_Ribbon.bas"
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


def code_names() -> set[str]:
    """The code name of every sheet of the template."""
    package = zipfile.ZipFile(TEMPLATE)
    found = set()
    for part in (n for n in package.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)):
        match = re.search(r'<sheetPr codeName="(\w+)"', package.read(part).decode("utf-8"))
        if match is not None:
            found.add(match.group(1))
    return found


class SheetHelpTests(unittest.TestCase):
    def test_the_ribbon_runs_show_sheet_help(self) -> None:
        source = RIBBON_MODULE.read_text(encoding="cp1252")
        self.assertRegex(source, r'Case "ksHelp"\s+RibbonMacro = "ShowSheetHelp"')
        self.assertRegex(source, r'Case "ShowSheetHelp"\s+M_Main\.ShowSheetHelp')

    def test_every_visible_sheet_has_a_text(self) -> None:
        # Part B of #863: every sheet but the hidden Lists, whose drop-down lists nobody reads on screen.
        names = code_names()
        self.assertIn("shCounterparties", names)
        texts = help_texts()
        self.assertEqual(set(texts), names - {"shLists"})
        for code_name in names - {"shLists"}:
            self.assertTrue(texts[code_name].strip(), code_name)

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
