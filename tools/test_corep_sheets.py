"""The COREP C 34 sheets of the template against their layout and mapping (#666, part B).

Each of the eight sheets is laid out like its EBA template: the column labels and codes in rows 9 and 10,
the row codes in column C and their labels in column D from row 11 (C 34.06: twenty open rows, ranked).
Every reportable cell of docs/corep/c34-mapping.json is where its row and column codes put it:
- a FILLED cell is empty and white, in a number format for a count or an amount and text for the rest;
- a NOT_FILLED cell is empty and grey, with a note that gives the mapping's reason;
- a cell without a datapoint in the EBA layout is empty and hatched.
No text of the workbook, no note and no sheet help promises that a cell will be filled later (#1096).
The workbook name of each sheet covers its value cells, from E11 to the last row and column.
"""
from __future__ import annotations

import re
import unittest
import zipfile
from typing import Any
from xml.etree import ElementTree

import corep as cp
from test_sheet_help import help_texts

TEMPLATE = cp.ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
SHEETS = {  # sheet: (code name, workbook name of the value cells)
    "C_34.02.a(0001)": ("shC3402aAll", "Corep_C3402aAll"),
    "C_34.02.a(0002)": ("shC3402aNoCCP", "Corep_C3402aNoCCP"),
    "C_34.02.b(0001)": ("shC3402bAll", "Corep_C3402bAll"),
    "C_34.02.b(0002)": ("shC3402bNoCCP", "Corep_C3402bNoCCP"),
    "C_34.03(0001)": ("shC3403SACCR", "Corep_C3403SACCR"),
    "C_34.03(0002)": ("shC3403Simple", "Corep_C3403Simple"),
    "C_34.06": ("shC3406", "Corep_C3406"),
    "C_34.10": ("shC3410", "Corep_C3410"),
}
LABEL_ROW, CODE_ROW, FIRST_ROW, FIRST_COLUMN = 9, 10, 11, 5
OPEN_ROWS = 20
GREY, HATCH = "D9D9D9", "BFBFBF"
# Whatever the sheet: a cell or note that says "Not yet" or names what it waits for (#1096).
WAITING = re.compile(r"\bnot yet\b|\bwait(?:s|ing)? for\b|\borange cells\b|#(?:107|111|850|851|858)\b", re.IGNORECASE)


def column_letters(number: int) -> str:
    letters = ""
    while number:
        number, rest = divmod(number - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def column_number(letters: str) -> int:
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


class CorepSheetTests(unittest.TestCase):
    layout: dict[str, Any]
    mapping: dict[str, Any]
    order: list[str]
    parts: dict[str, str]
    names: dict[str, str]
    shared: list[str]
    fills: list[tuple[str, str]]
    formats: list[dict[str, str]]

    @classmethod
    def setUpClass(cls) -> None:
        cls.layout = cp.load(cp.LAYOUT)
        cls.mapping = cp.load(cp.MAPPING)
        with zipfile.ZipFile(TEMPLATE) as package:
            entries = {name: package.read(name) for name in package.namelist()}
        workbook = entries["xl/workbook.xml"].decode("utf-8")
        rels = entries["xl/_rels/workbook.xml.rels"].decode("utf-8")
        targets = {re.search(r'Id="([^"]+)"', item).group(1): re.search(r'Target="([^"]+)"', item).group(1)  # type: ignore[union-attr]
                   for item in re.findall(r"<Relationship [^>]*/>", rels)}
        sheets = re.findall(r'<sheet name="([^"]+)" sheetId="\d+" r:id="([^"]+)"/>', workbook)
        cls.order = [name for name, _ in sheets]
        cls.parts = {name: "xl/" + targets[rid] for name, rid in sheets}
        cls.entries = entries
        cls.names = {name: value.replace("&apos;", "'") for name, value in
                     re.findall(r'<definedName name="([^"]+)">([^<]*)</definedName>', workbook)}
        root = ElementTree.fromstring(entries["xl/sharedStrings.xml"])
        cls.shared = ["".join(t.text or "" for t in item.iter(f"{MAIN}t")) for item in root.findall(f"{MAIN}si")]
        styles = ElementTree.fromstring(entries["xl/styles.xml"])
        cls.fills = []
        for fill in styles.findall(f"{MAIN}fills/{MAIN}fill"):
            pattern = fill.find(f"{MAIN}patternFill")
            colour = pattern.find(f"{MAIN}fgColor") if pattern is not None else None
            cls.fills.append(((pattern.get("patternType", "") if pattern is not None else ""),
                              (colour.get("rgb", "") if colour is not None else "")[-6:]))
        cls.formats = [dict(xf.attrib) for xf in styles.findall(f"{MAIN}cellXfs/{MAIN}xf")]

    entries: dict[str, bytes]

    def cells(self, sheet: str) -> dict[str, tuple[str | None, int]]:
        """Each cell of a sheet: its text (shared string or value) and its format."""
        found: dict[str, tuple[str | None, int]] = {}
        for cell in ElementTree.fromstring(self.entries[self.parts[sheet]]).iter(f"{MAIN}c"):
            value = cell.find(f"{MAIN}v")
            text = None
            if value is not None and value.text is not None:
                text = self.shared[int(value.text)] if cell.get("t") == "s" else value.text
            found[cell.attrib["r"]] = (text, int(cell.get("s", "0")))
        return found

    def notes(self, sheet: str) -> dict[str, str]:
        part = self.parts[sheet]
        rels_part = part.replace("worksheets/", "worksheets/_rels/") + ".rels"
        if rels_part not in self.entries:
            return {}
        rels = self.entries[rels_part].decode("utf-8")
        target = re.search(r'Target="\.\./(comments\d+\.xml)"', rels)
        if not target:
            return {}
        root = ElementTree.fromstring(self.entries["xl/" + target.group(1)])
        return {c.attrib["ref"]: "".join(t.text or "" for t in c.iter(f"{MAIN}t"))
                for c in root.iter(f"{MAIN}comment")}

    def fill(self, style: int) -> tuple[str, str]:
        return self.fills[int(self.formats[style].get("fillId", "0"))]

    def test_the_eight_sheets_follow_the_reconciliation_sheets_in_the_layouts_order(self) -> None:
        start = self.order.index("ReconSummary") + 1
        self.assertEqual(self.order[start:start + len(SHEETS)], list(cp.SHEETS))
        self.assertEqual(self.order[start + len(SHEETS)], "Calculator")  # #848, before TestCatalogue

    def test_code_name_tab_colour_and_protection(self) -> None:
        for sheet, (code_name, _) in SHEETS.items():
            xml = self.entries[self.parts[sheet]].decode("utf-8")
            with self.subTest(sheet=sheet):
                self.assertIn(f'codeName="{code_name}"', xml)
                self.assertIn('<tabColor rgb="FF008080"/>', xml)  # #905: the COREP tab color
                self.assertIn('<sheetProtection sheet="1"', xml)

    def test_the_codes_and_labels_of_the_layout(self) -> None:
        for layout in self.layout["sheets"]:
            sheet = layout["sheet"]
            cells = self.cells(sheet)
            with self.subTest(sheet=sheet):
                for k, column in enumerate(layout["columns"]):
                    letters = column_letters(FIRST_COLUMN + k)
                    self.assertEqual(cells[f"{letters}{CODE_ROW}"][0], column["code"])
                    self.assertEqual(cells[f"{letters}{LABEL_ROW}"][0], column["label"])
                after = column_letters(FIRST_COLUMN + len(layout["columns"]))
                self.assertIsNone(cells.get(f"{after}{CODE_ROW}", (None, 0))[0])
                rows = ([str(k) for k in range(1, OPEN_ROWS + 1)] if sheet == "C_34.06"
                        else [row["code"] for row in layout["rows"]])
                for i, code in enumerate(rows):
                    self.assertEqual(cells[f"C{FIRST_ROW + i}"][0], code)
                    if sheet != "C_34.06":
                        self.assertEqual(cells[f"D{FIRST_ROW + i}"][0], layout["rows"][i]["label"])
                self.assertIsNone(cells.get(f"C{FIRST_ROW + len(rows)}", (None, 0))[0])

    def test_every_cell_is_where_the_mapping_puts_it_and_shows_its_status(self) -> None:
        by_sheet: dict[str, dict[tuple[str, str], dict[str, Any]]] = {}
        for entry in self.mapping["cells"]:
            by_sheet.setdefault(entry["sheet"], {})[(entry["row"], entry["column"])] = entry
        counted = 0
        for layout in self.layout["sheets"]:
            sheet = layout["sheet"]
            cells, notes = self.cells(sheet), self.notes(sheet)
            rows = ([(FIRST_ROW + k, "open") for k in range(OPEN_ROWS)] if sheet == "C_34.06"
                    else [(FIRST_ROW + i, row["code"]) for i, row in enumerate(layout["rows"])])
            layout_rows = {row["code"]: row["cells"] for row in layout["rows"]}
            for number, code in rows:
                for k, column in enumerate(layout["columns"]):
                    ref = f"{column_letters(FIRST_COLUMN + k)}{number}"
                    text, style = cells[ref]
                    pattern, colour = self.fill(style)
                    entry = by_sheet[sheet].get((code, column["code"]))
                    with self.subTest(sheet=sheet, cell=ref):
                        if column["code"] not in layout_rows[code]:
                            self.assertIsNone(entry)
                            self.assertEqual((text, pattern, colour), (None, "lightUp", HATCH))
                            continue
                        assert entry is not None
                        counted += 1
                        if entry["status"] == "FILLED":
                            self.assertIsNone(text)
                            self.assertEqual(pattern, "none")
                            kind = layout_rows[code][column["code"]]["type"]
                            expected = {"#": "3", "€£$": "4"}.get(kind, "49")
                            self.assertEqual(self.formats[style].get("numFmtId"), expected)
                            self.assertNotIn(ref, notes)
                        else:
                            self.assertIsNone(text)
                            self.assertEqual((pattern, colour), ("solid", GREY))
                            self.assertEqual(notes.get(ref), "Not filled\n" + entry["reason"])
        open_cells = sum(1 for e in self.mapping["cells"] if e["sheet"] == "C_34.06")
        self.assertEqual(counted, len(self.mapping["cells"]) + (OPEN_ROWS - 1) * open_cells)

    def test_no_text_promises_a_later_fill(self) -> None:
        texts = [("shared string", text) for text in self.shared]
        for part, content in self.entries.items():
            if re.fullmatch(r"xl/comments\d+\.xml", part):
                texts += [(part, "".join(t.text or "" for t in note.iter(f"{MAIN}t")))
                          for note in ElementTree.fromstring(content).iter(f"{MAIN}comment")]
        texts += [(f"help of {code_name}", text) for code_name, text in help_texts().items()]
        self.assertGreater(len(texts), 2000)
        # The texts found only: a failure must not print every string of the workbook.
        self.assertEqual([(where, text) for where, text in texts if WAITING.search(text)], [])

    def test_the_waiting_texts_of_earlier_versions_would_be_found(self) -> None:
        for text in ("Not yet: #850", "Not yet: #851", "Orange cells wait for the issue they name.",
                     "A statement that the bank's whole CCR is in K-SACCR (#858) would allow it."):
            with self.subTest(text=text):
                self.assertIsNotNone(WAITING.search(text))

    def test_the_workbook_name_of_each_sheet_covers_its_value_cells(self) -> None:
        for layout in self.layout["sheets"]:
            sheet = layout["sheet"]
            rows = OPEN_ROWS if sheet == "C_34.06" else len(layout["rows"])
            last = column_letters(FIRST_COLUMN + len(layout["columns"]) - 1)
            with self.subTest(sheet=sheet):
                self.assertEqual(self.names[SHEETS[sheet][1]],
                                 f"'{sheet}'!$E${FIRST_ROW}:${last}${FIRST_ROW + rows - 1}")

    def test_the_status_cell_is_the_one_of_results(self) -> None:
        results = re.search(r'<c r="C5".*?</c>', self.entries[self.parts["Results"]].decode("utf-8"), re.S)
        assert results is not None
        for sheet in SHEETS:
            with self.subTest(sheet=sheet):
                self.assertIn(results.group(0), self.entries[self.parts[sheet]].decode("utf-8"))

    def test_home_links_every_sheet(self) -> None:
        home = self.entries[self.parts["Home"]].decode("utf-8")
        for sheet in SHEETS:
            with self.subTest(sheet=sheet):
                self.assertIn(f'location="\'{sheet}\'!A1" display="{sheet}"', home)


if __name__ == "__main__":
    unittest.main()
