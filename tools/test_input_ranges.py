"""The rows the input sheets' drop-downs and validation cover, as README and INSTALLATION state them (#1015)."""
from __future__ import annotations

import re
import unittest
import zipfile
from pathlib import Path

from test_template_buttons import sheet_parts

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
SHEETS = ("Trades", "NettingSets", "Counterparties")


def last_rows() -> dict[str, int]:
    """The last row of the ID column's validation and highlight, by input sheet."""
    with zipfile.ZipFile(TEMPLATE) as package:
        parts = sheet_parts(package)
        result = {}
        for sheet in SHEETS:
            xml = package.read(parts[sheet]).decode("utf-8")
            validation = re.findall(r'<dataValidation [^>]*sqref="C5:C(\d+)"', xml)
            highlight = re.findall(r'<conditionalFormatting [^>]*sqref="C5:C(\d+)"', xml)
            rows = {int(row) for row in validation + highlight}
            assert len(rows) == 1, (sheet, rows)
            result[sheet] = rows.pop()
    return result


def flat(path: str) -> str:
    return " ".join((ROOT / path).read_text(encoding="utf-8").split())


class InputRangeTests(unittest.TestCase):
    def test_the_readme_and_installation_give_the_template_ranges(self) -> None:
        rows = last_rows()
        for path in ("README.md", "INSTALLATION.md"):
            text = flat(path)
            for sheet, last in rows.items():
                with self.subTest(path=path, sheet=sheet):
                    self.assertRegex(text, rf"5 to {last:,}( on)? `{sheet}`")
            with self.subTest(path=path):
                self.assertNotIn("rows 5 to 5,000", text)


if __name__ == "__main__":
    unittest.main()
