"""The TestCatalogue sheet of the template against the expected files of tests/ (#1015)."""
from __future__ import annotations

import html
import json
import math
import re
import unittest
import zipfile
from pathlib import Path
from typing import Any

from test_template_buttons import sheet_parts

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
EXPECTED = ROOT / "tests" / "expected"
# The first words of the sheet's Source status for each class of tests/expected.
STATUS = {"published": ("Official",), "independent": ("Independent",),
          "illustrative": ("Illustrative", "Engineering scenario")}


def sheet_rows() -> dict[str, dict[str, Any]]:
    """The catalogue rows of the sheet by test ID: status, expected value, tolerance type and tolerance."""
    with zipfile.ZipFile(TEMPLATE) as package:
        shared = [html.unescape(re.sub(r"<[^>]+>", "", item))
                  for item in re.findall(r"<si>(.*?)</si>", package.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
        xml = package.read(sheet_parts(package)["TestCatalogue"]).decode("utf-8")
    cells: dict[str, Any] = {}
    for ref, attributes, value in re.findall(r'<c r="([A-Z]+\d+)"([^>]*)><v>([^<]*)</v></c>', xml):
        cells[ref] = shared[int(value)] if 't="s"' in attributes else float(value)
    rows = {}
    for number in range(7, 35):
        rows[cells[f"C{number}"]] = {"status": cells[f"G{number}"], "expected": cells[f"L{number}"],
                                     "type": cells[f"M{number}"], "tolerance": cells[f"N{number}"],
                                     "row": number}
    return rows


def catalogue() -> dict[str, dict[str, Any]]:
    """The output of tests/expected that each catalogue ID was ported to, with its unit scale on the sheet."""
    result = {}
    for path in sorted(EXPECTED.glob("*.json")):
        for output in json.loads(path.read_text(encoding="utf-8"))["outputs"]:
            if output.get("catalogue"):
                # The sheet keeps CRE99's printed USD thousands; the cases hold the unscaled figures.
                scale = 1000.0 if path.name.startswith("cre99-example") and output.get("unit") == "USD" else 1.0
                result[output["catalogue"]] = dict(output, scale=scale)
    return result


class TestCatalogueSheetTests(unittest.TestCase):
    def setUp(self) -> None:
        self.rows = sheet_rows()
        self.cases = catalogue()

    def test_every_row_of_the_sheet_has_its_case(self) -> None:
        self.assertEqual(sorted(self.rows), [f"T{number:02d}" for number in range(1, 29)])
        self.assertEqual(sorted(self.rows), sorted(self.cases))

    def test_the_source_status_follows_the_class_of_the_case(self) -> None:
        for test, row in self.rows.items():
            with self.subTest(test=test):
                self.assertTrue(row["status"].startswith(STATUS[self.cases[test]["reference"]["class"]]),
                                row["status"])

    def test_the_expected_value_is_the_cases_in_the_sheets_unit(self) -> None:
        for test, row in self.rows.items():
            case = self.cases[test]
            with self.subTest(test=test):
                if "text" in case:
                    self.assertEqual(row["expected"], case["text"])
                else:
                    self.assertTrue(math.isclose(row["expected"] * case["scale"], case["value"], rel_tol=1e-12),
                                    (row["expected"], case["value"]))

    def test_an_independent_value_keeps_the_tolerance_of_its_case(self) -> None:
        for test, row in self.rows.items():
            case = self.cases[test]
            if case["reference"]["class"] != "independent":
                continue
            with self.subTest(test=test):
                tolerance = case["tolerance"]["relative" if row["type"] == "rel" else "absolute"]
                scale = 1.0 if row["type"] == "rel" else case["scale"]
                self.assertTrue(math.isclose(row["tolerance"] * scale, tolerance, rel_tol=1e-9),
                                (row["type"], row["tolerance"], tolerance))

    def test_the_notes_name_the_independent_rows(self) -> None:
        with zipfile.ZipFile(TEMPLATE) as package:
            text = package.read("xl/sharedStrings.xml").decode("utf-8")
        # assertFalse rather than assertNotIn: a failure must not print every string of the workbook.
        self.assertFalse("T19 is illustrative" in text, "note D39 still calls T19 illustrative")
        self.assertTrue("&quot;Independent&quot;" in text or '"Independent"' in text,
                        "note D38 does not explain the Independent status")


if __name__ == "__main__":
    unittest.main()
