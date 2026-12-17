"""The children of every worksheet of the template follow the order of the schema (#837).

Excel refuses a worksheet whose children are out of order, such as mergeCells after
conditionalFormatting, although the XML is well formed and every parser accepts it.
"""

from __future__ import annotations

import re
import unittest
import zipfile
from pathlib import Path

TEMPLATE = Path(__file__).resolve().parents[1] / "src" / "workbook" / "SACCR_Template.xlsx"
ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
         "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells",
         "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins",
         "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors",
         "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls",
         "webPublishItems", "tableParts", "extLst"]


class SheetElementOrderTests(unittest.TestCase):

    def test_every_worksheet_keeps_the_order_of_the_schema(self) -> None:
        with zipfile.ZipFile(TEMPLATE) as package:
            for name in sorted(package.namelist()):
                if not re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name):
                    continue
                text = re.sub(r"<sheetData>.*?</sheetData>", "<sheetData/>", package.read(name).decode("utf-8"), flags=re.S)
                text = re.sub(r"<extLst>.*?</extLst>", "<extLst/>", text, flags=re.S)
                seen: list[str] = []
                for tag in re.findall(r"<([A-Za-z0-9]+)[ />]", text):
                    if tag in ORDER and tag not in seen:
                        seen.append(tag)
                with self.subTest(part=name):
                    self.assertEqual([ORDER.index(tag) for tag in seen], sorted(ORDER.index(tag) for tag in seen), seen)


if __name__ == "__main__":
    unittest.main()
