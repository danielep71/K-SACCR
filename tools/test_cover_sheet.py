"""The Cover of the workbook template (#1038): tools/cover_sheet.py."""
import re
import shutil
import tempfile
import unittest
from pathlib import Path

import cover_sheet as cover
import navigation_bar as bar

ROOT = Path(__file__).resolve().parents[1]


class CoverSheetTests(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.folder)
        for path in (cover.TEMPLATE, cover.VERSION_FILE):
            (self.folder / path).parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(ROOT / path, self.folder / path)

    def sheet(self, root: Path) -> str:
        package = bar.Package(root / cover.TEMPLATE)
        return package.text(cover.sheet_list(package)[0][2])

    def edit_sheet(self, change: "re.Pattern[str] | str", to: str) -> None:
        package = bar.Package(self.folder / cover.TEMPLATE)
        part = cover.sheet_list(package)[0][2]
        text = package.text(part)
        edited = re.sub(change, to, text, count=1)
        self.assertNotEqual(edited, text)
        package.put(part, edited)
        package.write(self.folder / cover.TEMPLATE)

    def test_committed_template_passes(self) -> None:
        self.assertEqual(cover.problems(ROOT), [])

    def test_write_is_idempotent(self) -> None:
        cover.write(self.folder)
        self.assertEqual((self.folder / cover.TEMPLATE).read_bytes(), (ROOT / cover.TEMPLATE).read_bytes())
        self.assertEqual(cover.problems(self.folder), [])

    def test_the_cover_is_the_first_sheet_and_the_template_opens_on_it(self) -> None:
        package = bar.Package(ROOT / cover.TEMPLATE)
        sheets = cover.sheet_list(package)
        self.assertEqual(sheets[0][0], "Cover")
        self.assertRegex(package.text("xl/workbook.xml"), r'<workbookView\b[^>]*\bactiveTab="0"')
        xml = package.text(sheets[0][2])
        self.assertIn('codeName="shCover"', xml)
        self.assertRegex(xml, r'<sheetView\b[^>]*tabSelected="1"')
        self.assertRegex(xml, r'<sheetView\b[^>]*showGridLines="0"')
        for name, _, part in sheets[1:]:
            with self.subTest(sheet=name):
                self.assertNotRegex(package.text(part), r'<sheetView\b[^>]*tabSelected="1"')

    def test_the_version_label_follows_the_version_file(self) -> None:
        release = (ROOT / cover.VERSION_FILE).read_text(encoding="utf-8").strip()
        self.assertIn("VERSION %s<" % release, self.sheet(ROOT))
        (self.folder / cover.VERSION_FILE).write_text("9.9.9\n", encoding="utf-8")
        self.assertTrue(any("version label" in p for p in cover.problems(self.folder)))
        cover.write(self.folder)
        self.assertIn("VERSION 9.9.9<", self.sheet(self.folder))
        self.assertEqual(cover.problems(self.folder), [])

    def test_a_cell_changed_by_hand_makes_the_cover_stale(self) -> None:
        self.edit_sheet(r"<t[^>]*>K-SACCR</t>", "<t>K-SACCR!</t>")
        found = cover.problems(self.folder)
        self.assertTrue(any("not current" in p for p in found), found)

    def test_a_link_to_a_missing_sheet_is_reported(self) -> None:
        self.edit_sheet(r"location=\"'README'!A1\"", "location=\"'Gone'!A1\"")
        self.assertTrue(any("which is not a sheet" in p for p in cover.problems(self.folder)))

    def test_the_cover_carries_no_bar_and_links_four_sheets(self) -> None:
        xml = self.sheet(ROOT)
        self.assertNotIn("<drawing ", xml)
        self.assertEqual(re.findall(r"location=\"'([^']+)'!A1\"", xml), ["Home", "Dashboard", "Reports", "README"])

    def test_the_names_refer_to_the_cover(self) -> None:
        names = cover.defined_names(bar.Package(ROOT / cover.TEMPLATE).text("xl/workbook.xml"))
        self.assertEqual(names["Cover_Notice"], "Cover!$C$2")
        self.assertEqual(names["Cover_Status"], "Cover!$P$22:$P$27")
        self.assertEqual(names["Cover_Entity"], "Cover!$I$34:$AF$34")
        self.assertEqual(names["Cover_Classification"], "Cover!$I$35:$AF$35")

    def test_the_status_block_reads_params_and_the_dashboard_with_formulas_only(self) -> None:
        # With macros disabled the status still shows: every value is a formula of the named blocks.
        xml = self.sheet(ROOT)
        formulas = re.findall(r'<c r="P(2[2-7])"[^>]*><f>([^<]+)</f>', xml)
        self.assertEqual([row for row, _ in formulas], [str(row) for row in range(22, 28)])
        joined = " ".join(formula for _, formula in formulas)
        for name in ("AsOfDate", "ReportingCcy", "Regime", "Dashboard_Run", "Dashboard_KeyFigures"):
            self.assertIn(name, joined)

    def test_the_entity_and_classification_are_the_only_unlocked_cells(self) -> None:
        xml = self.sheet(ROOT)
        self.assertRegex(xml, r'<sheetProtection [^>]*sheet="1"')
        package = bar.Package(ROOT / cover.TEMPLATE)
        xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", re.search(  # type: ignore[union-attr]
            r"<cellXfs[^>]*>(.*?)</cellXfs>", package.text("xl/styles.xml"), re.S).group(1), re.S)
        unlocked = sorted({int(cell.group(2)) for cell in re.finditer(r'<c r="([A-Z]+\d+)" s="(\d+)"', xml)
                           if 'locked="0"' in xfs[int(cell.group(2))]})
        rows = {re.sub(r"[A-Z]", "", cell.group(1)) for cell in re.finditer(r'<c r="([A-Z]+\d+)" s="(\d+)"', xml)
                if int(cell.group(2)) in unlocked}
        self.assertEqual(rows, {"34", "35"})


if __name__ == "__main__":
    unittest.main()
