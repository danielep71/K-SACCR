"""Tests of tools/screenshots.py, the processing of the documentation screenshots (#616)."""
from __future__ import annotations

import re
import tempfile
import unittest
from pathlib import Path

import screenshots

try:
    from PIL import Image  # type: ignore[import-not-found, unused-ignore]
except ImportError:  # pragma: no cover - Pillow is optional for the other tools
    Image = None


@unittest.skipIf(Image is None, "Pillow is not installed")
class ScreenshotTests(unittest.TestCase):
    def test_only_the_documentation_pictures_are_written_as_a_palette(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "screenshots"
            source.mkdir()
            picture = Image.new("RGB", (40, 20), (255, 255, 255))
            for x in range(40):
                picture.putpixel((x, 5), (x * 6, 56, 100))
            picture.save(source / "SACCR_Results_EAD.png")
            picture.save(source / "busy-dialog-1.png")
            root = Path(folder) / "repo"
            self.assertEqual([p.name for p in screenshots.pictures(source)], ["SACCR_Results_EAD.png"])
            self.assertEqual(screenshots.main([str(source), "--root", str(root), "--write"]), 0)
            written = root / "docs" / "assets" / "SACCR_Results_EAD.png"
            with Image.open(written) as image:
                self.assertEqual(image.mode, "P")
                self.assertEqual(image.size, (40, 20))
                self.assertLessEqual(len(image.getcolors(256) or []), 256)
            self.assertFalse((root / "docs" / "assets" / "busy-dialog-1.png").exists())

    def test_the_manual_copies_of_the_pictures_it_uses_are_refreshed(self) -> None:
        # One retake serves docs/assets and the manual (#1015): the manual keeps its own copy of a picture
        # as assets/<name without SACCR_, in lower case>.png, and only the copies it already has change.
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "screenshots"
            source.mkdir()
            picture = Image.new("RGB", (30, 10), (10, 120, 200))
            for name in ("SACCR_Reports_Overview", "SACCR_RunHistory", "SACCR_Cover"):
                picture.save(source / (name + ".png"))
            root = Path(folder) / "repo"
            manual = root / "docs" / "user-manual" / "v9.9.9"
            (manual / "assets").mkdir(parents=True)
            Image.new("RGB", (5, 5)).save(manual / "assets" / "reports_overview.png")
            Image.new("RGB", (5, 5)).save(manual / "assets" / "runhistory.png")
            self.assertEqual(screenshots.manual_name("SACCR_Import_NettingSets.png"), "import_nettingsets.png")
            self.assertEqual(screenshots.main([str(source), "--root", str(root), "--manual", str(manual)]), 0)
            with Image.open(manual / "assets" / "runhistory.png") as image:
                self.assertEqual(image.size, (5, 5))
            self.assertEqual(
                screenshots.main([str(source), "--root", str(root), "--manual", str(manual), "--write"]), 0)
            for name in ("reports_overview.png", "runhistory.png"):
                with Image.open(manual / "assets" / name) as image:
                    self.assertEqual((image.mode, image.size), ("P", (30, 10)))
            self.assertFalse((manual / "assets" / "cover.png").exists())

    def test_redact_covers_the_box_with_one_grey_and_changes_nothing_else(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            picture = Path(folder) / "import_nettingsets.png"
            image = Image.new("RGB", (40, 20), (255, 255, 255))
            for x in range(40):
                for y in range(20):
                    image.putpixel((x, y), (x * 6, y * 12, 100) if y % 2 else (125, 125, 125))
            image.quantize(colors=256, dither=Image.Dither.NONE).save(picture)
            with Image.open(picture) as before:
                old = before.convert("RGB")
            self.assertEqual(screenshots.main(["--redact", "5", "4", "20", "9", str(picture)]), 0)
            with Image.open(picture) as after:
                self.assertEqual((after.mode, after.size), ("P", (40, 20)))
                new = after.convert("RGB")
            inside = {new.getpixel((x, y)) for x in range(5, 21) for y in range(4, 10)}
            self.assertEqual(len(inside), 1)
            red, green, blue = inside.pop()
            self.assertLess(max(red, green, blue) - min(red, green, blue), 20)    # a grey
            for x in range(40):
                for y in range(20):
                    if not (5 <= x <= 20 and 4 <= y <= 9):
                        self.assertEqual(new.getpixel((x, y)), old.getpixel((x, y)))
            # A box outside the picture, or a picture that is not a palette, is refused and left alone.
            self.assertEqual(screenshots.main(["--redact", "5", "4", "40", "9", str(picture)]), 1)
            image.save(picture)
            content = picture.read_bytes()
            self.assertEqual(screenshots.main(["--redact", "5", "4", "20", "9", str(picture)]), 1)
            self.assertEqual(picture.read_bytes(), content)

    def test_a_folder_without_pictures_fails(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            self.assertEqual(screenshots.main([folder]), 1)


class ScreenshotPlanTests(unittest.TestCase):
    def test_every_documentation_picture_of_the_plan_is_described_and_every_state_is_prepared(self) -> None:
        root = Path(__file__).resolve().parents[1]
        script = (root / "tools" / "Take-SACCR-Screenshots.ps1").read_text(encoding="utf-8")
        entries = re.findall(r'@\{ State = "([a-z]+)"; File = "([A-Za-z0-9_-]+)"', script)
        self.assertTrue(entries)
        order = re.search(r'foreach \(\$state in @\(([^)]*)\)\)', script)
        assert order is not None
        states = re.findall(r'"([a-z]+)"', order.group(1))
        for state, _ in entries:
            self.assertIn(state, states)
            self.assertIn(f'"{state}" {{', script)
        readme = (root / "docs" / "assets" / "README.md").read_text(encoding="utf-8")
        described = set(re.findall(r"`(SACCR_[A-Za-z0-9_]+)\.png`", readme))
        pictures = {name for _, name in entries if name.startswith(screenshots.PREFIX)}
        self.assertEqual(sorted(pictures - described), [])
        self.assertEqual(len(pictures), len([name for _, name in entries if name.startswith(screenshots.PREFIX)]))

    def test_the_staging_files_are_loaded_from_a_folder_that_names_no_machine(self) -> None:
        # The Source file cell of the staging sheets, and so their pictures, shows the path of the file (#1096).
        root = Path(__file__).resolve().parents[1]
        script = (root / "tools" / "Take-SACCR-Screenshots.ps1").read_text(encoding="utf-8")
        self.assertIn('$neutral = Join-Path ([Environment]::GetFolderPath("CommonDocuments")) "K-SACCR"', script)
        load = script[script.index("$neutral = Join-Path"):script.index('"M_Main.ImportCsv_Silent"')]
        self.assertEqual(re.findall(r"\$file = (.*)", load), ["Join-Path $neutral $name"])

    def test_the_staging_step_keeps_the_files_already_in_the_shared_folder(self) -> None:
        # The folder is outside the run: only a file this run created is written and then deleted (#1096).
        root = Path(__file__).resolve().parents[1]
        script = (root / "tools" / "Take-SACCR-Screenshots.ps1").read_text(encoding="utf-8")
        step = script[script.index("$neutral = Join-Path"):script.index('"run" {')]
        self.assertNotIn("WriteAllText($file", step)
        created = step.index("[System.IO.File]::Open($file, [System.IO.FileMode]::CreateNew)")
        self.assertLess(step.index("if (Test-Path -LiteralPath $file)"), created)
        self.assertLess(created, step.index("$copies.Add($file)"))
        self.assertIn("if ($neutralCreated -and @(Get-ChildItem -LiteralPath $neutral", step)


if __name__ == "__main__":
    unittest.main()
