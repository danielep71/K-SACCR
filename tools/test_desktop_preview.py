"""The start-up check of the desktop preview and the Ribbon command that runs it (#861).

The check must work without PySide6, which CI does not install: it imports
PySide6 through an importer the tests replace. The workbook maps the check's
exit codes to its messages, so its constants must stay equal to the script's.
"""
from __future__ import annotations

import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from types import ModuleType

ROOT = Path(__file__).resolve().parents[1]
PREVIEW = ROOT / "desktop" / "preview"
SCRIPT = PREVIEW / "ksaccr_desktop_preview.py"
M_MAIN = ROOT / "src" / "workbook" / "M_Main.bas"
RIBBON = ROOT / "src" / "workbook" / "customUI14.xml"

sys.path.insert(0, str(PREVIEW))
import preview_support as support  # type: ignore[import-not-found]  # noqa: E402


def no_pyside(name: str) -> ModuleType:
    raise ImportError(f"No module named {name!r}")


def fake_import(name: str) -> ModuleType:
    return ModuleType(name)


class CheckTests(unittest.TestCase):
    def test_missing_pyside6_is_exit_code_2(self) -> None:
        code, reason = support.check(ROOT, no_pyside)
        self.assertEqual(code, support.EXIT_NO_PYSIDE6)
        self.assertEqual(code, 2)
        self.assertIn("PySide6", reason)

    def test_missing_demo_data_is_exit_code_3(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            code, reason = support.check(Path(temp), fake_import)
        self.assertEqual(code, support.EXIT_NO_DATA)
        self.assertEqual(code, 3)
        self.assertIn("cre99-example-1.json", reason)

    def test_pyside6_and_data_is_exit_code_0(self) -> None:
        self.assertEqual(support.check(ROOT, fake_import), (support.EXIT_OK, "ready"))

    def test_one_missing_file_is_enough(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            for path in support.demo_files(ROOT):
                target = root / path.relative_to(ROOT)
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(path, target)
            (root / "tests" / "expected" / "cre99-example-5.bcbs.json").unlink()
            code, reason = support.check(root, fake_import)
        self.assertEqual(code, support.EXIT_NO_DATA)
        self.assertIn("cre99-example-5.bcbs.json", reason)

    def test_the_script_checks_before_it_imports_pyside6(self) -> None:
        # The script's own --check runs in this Python: 0 with PySide6, 2 without it.
        result = subprocess.run([sys.executable, str(SCRIPT), "--check"], capture_output=True, text=True,
                                timeout=120, check=False)
        try:
            import PySide6  # type: ignore[import-not-found, unused-ignore]  # noqa: F401
            expected = support.EXIT_OK
        except ImportError:
            expected = support.EXIT_NO_PYSIDE6
        self.assertEqual(result.returncode, expected, result.stdout + result.stderr)

    def test_a_start_up_error_is_logged(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            previous = support.tempfile.tempdir
            support.tempfile.tempdir = temp
            try:
                try:
                    raise RuntimeError("boom")
                except RuntimeError as error:
                    path = support.log_error("Test", error)
            finally:
                support.tempfile.tempdir = previous
            text = Path(path).read_text(encoding="utf-8")
        self.assertEqual(Path(path).name, support.LOG_NAME)
        self.assertIn("RuntimeError: boom", text)


class WorkbookTests(unittest.TestCase):
    def setUp(self) -> None:
        self.main = M_MAIN.read_text(encoding="cp1252")

    def constant(self, name: str) -> str:
        match = re.search(rf"Private Const {name}\s+As \w+ = (\S+)", self.main)
        if match is None:
            raise AssertionError(f"M_Main has no constant {name}")
        return match.group(1).strip('"')

    def test_exit_codes_and_names_agree_with_the_script(self) -> None:
        self.assertEqual(int(self.constant("DESKTOP_EXIT_OK")), support.EXIT_OK)
        self.assertEqual(int(self.constant("DESKTOP_EXIT_PYSIDE6")), support.EXIT_NO_PYSIDE6)
        self.assertEqual(int(self.constant("DESKTOP_EXIT_DATA")), support.EXIT_NO_DATA)
        self.assertEqual(self.constant("DESKTOP_LOG"), support.LOG_NAME)
        script = self.constant("DESKTOP_SCRIPT").replace("\\", "/")
        self.assertTrue((ROOT / script).is_file(), script)

    def test_the_ribbon_command_runs_the_macro(self) -> None:
        self.assertIn('id="ksOpenDesktopPreview"', RIBBON.read_text(encoding="utf-8"))
        self.assertRegex(self.main, r"(?m)^Public Sub OpenDesktopPreview\(\)")

    def test_the_launch_quotes_every_path_and_never_waits_on_the_preview(self) -> None:
        body = re.search(r"(?ms)^Public Sub OpenDesktopPreview\(\).*?^End Sub", self.main)
        assert body is not None
        text = body.group(0)
        self.assertIn('.Run("""" & PythonPath & """ """ & Script & """ --check", 0, True)', text)
        self.assertIn('.Run """" & WindowlessPath & """ """ & Script & """", 1, False', text)


if __name__ == "__main__":
    unittest.main()
