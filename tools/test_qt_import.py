"""The report of a PySide6 import that fails (#1012).

No PySide6 here: the importer and the locator that say what Python finds are replaced, so that a missing package,
a folder without ``__init__.py`` (a damaged install) and an import that raises another error are all told.
The application's start and the preview's ``--check`` use the same report.
"""
from __future__ import annotations

import importlib
import io
import subprocess
import sys
import unittest
from collections.abc import Callable
from contextlib import redirect_stdout
from importlib.machinery import ModuleSpec
from pathlib import Path
from types import ModuleType
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))
sys.path.insert(0, str(ROOT / "desktop" / "preview"))

import preview_support  # type: ignore[import-not-found]  # noqa: E402
from ksaccr_app import qt_import  # noqa: E402

PYTHON = r"C:\work\.venv\Scripts\python.exe"
PACKAGE_FILE = r"C:\work\.venv\Lib\site-packages\PySide6\__init__.py"
PACKAGE_FOLDER = r"C:\work\.venv\Lib\site-packages\PySide6"


def raises(error: Exception) -> Callable[[str], ModuleType]:
    def importer(name: str) -> ModuleType:
        raise error
    return importer


def fails_on(module: str, error: Exception) -> Callable[[str], ModuleType]:
    def importer(name: str) -> ModuleType:
        if name == module:
            raise error
        return ModuleType(name)
    return importer


def nothing_found(name: str) -> ModuleSpec | None:
    return None


def regular_package(name: str) -> ModuleSpec | None:
    return ModuleSpec(name, None, origin=PACKAGE_FILE)


def namespace_folder(name: str) -> ModuleSpec | None:
    spec = ModuleSpec(name, None, origin=None, is_package=True)
    spec.submodule_search_locations = [PACKAGE_FOLDER]
    return spec


class DiagnoseTests(unittest.TestCase):
    def test_every_module_importing_is_no_problem(self) -> None:
        self.assertIsNone(qt_import.diagnose(lambda name: ModuleType(name), nothing_found))

    def test_a_missing_package_is_told_with_the_install_command(self) -> None:
        problem = qt_import.diagnose(raises(ModuleNotFoundError("No module named 'PySide6'")), nothing_found)
        assert problem is not None
        self.assertEqual(problem.kind, qt_import.MISSING)
        text = qt_import.report(problem, PYTHON, "3.12.3")
        self.assertIn(PYTHON, text)
        self.assertIn("3.12.3", text)
        self.assertIn("ModuleNotFoundError: No module named 'PySide6'", text)
        self.assertIn(f"{PYTHON} -m pip install PySide6", text)
        self.assertNotIn("uninstall", text)
        self.assertNotIn("cmd.exe", text)

    def test_a_folder_without_init_is_a_damaged_install(self) -> None:
        error = ImportError("cannot import name 'QtCore' from 'PySide6' (unknown location)")
        problem = qt_import.diagnose(raises(error), namespace_folder)
        assert problem is not None
        self.assertEqual(problem.kind, qt_import.DAMAGED)
        self.assertEqual(problem.package_folders, (PACKAGE_FOLDER,))
        text = qt_import.report(problem, PYTHON, "3.12.3")
        self.assertIn(PYTHON, text)
        self.assertIn("cannot import name 'QtCore' from 'PySide6' (unknown location)", text)
        self.assertIn("without __init__.py", text)
        self.assertIn(PACKAGE_FOLDER, text)
        self.assertIn(f"{PYTHON} -m pip uninstall -y PySide6 PySide6_Addons PySide6_Essentials shiboken6", text)
        self.assertIn(f"{PYTHON} -m pip install PySide6", text)

    def test_another_error_of_an_installed_package_is_told_with_its_text(self) -> None:
        error = ImportError("DLL load failed while importing QtCore: The specified module could not be found.")
        problem = qt_import.diagnose(fails_on("PySide6.QtGui", error), regular_package)
        assert problem is not None
        self.assertEqual(problem.kind, qt_import.FAILED)
        self.assertEqual(problem.module, "PySide6.QtGui")
        text = qt_import.report(problem, PYTHON, "3.12.3")
        self.assertIn(PYTHON, text)
        self.assertIn("DLL load failed while importing QtCore", text)
        self.assertIn(PACKAGE_FILE, text)
        self.assertIn("pip uninstall", text)

    def test_a_path_with_a_space_is_quoted_for_powershell_and_says_so(self) -> None:
        spaced = r"C:\Users\Jane Doe\proj\.venv\Scripts\python.exe"
        problem = qt_import.diagnose(raises(ImportError("x")), regular_package)
        assert problem is not None
        text = qt_import.report(problem, spaced, "3.12.3")
        self.assertIn(f'& "{spaced}" -m pip install PySide6', text)
        self.assertIn(f'& "{spaced}" -m pip uninstall -y PySide6', text)
        self.assertIn("In cmd.exe, leave out the leading &", text)

    def test_an_error_that_is_not_an_import_error_is_told_too(self) -> None:
        problem = qt_import.diagnose(raises(OSError("access denied")), regular_package)
        assert problem is not None
        self.assertEqual(problem.kind, qt_import.FAILED)
        self.assertIn("OSError: access denied", qt_import.report(problem, PYTHON, "3.12.3"))

    def test_the_report_names_the_python_that_ran_when_none_is_given(self) -> None:
        problem = qt_import.diagnose(raises(ImportError("x")), nothing_found)
        assert problem is not None
        text = qt_import.report(problem)
        self.assertIn(sys.executable, text)
        self.assertIn(sys.version.split()[0], text)


class PreviewCheckTests(unittest.TestCase):
    def test_the_preview_check_gives_the_same_report_with_exit_code_2(self) -> None:
        error = ImportError("cannot import name 'QtCore' from 'PySide6' (unknown location)")
        # The locator of the check is Python's own, so this machine decides between missing and damaged:
        # the exit code and the named Python and exception hold either way.
        code, reason = preview_support.check(ROOT, raises(error))
        self.assertEqual(code, preview_support.EXIT_NO_PYSIDE6)
        self.assertIn(sys.executable, reason)
        self.assertIn("cannot import name 'QtCore' from 'PySide6' (unknown location)", reason)
        self.assertIn("pip install PySide6", reason)


    def test_a_data_root_without_the_application_code_still_gives_exit_code_3(self) -> None:
        # In a fresh interpreter, so that no other test has put the checkout's desktop folder on sys.path.
        code = ("import sys, tempfile; sys.path.insert(0, sys.argv[1]); import preview_support as p; "
                "from pathlib import Path; from types import ModuleType; "
                "root = Path(tempfile.mkdtemp()); print(p.check(root, ModuleType)[0])")
        result = subprocess.run([sys.executable, "-I", "-c", code, str(ROOT / "desktop" / "preview")],
                                capture_output=True, text=True, timeout=120, check=False)
        self.assertEqual(result.stdout.strip(), str(preview_support.EXIT_NO_DATA), result.stdout + result.stderr)


class ApplicationStartTests(unittest.TestCase):
    def test_the_application_prints_the_report_and_exits_with_2(self) -> None:
        entry = importlib.import_module("ksaccr_desktop.__main__")    # by name: mypy must not follow it into Qt

        problem = qt_import.QtImportProblem(qt_import.FAILED, "PySide6.QtCore",
                                            "ImportError: DLL load failed while importing QtCore",
                                            PACKAGE_FILE, ())
        out = io.StringIO()
        with mock.patch.object(qt_import, "diagnose", return_value=problem), redirect_stdout(out):
            code = entry.main([])
        self.assertEqual(code, 2)
        self.assertIn(sys.executable, out.getvalue())
        self.assertIn("DLL load failed while importing QtCore", out.getvalue())
        self.assertNotIn("is not installed", out.getvalue())

    def test_check_exits_with_0_when_pyside6_can_be_imported(self) -> None:
        entry = importlib.import_module("ksaccr_desktop.__main__")    # by name: mypy must not follow it into Qt

        out = io.StringIO()
        with mock.patch.object(qt_import, "diagnose", return_value=None), redirect_stdout(out):
            code = entry.main(["--check"])
        self.assertEqual(code, 0)
        self.assertIn("ready", out.getvalue())


class LauncherTests(unittest.TestCase):
    """desktop/Start-Desktop.cmd: a double-click start that checks first, like the preview's launcher."""

    def setUp(self) -> None:
        self.data = (ROOT / "desktop" / "Start-Desktop.cmd").read_bytes()
        self.text = self.data.decode("ascii")

    def test_it_has_crlf_line_ends(self) -> None:
        self.assertNotIn(b"\n", self.data.replace(b"\r\n", b""), "a line ends with LF alone")
        self.assertTrue(self.data.endswith(b"\r\n"))

    def test_it_finds_the_checkout_from_its_own_folder(self) -> None:
        self.assertIn('for %%I in ("%~dp0..") do set "CHECKOUT=%%~fI"', self.text)
        self.assertIn('set "PYTHON=%CHECKOUT%\\.venv\\Scripts\\python.exe"', self.text)
        self.assertIn('set "PYTHONW=%CHECKOUT%\\.venv\\Scripts\\pythonw.exe"', self.text)

    def test_it_checks_then_starts_without_a_console_and_passes_the_arguments_on(self) -> None:
        self.assertIn('"%PYTHON%" -m ksaccr_desktop --check', self.text)
        self.assertIn('start "" "%PYTHONW%" -m ksaccr_desktop %*', self.text)
        self.assertLess(self.text.index("--check"), self.text.index('start ""'))
        self.assertIn('if not "%CODE%"=="0" goto :failed', self.text)

    def test_every_label_is_defined_once_and_the_setup_is_told(self) -> None:
        for label in (":noapp", ":novenv", ":failed"):
            with self.subTest(label=label):
                self.assertEqual(self.text.count(f"\r\n{label}\r\n"), 1)
        self.assertIn("python -m venv .venv", self.text)
        self.assertIn(".venv\\Scripts\\python.exe -m pip install PySide6", self.text)

    def test_no_bracketed_block_holds_a_path(self) -> None:
        # A path such as C:\Program Files (x86) closes a bracketed block of cmd early.
        self.assertNotRegex(self.text, r"\(\s*\r\n[^)]*%(?:APP|CHECKOUT|PYTHON)")

    def test_the_application_it_starts_is_in_the_checkout(self) -> None:
        self.assertTrue((ROOT / "desktop" / "ksaccr_desktop" / "__main__.py").is_file())


if __name__ == "__main__":
    unittest.main()
