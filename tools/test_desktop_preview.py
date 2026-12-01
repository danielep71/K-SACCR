"""The start-up check of the desktop preview, its launcher and the Ribbon command (#861).

The check must work without PySide6, which CI does not install: it imports
PySide6 through an importer the tests replace. The launcher maps the check's
exit codes to its messages, so its codes must stay equal to the script's. The
workbook's VBA starts no process (owner, 2026-11-30): managed endpoints block
Office macros that do, so the Ribbon command only shows how to start the
launcher.
"""
from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from types import ModuleType
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
PREVIEW = ROOT / "desktop" / "preview"
SCRIPT = PREVIEW / "ksaccr_desktop_preview.py"
LAUNCHER = PREVIEW / "Start-Desktop-Preview.cmd"
M_MAIN = ROOT / "src" / "workbook" / "M_Main.bas"
RIBBON = ROOT / "src" / "workbook" / "customUI14.xml"
VBA_SOURCES = [path for folder in ("src", "tests") for path in (ROOT / folder).rglob("*")
               if path.suffix.lower() in (".bas", ".cls", ".frm")]
# Any way for VBA to start a program: the Shell statement, the shells of Windows Script Host and of
# Explorer, ShellExecute and other APIs, a Run method, and a hyperlink followed to a program or script.
LAUNCHES = [re.compile(pattern, re.IGNORECASE) for pattern in (
    r"\bShell\s*\(", r"^\s*(?:Call\s+)?(?:VBA\.)?Shell\s+\S", r"WScript", r"Shell\.Application",
    r"ShellExecute", r"CreateProcess", r"WinExec", r"\.Run\s*[(\"]",
    r"FollowHyperlink[^\r\n]*\.(?:exe|cmd|bat|ps1|vbs|py)\b")]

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


class ClosingDayTests(unittest.TestCase):
    def test_a_date_held_by_another_row_is_refused(self) -> None:
        dates = ["2026-12-24", "2026-12-25"]
        self.assertIsNotNone(support.duplicate_closing_day(dates, -1, "2026-12-25"))
        self.assertIsNotNone(support.duplicate_closing_day(dates, 0, "2026-12-25"))

    def test_a_row_keeps_its_own_date_and_takes_a_free_one(self) -> None:
        dates = ["2026-12-24", "2026-12-25"]
        self.assertIsNone(support.duplicate_closing_day(dates, 1, "2026-12-25"))
        self.assertIsNone(support.duplicate_closing_day(dates, 1, "2026-12-31"))

    def test_the_first_new_day_is_the_reporting_date_or_the_next_weekday(self) -> None:
        self.assertEqual(support.next_closing_day([], "2026-09-30"), "2026-09-30")
        self.assertEqual(support.next_closing_day([], "2026-10-03"), "2026-10-05")

    def test_a_new_day_follows_the_last_one_and_is_never_taken(self) -> None:
        dates = ["2026-09-30", "2026-10-01"]
        new = support.next_closing_day(dates, "2026-09-30")
        self.assertEqual(new, "2026-10-02")
        self.assertIsNone(support.duplicate_closing_day(dates, -1, new))
        self.assertEqual(support.next_closing_day(["2026-10-02"], "2026-09-30"), "2026-10-05")


class ResetTests(unittest.TestCase):
    def test_reset_to_template_reads_the_template_not_the_saved_days(self) -> None:
        # PARAMS carries the saved closing days after a restart; the reset must read TEMPLATE (Codex on #879).
        text = SCRIPT.read_text(encoding="utf-8")
        reset = text[text.index("def reset_days"):text.index("model.itemChanged.connect(changed)")]
        self.assertIn('clean_closing_days(TEMPLATE["holidays"])', reset)
        self.assertNotIn('PARAMS["holidays"]', reset)


class CalendarTests(unittest.TestCase):
    """The Calendar panel of Run Settings (#877), on the Python reference of the TARGET rule."""

    def test_fifty_years_of_target_closing_days_from_the_reporting_date(self) -> None:
        days = support.calendar_days("2026-09-30")
        self.assertEqual(len(days), 6 * 50)  # 2026-12-25 to 2076-05-01: six closing days a year
        self.assertEqual((days[0]["date"], days[0]["description"], days[0]["weekday"]),
                         ("2026-12-25", "Christmas Day", "Fri"))
        self.assertEqual(days[-1]["date"], "2076-05-01")
        self.assertEqual([day["date"] for day in days], sorted({day["date"] for day in days}))
        self.assertTrue(all(day["weekend"] == (day["weekday"] in ("Sat", "Sun")) for day in days))

    def test_the_days_are_those_of_the_python_reference(self) -> None:
        import business_calendar as reference  # type: ignore[import-not-found,unused-ignore]
        days = {day["date"] for day in support.calendar_days("2027-01-01", years=10)}
        expected = {day.isoformat() for year in range(2027, 2037) for day in reference.target_holidays(year)}
        self.assertEqual(days, expected | {"2037-01-01"})
        good_friday = next(day for day in support.calendar_days("2027-01-01", years=1)
                           if day["description"] == "Good Friday")
        self.assertEqual(good_friday["date"], "2027-03-26")

    def test_a_day_the_calendar_closes_is_found_and_an_uncovered_date_is_not(self) -> None:
        self.assertTrue(support.calendar_closes("2026-12-25"))
        self.assertFalse(support.calendar_closes("2026-12-24"))
        self.assertFalse(support.calendar_closes("1990-01-01"))  # before TARGET opened
        self.assertFalse(support.calendar_closes("not a date"))

    def test_copy_to_table_keeps_each_date_once_with_the_tables_description(self) -> None:
        table = [{"date": "2026-12-25", "description": "Our Christmas"}, {"date": "2026-10-02", "description": "X"}]
        merged = support.merge_closing_days(table, support.calendar_days("2026-09-30", years=1))
        self.assertEqual([day["date"] for day in merged],
                         ["2026-10-02", "2026-12-25", "2026-12-26", "2027-01-01", "2027-03-26", "2027-03-29",
                          "2027-05-01"])
        self.assertEqual(merged[1]["description"], "Our Christmas")

    def test_bank_holidays_show_neutral_names_for_the_workbooks_codes(self) -> None:
        params = json.loads((ROOT / support.PARAMS_FILE).read_text(encoding="utf-8"))
        calendar = next(item for item in params["run_settings"] if item["code"] == "Calendar")
        self.assertEqual(set(support.BANK_HOLIDAYS), set(calendar["choices"]))
        self.assertEqual(support.BANK_HOLIDAYS["TARGET+TABLE"], "CALENDAR+TABLE")
        self.assertNotIn("TARGET", "".join(support.BANK_HOLIDAYS.values()))


class SettingsFileTests(unittest.TestCase):
    """The user's settings file of the Settings pages (#871): saved, loaded, merged, never trusted."""

    TEMPLATE = json.loads((ROOT / support.PARAMS_FILE).read_text(encoding="utf-8"))

    def setUp(self) -> None:
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / "K-SACCR" / support.SETTINGS_NAME

    def load(self, data: object) -> tuple[dict[str, Any], list[str]]:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text(json.dumps(data) if not isinstance(data, str) else data, encoding="utf-8")
        loaded: tuple[dict[str, Any], list[str]] = support.load_settings(self.path, self.TEMPLATE)
        return loaded

    def test_a_missing_file_gives_no_settings_and_no_note(self) -> None:
        self.assertEqual(support.load_settings(self.path, self.TEMPLATE), ({}, []))

    def test_every_page_comes_back_as_saved(self) -> None:
        settings = {
            "run_settings": {"AsOfDate": "2026-12-31", "ReportingCcy": "USD", "Regime": "BCBS",
                             "YearConvention": "360", "Calendar": "TARGET"},
            "parameters": {"Alpha": "1.5"},
            "supervisory_factors": {"IR": {"factor": "0.006"}},
            "fx": {"source": "ECB reference rate", "price_date": "2026-12-30",
                   "rates": [{"code": "EUR", "description": "Euro", "units_per_reporting_ccy": "1"},
                             {"code": "USD", "description": "US dollar", "units_per_reporting_ccy": "1.2"}]},
            "closing_days": [{"date": "2026-12-24", "description": "Christmas Eve"}],
            "application": {"theme": "Dark", "units": "Millions", "data_folder": r"D:\\K-SACCR"},
        }
        support.save_settings(self.path, settings)
        data = json.loads(self.path.read_text(encoding="utf-8"))
        self.assertEqual(data["version"], support.SETTINGS_VERSION)
        self.assertEqual(support.load_settings(self.path, self.TEMPLATE), (settings, []))

    def test_the_template_applies_to_anything_not_saved(self) -> None:
        merged = support.apply_settings(self.TEMPLATE, {"run_settings": {"Regime": "BCBS"}})
        values = {item["code"]: item["value"] for item in merged["run_settings"]}
        self.assertEqual(values["Regime"], "BCBS")
        self.assertEqual(values["AsOfDate"], "2026-09-30")
        self.assertEqual(merged["fx_table"], self.TEMPLATE["fx_table"])
        self.assertEqual(merged["holidays"], self.TEMPLATE["holidays"])
        self.assertEqual(merged["parameters"], self.TEMPLATE["parameters"])
        self.assertNotEqual(self.TEMPLATE["run_settings"][2]["value"], "BCBS")  # the template is not changed

    def test_saved_closing_days_replace_the_template_and_come_back_sorted(self) -> None:
        days = [{"date": "2026-12-31", "description": "Eve"}, {"date": "2026-12-24", "description": "Xmas"}]
        support.save_settings(self.path, {"closing_days": days})
        settings, _notes = support.load_settings(self.path, self.TEMPLATE)
        self.assertEqual([day["date"] for day in settings["closing_days"]], ["2026-12-24", "2026-12-31"])
        support.save_settings(self.path, {"closing_days": []})
        settings, _notes = support.load_settings(self.path, self.TEMPLATE)
        self.assertEqual(support.apply_settings(self.TEMPLATE, settings)["holidays"], [])

    def test_an_unreadable_or_foreign_file_gives_the_template_and_a_note(self) -> None:
        files: list[object] = ["{not json", [], {"version": 2, "parameters": {"Alpha": "1.5"}}, {"parameters": {}}]
        for data in files:
            with self.subTest(data=data):
                settings, notes = self.load(data)
                self.assertEqual(settings, {})
                self.assertEqual(len(notes), 1)

    def test_invalid_entries_are_ignored_one_by_one_with_a_note(self) -> None:
        settings, notes = self.load({
            "version": 1, "colour": "blue",
            "run_settings": {"AsOfDate": "30/09/2026", "Regime": "XYZ", "Calendar": "TARGET", "Unknown": "1"},
            "parameters": {"Alpha": "abc", "Nope": "1", "MultiplierFloor": "0.06"},
            "supervisory_factors": {"IR": {"factor": "x", "correlation": "0.5", "option_volatility": "0.6"}},
            "fx": {"source": "Bloomberg", "rates": [{"code": "USD", "units_per_reporting_ccy": "x"}]},
            "closing_days": [{"date": "2026-12-24"}, {"date": "2026-12-24"}],
            "application": {"theme": "Neon", "units": "Thousands"},
        })
        self.assertEqual(settings, {
            "run_settings": {"Calendar": "TARGET"},
            "parameters": {"MultiplierFloor": "0.06"},
            "supervisory_factors": {"IR": {"option_volatility": "0.6"}},
            "fx": {"rates": []},
            "application": {"units": "Thousands"},
        })
        self.assertEqual(len(notes), 12)  # IR has no correlation in the template: that one is ignored too

    def test_a_reporting_currency_must_be_in_the_currency_list(self) -> None:
        # The list of the Lists sheet (#875), not the FX table: TWD is in the table, CZK only in the list.
        for code in ("XXX", "TWD"):
            settings, notes = self.load({"version": 1, "run_settings": {"ReportingCcy": code},
                                         "fx": {"rates": [{"code": code, "units_per_reporting_ccy": "1"}]}})
            self.assertEqual((settings.get("run_settings"), len(notes)), (None, 1), code)
        settings, notes = self.load({"version": 1, "run_settings": {"ReportingCcy": "CZK"}})
        self.assertEqual((settings["run_settings"], notes), ({"ReportingCcy": "CZK"}, []))

    def test_duplicate_or_invalid_closing_days_are_never_saved(self) -> None:
        for days in ([{"date": "2026-12-24"}, {"date": "2026-12-24"}], [{"date": "24/12/2026"}],
                     [{"date": "2026-2-3"}], "2026-12-24"):
            with self.subTest(days=days):
                with self.assertRaises(ValueError):
                    support.save_settings(self.path, {"closing_days": days})
        self.assertFalse(self.path.exists())


class LauncherTests(unittest.TestCase):
    def setUp(self) -> None:
        self.data = LAUNCHER.read_bytes()
        self.text = self.data.decode("ascii")

    def test_the_launcher_has_crlf_line_ends(self) -> None:
        self.assertNotIn(b"\n", self.data.replace(b"\r\n", b""), "a line ends with LF alone")
        self.assertTrue(self.data.endswith(b"\r\n"))

    def test_the_launcher_finds_the_checkout_from_its_own_folder(self) -> None:
        self.assertIn('for %%I in ("%~dp0..\\..") do set "CHECKOUT=%%~fI"', self.text)
        self.assertIn('set "PYTHON=%CHECKOUT%\\.venv\\Scripts\\python.exe"', self.text)
        self.assertIn('set "PYTHONW=%CHECKOUT%\\.venv\\Scripts\\pythonw.exe"', self.text)

    def test_the_launcher_checks_then_starts_without_a_console(self) -> None:
        self.assertIn('"%PYTHON%" "%SCRIPT%" --check', self.text)
        self.assertIn('start "" "%PYTHONW%" "%SCRIPT%"', self.text)
        self.assertLess(self.text.index('"%SCRIPT%" --check'), self.text.index('start ""'))

    def test_the_launcher_maps_the_exit_codes_of_the_check(self) -> None:
        for code, label in ((support.EXIT_OK, ":start"), (support.EXIT_NO_PYSIDE6, ":nopyside"),
                            (support.EXIT_NO_DATA, ":nodata")):
            with self.subTest(code=code):
                self.assertIn(f'if "%CODE%"=="{code}" goto {label}', self.text)
                self.assertIn(f"\r\n{label}\r\n", self.text)
        self.assertIn('if not exist "%PYTHON%" goto :novenv', self.text)
        self.assertIn('if not exist "%SCRIPT%" goto :noscript', self.text)
        for label in (":start", ":noscript", ":novenv", ":nopyside", ":nodata", ":failed"):
            with self.subTest(label=label):
                self.assertEqual(self.text.count(f"\r\n{label}\r\n"), 1, f"{label} is defined once")
        self.assertIn("python -m venv .venv", self.text)
        self.assertIn(".venv\\Scripts\\python.exe -m pip install PySide6", self.text)
        self.assertIn("pause", self.text)

    def test_no_bracketed_block_holds_a_path(self) -> None:
        # A path such as C:\Program Files (x86) closes a bracketed block of cmd early.
        self.assertNotRegex(self.text, r"\(\s*\r\n[^)]*%(?:SCRIPT|CHECKOUT|PYTHON)")


class WorkbookTests(unittest.TestCase):
    def setUp(self) -> None:
        self.main = M_MAIN.read_text(encoding="cp1252")

    def constant(self, name: str) -> str:
        match = re.search(rf"Private Const {name}\s+As \w+ = (\S+)", self.main)
        if match is None:
            raise AssertionError(f"M_Main has no constant {name}")
        return match.group(1).strip('"')

    def test_the_workbook_names_the_script_and_the_launcher(self) -> None:
        for name in ("DESKTOP_SCRIPT", "DESKTOP_LAUNCHER"):
            with self.subTest(name=name):
                path = ROOT / self.constant(name).replace("\\", "/")
                self.assertTrue(path.is_file(), path)

    def test_the_ribbon_command_runs_the_macro(self) -> None:
        self.assertIn('id="ksOpenDesktopPreview"', RIBBON.read_text(encoding="utf-8"))
        self.assertRegex(self.main, r"(?m)^Public Sub OpenDesktopPreview\(\)")

    def test_no_vba_starts_a_process(self) -> None:
        self.assertGreater(len(VBA_SOURCES), 10)
        for path in VBA_SOURCES:
            code = [line for line in path.read_text(encoding="cp1252").splitlines()
                    if not line.lstrip().startswith("'")]
            for pattern in LAUNCHES:
                found = [line.strip() for line in code if pattern.search(line)]
                with self.subTest(file=path.name, pattern=pattern.pattern):
                    self.assertEqual(found, [])

    def test_the_macro_creates_no_object(self) -> None:
        body = re.search(r"(?ms)^Public Sub OpenDesktopPreview\(\).*?^End Sub", self.main)
        assert body is not None
        code = "\n".join(line for line in body.group(0).splitlines() if not line.lstrip().startswith("'"))
        self.assertNotIn("CreateObject", code)
        self.assertNotIn("Declare", code)
        # The path reaches the clipboard as Excel copies a cell of the hidden Lists sheet (owner, 2026-11-30).
        self.assertIn("Holder.Copy", code)
        self.assertIn("DESKTOP_CLIP_SHEET", code)


if __name__ == "__main__":
    unittest.main()
