"""The start-up check of the desktop preview, its launcher and the Ribbon command (#861).

The check must work without PySide6, which CI does not install: it imports
PySide6 through an importer the tests replace. The launcher maps the check's
exit codes to its messages, so its codes must stay equal to the script's. The
workbook's VBA starts no process (decided on 2026-11-30): managed endpoints block
Office macros that do, so the Ribbon command only shows how to start the
launcher.
"""
from __future__ import annotations

import importlib.util
import json
import os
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

    def test_bank_holidays_and_the_calendar_make_each_code_of_the_workbook(self) -> None:
        # Four neutral choices and two named calendars give the six codes of Params Calendar (#884).
        params = json.loads((ROOT / support.PARAMS_FILE).read_text(encoding="utf-8"))
        calendar = next(item for item in params["run_settings"] if item["code"] == "Calendar")
        made = {support.calendar_code(chosen, name) for chosen in support.BANK_HOLIDAYS for name in support.CALENDARS}
        self.assertEqual(made, set(calendar["choices"]))
        self.assertEqual(made, {"NONE", "TABLE", "TARGET", "TARGET+TABLE", "WEEKENDS", "WEEKENDS+TABLE"})
        for code in made:
            self.assertEqual(support.calendar_code(*support.split_calendar_code(code)), code)
        self.assertEqual(support.split_calendar_code("WEEKENDS+TABLE"), ("CALENDAR+TABLE", "WEEKENDS"))
        self.assertEqual(support.split_calendar_code("NONE"), ("NO HOLIDAYS", "TARGET"))
        self.assertNotIn("TARGET", "".join(support.BANK_HOLIDAYS))
        for bad in ("NATIONAL", "WEEKENDS+X", "TARGET+"):
            with self.subTest(code=bad), self.assertRaises(ValueError):
                support.split_calendar_code(bad)

    def test_weekends_lists_the_days_of_the_weekend_mask_as_target_lists_its_holidays(self) -> None:
        # The same rows as TARGET: date, the day's name and the weekday, none grey (decided on 2026-12-01; #892).
        days = support.calendar_days("2026-09-30", support.WEEKENDS, years=1)
        self.assertEqual(len(days), 104)  # 2026-09-30 to 2027-09-30
        self.assertEqual(days[0], {"date": "2026-10-03", "description": "Saturday", "weekday": "Sat", "weekend": False})
        friday_saturday = support.calendar_days("2026-09-30", support.WEEKENDS, years=1, weekend=48)
        self.assertEqual([day["weekday"] for day in friday_saturday[:3]], ["Fri", "Sat", "Fri"])
        self.assertTrue(support.calendar_closes("2026-10-03", support.WEEKENDS))
        self.assertFalse(support.calendar_closes("2026-12-25", support.WEEKENDS))
        self.assertTrue(support.calendar_closes("2026-10-02", support.WEEKENDS, 48))
        self.assertFalse(support.calendar_closes("2026-10-04", support.WEEKENDS, 48))
        self.assertTrue(support.calendar_closes("2026-10-04", "TARGET"))  # a Sunday: TARGET's weekend
        self.assertEqual(support.weekend_days("2026-09-30", years=1), 104)
        self.assertEqual(support.weekend_names(48), "Friday, Saturday")
        # On TARGET a holiday on a day of the weekend mask is grey: Christmas 2027 is a Saturday.
        target = {day["date"]: day for day in support.calendar_days("2027-01-01", "TARGET", years=1, weekend=48)}
        self.assertTrue(target["2027-12-25"]["weekend"])
        self.assertFalse(target["2027-12-26"]["weekend"])  # a Sunday, open with a Friday and Saturday weekend
        first, last = support.calendar_span("2026-09-30")
        self.assertEqual(support.weekend_days("2026-09-30"),
                         sum(1 for n in range((last - first).days + 1) if (first.toordinal() + n) % 7 in (0, 6)))


class ClosingDaysCsvTests(unittest.TestCase):
    """Export and import of the table of closing days (#882), in the repository's CSV convention."""

    DAYS = [{"date": "2026-12-25", "description": 'Christmas; "Day"'}, {"date": "2026-01-01", "description": ""}]

    def read(self, text: str) -> list[dict[str, str]]:
        days: list[dict[str, str]] = support.read_closing_days_csv(text.encode("utf-8"))
        return days

    def refused(self, data: str | bytes) -> str:
        with self.assertRaises(ValueError) as caught:
            support.read_closing_days_csv(data.encode("utf-8") if isinstance(data, str) else data)
        return str(caught.exception)

    def test_an_exported_file_imports_back_to_the_same_days(self) -> None:
        data = support.closing_days_csv(self.DAYS)
        self.assertTrue(data.startswith(b"\xef\xbb\xbfdate;description\r\n2026-01-01;\r\n"))
        self.assertEqual(support.read_closing_days_csv(data), sorted(self.DAYS, key=lambda day: day["date"]))

    def test_a_file_without_a_byte_order_mark_with_empty_lines_and_a_title_case_header_is_read(self) -> None:
        self.assertEqual(self.read("Date;Description\n\n2027-03-26; Good Friday \n2026-12-25;Christmas\n"),
                         [{"date": "2026-12-25", "description": "Christmas"},
                          {"date": "2027-03-26", "description": "Good Friday"}])
        self.assertEqual(self.read("date;description\n"), [])

    def test_every_bad_line_is_named_and_nothing_is_imported(self) -> None:
        message = self.refused("date;description\n2026-1-1;x\n2026-12-25;a\n2026-12-25;b;c\n2026-12-25;b\n"
                               "2026-12-26;=1+1\n")
        self.assertEqual(message.splitlines(), [
            "line 2: '2026-1-1' is not a yyyy-mm-dd date", "line 4: 2 fields expected, 3 found",
            "line 5: 2026-12-25 appears twice (first on line 3)", "line 6: the description starts like a formula"])

    def test_a_file_that_cannot_be_read_as_closing_days_is_refused(self) -> None:
        self.assertIn("empty", self.refused(""))
        self.assertIn("not separated by ';'", self.refused("date,description\n2026-12-25,x\n"))
        self.assertIn("header", self.refused("day;name\n2026-12-25;x\n"))
        self.assertIn("UTF-8", self.refused(b"date;description\n2026-12-25;\xe8\n"))
        self.assertIn("NUL", self.refused("date;description\n2026-12-25;a\x00\n"))
        self.assertIn("line 2", self.refused('date;description\n2026-12-25;"open\n'))
        self.assertIn("larger", self.refused(b"x" * (support.CLOSING_DAYS_MAX_BYTES + 1)))

    def test_only_the_first_ten_problems_are_listed(self) -> None:
        lines = "".join(f"2026-13-{day:02d};x\n" for day in range(1, 16))
        message = self.refused("date;description\n" + lines)
        self.assertEqual(len(message.splitlines()), support.CLOSING_DAYS_MAX_PROBLEMS + 1)
        self.assertTrue(message.endswith("... and 5 more"))

    def test_a_description_that_starts_like_a_formula_is_not_exported(self) -> None:
        with self.assertRaises(ValueError) as caught:
            support.closing_days_csv([{"date": "2026-12-25", "description": "@Christmas"}])
        self.assertIn("2026-12-25", str(caught.exception))

    def test_export_reads_a_description_as_the_import_does(self) -> None:
        # Spaces before a formula character do not hide it (Codex on #883), and are not written.
        for hidden in (" =1+1", "\t@SUM(A1)", "  -1"):
            with self.subTest(description=hidden), self.assertRaises(ValueError):
                support.closing_days_csv([{"date": "2026-12-25", "description": hidden}])
        days = [{"date": "2026-12-25", "description": "  Christmas  "}]
        data = support.closing_days_csv(days)
        self.assertIn(b"2026-12-25;Christmas\r\n", data)
        self.assertEqual(support.read_closing_days_csv(data), [{"date": "2026-12-25", "description": "Christmas"}])


@unittest.skipUnless(importlib.util.find_spec("PySide6"), "PySide6 is not installed (CI does not install it)")
class ClosingDaysTableTests(unittest.TestCase):
    """The table of closing days of the running preview (#882), on Qt's offscreen platform."""

    PROBE = """
import sys, tempfile
from pathlib import Path
sys.path.insert(0, sys.argv[1])
import ksaccr_desktop_preview as gui
from PySide6.QtWidgets import QApplication, QMessageBox, QPushButton
app = QApplication([])
QMessageBox.question = staticmethod(lambda *args, **kwargs: QMessageBox.Yes)
window = gui.MainWindow(Path(tempfile.mkdtemp()) / "settings.json")
window.bank_holidays.setCurrentIndex(window.bank_holidays.findData("CALENDAR+TABLE"))
saved = []
window.store = lambda section, value: saved.append(len(value))
next(button for button in window.findChildren(QPushButton) if button.text() == "Copy to table").click()
app.processEvents()
print(window.closing_model.rowCount(), window.closing_view.verticalHeader().count(), len(window.calendar_days),
      saved)
"""

    def test_copy_to_table_shows_the_copied_days_and_saves_them_once(self) -> None:
        result = subprocess.run([sys.executable, "-c", self.PROBE, str(PREVIEW)], capture_output=True, text=True,
                                timeout=120, check=False, env={**os.environ, "QT_QPA_PLATFORM": "offscreen"})
        self.assertEqual(result.returncode, 0, result.stderr)
        rows, shown, calendar, saved = result.stdout.strip().splitlines()[-1].split(" ", 3)
        self.assertGreater(int(calendar), 0)
        self.assertEqual(int(shown), int(rows))
        self.assertGreaterEqual(int(rows), int(calendar))
        self.assertEqual(saved, f"[{rows}]")

    WEEKENDS_PROBE = """
import sys, tempfile
from pathlib import Path
sys.path.insert(0, sys.argv[1])
import ksaccr_desktop_preview as gui
from PySide6.QtWidgets import QApplication, QPushButton
app = QApplication([])
window = gui.MainWindow(Path(tempfile.mkdtemp()) / "settings.json")
copy = next(button for button in window.findChildren(QPushButton) if button.text() == "Copy to table")
saved = []
window.store_item = lambda section, key, value: saved.append(value)
window.bank_holidays.setCurrentIndex(window.bank_holidays.findData("CALENDAR+TABLE"))
window.calendar_choice.setCurrentText("WEEKENDS")
print(saved[-1], copy.isEnabled(), window.calendar_view.model().rowCount() > 5000)
window.bank_holidays.setCurrentIndex(window.bank_holidays.findData("NO HOLIDAYS"))
window.calendar_choice.setCurrentText("TARGET")
print(saved[-1], copy.isEnabled(), window.calendar_choice.isEnabled())
"""

    FX_PROBE = """
import sys, tempfile
from pathlib import Path
sys.path.insert(0, sys.argv[1])
import ksaccr_desktop_preview as gui
from PySide6.QtWidgets import QApplication, QComboBox, QTableView
app = QApplication([])
window = gui.MainWindow(Path(tempfile.mkdtemp()) / "settings.json")
window.show_page(gui.SECTIONS.index("FX Rates"))
page = window.stack.currentWidget()
view = next(v for v in page.findChildren(QTableView) if v.model().columnCount() == 3)
model = view.model()
source = next(c for c in page.findChildren(QComboBox) if c.findText("ECB reference rate") >= 0)
saved = []
window.store = lambda section, value: saved.append(value)
headers = [model.headerData(c, gui.Qt.Horizontal) for c in range(3)]
source.setCurrentText("ECB reference rate")
fixing = model.headerData(2, gui.Qt.Horizontal)
model.item(1, 0).setText("chf")
print(headers, fixing, model.item(0, 0).text(), model.item(1, 0).text(), saved[-1]["rates"][1]["code"])
"""

    def test_the_fx_page_shows_the_pair_and_names_the_rate_after_its_source(self) -> None:
        # Currency Pair, Description and Closing or Fixing (decided on 2026-12-01); a typed code shows as its pair.
        result = subprocess.run([sys.executable, "-c", self.FX_PROBE, str(PREVIEW)], capture_output=True,
                                text=True, timeout=120, check=False,
                                env={**os.environ, "QT_QPA_PLATFORM": "offscreen"})
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(result.stdout.strip().splitlines()[-1],
                         "['Currency Pair', 'Description', 'Closing'] Fixing EUR/EUR EUR/CHF CHF")

    def test_bank_holidays_and_the_calendar_save_the_workbooks_code(self) -> None:
        # WEEKENDS shows no rows and copies nothing; NO HOLIDAYS greys the calendar (#884).
        result = subprocess.run([sys.executable, "-c", self.WEEKENDS_PROBE, str(PREVIEW)], capture_output=True,
                                text=True, timeout=120, check=False,
                                env={**os.environ, "QT_QPA_PLATFORM": "offscreen"})
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(result.stdout.strip().splitlines()[-2:],
                         ["WEEKENDS+TABLE False True", "NONE False False"])

    WEEKEND_PROBE = """
import sys, tempfile
from pathlib import Path
sys.path.insert(0, sys.argv[1])
import ksaccr_desktop_preview as gui
from PySide6.QtWidgets import QApplication
app = QApplication([])
window = gui.MainWindow(Path(tempfile.mkdtemp()) / "settings.json")
saved = []
window.store_item = lambda section, key, value: saved.append((key, value))
window.bank_holidays.setCurrentIndex(window.bank_holidays.findData("CALENDAR"))
window.calendar_choice.setCurrentText("WEEKENDS")
boxes = window.weekend_boxes
print([box.isChecked() for box in boxes])
boxes[4].setChecked(True)
boxes[6].setChecked(False)
print(saved[-1], window.calendar_days[0]["weekday"])
for box in boxes[:4]:
    box.setChecked(True)
print(boxes[6].isEnabled(), window.weekend_mask)
for box in boxes[:4]:
    box.setChecked(False)
boxes[5].setChecked(False)
print(boxes[4].isChecked(), boxes[4].isEnabled(), window.weekend_mask)
window.bank_holidays.setCurrentIndex(window.bank_holidays.findData("TABLE"))
print(window.weekend_box.isEnabled())
"""

    def test_the_weekend_checkboxes_save_the_mask_and_keep_an_open_day(self) -> None:
        # Saturday and Sunday by default; Friday and Saturday save 48 and list Fridays; the seventh day cannot
        # be checked, nor the last day of the weekend unchecked (Codex on #893); with TABLE the weekend does not
        # count (#892).
        result = subprocess.run([sys.executable, "-c", self.WEEKEND_PROBE, str(PREVIEW)], capture_output=True,
                                text=True, timeout=120, check=False,
                                env={**os.environ, "QT_QPA_PLATFORM": "offscreen"})
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(result.stdout.strip().splitlines()[-5:],
                         ["[False, False, False, False, False, True, True]", "('WeekendMask', '48') Fri",
                          "False 63", "True False 16", "False"])


    STYLE_PROBE = """
import sys, tempfile
from pathlib import Path
sys.path.insert(0, sys.argv[1])
import ksaccr_desktop_preview as gui
from PySide6.QtWidgets import QApplication, QLabel, QPushButton, QTableView
app = QApplication([])
app.setStyleSheet(gui.STYLE + gui.input_style())
window = gui.MainWindow(Path(tempfile.mkdtemp()) / "settings.json")
sections, forms, views, primaries = set(), set(), 0, set()
for index in range(len(gui.SECTIONS)):
    window.show_page(index)
    for label in window.findChildren(QLabel):
        if label.objectName() == "section":
            sections.add(label.text())
        if label.objectName() == "formlabel":
            forms.add(label.text())
    for view in window.findChildren(QTableView):
        views += view.alternatingRowColors()
    for button in window.findChildren(QPushButton):
        if button.objectName() == "primary":
            primaries.add(button.text())
print(sorted(sections))
print("Reporting date:" in forms and "Days of the year:" in forms, views > 0)
print(sorted(primaries))
print("#0B2545" in gui.STYLE and "border-radius: 14px" in gui.STYLE)
print("not completed, not continued after 1.3.7" in window.statusBar().currentMessage())
"""

    def test_every_page_has_header_bars_bold_labels_alternating_rows_and_main_buttons(self) -> None:
        # The common style of the pages (#897): the title of a card is a navy bar, the labels of a form are bold,
        # the tables alternate their rows, and the main action of a panel is the filled button.
        result = subprocess.run([sys.executable, "-c", self.STYLE_PROBE, str(PREVIEW)], capture_output=True,
                                text=True, timeout=180, check=False,
                                env={**os.environ, "QT_QPA_PLATFORM": "offscreen"})
        self.assertEqual(result.returncode, 0, result.stderr)
        lines = result.stdout.strip().splitlines()[-5:]
        for title in ("Calendar", "EAD by netting set", "Latest run", "Run", "Saved settings", "Table of closing days",
                      "Trade details"):
            self.assertIn(f"'{title}'", lines[0])
        self.assertEqual(lines[1], "True True")
        for button in ("Add closing day", "Add currency", "Copy to table", "Download ECB rates", "New trade",
                       "Run SA-CCR"):
            self.assertIn(f"'{button}'", lines[2])
        self.assertEqual(lines[3], "True")
        self.assertEqual(lines[4], "True")    # the status bar says what the preview is (#1096)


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

    def test_the_fx_table_is_the_currency_list_with_a_pair_label(self) -> None:
        # The default FX table is the euro and the 29 ECB currencies, in the list's order (#887).
        listed = (ROOT / "docs" / "csv" / "currencies.csv").read_text(encoding="utf-8").splitlines()[1:]
        self.assertEqual([(row["code"], row["description"]) for row in self.TEMPLATE["fx_table"]],
                         [tuple(line.split(";")) for line in listed])
        self.assertTrue(all(float(row["units_per_reporting_ccy"]) > 0 for row in self.TEMPLATE["fx_table"]))
        self.assertEqual(support.fx_pair("EUR", "usd "), "EUR/USD")
        self.assertEqual(support.fx_pair("USD", "EUR"), "USD/EUR")
        self.assertEqual(support.fx_pair("EUR", " "), "")
        # The page shows the pair alone: the code is what follows the slash, or the whole text (decided on 2026-12-01).
        for typed, code in (("EUR/USD", "USD"), ("eur/usd ", "USD"), ("try", "TRY"), ("", ""), ("EUR/", "")):
            self.assertEqual(support.fx_code(typed), code, typed)
        self.assertEqual(support.fx_rate_header("ECB reference rate"), "Fixing")
        self.assertEqual(support.fx_rate_header("Closing price"), "Closing")

    def test_a_weekend_mask_is_a_whole_number_from_1_to_126(self) -> None:
        for good in ("96", "48", "1", "126"):
            settings, notes = self.load({"version": 1, "run_settings": {"WeekendMask": good}})
            self.assertEqual((settings["run_settings"], notes), ({"WeekendMask": good}, []), good)
        for bad in ("127", "0", "0000011", "SAT,SUN", "-1"):
            settings, notes = self.load({"version": 1, "run_settings": {"WeekendMask": bad}})
            self.assertEqual((settings.get("run_settings"), len(notes)), (None, 1), bad)

    def test_actual_days_of_the_year_name_the_act_act_isda_convention(self) -> None:
        # ACTUAL is a choice of Days of the year, and its note names the convention (#885).
        year = next(item for item in self.TEMPLATE["run_settings"] if item["code"] == "YearConvention")
        self.assertEqual(year["choices"][-1], "ACTUAL")
        self.assertTrue(support.year_convention_note("ACTUAL", "x").startswith("ACT/ACT ISDA convention"))
        self.assertEqual(support.year_convention_note("365", "Days of the year"), "Days of the year")
        settings, notes = self.load({"version": 1, "run_settings": {"YearConvention": "ACTUAL"}})
        self.assertEqual((settings["run_settings"], notes), ({"YearConvention": "ACTUAL"}, []))

    def test_a_reporting_currency_must_be_in_the_currency_list(self) -> None:
        # The list of the Lists sheet (#875), not the saved FX rates: TWD is in the saved rates, not in the list.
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
        # The path reaches the clipboard as Excel copies a cell of the hidden Lists sheet (decided on 2026-11-30).
        self.assertIn("Holder.Copy", code)
        self.assertIn("DESKTOP_CLIP_SHEET", code)


if __name__ == "__main__":
    unittest.main()
