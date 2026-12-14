"""Tests of the desktop application's settings, engine builders and Settings pages (#950).

The store and the builders are plain Python and always run; the page tests need PySide6 and Qt's offscreen platform
and are skipped where either is missing, as the window tests are.
"""
from __future__ import annotations

import datetime as dt
import importlib
import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))

from ksaccr_app import app_settings as cfg  # noqa: E402
from ksaccr_app import engines  # noqa: E402

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")


class StoreTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)

    def test_a_missing_file_gives_the_defaults_without_a_note(self) -> None:
        settings, notes = cfg.load_settings(self.dir / "none.json")
        self.assertEqual(settings, cfg.Settings())
        self.assertEqual(notes, [])

    def test_save_then_load_round_trips(self) -> None:
        settings = cfg.Settings()
        settings.application.workbook = "C:/x/SACCR.xlsm"
        settings.application.macro_security = cfg.MACRO_SESSION_LOW
        settings.run.regime = "BCBS"
        settings.run.weekend_mask = 65
        path = self.dir / "sub" / cfg.SETTINGS_NAME
        cfg.save_settings(path, settings)
        loaded, notes = cfg.load_settings(path)
        self.assertEqual(notes, [])
        self.assertEqual(loaded, settings)
        self.assertFalse(path.with_name(path.name + ".tmp").exists())

    def test_invalid_entries_fall_back_one_by_one_with_a_note_each(self) -> None:
        path = self.dir / "s.json"
        path.write_text(json.dumps({
            "version": cfg.SETTINGS_VERSION,
            "application": {"macro_security": "ANYTHING", "theme": "Follow Windows", "workbook": 7},
            "run": {"as_of": "2026-02-30", "regime": "BCBS", "weekend_mask": 0},
        }), encoding="utf-8")
        settings, notes = cfg.load_settings(path)
        self.assertEqual(settings.application.macro_security, cfg.MACRO_TRUST_CENTER)
        self.assertEqual(settings.application.theme, "Light")
        self.assertEqual(settings.application.workbook, "")
        self.assertEqual(settings.run.regime, "BCBS")
        self.assertEqual(settings.run.weekend_mask, cfg.WEEKEND_DEFAULT)
        self.assertGreaterEqual(len(notes), 4)

    def test_the_theme_is_light_or_dark_and_any_other_value_opens_light(self) -> None:
        path = self.dir / "s.json"
        for saved, expected, noted in (("Dark", "Dark", False), ("Light", "Light", False),
                                       ("Follow Windows", "Light", True), ("dark", "Light", True)):
            path.write_text(json.dumps({"version": cfg.SETTINGS_VERSION, "application": {"theme": saved}}),
                            encoding="utf-8")
            settings, notes = cfg.load_settings(path)
            self.assertEqual(settings.application.theme, expected, saved)
            self.assertEqual(any(note.startswith("theme:") for note in notes), noted, saved)

    def test_a_file_that_is_not_utf8_gives_the_defaults_and_says_so(self) -> None:
        path = self.dir / "s.json"
        path.write_bytes(b'{"version": 1, "application": {"workbook": "\xff\xfe"}}')
        settings, notes = cfg.load_settings(path)
        self.assertEqual(settings, cfg.Settings())
        self.assertIn("UTF-8", notes[0])

    def test_a_broken_file_gives_the_defaults_and_says_so(self) -> None:
        path = self.dir / "s.json"
        path.write_text("{not json", encoding="utf-8")
        settings, notes = cfg.load_settings(path)
        self.assertEqual(settings, cfg.Settings())
        self.assertEqual(len(notes), 1)
        path.write_text(json.dumps({"version": 99}), encoding="utf-8")
        self.assertIn("version", cfg.load_settings(path)[1][0])
        path.write_text("[]", encoding="utf-8")
        self.assertEqual(len(cfg.load_settings(path)[1]), 1)

    def test_the_default_locations_follow_the_platform(self) -> None:
        env = {"APPDATA": "C:/Users/u/AppData/Roaming", "HOME": "/home/u"}
        windows = cfg.settings_path(env, "win32")
        self.assertEqual(windows.name, cfg.SETTINGS_NAME)
        self.assertIn(cfg.APP_FOLDER, windows.parts)
        self.assertIn(cfg.APP_FOLDER, cfg.default_data_dir(env, "win32").parts)

    def test_the_engine_settings_use_the_workbook_codes(self) -> None:
        run = cfg.RunSettings()
        run.as_of = "2026-06-30"
        run.year_convention = "360"
        request = cfg.request_settings(run)
        self.assertEqual(request["AsOfDate"], dt.date(2026, 6, 30))
        self.assertEqual(request["YearConvention"], 360)
        run.year_convention = "ACTUAL"
        self.assertEqual(cfg.request_settings(run)["YearConvention"], "ACTUAL")

    def test_the_workbook_and_the_inputs_are_checked_in_words(self) -> None:
        self.assertIn("No engine workbook", cfg.check_workbook(""))
        self.assertIn(".xlsm", cfg.check_workbook(str(self.dir / "a.xlsx")))
        self.assertIn("not found", cfg.check_workbook(str(self.dir / "a.xlsm")))
        (self.dir / "a.xlsm").write_bytes(b"x")
        self.assertEqual(cfg.check_workbook(str(self.dir / "a.xlsm")), "")
        self.assertIn("No input folder", cfg.find_inputs("")[1])
        self.assertIn("not found", cfg.find_inputs(str(self.dir / "nope"))[1])
        found, why = cfg.find_inputs(str(self.dir))
        self.assertEqual(found, {})
        self.assertIn("netting-sets.csv", why)
        for _kind, name in cfg.INPUT_FILES:
            (self.dir / name).write_text("h\n", encoding="utf-8")
        found, why = cfg.find_inputs(str(self.dir))
        self.assertEqual(why, "")
        self.assertIn("Trades", found)


class BuilderTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)

    def test_no_workbook_means_no_engine_and_a_reason(self) -> None:
        engine, why = engines.build_excel_engine(cfg.Settings())
        self.assertIsNone(engine)
        self.assertIn("workbook", why)

    def test_missing_windows_parts_are_told_in_words(self) -> None:
        settings = cfg.Settings()
        (self.dir / "a.xlsm").write_bytes(b"x")
        settings.application.workbook = str(self.dir / "a.xlsm")
        if sys.platform == "win32":
            self.skipTest("the Windows parts exist here")
        engine, why = engines.build_excel_engine(settings)
        self.assertIsNone(engine)
        self.assertIn("cannot start", why)

    def test_an_unusable_data_folder_is_told_in_words_not_raised(self) -> None:
        class Tools:
            def alive(self, pid: int) -> bool:
                return False

            def is_excel(self, pid: int) -> bool:
                return False

            def kill(self, pid: int) -> None:
                return None

        class Factory:
            def availability(self) -> Any:
                from ksaccr_engine.contract import Availability
                return Availability(True)

        (self.dir / "a.xlsm").write_bytes(b"x")
        blocker = self.dir / "a-file"
        blocker.write_text("not a folder", encoding="utf-8")
        settings = cfg.Settings()
        settings.application.workbook = str(self.dir / "a.xlsm")
        settings.application.data_folder = str(blocker)
        engine, why = engines.build_excel_engine(settings, Factory(), Tools())
        self.assertIsNone(engine)
        self.assertIn("data folder cannot be used", why)
        settings.application.data_folder = str(self.dir / "good")
        engine, why = engines.build_excel_engine(settings, Factory(), Tools())
        self.assertEqual(why, "")
        self.assertIsNotNone(engine)

    def test_the_request_carries_the_inputs_and_the_settings(self) -> None:
        settings = cfg.Settings()
        request, why = engines.build_request(settings)
        self.assertIsNone(request)
        self.assertIn("input folder", why)
        for _kind, name in cfg.INPUT_FILES:
            (self.dir / name).write_text("h\n", encoding="utf-8")
        settings.application.input_folder = str(self.dir)
        request, why = engines.build_request(settings, "run-x")
        self.assertEqual(why, "")
        assert request is not None
        self.assertEqual(request.run_id, "run-x")
        self.assertEqual(request.settings["Regime"], settings.run.regime)
        self.assertIn("NettingSets", request.inputs)


QT: tuple[Any, Any, Any, Any] | None
try:
    _widgets = importlib.import_module("PySide6.QtWidgets")
    _test = importlib.import_module("PySide6.QtTest")
    _shell = importlib.import_module("ksaccr_desktop.shell")
    _pages = importlib.import_module("ksaccr_desktop.settings_pages")
    QT = (_widgets, _test, _shell, _pages)
except (ImportError, OSError):
    QT = None


@unittest.skipIf(QT is None, "PySide6 and its system libraries are not available")
class PagesTest(unittest.TestCase):
    app: Any

    @classmethod
    def setUpClass(cls) -> None:
        assert QT is not None
        cls.app = QT[0].QApplication.instance() or QT[0].QApplication([])

    def setUp(self) -> None:
        assert QT is not None
        self.saved = 0
        self.settings = cfg.Settings()
        self.page = QT[3].SettingsPage(self.settings, ["a note"], self._save)
        self.addCleanup(self.page.close)

    def _save(self) -> None:
        self.saved += 1

    def test_the_tabs_are_the_four_pages_and_the_unbuilt_ones_say_so(self) -> None:
        names = [self.page.tabText(i) for i in range(self.page.count())]
        self.assertEqual(names, ["Run Settings", "Supervisory Parameters", "FX Rates", "Application"])
        for index in (1, 2):
            view = self.page.widget(index)
            self.assertEqual(view.mode, "empty")
            self.assertIn("planned", view.title.text())
            self.assertIn("#950", view.hint.text())

    def test_a_change_updates_the_settings_and_saves(self) -> None:
        run_page = self.page.run_page
        run_page.regime.setCurrentText("BCBS")
        self.assertEqual(self.settings.run.regime, "BCBS")
        self.assertEqual(self.saved, 1)
        app_page = self.page.application_page
        app_page.workbook.setText("C:/x/y.xlsm")
        app_page.workbook.editingFinished.emit()
        self.assertEqual(self.settings.application.workbook, "C:/x/y.xlsm")
        self.assertIn("not found", app_page.workbook_status.text())

    def test_the_session_low_mode_carries_a_warning_in_words(self) -> None:
        app_page = self.page.application_page
        app_page.macro.setCurrentIndex(app_page.macro.findData(cfg.MACRO_SESSION_LOW))
        self.assertEqual(self.settings.application.macro_security, cfg.MACRO_SESSION_LOW)
        self.assertTrue(app_page.macro_note.text().startswith("Warning"))

    def test_the_last_weekend_day_cannot_be_unchecked(self) -> None:
        run_page = self.page.run_page
        for box in run_page.days:
            box.setChecked(False)
        self.assertNotEqual(self.settings.run.weekend_mask, 0)
        self.assertEqual(sum(box.isChecked() for box in run_page.days), 1)
        self.assertIn("at least one", run_page.note.text())

    def test_reset_returns_the_template_values_and_saves(self) -> None:
        self.settings.application.workbook = "C:/x/y.xlsm"
        self.settings.run.regime = "BCBS"
        self.page._reset()
        self.assertEqual(self.settings, cfg.Settings())
        self.assertEqual(self.page.run_page.regime.currentText(), cfg.Settings().run.regime)
        self.assertEqual(self.page.application_page.workbook.text(), "")
        self.assertGreaterEqual(self.saved, 1)

    def test_the_load_notes_are_shown(self) -> None:
        notes = self.page.application_page.notes
        self.assertIn("a note", notes.text())


if __name__ == "__main__":
    unittest.main()
