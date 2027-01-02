"""Tests of the desktop application's tokens, style sheet, demonstration engine and window (#695).

The tokens, the style sheet and the demonstration engine are plain Python and always run. The window tests need
PySide6 and the system libraries Qt loads; where either is missing they are skipped, as the preview's are.
"""
from __future__ import annotations

import importlib
import json
import os
import re
import subprocess
import sys
import threading
import unittest
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))

from ksaccr_app.dashboard import build_dashboard  # noqa: E402
from ksaccr_app.run_service import (  # noqa: E402
    STATE_CANCELLED,
    STATE_DONE,
    STATE_FAILED,
    RunService,
)
from ksaccr_desktop import demo, shots, stylesheet, tokens  # noqa: E402
from ksaccr_engine.contract import STEPS, CancelToken, EngineError, RunRequest  # noqa: E402

SHEET_STYLE = json.loads((ROOT / "docs" / "workbook" / "sheet-style.json").read_text(encoding="utf-8"))


class TokensTest(unittest.TestCase):
    def test_contrast_of_known_pairs(self) -> None:
        self.assertAlmostEqual(tokens.contrast("#000000", "#FFFFFF"), 21.0, places=1)
        self.assertAlmostEqual(tokens.contrast("#FFFFFF", "#FFFFFF"), 1.0, places=2)

    def test_every_theme_keeps_text_at_4_5_to_1(self) -> None:
        for name, theme in tokens.THEMES.items():
            self.assertEqual(tokens.weak_pairs(theme), [], name)

    def test_a_weak_pair_is_found(self) -> None:
        weak = tokens.Tokens(**{**tokens.LIGHT.__dict__, "text": "#CCCCCC"})
        self.assertIn("text", {foreground for foreground, _, _ in tokens.weak_pairs(weak)})

    def test_the_header_colour_and_font_are_the_workbooks(self) -> None:
        self.assertEqual(tokens.LIGHT.header_bg, "#" + SHEET_STYLE["header_fill"])
        self.assertEqual(tokens.LIGHT.font_families[0], SHEET_STYLE["font"])

    def test_every_colour_is_a_six_digit_hex(self) -> None:
        colors = tokens.LIGHT.colors()
        self.assertTrue(colors)
        for name, value in colors.items():
            self.assertRegex(value, r"^#[0-9A-F]{6}$", name)

    def test_the_themes_are_light_and_dark_as_the_settings_offer_them(self) -> None:
        settings = importlib.import_module("ksaccr_app.app_settings")
        self.assertEqual(tuple(tokens.THEMES), ("Light", "Dark"))
        self.assertEqual(settings.THEMES, tuple(tokens.THEMES))
        self.assertEqual(tokens.DEFAULT_THEME, "Light")

    def test_dark_is_black_with_light_text_and_visible_edges(self) -> None:
        dark = tokens.DARK
        self.assertEqual(dark.window_bg, "#000000")
        self.assertNotEqual(dark.card_bg, dark.window_bg)
        self.assertGreater(tokens.luminance(dark.text), 0.7)
        # Cards, tables and fields keep their edges on black: the border reaches 3:1 (WCAG 2.1, 1.4.11).
        for background in (dark.card_bg, dark.window_bg):
            self.assertGreaterEqual(tokens.contrast(dark.border, background), 3.0)
        self.assertEqual(dark.font_families, tokens.LIGHT.font_families)

    def test_no_page_writes_a_colour_of_its_own(self) -> None:
        folder = ROOT / "desktop" / "ksaccr_desktop"
        found = {path.name: re.findall(r"#[0-9A-Fa-f]{6}\b", path.read_text(encoding="utf-8"))
                 for path in folder.glob("*.py") if path.name != "tokens.py"}
        self.assertEqual({name: hits for name, hits in found.items() if hits}, {})

    def test_the_default_theme_exists(self) -> None:
        self.assertIn(tokens.DEFAULT_THEME, tokens.THEMES)


class StylesheetTest(unittest.TestCase):
    def test_every_colour_comes_from_the_tokens(self) -> None:
        for theme in tokens.THEMES.values():
            css = stylesheet.build_stylesheet(theme)
            used = set(re.findall(r"#[0-9A-Fa-f]{6}", css))
            self.assertLessEqual(used, set(theme.colors().values()))

    def test_the_sheet_covers_the_objects_the_window_names(self) -> None:
        css = stylesheet.build_stylesheet(tokens.LIGHT)
        for name in ("nav", "sidebar", "title", "card", "error", "warn", "primary", "kpi", "log"):
            self.assertIn(f"#{name}", css)
        self.assertIn("'Aptos'", css)


class DemoEngineTest(unittest.TestCase):
    def request(self) -> RunRequest:
        return RunRequest("demo-1", {})

    def test_the_same_run_gives_the_same_tables(self) -> None:
        first = demo.DemoEngine().run(self.request(), timeout_s=5)
        second = demo.DemoEngine().run(self.request(), timeout_s=5)
        self.assertEqual(first.tables, second.tables)
        self.assertEqual(first.summary, second.summary)
        self.assertEqual(first.engine.engine, "demo")

    def test_it_reports_every_step_and_honours_cancel(self) -> None:
        seen = []
        demo.DemoEngine().run(self.request(), timeout_s=5, progress=lambda p: seen.append(p.message))
        self.assertEqual(seen, list(STEPS))
        token = CancelToken()
        token.cancel()
        with self.assertRaises(EngineError) as caught:
            demo.DemoEngine().run(self.request(), timeout_s=5, cancel=token)
        self.assertEqual(caught.exception.code, "RUN-CANCELLED")

    def test_a_cancel_during_the_last_step_is_honoured(self) -> None:
        token = CancelToken()

        def cancel_on_last(progress: Any) -> None:
            if progress.step == progress.total:
                token.cancel()

        with self.assertRaises(EngineError) as caught:
            demo.DemoEngine().run(self.request(), timeout_s=5, cancel=token, progress=cancel_on_last)
        self.assertEqual(caught.exception.code, "RUN-CANCELLED")

    def test_it_runs_through_the_service_and_the_dashboard_reads_it(self) -> None:
        handle = RunService(demo.DemoEngine()).start(self.request(), timeout_s=5)
        self.assertTrue(handle.wait(5))
        self.assertEqual(handle.state, STATE_DONE)
        assert handle.result is not None
        board = build_dashboard(handle.result)
        self.assertEqual(len(board.netting_sets), 4)
        self.assertEqual(board.missing_columns, [])
        self.assertEqual(board.totals[0].label, "TOTAL CRR")
        incomplete = [n for n in board.netting_sets if n.status == "INCOMPLETE"][0]
        self.assertIsNone(incomplete.figures.ead)
        self.assertGreaterEqual(handle.record.duration_s or 0.0, 0.0)

    def test_the_demo_is_not_a_calculation_and_says_so(self) -> None:
        source = (ROOT / "desktop" / "ksaccr_desktop" / "demo.py").read_text(encoding="utf-8")
        self.assertIn("not an SA-CCR calculation", source)

    def test_importing_the_package_needs_neither_qt_nor_excel(self) -> None:
        code = ("import sys; sys.path.insert(0, 'desktop'); import ksaccr_desktop, ksaccr_desktop.tokens, "
                "ksaccr_desktop.stylesheet, ksaccr_desktop.demo; "
                "bad = [m for m in sys.modules if m.split('.')[0] in ('PySide6', 'win32com', 'pythoncom') "
                "or m.endswith('excel_com')]; print(bad)")
        out = subprocess.run([sys.executable, "-I", "-c", code], cwd=ROOT, capture_output=True, text=True,
                             check=True).stdout.strip()
        self.assertEqual(out, "[]")


class ScreenshotScaleTest(unittest.TestCase):
    def test_a_scale_is_read_as_a_number_or_a_percentage(self) -> None:
        self.assertEqual(shots.parse_scale("1"), 1.0)
        self.assertEqual(shots.parse_scale("1.5"), 1.5)
        self.assertEqual(shots.parse_scale("200%"), 2.0)
        self.assertEqual(shots.parse_scale(" 125% "), 1.25)

    def test_a_scale_outside_1_to_4_or_not_a_number_is_refused(self) -> None:
        for text in ("0.5", "5", "-1", "abc", "", "%"):
            with self.assertRaises(ValueError, msg=text):
                shots.parse_scale(text)

    def test_the_file_name_carries_the_scale_only_when_it_is_not_1(self) -> None:
        self.assertEqual(shots.shot_name(1, "Dashboard"), "01-dashboard.png")
        self.assertEqual(shots.shot_name(4, "Netting Sets", 1.5), "04-netting-sets@1.5x.png")
        self.assertEqual(shots.shot_name(8, "Settings", 2.0), "08-settings@2x.png")

    def test_a_bad_scale_stops_the_start_with_exit_code_2(self) -> None:
        code = ("import sys; sys.path.insert(0, 'desktop'); from ksaccr_desktop.__main__ import main; "
                "print(main(['--demo', '--scale', '9']))")
        out = subprocess.run([sys.executable, "-I", "-c", code], cwd=ROOT, capture_output=True, text=True,
                             check=True).stdout
        self.assertTrue(out.rstrip().endswith("2"), out)


def _qt() -> tuple[Any, Any, Any] | None:
    """(QtWidgets, QtTest, shell) when Qt can start here, else None."""
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    try:
        widgets = importlib.import_module("PySide6.QtWidgets")
        qtest = importlib.import_module("PySide6.QtTest")
        shell = importlib.import_module("ksaccr_desktop.shell")
    except ImportError:
        return None
    return widgets, qtest, shell


QT = _qt()
# The default data folder of a window built without one: a folder of the tests, never the user's own, since a
# live window creates its portfolio file there (#865).
_DATA_HOME: Any = None


def setUpModule() -> None:
    import tempfile

    global _DATA_HOME
    _DATA_HOME = tempfile.TemporaryDirectory()
    for name in ("XDG_DATA_HOME", "LOCALAPPDATA"):
        os.environ[name] = _DATA_HOME.name


def tearDownModule() -> None:
    if _DATA_HOME is not None:
        _DATA_HOME.cleanup()


def stored(path: Path) -> dict[str, list[dict[str, str]]]:
    """The records a portfolio file holds, read through a connection of its own."""
    from ksaccr_app import portfolio_store as ps

    with ps.PortfolioStore.open(path) as store:
        return store.load()


@unittest.skipIf(QT is None, "PySide6 or its system libraries are not available")
class WindowTest(unittest.TestCase):
    app: Any = None

    @classmethod
    def setUpClass(cls) -> None:
        assert QT is not None
        widgets, _, _ = QT
        cls.app = widgets.QApplication.instance() or widgets.QApplication([])
        cls.app.setStyleSheet(stylesheet.build_stylesheet(tokens.LIGHT))

    def window(self, engine: Any, demo_mode: bool = True) -> Any:
        assert QT is not None
        window = QT[2].MainWindow(engine, demo=demo_mode)
        self.addCleanup(window.close)
        window.show()
        self.app.processEvents()
        return window

    def finish(self, window: Any) -> None:
        self.assertIsNotNone(window.handle)
        self.assertTrue(window.handle.wait(10))
        for _ in range(5):
            self.app.processEvents()

    def test_it_starts_and_shuts_down_with_its_sections(self) -> None:
        window = self.window(demo.DemoEngine())
        sections = ["Dashboard", "Counterparties", "Trades", "Netting Sets", "Calculation", "Results",
                    "Report views", "History", "Limits", "Reconciliation", "COREP", "Basel vs CRR", "Reports", "Settings"]
        self.assertEqual([window.nav.item(i).text() for i in range(window.nav.count())], sections)
        self.assertEqual(window.stack.count(), len(sections))
        self.assertEqual(window.views["Dashboard"].mode, "empty")
        self.assertTrue(window.close())

    def shoot(self, display: float, *scale: str) -> tuple[list[str], str, tuple[int, int]]:
        """The files, the printed lines and the size of the first picture of a 900x600 run on a display set to
        ``display`` (the offscreen screen reports 96 x display dots per inch, as Windows does at that setting)."""
        import json
        import tempfile

        with tempfile.TemporaryDirectory() as folder:
            config = Path(folder) / "screen.json"
            config.write_text(json.dumps({"screens": [{"name": "S", "x": 0, "y": 0, "width": 1920, "height": 1080,
                                                       "logicalDpi": 96 * display, "logicalBaseDpi": 96}]}))
            shots_folder = Path(folder) / "shots"
            code = (f"import os, sys; os.environ['QT_QPA_PLATFORM'] = 'offscreen:configfile={config.as_posix()}'; "
                    "sys.path.insert(0, 'desktop'); from ksaccr_desktop.__main__ import main; "
                    f"print(main(['--demo', '--size', '900x600', *{list(scale)!r}, "
                    f"'--screenshots', {str(shots_folder)!r}]))")
            env = {key: value for key, value in os.environ.items() if not key.startswith("QT_")}
            out = subprocess.run([sys.executable, "-I", "-c", code], cwd=ROOT, capture_output=True, text=True,
                                 check=True, env=env).stdout.strip()
            names = sorted(path.name for path in shots_folder.iterdir())
            header = (shots_folder / names[0]).read_bytes()[16:24]
            return names, out, (int.from_bytes(header[:4], "big"), int.from_bytes(header[4:], "big"))

    def test_screenshots_at_a_scale_save_one_picture_per_page_named_with_it(self) -> None:
        assert QT is not None
        names, out, size = self.shoot(1.0, "--scale", "1.5")
        self.assertEqual(out.splitlines()[-1], "0")
        self.assertEqual(len(names), len(QT[2].SECTIONS))
        self.assertEqual(names[0], "01-dashboard@1.5x.png")
        self.assertEqual(names[-1], f"{len(QT[2].SECTIONS):02d}-settings@1.5x.png")
        self.assertEqual(size, (1350, 900))

    def test_the_scale_replaces_the_one_the_display_is_set_to(self) -> None:
        # Qt's own factor would multiply the display's: 1.5 on a screen at 150 % would give 2.25 (#997).
        self.assertEqual(self.shoot(1.5, "--scale", "1.5")[::2], (self.shoot(1.0, "--scale", "1.5")[0], (1350, 900)))
        names, out, size = self.shoot(1.5, "--scale", "1")
        self.assertEqual((names[0], size), ("01-dashboard.png", (900, 600)))

    def test_without_a_scale_the_files_are_named_after_the_one_of_the_display(self) -> None:
        names, out, size = self.shoot(1.5)
        self.assertEqual((names[0], size, out), ("01-dashboard@1.5x.png", (1350, 900), "0"))

    def test_demo_mode_needs_no_workbook_and_no_excel(self) -> None:
        # A fresh interpreter: other tests of this suite import the Excel adapter, which would hide the check.
        code = ("import os, sys; os.environ['QT_QPA_PLATFORM'] = 'offscreen'; sys.path.insert(0, 'desktop'); "
                "from PySide6.QtWidgets import QApplication; from ksaccr_desktop import demo, shell; "
                "app = QApplication([]); w = shell.MainWindow(demo.DemoEngine(), demo=True); w.show(); "
                "w.start_run(); assert w.handle.wait(10); app.processEvents(); app.processEvents(); "
                "print(w.handle.state, [m for m in sys.modules if m.endswith('excel_com') "
                "or m.split('.')[0] in ('win32com', 'pythoncom')])")
        out = subprocess.run([sys.executable, "-I", "-c", code], cwd=ROOT, capture_output=True, text=True,
                             check=True).stdout.strip()
        self.assertEqual(out, "DONE []")

    def test_a_demo_run_fills_the_dashboard(self) -> None:
        window = self.window(demo.DemoEngine())
        window.start_run()
        self.finish(window)
        self.assertEqual(window.views["Dashboard"].mode, "content")
        self.assertEqual(window.handle.state, STATE_DONE)
        self.assertEqual(len(window.board.netting_sets), 4)
        self.assertEqual(window.steps.count(), len(STEPS))
        self.assertTrue(window.run_state.text().startswith("Done"))
        self.assertTrue(window.run_button.isEnabled())
        self.assertIn("run", window.statusBar().currentMessage())

    def test_the_dashboard_shows_the_breakdowns_and_results_the_parameters(self) -> None:
        assert QT is not None
        widgets = QT[0]
        window = self.window(demo.DemoEngine())
        window.start_run()
        self.finish(window)
        page = window.views["Dashboard"]
        tables = {view.accessibleName(): view.model() for view in page.findChildren(widgets.QTableView)}
        add_ons = tables["Add-on by asset class and regime"]
        self.assertEqual([add_ons.item(i, 1).text() for i in range(add_ons.rowCount())],
                         ["IR", "FX", "CR", "EQ", "CO"])
        self.assertEqual(add_ons.item(0, 2).text(), "2,400,000.00")
        statuses = tables["Netting sets by status"]
        self.assertEqual([(statuses.item(i, 0).text(), statuses.item(i, 1).text())
                          for i in range(statuses.rowCount())], [("VALID", "3"), ("INCOMPLETE", "1")])
        record_tab = window.results_page.tabs.widget(window.results_page.tabs.count() - 1)
        names = {view.accessibleName(): view.model() for view in record_tab.findChildren(widgets.QTableView)}
        parameters = names["Parameters of the run"]
        self.assertEqual([parameters.item(i, 0).text() for i in range(parameters.rowCount())],
                         ["AsOfDate", "ReportingCcy", "Alpha"])
        self.assertEqual(parameters.item(0, 1).text(), "2026-09-30")

    def test_without_a_workbook_the_run_says_why_in_words(self) -> None:
        window = self.window(None, demo_mode=False)
        self.assertIn("Settings", window.views["Dashboard"].hint.text())
        window.start_run()
        self.assertIsNone(window.handle)
        self.assertEqual(window.run_state.text(), "Cannot start")
        self.assertTrue(window.problem.text().startswith("Error:"))
        self.assertTrue(window.run_button.isEnabled())

    def test_a_live_run_reads_the_portfolio_file_and_is_kept_in_it(self) -> None:
        import tempfile

        from ksaccr_app import app_settings as cfg

        assert QT is not None
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        folder = Path(tmp.name)
        settings = cfg.Settings()
        settings.application.data_folder = tmp.name
        settings.application.portfolio_file = str(folder / "book.sqlite")
        saved = folder / "settings.json"
        window = QT[2].MainWindow(None, demo=False, settings=settings, settings_file=saved,
                                  engine_factory=lambda _s: (demo.DemoEngine(), ""))
        self.addCleanup(window.close)
        window.show()
        # An empty portfolio is not run: the reason is told in words.
        window.start_run()
        self.assertIsNone(window.handle)
        self.assertIn("no trades", window.problem.text())
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        window.start_run()
        self.finish(window)
        self.assertEqual(window.handle.state, STATE_DONE)
        self.assertEqual(window.views["Dashboard"].mode, "content")
        # The run read the portfolio written as the contract's files, and the file keeps the run.
        written = sorted(path.name for path in (folder / "run-inputs").iterdir())
        self.assertEqual(written, ["counterparties.csv", "netting-sets.csv", "trades.csv"])
        runs = window.store.runs()
        self.assertEqual([(r["run_id"], r["state"]) for r in runs], [(window.handle.record.run_id, STATE_DONE)])
        self.assertEqual(runs[0]["fingerprint"], window.handle.record.fingerprint)
        window.save_settings()
        self.assertEqual(json.loads(saved.read_text(encoding="utf-8"))["application"]["portfolio_file"],
                         str(folder / "book.sqlite"))

    def test_a_run_is_kept_in_the_portfolio_file_it_started_on(self) -> None:
        import tempfile

        from ksaccr_app import app_settings as cfg
        from ksaccr_app import portfolio_store as ps

        assert QT is not None
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        folder = Path(tmp.name)
        settings = cfg.Settings()
        settings.application.data_folder = tmp.name
        settings.application.portfolio_file = str(folder / "book.sqlite")
        window = QT[2].MainWindow(None, demo=False, settings=settings, settings_file=folder / "settings.json",
                                  engine_factory=lambda _s: (demo.DemoEngine(), ""))
        self.addCleanup(window.close)
        window.show()
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        window.start_run()
        # Another portfolio file is chosen while the run is going: the run still belongs to the first one.
        window.input_file.setText(str(folder / "other.sqlite"))
        window._portfolio_file_changed()
        self.finish(window)
        self.assertEqual(window.handle.state, STATE_DONE)
        self.assertEqual(window.store.path, folder / "other.sqlite")
        self.assertEqual(window.store.runs(), [])
        self.assertEqual(window.unkept, {})
        with ps.PortfolioStore.open(folder / "book.sqlite") as first:
            self.assertEqual([r["run_id"] for r in first.runs()], [window.handle.record.run_id])

    def test_a_run_ending_as_the_window_closes_is_kept(self) -> None:
        import tempfile

        from ksaccr_app import app_settings as cfg
        from ksaccr_app import portfolio_store as ps

        assert QT is not None
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        folder = Path(tmp.name)
        settings = cfg.Settings()
        settings.application.data_folder = tmp.name
        settings.application.portfolio_file = str(folder / "book.sqlite")
        window = QT[2].MainWindow(None, demo=False, settings=settings, settings_file=folder / "settings.json",
                                  engine_factory=lambda _s: (demo.DemoEngine(), ""))
        window.show()
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        window.start_run()
        # The window closes before the event loop tells it the run ended.
        window.close()
        self.assertNotEqual(window.handle.state, "RUNNING")
        with ps.PortfolioStore.open(folder / "book.sqlite") as store:
            self.assertEqual([(r["run_id"], r["state"]) for r in store.runs()],
                             [(window.handle.record.run_id, window.handle.state)])

    def test_a_missing_engine_is_told_in_words_not_raised(self) -> None:
        assert QT is not None
        window = QT[2].MainWindow(None, demo=False, engine_factory=lambda _s: (None, "No Excel here."))
        self.addCleanup(window.close)
        window.start_run()
        self.assertIsNone(window.handle)
        self.assertIn("No Excel here.", window.problem.text())

    def test_the_amount_units_scale_the_display_only(self) -> None:
        assert QT is not None
        shell = importlib.import_module("ksaccr_desktop.widgets")
        self.assertEqual(shell.amount(1_234_567.0), "1,234,567.00")
        self.assertEqual(shell.amount(1_234_567.0, "Thousands"), "1,234.57")
        self.assertEqual(shell.amount(1_234_567.0, "Millions"), "1.23")
        self.assertEqual(shell.amount(None, "Millions"), "n/a")
        window = self.window(demo.DemoEngine())
        window.start_run()
        self.finish(window)
        before = window.board.totals[0].figures.ead
        window.settings.application.amount_units = "Thousands"
        window.save_settings()
        self.assertEqual(window.board.totals[0].figures.ead, before)
        self.assertEqual(window.views["Dashboard"].mode, "content")
        self.assertEqual(window._shown[2], "Thousands")

    def test_a_theme_chosen_on_the_application_page_applies_at_once_and_is_saved(self) -> None:
        import tempfile

        theme = importlib.import_module("ksaccr_desktop.theme")
        gui = importlib.import_module("PySide6.QtGui")
        cfg = importlib.import_module("ksaccr_app.app_settings")
        with tempfile.TemporaryDirectory() as folder:
            saved = Path(folder) / "settings.json"
            assert QT is not None
            window = QT[2].MainWindow(demo.DemoEngine(), demo=True, settings=cfg.Settings(), settings_file=saved)
            self.addCleanup(lambda: theme.apply_theme(self.app, tokens.LIGHT))
            self.addCleanup(window.close)
            window.show()
            page = window.settings_page.application_page
            page.theme.setCurrentText("Dark")
            self.app.processEvents()
            self.assertEqual(window.tokens.name, "Dark")
            self.assertIn(f"background: {tokens.DARK.window_bg}", self.app.styleSheet())
            window_colour = self.app.palette().color(gui.QPalette.ColorRole.Window).name().upper()
            self.assertEqual(window_colour, tokens.DARK.window_bg)
            self.assertEqual(cfg.load_settings(saved)[0].application.theme, "Dark")
            page.theme.setCurrentText("Light")
            self.app.processEvents()
            self.assertEqual(window.tokens.name, "Light")
            self.assertEqual(self.app.styleSheet(), stylesheet.build_stylesheet(tokens.LIGHT))
            self.assertEqual(self.app.palette(), self.app.style().standardPalette())
            self.assertEqual(cfg.load_settings(saved)[0].application.theme, "Light")

    def test_a_saved_dark_theme_opens_dark_after_a_restart(self) -> None:
        import tempfile

        with tempfile.TemporaryDirectory() as folder:
            saved = Path(folder) / "settings.json"
            saved.write_text(json.dumps({"version": 1, "application": {"theme": "Dark"}}), encoding="utf-8")
            shots = Path(folder) / "shots"
            code = ("import os, sys; os.environ['QT_QPA_PLATFORM'] = 'offscreen'; sys.path.insert(0, 'desktop'); "
                    "from ksaccr_desktop.__main__ import main; "
                    f"print(main(['--demo', '--size', '900x600', '--settings', {str(saved)!r}, "
                    f"'--screenshots', {str(shots)!r}]))")
            out = subprocess.run([sys.executable, "-I", "-c", code], cwd=ROOT, capture_output=True, text=True,
                                 check=True).stdout.strip()
            self.assertEqual(out.splitlines()[-1], "0")
            gui = importlib.import_module("PySide6.QtGui")
            picture = gui.QImage(str(shots / "01-dashboard.png"))
            # The bottom right corner of the page, below the tables, is the window background.
            corner = picture.pixelColor(picture.width() - 4, picture.height() - 40).name().upper()
            self.assertEqual(corner, tokens.DARK.window_bg)

    def test_results_show_the_breakdown_of_the_selected_netting_set(self) -> None:
        window = self.window(demo.DemoEngine())
        self.assertEqual(window.views["Results"].mode, "empty")
        window.start_run()
        self.finish(window)
        self.assertEqual(window.views["Results"].mode, "content")
        page = window.results_page
        self.assertEqual([page.tabs.tabText(i) for i in range(page.tabs.count())],
                         ["Netting sets", "Checks", "Run record"])
        self.assertIn("Demo mode", page.notes.text())
        self.assertEqual(page.netting_sets.model().rowCount(), 4)
        page.select_netting_set("NS-DEMO-1")
        counts = {name: view.model().rowCount() for name, view in page.breakdown.items()}
        self.assertEqual(counts, {"hedging_sets": 2, "buckets": 1, "trades": 2})
        # Selecting a row of the table fills the same breakdown.
        page.netting_sets.selectRow(0)
        self.app.processEvents()
        self.assertEqual(page.breakdown_tabs.count(), 3)

    def test_the_run_record_names_engine_settings_and_times(self) -> None:
        window = self.window(demo.DemoEngine())
        window.start_run()
        self.finish(window)
        pairs = dict(importlib.import_module("ksaccr_desktop.results_pages").record_pairs(window.handle.record))
        self.assertEqual(pairs["Engine"], demo.DEMO_NAME)
        self.assertEqual(pairs["Engine version"], demo.DEMO_VERSION)
        self.assertIn("Setting: Regime", pairs)
        self.assertTrue(pairs["Started"])

    def test_reports_save_and_open_a_run_again(self) -> None:
        import tempfile

        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        folder = Path(tmp.name)
        window = self.window(demo.DemoEngine())
        reports = window.reports_page
        self.assertFalse(reports.save_json_button.isEnabled())
        self.assertTrue(reports.open_button.isEnabled())
        window.start_run()
        self.finish(window)
        self.assertTrue(reports.save_json_button.isEnabled())
        self.assertTrue(reports.save_json(folder / "run.json"))
        self.assertTrue(reports.save_report(folder / "run.html"))
        self.assertIn("NS-DEMO-1", (folder / "run.html").read_text(encoding="utf-8"))
        # A window without an engine shows the saved run as it was saved.
        other = self.window(None, demo_mode=False)
        self.assertTrue(other.reports_page.open_file(folder / "run.json"))
        self.app.processEvents()
        self.assertEqual(other.views["Dashboard"].mode, "content")
        self.assertEqual(other.views["Results"].mode, "content")
        self.assertEqual(other.board, window.board)
        self.assertIn("Opened from", other.results_page.notes.text())
        self.assertIn("Demo mode", other.results_page.notes.text())

    def test_changing_the_units_keeps_an_opened_unfinished_run_on_screen(self) -> None:
        import tempfile

        from ksaccr_app import run_export

        class Failing(demo.DemoEngine):
            def run(self, request: RunRequest, **_: Any) -> Any:
                raise EngineError("INPUT-REJECTED", "Rejected.", "detail")

        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        failed = self.window(Failing())
        failed.start_run()
        self.finish(failed)
        path = run_export.export_json(failed.handle.record, None, Path(tmp.name) / "failed.json")
        window = self.window(demo.DemoEngine())
        window.start_run()
        self.finish(window)
        self.assertTrue(window.reports_page.open_file(path))
        self.assertEqual(window.results_page.record.state, failed.handle.record.state)
        window.settings.application.amount_units = "Millions"
        window.save_settings()
        self.assertEqual(window.results_page.record.state, failed.handle.record.state)
        self.assertIsNone(window.reports_page.result)

    def test_reports_tell_a_bad_file_or_folder_in_words(self) -> None:
        import tempfile

        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        folder = Path(tmp.name)
        (folder / "other.json").write_text("{}", encoding="utf-8")
        window = self.window(demo.DemoEngine())
        self.assertFalse(window.reports_page.open_file(folder / "other.json"))
        self.assertTrue(window.reports_page.outcome.text().startswith("Error:"))
        self.assertFalse(window.reports_page.open_file(folder / "missing.json"))
        self.assertEqual(window.views["Dashboard"].mode, "empty")
        window.start_run()
        self.finish(window)
        (folder / "a-file").write_text("x", encoding="utf-8")
        self.assertFalse(window.reports_page.save_json(folder / "a-file" / "run.json"))
        self.assertTrue(window.reports_page.outcome.text().startswith("Error:"))

    def test_a_failed_run_shows_an_error_in_words(self) -> None:
        class Failing(demo.DemoEngine):
            def run(self, request: RunRequest, **_: Any) -> Any:
                raise EngineError("ENGINE-UNAVAILABLE", "No Excel here.", "detail text")

        window = self.window(Failing())
        window.start_run()
        self.finish(window)
        self.assertEqual(window.handle.state, STATE_FAILED)
        self.assertEqual(window.views["Dashboard"].mode, "error")
        self.assertTrue(window.views["Dashboard"].problem.text().startswith("Error:"))
        self.assertIn("ENGINE-UNAVAILABLE", window.problem.text())
        self.assertTrue(window.run_button.isEnabled())
        self.assertEqual(window.views["Results"].mode, "content")
        self.assertEqual(window.results_page.tabs.count(), 1)
        self.assertTrue(window.reports_page.save_json_button.isEnabled())

    def test_cancel_stops_a_slow_run(self) -> None:
        window = self.window(demo.DemoEngine(step_delay_s=0.3))
        window.start_run()
        self.assertTrue(window.cancel_button.isEnabled())
        threading.Timer(0.5, window.handle.cancel).start()
        self.finish(window)
        self.assertEqual(window.handle.state, STATE_CANCELLED)
        self.assertEqual(window.run_state.text(), "Cancelled")

    def test_every_page_is_built_and_says_what_it_depends_on(self) -> None:
        assert QT is not None
        window = self.window(demo.DemoEngine())
        self.assertEqual(list(window.views), [name for name, _ in QT[2].SECTIONS])
        for name in ("Counterparties", "Trades", "Netting Sets", "Settings", "Reports", "Calculation"):
            self.assertEqual(window.views[name].mode, "content", name)

    def test_the_status_bar_says_the_preview_is_not_completed_and_not_continued(self) -> None:
        assert QT is not None
        window = self.window(demo.DemoEngine())
        self.assertIn("not completed", QT[2].STATUS)
        self.assertIn("not continued after 1.3.7", QT[2].STATUS)
        notes = [child.text() for child in window.statusBar().children() if hasattr(child, "text")]
        self.assertEqual(notes, [QT[2].STATUS])

    # -- the input pages (#697) ----------------------------------------------------------------------
    def live_window(self, folder: Path) -> Any:
        """A live window whose data folder is ``folder`` and whose portfolio file is ``folder/portfolio.sqlite``."""
        from ksaccr_app import app_settings as cfg

        assert QT is not None
        settings = cfg.Settings()
        settings.application.data_folder = str(folder)
        settings.application.portfolio_file = str(folder / "portfolio.sqlite")
        window = QT[2].MainWindow(None, demo=False, settings=settings)
        self.addCleanup(window.close)
        window.show()
        self.app.processEvents()
        return window

    def tmp(self) -> Path:
        import tempfile

        holder = tempfile.TemporaryDirectory()
        self.addCleanup(holder.cleanup)
        return Path(holder.name)

    def test_demo_mode_shows_a_synthetic_portfolio_it_never_saves(self) -> None:
        window = self.window(demo.DemoEngine())
        counts = {kind: page.model.rowCount() for kind, page in window.input_pages.items()}
        self.assertEqual(counts, {"Counterparties": 2, "NettingSets": 2, "Trades": 6})
        page = window.input_pages["Trades"]
        self.assertIn("Demo mode", page.banner.text())
        self.assertTrue(page.new_button.isEnabled())

    def test_a_record_is_entered_checked_and_saved_to_the_portfolio_file(self) -> None:
        folder = self.tmp()
        window = self.live_window(folder)
        page = window.input_pages["Counterparties"]
        dialog = page.dialog(None)
        dialog.set_value("counterparty_id", "CP-1")
        dialog.set_value("counterparty_name", "Synthetic Bank One")
        dialog.set_value("report_category", "BANK")
        self.assertTrue(dialog.save())
        page._stored(dialog)
        self.assertEqual(page.model.rowCount(), 1)
        rows = stored(folder / "portfolio.sqlite")["Counterparties"]
        self.assertEqual([(r["counterparty_id"], r["counterparty_name"], r["report_category"]) for r in rows],
                         [("CP-1", "Synthetic Bank One", "BANK")])
        self.assertIn("Saved CP-1", page.status.text())

    def test_a_refused_record_stays_in_its_form_with_codes_and_is_not_saved(self) -> None:
        folder = self.tmp()
        window = self.live_window(folder)
        dialog = window.input_pages["Trades"].dialog(None)
        dialog.set_value("trade_id", "T-1")
        dialog.set_value("netting_set_id", "NS-NONE")
        dialog.set_value("asset_class", "IR")
        dialog.set_value("risk_factor", "EUR")
        dialog.set_value("direction", "Long")
        dialog.set_value("market_value_amount", "1e5")
        self.assertFalse(dialog.save())
        self.assertTrue(dialog.findings.text().startswith("Not saved."))
        self.assertIn("CSV-REQUIRED", dialog.findings.text())
        self.assertIn("Notional", dialog.findings.text())
        self.assertIn("CSV-NETTING-SET-UNKNOWN", dialog.findings.text())
        self.assertTrue(dialog.fields["notional_amount"].property("invalid"))
        self.assertFalse(dialog.fields["trade_id"].property("invalid"))
        self.assertEqual(window.portfolio.rows["Trades"], [])
        self.assertEqual(stored(folder / "portfolio.sqlite")["Trades"], [])

    def test_import_export_filter_and_delete_keep_the_contract(self) -> None:
        folder, out = self.tmp(), self.tmp()
        window = self.live_window(folder)
        valid = ROOT / "tests" / "csv" / "valid"
        self.assertTrue(window.import_folder(valid, confirm=False))
        trades = window.input_pages["Trades"]
        self.assertEqual(trades.model.rowCount(), len(window.portfolio.rows["Trades"]))
        self.assertIn("Imported", trades.status.text())
        self.assertEqual(stored(folder / "portfolio.sqlite")["Trades"], window.portfolio.rows["Trades"])
        # The filter keeps the records holding its text, and the count says so.
        key = window.portfolio.rows["Trades"][0]["trade_id"]
        trades.filter.setText(key)
        self.assertLess(trades.proxy.rowCount(), trades.model.rowCount())
        self.assertIn("shown", trades.count.text())
        # A netting set a trade refers to is kept, and the page says why.
        netting = window.input_pages["NettingSets"]
        used = window.portfolio.rows["Trades"][0]["netting_set_id"]
        netting.select_key(used)
        self.assertFalse(netting.delete_selected(confirm=False))
        self.assertIn("is kept", netting.status.text())
        # Export writes files the contract reads back as they are.
        self.assertTrue(window.export_folder(out))
        from ksaccr_app import portfolio as pf

        again, problems = pf.Portfolio.from_folder(out)
        assert again is not None, problems
        self.assertEqual(again.rows, window.portfolio.rows)
        self.assertEqual(window.check_portfolio(), [])
        self.assertIn("keeps the CSV contract", trades.status.text())

    def test_a_reset_of_the_settings_reads_the_default_portfolio_again(self) -> None:
        folder = self.tmp()
        window = self.live_window(folder)
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        self.assertEqual(window.portfolio.counts()["Trades"], 6)
        window.settings.application.portfolio_file = ""
        window.settings.application.data_folder = str(self.tmp())
        window.save_settings()
        self.assertEqual(window.portfolio.counts()["Trades"], 0)
        self.assertEqual(window.input_pages["Trades"].model.rowCount(), 0)

    def test_a_new_data_folder_moves_the_default_portfolio_before_any_save(self) -> None:
        from ksaccr_app import app_settings as cfg

        assert QT is not None
        first, second = self.tmp(), self.tmp()
        settings = cfg.Settings()
        settings.application.data_folder = str(first)
        window = QT[2].MainWindow(None, demo=False, settings=settings)
        self.addCleanup(window.close)
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        self.assertEqual(len(stored(first / "portfolio.sqlite")["Trades"]), 6)
        # The data folder changes while the portfolio file is left at its default: the portfolio follows it.
        window.settings.application.data_folder = str(second)
        window.save_settings()
        self.assertEqual(window.portfolio.counts()["Trades"], 0)
        page = window.input_pages["Counterparties"]
        dialog = page.dialog(None)
        dialog.set_value("counterparty_id", "CP-9")
        dialog.set_value("counterparty_name", "Synthetic Bank Nine")
        dialog.set_value("report_category", "BANK")
        self.assertTrue(dialog.save())
        page._stored(dialog)
        moved = stored(second / "portfolio.sqlite")
        self.assertEqual([r["counterparty_id"] for r in moved["Counterparties"]], ["CP-9"])
        self.assertEqual(moved["Trades"], [])
        self.assertNotIn("CP-9", [r["counterparty_id"] for r in stored(first / "portfolio.sqlite")["Counterparties"]])
        # A data folder changed without saving the settings is followed before a run reads it.
        window.settings.application.data_folder = str(first)
        window._prepare_live_run()
        self.assertEqual(window.portfolio_file, first / "portfolio.sqlite")
        self.assertEqual(window.portfolio.counts()["Trades"], 6)

    def test_a_failed_autosave_is_told_and_undone_not_reported_as_saved(self) -> None:
        import sqlite3
        from unittest import mock

        from ksaccr_app import portfolio_store as ps

        folder = self.tmp()
        window = self.live_window(folder)
        page = window.input_pages["Counterparties"]
        dialog = page.dialog(None)
        dialog.set_value("counterparty_id", "CP-1")
        dialog.set_value("counterparty_name", "Synthetic Bank One")
        dialog.set_value("report_category", "BANK")
        self.assertTrue(dialog.save())
        failure = sqlite3.OperationalError("disk I/O error")
        with mock.patch.object(ps.PortfolioStore, "save", side_effect=failure):
            page._stored(dialog)
        self.assertNotIn("Saved", page.status.text())
        self.assertIn("not saved (disk I/O error)", page.status.text())
        self.assertEqual(window.portfolio.counts()["Counterparties"], 0)
        self.assertEqual(page.model.rowCount(), 0)
        # A delete and an import that cannot be saved are refused the same way.
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        trades = window.input_pages["Trades"]
        trades.select_key(window.portfolio.rows["Trades"][0]["trade_id"])
        with mock.patch.object(ps.PortfolioStore, "save", side_effect=failure), \
                mock.patch.object(ps.PortfolioStore, "replace", side_effect=failure):
            self.assertFalse(trades.delete_selected(confirm=False))
            self.assertFalse(window.import_folder(ROOT / "tests" / "csv" / "valid", confirm=False))
        self.assertIn("was not imported (disk I/O error); nothing changed", trades.status.text())
        self.assertEqual(window.portfolio.counts()["Trades"], 6)
        self.assertEqual(len(stored(folder / "portfolio.sqlite")["Trades"]), 6)

    def test_the_database_refusal_of_a_change_is_told_and_undone(self) -> None:
        from unittest import mock

        from ksaccr_app import portfolio_store as ps

        folder = self.tmp()
        window = self.live_window(folder)
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        refusal = ps.StoreError(ps.STORE_CONSTRAINT, "Trades record 7 ('T-X'): refused")
        page = window.input_pages["Trades"]
        page.select_key(window.portfolio.rows["Trades"][0]["trade_id"])
        with mock.patch.object(ps.PortfolioStore, "save", side_effect=refusal):
            self.assertFalse(page.delete_selected(confirm=False))
        self.assertIn("refused", page.status.text())
        self.assertEqual(window.portfolio.counts()["Trades"], 6)

    def test_a_copy_of_the_portfolio_file_holds_its_records(self) -> None:
        folder, out = self.tmp(), self.tmp()
        window = self.live_window(folder)
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        self.assertTrue(window.backup_portfolio(out / "copy.sqlite"))
        self.assertIn("Copied the portfolio file", window.input_pages["Trades"].status.text())
        self.assertEqual(stored(out / "copy.sqlite"), stored(folder / "portfolio.sqlite"))
        self.assertFalse(window.backup_portfolio(folder / "portfolio.sqlite"))

    def test_the_csv_folder_of_an_earlier_version_is_read_once_into_a_new_file(self) -> None:
        import shutil

        folder = self.tmp()
        (folder / "portfolio").mkdir()
        for name in ("netting-sets.csv", "trades.csv"):
            shutil.copy(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures" / name, folder / "portfolio" / name)
        # Without their counterparties, the netting sets name counterparties that are not there: refused.
        window = self.live_window(folder)
        self.assertEqual(window.portfolio.counts()["Trades"], 0)
        self.assertIn("was not read into", window.input_pages["Trades"].banner.text())
        self.assertIn("NS-COUNTERPARTY-UNKNOWN", window.input_pages["Trades"].banner.text())
        self.assertTrue((folder / "portfolio" / "trades.csv").is_file())
        # A folder the database accepts is read into the new file, and the folder is left as it was.
        other = self.tmp()
        valid = ROOT / "tests" / "csv" / "valid"
        (other / "portfolio").mkdir()
        for name in ("netting-sets.csv", "trades.csv", "counterparties.csv"):
            if (valid / name).is_file():
                shutil.copy(valid / name, other / "portfolio" / name)
        again = self.live_window(other)
        self.assertGreater(again.portfolio.counts()["Trades"], 0)
        self.assertIn("was read into", again.input_pages["Trades"].banner.text())
        self.assertEqual(stored(other / "portfolio.sqlite")["Trades"], again.portfolio.rows["Trades"])
        before = (other / "portfolio" / "trades.csv").read_bytes()
        reopened = self.live_window(other)
        self.assertNotIn("was read into", reopened.input_pages["Trades"].banner.text())
        self.assertEqual((other / "portfolio" / "trades.csv").read_bytes(), before)

    def test_an_economic_trade_saved_with_one_leg_reopens_for_editing(self) -> None:
        folder = self.tmp()
        window = self.live_window(folder)
        self.assertTrue(window.import_folder(ROOT / "desktop" / "ksaccr_engine" / "live_fixtures", confirm=False))
        first = dict(window.portfolio.rows["Trades"][0])
        first.update(trade_id="T-LEG-2", economic_trade_id="E-1", mtm_leg="N", market_value_amount="0")
        self.assertEqual([p for p in window.portfolio.put("Trades", first) if p.severity == "ERROR"], [])
        self.assertTrue(window.portfolio_changed())
        again = self.live_window(folder)
        self.assertIsNotNone(again.portfolio)
        self.assertTrue(again.input_pages["Trades"].new_button.isEnabled())
        self.assertIn("1 finding between records", again.input_pages["Trades"].banner.text())
        self.assertIn("CSV-ECON", " ".join(p.code for p in again.check_portfolio()))

    def test_a_folder_that_breaks_the_contract_is_neither_imported_nor_edited(self) -> None:
        folder, bad = self.tmp(), self.tmp()
        (bad / "netting-sets.csv").write_text("netting_set_id\nNS-1\n", encoding="utf-8")
        window = self.live_window(folder)
        self.assertFalse(window.import_folder(bad, confirm=False))
        self.assertIn("CSV-HEADER-MISSING", window.input_pages["NettingSets"].status.text())
        self.assertEqual(window.portfolio.counts()["NettingSets"], 0)
        # A portfolio file that is not one keeps the pages closed and is left as it was.
        (bad / "portfolio.sqlite").write_text("not a database", encoding="utf-8")
        broken = self.live_window(bad)
        page = broken.input_pages["NettingSets"]
        self.assertIsNone(broken.portfolio)
        self.assertFalse(page.new_button.isEnabled())
        self.assertIn("cannot be used", page.banner.text())
        self.assertIn("STORE-NOT-PORTFOLIO", page.banner.text())
        self.assertEqual((bad / "portfolio.sqlite").read_text(encoding="utf-8"), "not a database")

    def test_the_keyboard_reaches_every_page_and_the_run(self) -> None:
        assert QT is not None
        qtest = QT[1]
        window = self.window(demo.DemoEngine())
        qtest.QTest.keyClick(window.nav, importlib.import_module("PySide6.QtCore").Qt.Key_Down)
        self.assertEqual(window.stack.currentIndex(), 1)
        window.show_page(4)
        self.assertEqual(window.stack.currentIndex(), 4)
        self.assertTrue(window.run_button.accessibleName())
        self.assertTrue(window.nav.accessibleName())

    def test_the_sidebar_follows_the_window_width(self) -> None:
        window = self.window(demo.DemoEngine())
        window.resize(1280, 800)
        self.app.processEvents()
        self.assertEqual((window.sidebar_mode, window.sidebar.width()), ("wide", 220))
        window.resize(800, 600)
        self.app.processEvents()
        self.assertEqual((window.sidebar_mode, window.sidebar.width()), ("narrow", 160))
        window.toggle_sidebar()
        self.assertTrue(window.sidebar.isHidden())
        window.toggle_sidebar()
        self.assertFalse(window.sidebar.isHidden())

    def test_state_view_shows_each_state_in_words(self) -> None:
        assert QT is not None
        view = importlib.import_module("ksaccr_desktop.states").StateView()
        view.show_loading("Reading the results")
        self.assertEqual((view.mode, view.title.text()), ("loading", "Loading"))
        self.assertFalse(view.bar.isHidden())
        self.assertTrue(view.retry.isHidden())
        calls = []
        view.show_error("It broke", "why", retry=lambda: calls.append(1))
        self.assertTrue(view.problem.text().startswith("Error: It broke"))
        view.retry.click()
        self.assertEqual(calls, [1])
        view.show_empty("Nothing", "Do this")
        self.assertEqual(view.mode, "empty")
        self.assertTrue(view.retry.isHidden())
        widget = QT[0].QLabel("content")
        view.set_content(widget)
        self.assertEqual(view.mode, "content")


if __name__ == "__main__":
    unittest.main()
