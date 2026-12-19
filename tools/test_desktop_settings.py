"""Tests of the desktop application's settings, engine builders and Settings pages (#950).

The store and the builders are plain Python and always run; the page tests need PySide6 and Qt's offscreen platform
and are skipped where either is missing, as the window tests are.
"""
from __future__ import annotations

import datetime as dt
import importlib
import json
import os
import re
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

    def test_the_limit_levels_go_to_the_engine_under_the_workbook_codes(self) -> None:
        # #1014: the three levels of the internal limits (#837) are run settings, sent at every run
        run = cfg.RunSettings()
        request = cfg.request_settings(run)
        self.assertEqual((request["LimitEarlyWarning"], request["LimitBreach"], request["LimitEscalation"]),
                         cfg.LIMIT_DEFAULTS)
        engine = importlib.import_module("ksaccr_engine.excel_engine")
        self.assertEqual(set(request) - set(engine.PARAMETER_CODES), set())

    def test_limit_levels_that_do_not_increase_fall_back_with_a_note(self) -> None:
        for levels, fine in (((0.7, 0.9, 1.5), True), ((0.9, 0.8, 1.2), False), ((0.0, 1.0, 1.2), False),
                             ((0.8, 1.0, 1.0), False), (("x", 1.0, 1.2), False), ((True, 1.0, 1.2), False)):
            raw = dict(zip(cfg.LIMIT_NAMES, levels))
            path = self.dir / "settings.json"
            path.write_text(json.dumps({"version": cfg.SETTINGS_VERSION, "run": raw}), encoding="utf-8")
            settings, notes = cfg.load_settings(path)
            got = tuple(getattr(settings.run, name) for name in cfg.LIMIT_NAMES)
            self.assertEqual(got, levels if fine else cfg.LIMIT_DEFAULTS, levels)
            self.assertEqual(len(notes), 0 if fine else 1, levels)
        self.assertEqual(cfg.limit_problem((0.9, 0.8, 1.2)),
                         "The limit levels must increase: early warning, then breach, then escalation.")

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


class TablesTest(unittest.TestCase):
    """The closing days, the supervisory parameters and the FX rates of the store (#950)."""

    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = Path(self.tmp.name) / cfg.SETTINGS_NAME

    def test_tables_never_edited_keep_the_workbook_s_own(self) -> None:
        settings = cfg.Settings()
        self.assertIsNone(cfg.request_holidays(settings))
        self.assertIsNone(cfg.request_fx(settings))
        self.assertEqual(cfg.parameter_state(settings), cfg.REGULATORY)

    def test_the_request_carries_every_parameter_as_the_page_shows_it(self) -> None:
        # The whole set, so that a run uses the values shown even when the engine workbook's Params holds others
        settings = cfg.Settings()
        regulatory = {row["code"]: row["value"] for row in cfg.template_parameters()}
        self.assertEqual(len(regulatory), 16)
        self.assertEqual(cfg.request_overrides(settings), regulatory)
        settings.parameters = {"Alpha": 1.0}
        self.assertEqual(cfg.request_overrides(settings), regulatory | {"Alpha": 1.0})
        engine = importlib.import_module("ksaccr_engine.excel_engine")
        self.assertEqual(set(regulatory) - set(engine.PARAMETER_CODES), set())

    def test_a_convention_does_not_make_the_run_what_if(self) -> None:
        # CORE_Engine.ClassifyRun does not compare IRBucketOffset: the desktop calls the run as the engine does
        settings = cfg.Settings()
        settings.parameters = {"IRBucketOffset": False}
        self.assertEqual(cfg.parameter_state(settings), cfg.REGULATORY)
        self.assertIs(cfg.request_overrides(settings)["IRBucketOffset"], False)
        settings.parameters["Alpha"] = 1.0
        self.assertEqual(cfg.deviations(settings), {"Alpha": 1.0})
        self.assertEqual(cfg.parameter_state(settings), cfg.WHAT_IF)

    def test_a_file_written_before_the_tables_still_loads(self) -> None:
        self.path.write_text(json.dumps({"version": 1, "application": {}, "run": {}}), encoding="utf-8")
        settings, notes = cfg.load_settings(self.path)
        self.assertEqual((settings, notes), (cfg.Settings(), []))

    def test_the_tables_round_trip(self) -> None:
        settings = cfg.Settings()
        settings.holidays = [cfg.ClosingDay("2026-12-24", "Christmas Eve"), cfg.ClosingDay("2026-12-31")]
        settings.parameters = {"Alpha": 1.0, "IRBucketOffset": False, "BusinessDaysPerYear": 252}
        settings.fx = cfg.FxSettings("EUR", {"EUR": 1.0, "USD": 1.17, "GBP": 0.87})
        cfg.save_settings(self.path, settings)
        loaded, notes = cfg.load_settings(self.path)
        self.assertEqual(notes, [])
        self.assertEqual(loaded, settings)
        self.assertEqual(cfg.parameter_state(loaded), cfg.WHAT_IF)

    def test_invalid_rows_are_left_out_with_a_note_each(self) -> None:
        self.path.write_text(json.dumps({
            "version": 1,
            "holidays": [{"date": "2026-12-31"}, {"date": "2026-12-24", "description": " Eve "},
                         {"date": "2026-12-31", "description": "again"}, {"date": "31/12/2026"}, "x"],
            "parameters": {"Alpha": "1,2", "Nope": 1, "MultiplierFloor": "abc", "IRBucketOffset": "true",
                           "BasisFactor": 0.5},
            "fx": {"base": "EUR", "rates": {"USD": 1.2, "XXX": 3, "GBP": -1, "JPY": "170"}},
        }), encoding="utf-8")
        settings, notes = cfg.load_settings(self.path)
        assert settings.holidays is not None and settings.fx is not None
        self.assertEqual([day.date for day in settings.holidays], ["2026-12-24", "2026-12-31"])
        self.assertEqual(settings.holidays[0].description, "Eve")
        # BasisFactor equals its regulatory value and IRBucketOffset TRUE too: neither is an override
        self.assertEqual(settings.parameters, {"Alpha": 1.2})
        self.assertEqual(settings.fx.rates, {"USD": 1.2, "EUR": 1.0})
        joined = " ".join(notes)
        for text in ("31/12/2026", "Nope", "MultiplierFloor", "XXX", "GBP", "JPY"):
            self.assertIn(text, joined)

    def test_a_table_of_the_wrong_shape_is_ignored_with_a_note(self) -> None:
        self.path.write_text(json.dumps({"version": 1, "holidays": "x", "parameters": [1], "fx": {"base": "ZZZ",
                                                                                                  "rates": {}}}),
                             encoding="utf-8")
        settings, notes = cfg.load_settings(self.path)
        self.assertEqual((settings.holidays, settings.parameters, settings.fx), (None, {}, None))
        self.assertEqual(len(notes), 3)

    def test_more_closing_days_than_the_workbook_holds_are_cut_with_a_note(self) -> None:
        days = [{"date": (dt.date(2027, 1, 1) + dt.timedelta(days=i)).isoformat()} for i in range(cfg.HOLIDAY_LIMIT + 5)]
        self.path.write_text(json.dumps({"version": 1, "holidays": days}), encoding="utf-8")
        settings, notes = cfg.load_settings(self.path)
        assert settings.holidays is not None
        self.assertEqual(len(settings.holidays), cfg.HOLIDAY_LIMIT)
        self.assertIn("more than", notes[0])

    def test_a_parameter_takes_the_type_of_its_regulatory_value(self) -> None:
        self.assertEqual(cfg.parameter_value("250", 250), 250)
        self.assertIsInstance(cfg.parameter_value("250", 250), int)
        self.assertEqual(cfg.parameter_value("2.5", 250), 2.5)
        self.assertEqual(cfg.parameter_value("1,25", 1.4), 1.25)
        self.assertIs(cfg.parameter_value("false", True), False)
        for text, regulatory in (("x", 1.4), ("nan", 1.4), ("1", True), (True, 1.4)):
            with self.assertRaises(ValueError):
                cfg.parameter_value(text, regulatory)

    def test_the_request_carries_the_edited_tables(self) -> None:
        settings = cfg.Settings()
        settings.holidays = [cfg.ClosingDay("2026-12-31"), cfg.ClosingDay("2026-12-24")]
        settings.parameters = {"Alpha": 1.0}
        self.assertEqual(cfg.request_holidays(settings), [dt.date(2026, 12, 31), dt.date(2026, 12, 24)])
        self.assertEqual(cfg.request_overrides(settings)["Alpha"], 1.0)
        settings.holidays = []
        self.assertEqual(cfg.request_holidays(settings), [])     # an emptied table empties the workbook's

    def test_fx_rates_are_rebased_on_the_run_s_reporting_currency(self) -> None:
        settings = cfg.Settings()
        settings.fx = cfg.FxSettings("EUR", {"EUR": 1.0, "USD": 1.25, "GBP": 0.8})
        self.assertEqual(cfg.request_fx(settings), [("EUR", 1.0), ("GBP", 0.8), ("USD", 1.25)])
        settings.run.reporting_ccy = "USD"     # per 1 USD: EUR 1 / 1.25, GBP 0.8 / 1.25
        rebased = dict(cfg.request_fx(settings) or [])
        self.assertEqual(rebased["USD"], 1.0)
        self.assertAlmostEqual(rebased["EUR"], 0.8, places=12)
        self.assertAlmostEqual(rebased["GBP"], 0.64, places=12)
        settings.run.reporting_ccy = "CHF"     # not in the edited table: the workbook's own table is kept
        self.assertIsNone(cfg.request_fx(settings))

    def test_a_factor_value_is_a_number_within_the_workbook_s_range(self) -> None:
        # #1003: the ranges of CORE_Engine.LoadSFTable (SF-RANGE), so that a value the window takes never stops a run
        self.assertEqual(cfg.factor_value("0,006", "factor"), 0.006)
        self.assertEqual(cfg.factor_value("1", "correlation"), 1.0)
        self.assertEqual(cfg.factor_value("5", "option_volatility"), 5.0)
        for text, name in (("1.01", "factor"), ("-0.1", "correlation"), ("5.5", "option_volatility"), ("x", "factor"),
                           ("nan", "factor"), (True, "factor"), ("inf", "option_volatility")):
            with self.assertRaises(ValueError):
                cfg.factor_value(text, name)

    def test_the_request_carries_the_whole_factor_table_as_the_page_shows_it(self) -> None:
        settings = cfg.Settings()
        rows = cfg.request_factors(settings)
        template = cfg.template_factors()
        self.assertEqual([row[0] for row in rows], [str(row["key"]) for row in template])
        self.assertEqual(rows[0], ("IR", 0.005, None, 0.5))     # no correlation: None, the engine keeps its cell
        self.assertEqual(cfg.parameter_state(settings), cfg.REGULATORY)
        settings.factors = {"IR": {"factor": 0.006}, "CR_AAA": {"correlation": 0.4}}
        rows = cfg.request_factors(settings)
        self.assertEqual(rows[0], ("IR", 0.006, None, 0.5))
        self.assertEqual(next(row for row in rows if row[0] == "CR_AAA"), ("CR_AAA", 0.0038, 0.4, 1.0))
        self.assertEqual(cfg.parameter_state(settings), cfg.WHAT_IF)
        self.assertEqual(cfg.factor_deviations(settings), [("IR", "factor", 0.006, 0.005),
                                                           ("CR_AAA", "correlation", 0.4, 0.5)])

    def test_the_factors_round_trip_and_bad_ones_are_left_out_with_a_note(self) -> None:
        settings = cfg.Settings()
        settings.factors = {"EQ_SINGLE": {"factor": 0.3, "option_volatility": 1.0}}
        cfg.save_settings(self.path, settings)
        loaded, notes = cfg.load_settings(self.path)
        self.assertEqual((loaded, notes), (settings, []))
        self.assertEqual(cfg.parameter_state(loaded), cfg.WHAT_IF)
        self.path.write_text(json.dumps({"version": 1, "factors": {
            "IR": {"factor": "0,006", "correlation": 0.5, "option_volatility": 0.5},
            "CR_AAA": {"factor": 1.5, "volatility": 1}, "NOPE": {"factor": 0.1}, "FX": 0.04,
            "EQ_INDEX": {"correlation": "x"}}}), encoding="utf-8")
        loaded, notes = cfg.load_settings(self.path)
        # IR has no correlation; its option volatility is the regulatory one, so not an override
        self.assertEqual(loaded.factors, {"IR": {"factor": 0.006}})
        joined = " ".join(notes)
        self.assertEqual(len(notes), 6)
        for text in ("IR has no 'correlation'", "CR_AAA factor 1.5", "'volatility'", "'NOPE'", "FX is not an object",
                     "EQ_INDEX correlation 'x'"):
            self.assertIn(text, joined)
        self.path.write_text(json.dumps({"version": 1, "factors": [1]}), encoding="utf-8")
        loaded, notes = cfg.load_settings(self.path)
        self.assertEqual((loaded.factors, len(notes)), ({}, 1))

    def test_added_currencies_and_the_source_of_the_rates_round_trip(self) -> None:
        # #1003: an added currency, the source and the price date are saved with the rates
        settings = cfg.Settings()
        settings.fx = cfg.FxSettings("EUR", {"EUR": 1.0, "USD": 1.17, "ARS": 11.5}, {"ARS": "Argentine peso"},
                                     "ECB reference rate", "2026-09-30")
        cfg.save_settings(self.path, settings)
        loaded, notes = cfg.load_settings(self.path)
        self.assertEqual((loaded, notes), (settings, []))
        self.assertEqual(cfg.request_fx_details(loaded),
                         ({"ARS": "Argentine peso"}, "ECB reference rate", dt.date(2026, 9, 30)))
        # A table saved before #1003 loads with Manual as its source and no price date
        self.path.write_text(json.dumps({"version": 1, "fx": {"base": "EUR", "rates": {"USD": 1.2}}}),
                             encoding="utf-8")
        loaded, notes = cfg.load_settings(self.path)
        self.assertEqual((loaded.fx, notes), (cfg.FxSettings("EUR", {"USD": 1.2, "EUR": 1.0}), []))
        assert loaded.fx is not None
        self.assertEqual((loaded.fx.added, loaded.fx.source, loaded.fx.price_date), ({}, "Manual", ""))

    def test_a_bad_added_currency_or_source_is_left_out_with_a_note(self) -> None:
        self.path.write_text(json.dumps({"version": 1, "fx": {
            "base": "EUR", "rates": {"USD": 1.2, "ARS": 11.5, "XAU": 0.0005, "SEK": 11.0, "ABC": 2.0},
            "added": {"ARS": "Peso", "ars": "lower case", "USD": "again", "SEK": "in the template", "XAU": 5,
                      "ABCD": "four letters", "QQQ": "no rate"},
            "source": 7, "price_date": "30/09/2026"}}), encoding="utf-8")
        settings, notes = cfg.load_settings(self.path)
        assert settings.fx is not None
        self.assertEqual(settings.fx.added, {"ARS": "Peso", "XAU": ""})
        self.assertEqual(set(settings.fx.rates), {"EUR", "USD", "ARS", "XAU", "SEK"})
        self.assertEqual((settings.fx.source, settings.fx.price_date), ("Manual", ""))
        joined = " ".join(notes)
        for text in ("'ars'", "USD is already", "SEK is already", "'ABCD'", "QQQ has no rate", "'ABC'",
                     "source 7", "30/09/2026"):
            self.assertIn(text, joined)
        self.path.write_text(json.dumps({"version": 1, "fx": {"base": "EUR", "rates": {}, "added": ["ARS"]}}),
                             encoding="utf-8")
        settings, notes = cfg.load_settings(self.path)
        self.assertIn("added currencies are not an object", " ".join(notes))

    def test_a_currency_code_is_three_capital_letters_not_in_the_table(self) -> None:
        self.assertEqual(cfg.currency_problem("NOK", {"EUR"}), "")
        for code in ("nok", "NO", "NOKK", "N0K", "", "EUR"):
            self.assertTrue(cfg.currency_problem(code, {"EUR"}), code)
        # The desktop's limit is the rows the adapter reads
        engine = importlib.import_module("ksaccr_engine.excel_engine")
        self.assertEqual(cfg.FX_LIMIT, engine.FX_ROWS)

    def test_the_template_factors_are_the_engine_s_regulatory_table(self) -> None:
        # The window sends the template's table with every run; CORE_Engine.ClassifyRun compares the workbook's table
        # with RegulatoryFactorRows. Were they to differ, every run from the window would be WHAT-IF.
        source = (ROOT / "src" / "core" / "CORE_Engine.bas").read_text(encoding="cp1252")
        body = source.split("Public Function RegulatoryFactorRows()", 1)[1].split("End Function", 1)[0]
        regulatory = [line.split("|") for line in re.findall(r'"([A-Z_0-9]+\|[^"]*)"', body)]
        self.assertEqual(len(regulatory), 26)

        def number(value: Any) -> float:
            return 0.0 if value in (None, "") else float(value)

        template = [[str(row["key"]), str(row["asset_class"]), str(row["category"] or ""), number(row["factor"]),
                     number(row["correlation"]), number(row["option_volatility"]),
                     str(row["commodity_hedging_set"] or ""), "" if row["regimes"] == "BOTH" else str(row["regimes"])]
                    for row in cfg.template_factors()]
        expected = [[key, cls, cat, number(sf), number(corr), number(vol), group, regimes]
                    for key, cls, cat, sf, corr, vol, group, regimes in regulatory]
        self.assertEqual(template, expected)

    def test_the_template_tables_are_read(self) -> None:
        self.assertEqual(len(cfg.template_parameters()), 16)
        self.assertEqual(cfg.template_fx()[0]["code"], "EUR")
        self.assertTrue(all(row.get("reference") for row in cfg.template_factors()))
        self.assertEqual(cfg.template_holidays(), [])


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
        request, why = engines.build_request(settings, {"Trades": self.dir / "trades.csv"})
        self.assertIsNone(request)
        self.assertIn("NettingSets", why)
        inputs = {}
        for kind, name in cfg.INPUT_FILES:
            (self.dir / name).write_text("h\n", encoding="utf-8")
            inputs[kind] = self.dir / name
        request, why = engines.build_request(settings, inputs, "run-x")
        self.assertEqual(why, "")
        assert request is not None
        self.assertEqual(request.run_id, "run-x")
        self.assertEqual(request.settings["Regime"], settings.run.regime)
        self.assertIn("NettingSets", request.inputs)
        self.assertEqual((request.fx_rates, request.holidays), (None, None))
        self.assertEqual(request.parameter_overrides, cfg.request_overrides(cfg.Settings()))
        settings.parameters = {"Alpha": 1.0}
        settings.fx = cfg.FxSettings("EUR", {"EUR": 1.0, "USD": 1.2})
        settings.holidays = [cfg.ClosingDay("2026-12-31")]
        request, _why = engines.build_request(settings, inputs, "run-y")
        assert request is not None and request.fx_rates is not None
        self.assertEqual(request.parameter_overrides["Alpha"], 1.0)
        self.assertEqual([(r.currency, r.rate) for r in request.fx_rates], [("EUR", 1.0), ("USD", 1.2)])
        self.assertEqual(request.holidays, [dt.date(2026, 12, 31)])

    def test_the_request_carries_the_added_currencies_and_the_source_of_the_rates(self) -> None:
        settings = cfg.Settings()
        settings.fx = cfg.FxSettings("EUR", {"EUR": 1.0, "ARS": 11.5}, {"ARS": "Peso"}, "Closing price", "2026-09-30")
        inputs = {}
        for kind, name in cfg.INPUT_FILES:
            (self.dir / name).write_text("h\n", encoding="utf-8")
            inputs[kind] = self.dir / name
        request, _why = engines.build_request(settings, inputs, "run-fx")
        assert request is not None and request.fx_rates is not None
        self.assertEqual([(r.currency, r.rate, r.description) for r in request.fx_rates],
                         [("ARS", 11.5, "Peso"), ("EUR", 1.0, "")])
        self.assertEqual((request.fx_source, request.fx_price_date), ("Closing price", dt.date(2026, 9, 30)))
        settings.fx = None    # the workbook's own table: nothing to name
        request, _why = engines.build_request(settings, inputs, "run-own")
        assert request is not None
        self.assertEqual((request.fx_rates, request.fx_source, request.fx_price_date), (None, "", None))

    def test_the_request_carries_the_factor_table(self) -> None:
        # #1003: every row, with the user's values, as the contract's SupervisoryFactor
        settings = cfg.Settings()
        settings.factors = {"EQ_INDEX": {"factor": 0.25}}
        inputs = {}
        for kind, name in cfg.INPUT_FILES:
            (self.dir / name).write_text("h\n", encoding="utf-8")
            inputs[kind] = self.dir / name
        request, _why = engines.build_request(settings, inputs, "run-f")
        assert request is not None and request.factors is not None
        self.assertEqual(len(request.factors), len(cfg.template_factors()))
        row = next(row for row in request.factors if row.key == "EQ_INDEX")
        self.assertEqual((row.factor, row.correlation, row.option_volatility), (0.25, 0.8, 0.75))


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

    def test_the_tabs_are_the_four_pages(self) -> None:
        names = [self.page.tabText(i) for i in range(self.page.count())]
        self.assertEqual(names, ["Run Settings", "Supervisory Parameters", "FX Rates", "Application"])
        self.assertIs(self.page.widget(1), self.page.parameters_page)
        self.assertIs(self.page.widget(2), self.page.fx_page)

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

    def test_the_limit_levels_are_edited_in_percent_and_must_increase(self) -> None:
        run_page = self.page.run_page
        early, breach, escalation = run_page.limits
        self.assertEqual([spin.value() for spin in run_page.limits], [80.0, 100.0, 120.0])
        escalation.setValue(150.0)
        self.assertEqual(self.settings.run.limit_escalation, 1.5)
        self.assertEqual(self.saved, 1)
        early.setValue(110.0)  # above the breach level: refused, the last valid levels are kept
        self.assertEqual(self.settings.run.limit_early_warning, 0.8)
        self.assertIn("must increase", run_page.note.text())
        self.assertEqual(self.saved, 1)
        early.setValue(90.0)
        self.assertEqual(self.settings.run.limit_early_warning, 0.9)
        self.assertEqual(run_page.note.text(), "")
        self.settings.run.limit_breach = 1.25
        run_page.refresh()
        self.assertEqual(breach.value(), 125.0)

    def test_reset_returns_the_template_values_and_saves(self) -> None:
        self.settings.application.workbook = "C:/x/y.xlsm"
        self.settings.run.regime = "BCBS"
        self.settings.holidays = [cfg.ClosingDay("2026-12-31")]
        self.settings.parameters["Alpha"] = 1.0
        self.settings.factors["EQ_SINGLE"] = {"factor": 0.3}    # #1003: a factor override is reset too (Codex, #1042)
        self.settings.fx = cfg.FxSettings("EUR", {"EUR": 1.0, "USD": 2.0})
        self.page._reset()
        self.assertEqual(self.settings, cfg.Settings())
        self.assertEqual(self.page.run_page.regime.currentText(), cfg.Settings().run.regime)
        self.assertEqual(self.page.application_page.workbook.text(), "")
        self.assertGreaterEqual(self.saved, 1)

    def test_the_load_notes_are_shown(self) -> None:
        notes = self.page.application_page.notes
        self.assertIn("a note", notes.text())


@unittest.skipIf(QT is None, "PySide6 and its system libraries are not available")
class TablePagesTest(unittest.TestCase):
    """The closing days, Supervisory Parameters and FX Rates in the window (#950)."""

    app: Any

    @classmethod
    def setUpClass(cls) -> None:
        assert QT is not None
        cls.app = QT[0].QApplication.instance() or QT[0].QApplication([])

    def setUp(self) -> None:
        assert QT is not None
        self.saved = 0
        self.settings = cfg.Settings()
        self.page = QT[3].SettingsPage(self.settings, [], self._save)
        self.addCleanup(self.page.close)

    def _save(self) -> None:
        self.saved += 1

    def _add_day(self, day: str, text: str = "") -> None:
        run_page = self.page.run_page
        run_page.day_date.setDate(importlib.import_module("PySide6.QtCore").QDate.fromString(day, "yyyy-MM-dd"))
        run_page.day_text.setText(text)
        run_page.add_day()

    def test_closing_days_are_added_sorted_once_and_saved(self) -> None:
        run_page = self.page.run_page
        self.assertIn("keeps its own table", run_page.days_state.text())
        self._add_day("2026-12-31", "New Year's Eve")
        self._add_day("2026-12-24", "Christmas Eve")
        self._add_day("2026-12-31")
        self.assertIn("already in the table", run_page.day_note.text())
        assert self.settings.holidays is not None
        self.assertEqual([d.date for d in self.settings.holidays], ["2026-12-24", "2026-12-31"])
        self.assertEqual(run_page.days_table.item(0, 1).text(), "Christmas Eve")
        self.assertEqual(self.saved, 2)
        self.assertIn("2 closing day(s)", run_page.days_state.text())
        run_page.days_table.selectRow(0)
        run_page.remove_days()
        self.assertEqual([d.date for d in self.settings.holidays], ["2026-12-31"])

    def test_remove_all_empties_and_reset_returns_the_template_table(self) -> None:
        run_page = self.page.run_page
        assert QT is not None
        self._add_day("2026-12-31")
        for button in run_page.findChildren(QT[0].QPushButton):
            if button.text() == "Remove all":
                button.click()
        self.assertEqual(self.settings.holidays, [])
        self.assertEqual(run_page.days_table.rowCount(), 0)
        for button in run_page.findChildren(QT[0].QPushButton):
            if button.text() == "Reset to template":
                button.click()
        self.assertEqual(self.settings.holidays, cfg.template_holidays())

    def test_the_table_is_marked_unused_when_bank_holidays_ignore_it(self) -> None:
        run_page = self.page.run_page
        run_page.calendar.setCurrentText("TARGET")
        self.assertFalse(run_page.days_unused.isHidden())
        self.assertIn("TARGET", run_page.days_unused.text())
        run_page.calendar.setCurrentText("TARGET+TABLE")
        self.assertTrue(run_page.days_unused.isHidden())

    def test_the_table_stops_at_the_workbook_s_limit(self) -> None:
        start = dt.date(2027, 1, 1)
        self.settings.holidays = [cfg.ClosingDay((start + dt.timedelta(days=i)).isoformat())
                                  for i in range(cfg.HOLIDAY_LIMIT)]
        self._add_day("2026-12-24")
        self.assertIn("at most", self.page.run_page.day_note.text())
        self.assertEqual(len(self.settings.holidays), cfg.HOLIDAY_LIMIT)

    def test_parameters_are_read_only_until_edit(self) -> None:
        page = self.page.parameters_page
        self.assertFalse(bool(page.params.item(0, 2).flags() & _editable_flag()))
        page.edit.setChecked(True)
        self.assertTrue(bool(page.params.item(0, 2).flags() & _editable_flag()))
        self.assertEqual(page.edit.text(), "Editing")
        self.assertEqual(page.state.text(), cfg.REGULATORY)
        self.assertEqual(page.factors.rowCount(), len(cfg.template_factors()))
        # #1003: the factor values become editable with Edit, the rest of a factor row never does
        page.edit.setChecked(False)
        self.assertFalse(bool(page.factors.item(0, 3).flags() & _editable_flag()))
        page.edit.setChecked(True)
        self.assertTrue(bool(page.factors.item(0, 3).flags() & _editable_flag()))
        self.assertTrue(bool(page.factors.item(0, 5).flags() & _editable_flag()))
        self.assertFalse(bool(page.factors.item(0, 4).flags() & _editable_flag()))    # IR has no correlation
        for column in (0, 1, 2, 6, 7, 8):
            self.assertFalse(bool(page.factors.item(0, column).flags() & _editable_flag()), column)

    def test_a_factor_off_the_regulatory_table_makes_the_run_what_if_until_restore(self) -> None:
        page = self.page.parameters_page
        page.edit.setChecked(True)
        row = [page.factors.item(r, 0).text() for r in range(page.factors.rowCount())].index("EQ_SINGLE")
        page.factors.item(row, 3).setText("0,3")
        self.assertEqual(self.settings.factors, {"EQ_SINGLE": {"factor": 0.3}})
        self.assertEqual((page.state.text(), page.state.objectName()), (cfg.WHAT_IF, "warn"))
        self.assertIn("EQ_SINGLE factor 0.3 (regulatory 0.32)", page.whatif.text())
        self.assertEqual(self.saved, 1)
        page.factors.item(row, 4).setText("2")
        self.assertIn("must be a number from 0 to 1", page.error.text())
        self.assertEqual(page.factors.item(row, 4).text(), "0.5")
        self.assertEqual(self.settings.factors, {"EQ_SINGLE": {"factor": 0.3}})
        page.factors.item(row, 3).setText("0.32")    # the regulatory value again: no longer an override
        self.assertEqual(self.settings.factors, {})
        self.assertEqual(page.state.text(), cfg.REGULATORY)
        page.factors.item(row, 5).setText("1.5")
        row_alpha = [page.params.item(r, 0).text() for r in range(page.params.rowCount())].index("Alpha")
        page.params.item(row_alpha, 2).setText("1")
        page.restore()
        self.assertEqual((self.settings.factors, self.settings.parameters, page.state.text()), ({}, {}, cfg.REGULATORY))
        self.assertEqual(page.factors.item(row, 5).text(), "1.2")
        self.assertTrue(page.whatif.isHidden())

    def test_a_value_off_the_regulatory_set_makes_the_run_what_if_until_restore(self) -> None:
        page = self.page.parameters_page
        page.edit.setChecked(True)
        row = [page.params.item(r, 0).text() for r in range(page.params.rowCount())].index("Alpha")
        page.params.item(row, 2).setText("1")
        self.assertEqual(self.settings.parameters, {"Alpha": 1.0})
        self.assertEqual(page.state.text(), cfg.WHAT_IF)
        self.assertEqual(page.state.objectName(), "warn")
        self.assertIn("Alpha 1 (regulatory 1.4)", page.whatif.text())
        self.assertEqual(self.saved, 1)
        page.params.item(row, 2).setText("abc")
        self.assertIn("must be a number", page.error.text())
        self.assertEqual(self.settings.parameters, {"Alpha": 1.0})
        self.assertEqual(page.params.item(row, 2).text(), "1")
        page.params.item(row, 2).setText("1.4")    # the regulatory value again: no longer an override
        self.assertEqual(self.settings.parameters, {})
        page.params.item(row, 2).setText("2")
        page.restore()
        self.assertEqual((self.settings.parameters, page.state.text()), ({}, cfg.REGULATORY))
        self.assertTrue(page.whatif.isHidden())

    def test_a_changed_convention_is_noted_but_the_run_stays_regulatory(self) -> None:
        page = self.page.parameters_page
        page.edit.setChecked(True)
        row = [page.params.item(r, 0).text() for r in range(page.params.rowCount())].index("IRBucketOffset")
        page.params.item(row, 2).setText("FALSE")
        self.assertEqual(self.settings.parameters, {"IRBucketOffset": False})
        self.assertEqual((page.state.text(), page.state.objectName()), (cfg.REGULATORY, "ok"))
        self.assertIn("Convention changed: IRBucketOffset FALSE", page.whatif.text())
        self.assertNotIn("WHAT-IF:", page.whatif.text())
        self.assertEqual(page.whatif.objectName(), "note")
        page.restore()
        self.assertTrue(page.whatif.isHidden())

    def test_fx_rates_show_the_template_until_a_rate_is_changed(self) -> None:
        page = self.page.fx_page
        self.assertIn("keeps its own FX table", page.state.text())
        self.assertEqual(page.table.rowCount(), len(cfg.template_fx()))
        self.assertEqual(page.table.item(0, 0).text(), "EUR/EUR")
        self.assertFalse(bool(page.table.item(0, 2).flags() & _editable_flag()))
        codes = [page.table.item(r, 0).data(_user_role()) for r in range(page.table.rowCount())]
        row = codes.index("USD")
        page.table.item(row, 2).setText("1.2")
        assert self.settings.fx is not None
        self.assertEqual((self.settings.fx.base, self.settings.fx.rates["USD"]), ("EUR", 1.2))
        self.assertEqual(len(self.settings.fx.rates), len(cfg.template_fx()))
        self.assertIn("Manual", page.state.text())
        page.table.item(row, 2).setText("-1")
        self.assertIn("greater than zero", page.error.text())
        self.assertEqual(self.settings.fx.rates["USD"], 1.2)
        page.reset()
        self.assertIsNone(self.settings.fx)

    def test_a_currency_is_added_with_its_rate_and_removed(self) -> None:
        # #1003: Add currency takes a code beyond the template's and its rate; only an added one can be removed
        page = self.page.fx_page
        rows = page.table.rowCount()
        page.new_code.setText("ars")
        page.new_description.setText("Argentine peso")
        page.new_rate.setText("11,5")
        page._add_clicked()
        assert self.settings.fx is not None
        self.assertEqual(self.settings.fx.added, {"ARS": "Argentine peso"})
        self.assertEqual(self.settings.fx.rates["ARS"], 11.5)
        self.assertEqual(len(self.settings.fx.rates), len(cfg.template_fx()) + 1)    # the template's rates are kept
        self.assertEqual(page.table.rowCount(), rows + 1)
        self.assertEqual(page.table.item(rows, 0).text(), "EUR/ARS")
        self.assertEqual(page.new_code.text(), "")
        self.assertIn("1 added", page.count.text())
        self.assertEqual(self.saved, 1)
        for code, rate, why in (("ARS", "1", "already"), ("NOK", "1", "already"), ("USD", "1", "already"), ("NO", "1", "three capital"),
                                ("DKX", "-2", "greater than zero")):
            self.assertIn(why, page.add_currency(code, "", rate))
        # A changed rate keeps the added currency, and a new reporting currency requotes it
        page.table.item(rows, 2).setText("12")
        self.assertEqual((self.settings.fx.added, self.settings.fx.rates["ARS"]), ({"ARS": "Argentine peso"}, 12.0))
        self.assertIn("template", page.remove_currency("USD"))
        page.table.setCurrentCell(rows, 0)
        page._remove_clicked()
        self.assertEqual(self.settings.fx.added, {})
        self.assertNotIn("ARS", self.settings.fx.rates)
        self.assertEqual(page.table.rowCount(), rows)

    def test_the_engine_s_limit_of_currencies_is_kept(self) -> None:
        page = self.page.fx_page
        template = len(cfg.template_fx())
        for index in range(cfg.FX_LIMIT - template):
            code = "Q" + chr(65 + index // 26) + chr(65 + index % 26)
            self.assertEqual(page.add_currency(code, "", "2"), "", code)
        self.assertIn(f"at most {cfg.FX_LIMIT}", page.add_currency("ZZZ", "", "2"))

    def test_the_source_and_the_price_date_of_the_rates_are_named(self) -> None:
        page = self.page.fx_page
        # Leaving the fields as the template shows them changes nothing
        self.assertEqual(page.set_source(page.template_source), "")
        self.assertEqual(page.set_price_date(page.template_date), "")
        self.assertIsNone(self.settings.fx)
        self.assertEqual(page.set_source("ECB reference rate"), "")
        assert self.settings.fx is not None
        self.assertEqual(len(self.settings.fx.rates), len(cfg.template_fx()))    # the rates shown become the user's
        self.assertEqual(page.set_price_date("2026-09-30"), "")
        self.assertEqual((self.settings.fx.source, self.settings.fx.price_date), ("ECB reference rate", "2026-09-30"))
        page.refresh()
        self.assertIn("ECB reference rate of 2026-09-30", page.state.text())
        self.assertIn("not a date", page.set_price_date("30/09/2026"))
        self.assertIn("cannot be empty", page.set_source("  "))
        self.assertEqual(self.settings.fx.price_date, "2026-09-30")
        self.assertEqual(page.set_price_date(""), "")    # no price date
        self.assertEqual(self.settings.fx.price_date, "")
        page.price_date.setText("2026-10-01")
        page.price_date.editingFinished.emit()
        self.assertEqual(self.settings.fx.price_date, "2026-10-01")
        page.reset()
        self.assertEqual((page.source.currentText(), page.price_date.text()), (page.template_source, page.template_date))

    def test_a_source_or_date_that_first_makes_the_fx_table_is_saved(self) -> None:
        # The table made by the first change already holds Manual and no date: choosing them must still save (Codex, #1042)
        page = self.page.fx_page
        for change, value, field in ((page.set_source, "Manual", "source"), (page.set_price_date, "", "price_date")):
            page.reset()
            self.assertIsNone(self.settings.fx)
            saved = self.saved
            self.assertEqual(change(value), "")
            assert self.settings.fx is not None
            self.assertEqual(getattr(self.settings.fx, field), value)
            self.assertEqual(self.saved, saved + 1, field)

    def _clipboard(self) -> Any:
        assert QT is not None
        return importlib.import_module("PySide6.QtGui").QGuiApplication.clipboard()

    def _keys(self, view: Any, sequence: str) -> None:
        assert QT is not None
        gui = importlib.import_module("PySide6.QtGui")
        window = view.window()
        window.show()
        window.activateWindow()
        QT[1].QTest.qWaitForWindowActive(window)
        view.setFocus()
        self.app.processEvents()
        key = gui.QKeySequence(getattr(gui.QKeySequence.StandardKey, sequence))[0]
        QT[1].QTest.keyClick(view, key.key(), key.keyboardModifiers())

    def test_closing_days_are_copied_and_pasted_with_the_clipboard(self) -> None:
        # #1003: Ctrl+C copies the table as Excel copies a range; Ctrl+V adds the pasted days; a bad one changes nothing
        run_page = self.page.run_page
        self._add_day("2026-12-25", "Christmas")
        clipboard = self._clipboard()
        clipboard.setText("")
        self._keys(run_page.days_table, "Copy")
        self.assertEqual(clipboard.text(), "Date\tDescription\r\n2026-12-25\tChristmas\r\n")
        clipboard.setText("2026-12-24\tChristmas Eve\r\n2026-12-31\t\r\n")
        self._keys(run_page.days_table, "Paste")
        assert self.settings.holidays is not None
        self.assertEqual([day.date for day in self.settings.holidays], ["2026-12-24", "2026-12-25", "2026-12-31"])
        self.assertEqual(run_page.day_note.text(), "2 closing day(s) pasted.")
        self.assertEqual(run_page.days_table.rowCount(), 3)
        saved = self.saved
        run_page.paste_days("2027-01-01\r\n06/01/2027\r\n")
        self.assertIn("not a date yyyy-mm-dd", run_page.day_note.text())
        self.assertEqual(len(self.settings.holidays), 3)
        self.assertEqual(self.saved, saved)

    def test_parameters_and_factors_are_pasted_only_in_edit_mode(self) -> None:
        page = self.page.parameters_page
        page.paste_table("Alpha\t1.2")
        self.assertIn("Press Edit", page.error.text())
        self.assertEqual(self.settings.parameters, {})
        page.edit.setChecked(True)
        page.paste_table("Code\tDescription\tValue\tReference\r\nAlpha\tAlpha multiplier\t1,2\tCRE52.1\r\n")
        self.assertEqual(self.settings.parameters, {"Alpha": 1.2})
        self.assertEqual((page.state.text(), page.pasted.text()), (cfg.WHAT_IF, "1 parameter value(s) pasted."))
        self.assertEqual(page.error.text(), "")
        page.paste_table("Alpha\t1.3\r\nNope\t1")    # refused whole: Alpha keeps 1.2
        self.assertIn("'Nope'", page.error.text())
        self.assertEqual(self.settings.parameters, {"Alpha": 1.2})
        page.tabs.setCurrentIndex(1)
        clipboard = self._clipboard()
        self._keys(page.factors, "Copy")
        self.assertTrue(clipboard.text().startswith("Key\tClass\tCategory\tFactor"), clipboard.text()[:80])
        clipboard.setText("EQ_SINGLE\t0.3\t0.5\t1.2\r\n")
        self._keys(page.factors, "Paste")
        self.assertEqual(self.settings.factors, {"EQ_SINGLE": {"factor": 0.3}})
        self.assertIn("EQ_SINGLE factor 0.3", page.whatif.text())
        row = [page.factors.item(r, 0).text() for r in range(page.factors.rowCount())].index("EQ_SINGLE")
        self.assertEqual(page.factors.item(row, 3).text(), "0.3")

    def test_fx_rates_are_copied_and_pasted_with_the_clipboard(self) -> None:
        page = self.page.fx_page
        page.add_currency("ARS", "Argentine peso", "1100")
        copied = page.copy_table()
        self.assertTrue(copied.startswith("Currency pair\tDescription\tUnits per 1 EUR\r\nEUR/EUR\tEuro\t1\r\n"))
        self.assertIn("EUR/ARS\tArgentine peso\t1100\r\n", copied)
        assert self.settings.fx is not None
        source = self.settings.fx.source
        page.paste_table("EUR/USD\t1.2\r\nEUR/ARS\t1200\r\n")
        self.assertEqual((self.settings.fx.rates["USD"], self.settings.fx.rates["ARS"]), (1.2, 1200.0))
        self.assertEqual((self.settings.fx.added, self.settings.fx.source), ({"ARS": "Argentine peso"}, source))
        self.assertEqual(page.pasted.text(), "2 rate(s) pasted.")
        page.paste_table("EUR/USD\t1.3\r\nEUR/CLP\t1000\r\n")
        self.assertIn("Add currency", page.error.text())
        self.assertEqual(self.settings.fx.rates["USD"], 1.2)

    def test_a_new_reporting_currency_requotes_the_fx_table(self) -> None:
        page = self.page.fx_page
        self.settings.fx = cfg.FxSettings("EUR", {code: 1.0 for code in ("EUR", "GBP")} | {"USD": 1.25})
        self.page.run_page.currency.setCurrentText("USD")
        codes = [page.table.item(r, 0).data(_user_role()) for r in range(page.table.rowCount())]
        self.assertEqual(page.table.item(codes.index("EUR"), 0).text(), "USD/EUR")
        self.assertEqual(page.table.item(codes.index("EUR"), 2).text(), "0.8")
        self.assertEqual(page.table.item(codes.index("USD"), 2).text(), "1")
        self.assertIn("Units per 1 USD", page.table.horizontalHeaderItem(2).text())

    def test_the_user_can_drag_every_column_and_a_refresh_keeps_the_width(self) -> None:
        assert QT is not None
        widgets = importlib.import_module("PySide6.QtWidgets")
        self._add_day("2026-12-24", "Christmas Eve")
        tables = (self.page.run_page.days_table, self.page.parameters_page.params,
                  self.page.parameters_page.factors, self.page.fx_page.table)
        for table in tables:
            header = table.horizontalHeader()
            self.assertTrue(header.stretchLastSection(), table.accessibleName())
            for index in range(table.columnCount()):
                self.assertEqual(header.sectionResizeMode(index), widgets.QHeaderView.ResizeMode.Interactive,
                                 f"{table.accessibleName()} column {index}")
                if index < table.columnCount() - 1:    # the last column also takes the free width
                    self.assertLessEqual(table.columnWidth(index), QT[3].FIT_LIMIT)
                    self.assertGreaterEqual(table.columnWidth(index), QT[3].FIT_FLOOR)
        page = self.page.fx_page
        page.table.setColumnWidth(0, 211)
        page.refresh()
        self.assertEqual(page.table.columnWidth(0), 211)
        days = self.page.run_page.days_table
        days.setColumnWidth(0, 157)
        self._add_day("2026-12-31", "New Year's Eve")
        self.assertEqual(days.columnWidth(0), 157)

    def test_in_the_dark_theme_the_two_pages_are_dark_with_light_content(self) -> None:
        theme = importlib.import_module("ksaccr_desktop.theme")
        tokens = importlib.import_module("ksaccr_desktop.tokens")
        gui = importlib.import_module("PySide6.QtGui")
        theme.apply_theme(self.app, tokens.DARK)
        self.addCleanup(lambda: theme.apply_theme(self.app, tokens.LIGHT))
        self.page.resize(900, 600)
        self.page.show()
        for widget in (self.page.parameters_page, self.page.fx_page):
            self.page.setCurrentWidget(widget)
            self.app.processEvents()
            image = widget.grab().toImage()
            dark = light = 0
            for x in range(0, image.width(), 7):
                for y in range(0, image.height(), 7):
                    level = gui.QColor(image.pixel(x, y)).lightnessF()
                    dark += level < 0.2
                    light += level > 0.7
            total = len(range(0, image.width(), 7)) * len(range(0, image.height(), 7))
            self.assertGreater(dark / total, 0.6, type(widget).__name__)    # a black background
            self.assertGreater(light, 0, type(widget).__name__)             # and light content on it

    def test_the_pages_write_no_colour_of_their_own(self) -> None:
        text = (ROOT / "desktop" / "ksaccr_desktop" / "settings_pages.py").read_text(encoding="utf-8")
        for word in ("QColor", "setBackground", "setForeground", "setStyleSheet", "QPalette"):
            self.assertNotIn(word, text)


def _editable_flag() -> Any:
    assert QT is not None
    return importlib.import_module("PySide6.QtCore").Qt.ItemFlag.ItemIsEditable


def _user_role() -> Any:
    return importlib.import_module("PySide6.QtCore").Qt.ItemDataRole.UserRole


if __name__ == "__main__":
    unittest.main()
