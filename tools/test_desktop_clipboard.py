"""Tests of copying the desktop Settings tables to Excel and pasting them back (#1003).

Plain Python: ``ksaccr_app.settings_clipboard`` needs neither PySide6 nor Excel. The page tests, with the clipboard,
are in test_desktop_settings.py.
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))

from ksaccr_app import app_settings as cfg  # noqa: E402
from ksaccr_app import settings_clipboard as clip  # noqa: E402

# As Excel puts a copied range on the clipboard: tab-separated, CRLF line ends, a last line end.
EXCEL_PARAMETERS = "Code\tDescription\tValue\tReference\r\nAlpha\tAlpha multiplier\t1,2\tCRE52.1\r\n"


class TextTest(unittest.TestCase):
    def test_a_table_is_written_as_excel_copies_a_range(self) -> None:
        text = clip.to_tsv(("A", "B"), [("x\ty", None), (1, "two\nlines")])
        self.assertEqual(text, "A\tB\r\nx y\t\r\n1\ttwo lines\r\n")

    def test_a_paste_is_read_with_excel_s_quotes_and_without_blank_rows(self) -> None:
        text = 'Date\tDescription\r\n2026-12-24\t"Eve, ""half"" day"\r\n\r\n\t\r\n2026-12-31\t\r\n'
        self.assertEqual(clip.parse_tsv(text), [["Date", "Description"], ["2026-12-24", 'Eve, "half" day'],
                                                ["2026-12-31", ""]])

    def test_a_cell_with_quotes_survives_the_round_trip(self) -> None:
        # A cell that starts with a quote is quoted as Excel does, so a paste reads it back as one cell (Codex, #1042)
        rows = [["2026-12-24", '"Christmas Eve'], ["2026-12-25", "Christmas"], ["2026-12-26", '"St" Stephen'],
                ["2026-12-31", 'Year "end"']]
        text = clip.to_tsv(("Date", "Description"), rows)
        self.assertEqual(clip.parse_tsv(text), [["Date", "Description"], *rows])
        days = [cfg.ClosingDay(date, description) for date, description in rows]
        self.assertEqual(clip.paste_days([], clip.days_tsv(days))[0], days)

    def test_an_empty_paste_is_refused(self) -> None:
        settings = cfg.Settings()
        for text in ("", "\r\n", "Code\tDescription\tValue\tReference\r\n"):
            with self.assertRaises(clip.PasteError):
                clip.paste_parameters(settings, text)
        self.assertEqual(settings.parameters, {})


class DaysTest(unittest.TestCase):
    def test_the_days_round_trip_and_a_pasted_day_is_added_or_redescribed(self) -> None:
        days = [cfg.ClosingDay("2026-12-25", "Christmas")]
        self.assertEqual(clip.days_tsv(days), "Date\tDescription\r\n2026-12-25\tChristmas\r\n")
        result, message = clip.paste_days(days, "2026-12-31\tNew Year's Eve\r\n2026-12-25\tChristmas Day\r\n2027-01-01")
        self.assertEqual(result, [cfg.ClosingDay("2026-12-25", "Christmas Day"),
                                  cfg.ClosingDay("2026-12-31", "New Year's Eve"), cfg.ClosingDay("2027-01-01", "")])
        self.assertEqual(message, "3 closing day(s) pasted.")
        result, _message = clip.paste_days([], clip.days_tsv(days))    # with its header
        self.assertEqual(result, days)

    def test_a_bad_day_refuses_the_whole_paste(self) -> None:
        days = [cfg.ClosingDay("2026-12-25")]
        for text, why in (("2026-12-24\r\n25/12/2026", "not a date yyyy-mm-dd"), ("2026-12-24\r\n2026-12-24", "twice"),
                          ("2026-02-30", "not a date")):
            with self.assertRaises(clip.PasteError) as caught:
                clip.paste_days(days, text)
            self.assertIn(why, str(caught.exception))
        many = "\r\n".join(f"2027-{1 + i // 28:02d}-{1 + i % 28:02d}" for i in range(cfg.HOLIDAY_LIMIT))
        with self.assertRaises(clip.PasteError) as caught:
            clip.paste_days(days, many)
        self.assertIn(f"more than the {cfg.HOLIDAY_LIMIT}", str(caught.exception))


class ParametersTest(unittest.TestCase):
    def test_the_parameters_round_trip(self) -> None:
        settings = cfg.Settings()
        settings.parameters = {"Alpha": 1.2, "IRBucketOffset": False}
        copied = clip.parameters_tsv(settings)
        self.assertTrue(copied.startswith("Code\tDescription\tValue\tReference\r\nAlpha\t"))
        self.assertIn("\t1.2\t", copied)
        self.assertIn("IRBucketOffset\t", copied)
        other = cfg.Settings()
        self.assertEqual(clip.paste_parameters(other, copied), f"{len(cfg.template_parameters())} parameter value(s) "
                                                               "pasted.")
        self.assertEqual(other.parameters, settings.parameters)

    def test_excel_s_paste_and_a_short_paste_take_the_value_by_code(self) -> None:
        settings = cfg.Settings()
        clip.paste_parameters(settings, EXCEL_PARAMETERS)
        self.assertEqual(settings.parameters, {"Alpha": 1.2})
        clip.paste_parameters(settings, "Alpha\t1.4\r\nBusinessDaysPerYear\t252\r\n")    # code and value only
        self.assertEqual(settings.parameters, {"BusinessDaysPerYear": 252})    # 1.4 is the regulatory alpha
        # The header names the columns, in any order
        clip.paste_parameters(settings, "Code\tValue\r\nBusinessDaysPerYear\t250\r\n")
        self.assertEqual(settings.parameters, {})

    def test_a_bad_row_refuses_the_whole_paste(self) -> None:
        for text, why in (("Alpha\t1.2\r\nNope\t1", "'Nope' is not a supervisory parameter"),
                          ("Alpha\t1.2\r\nMultiplierFloor\tabc", "must be a number"),
                          ("Alpha\t1.2\r\nIRBucketOffset\tVERO", "TRUE or FALSE"),
                          ("Alpha\t1.2\r\nAlpha\t1.3", "twice"),
                          ("Code\tDescription\r\nAlpha\tx", "no Value column")):
            settings = cfg.Settings()
            with self.assertRaises(clip.PasteError) as caught:
                clip.paste_parameters(settings, text)
            self.assertIn(why, str(caught.exception))
            self.assertEqual(settings.parameters, {}, text)


class FactorsTest(unittest.TestCase):
    def test_the_factors_round_trip(self) -> None:
        settings = cfg.Settings()
        settings.factors = {"EQ_SINGLE": {"factor": 0.3}, "CR_AAA": {"correlation": 0.4}}
        copied = clip.factors_tsv(settings)
        lines = copied.split("\r\n")
        self.assertEqual(lines[0], "\t".join(clip.FACTOR_HEADERS))
        self.assertTrue(lines[1].startswith("IR\tIR\t\t0.005\t\t0.5\t"))    # no correlation: a blank cell
        other = cfg.Settings()
        self.assertEqual(clip.paste_factors(other, copied), f"{len(cfg.template_factors())} factor row(s) pasted.")
        self.assertEqual(other.factors, settings.factors)
        self.assertEqual(cfg.parameter_state(other), cfg.WHAT_IF)

    def test_a_short_paste_is_the_key_and_its_three_values(self) -> None:
        settings = cfg.Settings()
        clip.paste_factors(settings, "eq_index\t0,25\t0.8\t0.75\r\nIR\t0.006\t\t0.5\r\n")
        self.assertEqual(settings.factors, {"EQ_INDEX": {"factor": 0.25}, "IR": {"factor": 0.006}})

    def test_a_bad_row_refuses_the_whole_paste(self) -> None:
        for text, why in (("IR\t0.006\t\t0.5\r\nCO_NEW\t0.2\t0.4\t0.7", "not a key"),
                          ("IR\t0.006\t0.3\t0.5", "IR has no correlation"),
                          ("CR_AAA\t0.0038\t1.5\t1", "from 0 to 1"),
                          ("CR_AAA\t0.0038\t\t1", "must be a number"),
                          ("EQ_INDEX\t0.2\t0.8\t6", "from 0 to 5"),
                          ("IR\t0.006\t\t0.5\r\nir\t0.007\t\t0.5", "twice")):
            settings = cfg.Settings()
            with self.assertRaises(clip.PasteError) as caught:
                clip.paste_factors(settings, text)
            self.assertIn(why, str(caught.exception))
            self.assertEqual(settings.factors, {}, text)


class FxTest(unittest.TestCase):
    RATES = {"EUR": 1.0, "USD": 1.17, "GBP": 0.87, "ARS": 1100.0}

    def test_the_rates_round_trip_by_pair_or_by_currency(self) -> None:
        rows = [("EUR", "Euro", 1.0), ("USD", "US dollar", 1.17), ("ARS", "(added)", 1100.0)]
        copied = clip.fx_tsv("EUR", rows)
        self.assertEqual(copied, "Currency pair\tDescription\tUnits per 1 EUR\r\nEUR/EUR\tEuro\t1\r\n"
                                 "EUR/USD\tUS dollar\t1.17\r\nEUR/ARS\t(added)\t1100\r\n")
        rates, message = clip.paste_fx("EUR", self.RATES, copied.replace("1.17", "1,2"))
        self.assertEqual(rates, self.RATES | {"USD": 1.2})
        self.assertEqual(message, "3 rate(s) pasted.")
        rates, _message = clip.paste_fx("EUR", self.RATES, "gbp\t0.9\r\nEUR/USD\t1.1\r\n")
        self.assertEqual(rates, self.RATES | {"GBP": 0.9, "USD": 1.1})

    def test_a_bad_row_refuses_the_whole_paste(self) -> None:
        for text, why in (("USD\t1.2\r\nJPY\t160", "add a currency with Add currency"),
                          ("USD\t0", "greater than zero"), ("USD\tabc", "not a number"),
                          ("EUR\t1.1", "the reporting currency EUR is 1"), ("USD\t1.2\r\nUSD\t1.3", "twice"),
                          ("USD/GBP\t0.7", "not quoted per 1 EUR"),
                          ("Currency pair\tDescription\tUnits per 1 USD\r\nUSD/EUR\tEuro\t0.85", "per 1 USD")):
            with self.assertRaises(clip.PasteError) as caught:
                clip.paste_fx("EUR", self.RATES, text)
            self.assertIn(why, str(caught.exception))


if __name__ == "__main__":
    unittest.main()
