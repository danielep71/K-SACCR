"""The Calculator sheet of the workbook template (#848): tools/calculator_sheet.py.

The sheet's formulas are repeated in Python by ``calculator_sheet.evaluate``, which also gives the values the
template keeps. Here that mirror is compared with the expected results of the test fixtures of one netting
set with no CCP: every trade-level figure of any fixture (each trade alone in its netting set) and every
netting-set figure of the fixtures of one trade. The VBA test TEST_Calculator compares the sheet itself with the
engine in Excel.
"""
from __future__ import annotations

import dataclasses
import datetime
import json
import re
import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

import calculator_sheet as calc
import navigation_bar as bar
from cover_sheet import defined_names, sheet_list

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "tests" / "fixtures"
EXPECTED = ROOT / "tests" / "expected"
CLASSES = {"interest_rate": "IR", "foreign_exchange": "FX", "credit": "CR", "equity": "EQ", "commodity": "CO",
           "other": "OT"}
ROLES = {"none": "N", "client": "CLIENT", "clearing_member": "CM"}
TRADE_FIGURES = {"supervisory_delta": "delta", "adjusted_notional": "d", "lambda_shift": "lambda",
                 "supervisory_factor": "SF", "remaining_maturity": "M"}
SET_FIGURES = {"replacement_cost": "RC", "exposure_value": "EAD", "multiplier": "multiplier",
               "potential_future_exposure": "PFE", "aggregate_add_on": "AddOn", "margin_period_of_risk": "MPOR",
               "maturity_factor": "MF_U", "maturity_factor_margined": "MF_M", "cap_applied": "cap_applied"}
ADD_ON = "add_on."


def serial(text: str | None) -> int | None:
    if text is None:
        return None
    return (datetime.date.fromisoformat(text) - datetime.date(1899, 12, 30)).days


def inputs_of(trade: dict[str, Any], netting_set: dict[str, Any]) -> dict[str, object]:
    def text(value: object) -> str | None:
        return None if value is None else str(value)
    return {
        "AssetClass": CLASSES[str(trade["asset_class"])], "SubClass": text(trade["sub_class"]),
        "RiskFactor": text(trade["risk_factor"]), "Instrument": str(trade["instrument"]).capitalize()
        if trade["instrument"] != "cdo" else "CDO",
        "Direction": str(trade["direction"]).capitalize(), "OptionType": text(trade["option_type"]) and
        str(trade["option_type"]).capitalize(), "Nature": str(trade["nature"]).capitalize(),
        "Notional": trade["notional_amount"], "NotionalCcy": text(trade.get("notional_currency")),
        "MtM": trade["market_value_amount"], "MtMCcy": text(trade.get("market_value_currency")),
        "StartDate": serial(trade["start_date"]), "EndDate": serial(trade["end_date"]),
        "MaturityDate": serial(trade["maturity_date"]),
        "ExpiryDate": serial(trade["option_expiry_date"]),
        "Price": trade["underlying_price"], "Strike": trade["strike_price"], "Lambda": trade["lambda_price"],
        "Attachment": trade["attachment_rate"], "Detachment": trade["detachment_rate"],
        "Settlement": "STM" if trade["settlement_type"] == "settled_to_market" else "N",
        "NextReset": serial(trade["next_reset_date"]),
        "Margined": "Y" if netting_set["margined"] else "N",
        "ClearingRole": ROLES[str(netting_set["clearing_role"])],
        "RemarginBD": netting_set["remargin_period_business_days"],
        "LargeIlliquid": "Y" if netting_set["large_or_illiquid"] else "N",
        "Disputes": "Y" if netting_set["margin_disputes"] else "N",
        "MPOROverride": netting_set["mpor_override_business_days"],
        "VM": netting_set["variation_margin_net_amount"], "NICA": netting_set["independent_collateral_net_amount"],
        "TH": netting_set["threshold_amount"], "MTA": netting_set["minimum_transfer_amount"],
        "AlphaOverride": netting_set["alpha_factor"],
    }


class FixtureMirrorTests(unittest.TestCase):
    """The mirror of the sheet's formulas against the expected results of the fixtures."""

    template: calc.ParamsView

    @classmethod
    def setUpClass(cls) -> None:
        cls.template = calc.params_view(bar.Package(ROOT / calc.TEMPLATE))

    def view(self, fixture: dict[str, Any]) -> calc.ParamsView:
        values = dict(self.template.values)
        values["AsOfDate"] = serial(str(fixture["valuation_date"]))
        values["ReportingCcy"] = fixture["calculation_currency"]
        values.update(fixture["parameters"])
        return calc.ParamsView(values, self.template.table, {}, [])

    def fixtures(self) -> list[dict[str, Any]]:
        found = []
        for path in sorted(FIXTURES.glob("*.json")):
            fixture = json.loads(path.read_text(encoding="utf-8"))
            if fixture.get("kind") == "saccr-fixture" and fixture["netting_set"]["clearing_role"] in ROLES:
                found.append(fixture)
        return found

    def assert_close(self, got: object, output: dict[str, Any], label: str) -> None:
        if "text" in output:
            self.assertEqual(got, output["text"], label)
            return
        tolerance = output.get("tolerance") or {"absolute": 1e-6, "relative": 1e-9}
        want = float(output["value"])
        assert isinstance(got, (int, float)), label
        allowed = max(float(tolerance.get("absolute", 0)), float(tolerance.get("relative", 0)) * abs(want))
        self.assertLessEqual(abs(float(got) - want), allowed, "%s: %r against %r" % (label, got, want))

    def test_the_figures_of_the_fixtures(self) -> None:
        compared = 0
        for fixture in self.fixtures():
            view = self.view(fixture)
            trades = {str(t["id"]): t for t in fixture["trades"]}
            for path in sorted(EXPECTED.glob("%s.*.json" % fixture["id"])):
                expected = json.loads(path.read_text(encoding="utf-8"))
                column = 0 if expected["regime"] == "CRR" else 1
                for output in expected["outputs"]:
                    quantity = str(output["quantity"])
                    if "trade" in output and quantity in TRADE_FIGURES:
                        key = TRADE_FIGURES[quantity]
                        trade = trades[str(output["trade"])]
                    elif "trade" not in output and len(trades) == 1 and (
                            quantity in SET_FIGURES or quantity.startswith(ADD_ON)):
                        key = SET_FIGURES.get(quantity, "AddOn")
                        trade = next(iter(trades.values()))
                    else:
                        continue
                    values = calc.evaluate(inputs_of(trade, fixture["netting_set"]), view)
                    label = "%s %s %s" % (path.name, quantity, output.get("trade", ""))
                    with self.subTest(label):
                        self.assertNotIn(values["trade_check"][column], ("Enter a trade",), label)
                        if key not in ("lambda", "M", "SF"):
                            self.assertEqual(values["status"][column], "OK", label)
                        self.assert_close(values[key][column], output, label)
                        compared += 1
        self.assertGreaterEqual(compared, 25)

    def test_a_regime_reads_the_credit_row_of_the_other(self) -> None:
        example = calc.example_inputs() | {"AssetClass": "CR", "SubClass": "BBB", "EndDate": 47391}
        values = calc.evaluate(example, self.template)
        self.assertEqual(values["key"], ("CR_CQS3", "CR_BBB"))
        self.assertEqual(values["SF"][0], values["SF"][1])
        values = calc.evaluate(example | {"SubClass": "CQS1"}, self.template)
        self.assertEqual(values["key"], ("CR_CQS1", "CR_AAA"))

    def test_other_risks_are_crr_only(self) -> None:
        values = calc.evaluate(calc.example_inputs() | {"AssetClass": "OT", "RiskFactor": "X", "EndDate": None,
                                                        "MaturityDate": 47391}, self.template)
        self.assertEqual(values["status"][0], "OK")
        self.assertTrue(str(values["status"][1]).startswith("Not available under BCBS"))
        self.assertEqual(values["EAD"][1], "")

    def test_the_reason_of_a_rejected_check_is_shown_beside_it(self) -> None:
        # The check cells keep the full reason (Calc_Status reads it); the Rule and reference cell shows it (#1092).
        rule = calc.STEPS[0].rule
        other = calc.example_inputs() | {"AssetClass": "OT", "RiskFactor": "X", "EndDate": None, "MaturityDate": 47391}
        values = calc.evaluate(other, self.template)
        self.assertEqual(calc.reason_text(*values["trade_check"], rule),
                         "BCBS: Not available under BCBS: other risks are a CRR class")
        values = calc.evaluate(calc.example_inputs() | {"MtM": None}, self.template)
        self.assertEqual(values["status"], ("Enter the MtM",) * 2)
        self.assertEqual(calc.reason_text(*values["trade_check"], rule), "Enter the MtM")
        values = calc.evaluate(calc.example_inputs() | {"VM": -1000}, self.template)
        self.assertEqual(calc.reason_text(*values["set_check"], rule),
                         "CRR: VM posted on an unmargined set (CRR Art. 272(7a))")
        values = calc.evaluate(other | {"MtM": None}, self.template)
        self.assertEqual(calc.reason_text(*values["trade_check"], rule),
                         "CRR: Enter the MtM; BCBS: Not available under BCBS: other risks are a CRR class")
        for valid in (calc.example_inputs(), {}):
            values = calc.evaluate(valid, self.template)
            self.assertEqual(calc.reason_text(*values["trade_check"], rule), rule)

    def test_an_option_with_every_day_to_its_expiry_closed_is_rejected(self) -> None:
        # The engine refuses it (no counted day left); the Calculator must too, not divide by zero (#1081).
        as_of = float(self.template.values["AsOfDate"])  # type: ignore[arg-type]
        option = calc.example_inputs() | {"AssetClass": "EQ", "SubClass": "SINGLE", "RiskFactor": "X",
                                          "Instrument": "Option", "OptionType": "Call", "EndDate": None,
                                          "MaturityDate": as_of + 30, "ExpiryDate": as_of + 1,
                                          "Price": 100, "Strike": 100}
        open_day = calc.evaluate(option, self.template)
        self.assertEqual(open_day["status"], ("OK", "OK"))
        closed = dataclasses.replace(self.template, values=self.template.values | {"Calendar": "TABLE"},
                                     holidays=[as_of + 1])
        values = calc.evaluate(option, closed)
        self.assertEqual(values["status"], ("No counted day is left before the expiry",) * 2)
        self.assertEqual(values["EAD"], ("", ""))

    def test_a_currency_without_a_usable_rate_is_rejected(self) -> None:
        # The engine ignores a missing or non-positive rate (DIAG_FX_RATE) and rejects the trade; params_view keeps
        # only positive rates and the sheet's rate() falls through NA() to the same text (#1081).
        trade = calc.example_inputs() | {"NotionalCcy": "USD", "MtMCcy": "USD"}
        self.assertEqual(calc.evaluate(trade, self.template)["status"], ("OK", "OK"))
        view = dataclasses.replace(self.template, fx={k: v for k, v in self.template.fx.items() if k != "USD"})
        values = calc.evaluate(trade, view)
        self.assertEqual(values["status"], ("The notional currency is not in the FX rates of Params",) * 2)
        self.assertTrue(all(rate > 0 for rate in self.template.fx.values()))

    def test_the_fx_ranges_cover_the_rows_a_user_adds(self) -> None:
        self.assertEqual(calc.FX_ROWS, 200)  # FX_SPARE of tools/test_params_layout.py
        self.assertTrue(calc.FX_CODES.endswith("$C$263") and calc.FX_RATES.endswith("$E$263"))
        self.assertIn("Params!$E$64:$E$263", calc.rate("X"))
        self.assertIn("NA()", calc.rate("X"))  # a blank or zero rate falls to the reporting currency or the text

    def test_an_option_whose_row_has_no_volatility_is_rejected(self) -> None:
        # CORE_Engine.TradeDelta rejects it (supervisory volatility missing); the Calculator must not divide by 0.
        as_of = float(self.template.values["AsOfDate"])  # type: ignore[arg-type]
        option = calc.example_inputs() | {"AssetClass": "EQ", "SubClass": "SINGLE", "RiskFactor": "X",
                                          "Instrument": "Option", "OptionType": "Call", "EndDate": None,
                                          "MaturityDate": as_of + 30, "ExpiryDate": as_of + 20,
                                          "Price": 100, "Strike": 100}
        table = [(k, f, 0.0 if k.upper() == "EQ_SINGLE" else v, r) for k, f, v, r in self.template.table]
        self.assertNotEqual(table, self.template.table)
        values = calc.evaluate(option, dataclasses.replace(self.template, table=table))
        self.assertEqual(values["status"], ("The Params row has no supervisory option volatility",) * 2)
        self.assertEqual(values["EAD"], ("", ""))

    def test_an_fx_table_not_rebased_to_the_reporting_currency_is_refused(self) -> None:
        # LoadFXTable stops the run when the reporting currency's rate is not 1 (#1081).
        trade = calc.example_inputs()
        self.assertEqual(calc.evaluate(trade, self.template)["status"], ("OK", "OK"))
        view = dataclasses.replace(self.template, values=self.template.values | {"ReportingCcy": "USD"})
        self.assertIn("USD", view.fx)
        values = calc.evaluate(trade, view)
        self.assertEqual(values["status"], ("The rate of the reporting currency on Params must be 1",) * 2)
        self.assertEqual(values["EAD"], ("", ""))

    def test_a_next_reset_date_needs_the_settlement_type_stm(self) -> None:
        # ReadTradeSettlement rejects a reset date on a trade that is not STM (DIAG_TR_RESET_NONSTM, #1081).
        as_of = float(self.template.values["AsOfDate"])  # type: ignore[arg-type]
        trade = calc.example_inputs() | {"Settlement": "STM", "NextReset": as_of + 30}
        self.assertEqual(calc.evaluate(trade, self.template)["status"], ("OK", "OK"))
        for settlement in ("N", None):
            values = calc.evaluate(trade | {"Settlement": settlement}, self.template)
            self.assertEqual(values["status"], ("A next reset date needs the settlement type STM",) * 2)


class CalculatorSheetTests(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.folder)
        for path in (calc.TEMPLATE, bar.CONTRACT):
            (self.folder / path).parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(ROOT / path, self.folder / path)
        self.package = bar.Package(ROOT / calc.TEMPLATE)
        self.part = next(p for n, _, p in sheet_list(self.package) if n == calc.SHEET)
        self.xml = self.package.text(self.part)

    def test_committed_template_passes(self) -> None:
        self.assertEqual(calc.problems(ROOT), [])

    def test_write_is_idempotent(self) -> None:
        calc.write(self.folder)
        self.assertEqual((self.folder / calc.TEMPLATE).read_bytes(), (ROOT / calc.TEMPLATE).read_bytes())

    def test_a_changed_formula_is_found(self) -> None:
        package = bar.Package(self.folder / calc.TEMPLATE)
        package.put(self.part, self.xml.replace("SQRT(", "SQRT(1*", 1))
        package.write(self.folder / calc.TEMPLATE)
        self.assertTrue(any("not current" in p for p in calc.problems(self.folder)))

    def test_the_sheet_sits_before_test_catalogue_with_its_code_name(self) -> None:
        names = [name for name, _, _ in sheet_list(self.package)]
        self.assertEqual(names.index(calc.SHEET) + 1, names.index(calc.BEFORE))
        self.assertIn('codeName="%s"' % calc.CODE_NAME, self.xml)
        self.assertTrue((ROOT / "src" / "workbook" / ("%s.cls" % calc.CODE_NAME)).is_file())

    def test_every_input_and_output_has_its_name(self) -> None:
        names = defined_names(self.package.text("xl/workbook.xml"))
        for field in calc.TRADE_FIELDS + calc.NETTING_SET_FIELDS:
            self.assertEqual(names[calc.name(field.name)], "%s!$D$%d" % (calc.SHEET, calc.INPUT_ROWS[field.name]))
        for output, key in calc.OUTPUT_NAMES.items():
            row = calc.STEP_ROWS[key]
            self.assertEqual(names[output], "%s!$G$%d:$H$%d" % (calc.SHEET, row, row))

    def test_no_formula_calls_the_workbook_macros(self) -> None:
        formulas = re.findall(r"<f>([^<]*)</f>", self.xml)
        self.assertGreater(len(formulas), 2 * len(calc.STEPS))
        for formula in formulas:
            self.assertNotRegex(formula, r"\bSACCR_|\b_xl", formula[:80])

    def test_the_inputs_are_the_only_unlocked_cells(self) -> None:
        styles = self.package.text("xl/styles.xml")
        xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)",
                         re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", styles, re.S).group(1), re.S)  # type: ignore[union-attr]
        unlocked = {cell for cell, style in re.findall(r'<c r="([A-Z]+\d+)" s="(\d+)"', self.xml)
                    if 'locked="0"' in xfs[int(style)]}
        self.assertEqual(unlocked, {"D%d" % row for row in calc.INPUT_ROWS.values()})

    def test_the_cached_values_are_those_of_the_example(self) -> None:
        values = calc.evaluate(calc.example_inputs(), calc.params_view(self.package))
        self.assertEqual(values["status"], ("OK", "OK"))
        ead = re.search(r'<c r="G%d"[^>]*><f>[^<]*</f><v>([^<]*)</v>' % calc.STEP_ROWS["EAD"], self.xml)
        assert ead is not None
        self.assertAlmostEqual(float(ead.group(1)), float(str(values["EAD"][0])), places=6)

    def test_the_check_rows_and_the_inputs_beside_them_keep_the_row_height(self) -> None:
        # A reason no longer has to fit in the narrow regime columns (#1092).
        heights = {int(row): float(height) for row, height in re.findall(r'<row r="(\d+)"[^>]* ht="([^"]+)"', self.xml)}
        rows = [calc.STEP_ROWS[key] for key in calc.CHECK_ROWS]
        self.assertEqual(rows, [calc.TRADE_ROW, calc.TRADE_ROW + 1, calc.TRADE_ROW + 2])
        for row in rows:
            self.assertEqual(heights[row], calc.ROW_HEIGHT, row)
        for step in calc.STEPS:
            # The other rows keep the height their rule needs; the rule of a check row fits on one line.
            needed = calc.lines(step.rule, calc.RULE_CHARS) * 11.0 + 4
            self.assertEqual(heights[calc.STEP_ROWS[step.key]], max(calc.ROW_HEIGHT, needed), step.key)
            if step.key in calc.CHECK_ROWS:
                self.assertLessEqual(len(step.rule), calc.RULE_CHARS, step.key)

    def test_a_check_cell_shows_rejected_and_its_row_the_reason(self) -> None:
        checks = "G%d:H%d" % (calc.STEP_ROWS[calc.CHECK_ROWS[0]], calc.STEP_ROWS[calc.CHECK_ROWS[-1]])
        rule = re.search(r'<conditionalFormatting sqref="%s"><cfRule type="expression" dxfId="(\d+)" priority="1">'
                         r'<formula>AND\(G7&lt;&gt;"OK",G7&lt;&gt;"Enter a trade"\)</formula>' % checks, self.xml)
        assert rule is not None
        styles = self.package.text("xl/styles.xml")
        dxfs = re.findall(r"<dxf>.*?</dxf>", re.search(r"<dxfs\b[^>]*>(.*?)</dxfs>", styles, re.S).group(1), re.S)  # type: ignore[union-attr]
        self.assertIn('formatCode=";;;&quot;Rejected&quot;"', dxfs[int(rule.group(1))])
        for step in calc.STEPS:
            row = calc.STEP_ROWS[step.key]
            cell = re.search(r'<c r="I%d"[^>]*>(.*?)</c>' % row, self.xml)
            assert cell is not None
            if step.key in calc.REASON_ROWS:
                self.assertIn("<f>%s</f>" % escape(calc.reason_formula(row, step.rule)), cell.group(1))
                self.assertIn("<v>%s</v>" % escape(step.rule), cell.group(1))
            else:
                self.assertNotIn("<f>", cell.group(1), step.key)

    def test_home_and_readme_list_it(self) -> None:
        with zipfile.ZipFile(ROOT / calc.TEMPLATE) as package:
            parts = {name: part for name, _, part in sheet_list(self.package)}
            home = package.read(parts["Home"]).decode("utf-8")
            readme = package.read(parts["README"]).decode("utf-8")
        self.assertIn("location=\"'%s'!A1\"" % calc.SHEET, home)
        strings = calc.Strings(self.package.text("xl/sharedStrings.xml"))
        self.assertIsNotNone(calc.list_row(readme, strings, "C", calc.SHEET))
        card = calc.list_row(readme, strings, "C", "Reference card")
        assert card is not None
        self.assertIn('HYPERLINK("#README!C%d"' % card, readme)


if __name__ == "__main__":
    unittest.main()
