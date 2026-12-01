"""Tests of tools/preview_params.py (#871): the template's parameters for the desktop preview."""
from __future__ import annotations

import io
import json
import shutil
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from typing import Any

import preview_params as tool

ROOT = Path(__file__).resolve().parents[1]


class PreviewParamsTests(unittest.TestCase):
    data: dict[str, Any]

    @classmethod
    def setUpClass(cls) -> None:
        cls.data = tool.build(ROOT)

    def test_the_committed_file_is_what_the_template_gives(self) -> None:
        committed = (ROOT / tool.OUTPUT).read_text(encoding="utf-8")
        self.assertEqual(committed, tool.render(self.data))

    def test_run_settings_are_the_users_choices_in_order(self) -> None:
        codes = [item["code"] for item in self.data["run_settings"]]
        self.assertEqual(codes, list(tool.RUN_SETTINGS))
        settings = {item["code"]: item for item in self.data["run_settings"]}
        self.assertRegex(settings["AsOfDate"]["value"], r"^\d{4}-\d{2}-\d{2}$")
        self.assertEqual(settings["Regime"]["choices"], ["CRR", "BCBS"])
        self.assertIn("365", settings["YearConvention"]["choices"])
        self.assertIn("TABLE", settings["Calendar"]["choices"])

    def test_parameters_have_a_value_and_a_reference(self) -> None:
        codes = [item["code"] for item in self.data["parameters"]]
        self.assertEqual(codes, list(tool.PARAMETERS))
        for item in self.data["parameters"]:
            with self.subTest(code=item["code"]):
                self.assertNotIn(item["value"], (None, ""))
                self.assertTrue(item["description"])
        alpha = next(item for item in self.data["parameters"] if item["code"] == "Alpha")
        self.assertEqual(alpha["value"], 1.4)
        self.assertIn("CRE52.1", alpha["reference"])
        offset = next(item for item in self.data["parameters"] if item["code"] == "IRBucketOffset")
        self.assertIs(offset["value"], True)

    def test_the_factor_and_fx_tables_are_complete(self) -> None:
        keys = [row["key"] for row in self.data["sf_table"]]
        self.assertEqual(keys[:2], ["IR", "FX"])
        self.assertEqual(len(keys), len(set(keys)))
        self.assertTrue(all(isinstance(row["factor"], (int, float)) for row in self.data["sf_table"]))
        codes = [row["code"] for row in self.data["fx_table"]]
        self.assertEqual(codes[0], "EUR")
        self.assertEqual(self.data["fx_table"][0]["units_per_reporting_ccy"], 1)
        self.assertEqual(len(codes), len(set(codes)))
        self.assertTrue(self.data["fx_source"])
        self.assertIsInstance(self.data["holidays"], list)

    def test_the_reporting_currency_offers_the_currency_list(self) -> None:
        # The list of the Lists sheet (#875): the euro first, then the others by code, with their names.
        codes = [row["code"] for row in self.data["currencies"]]
        self.assertEqual(len(codes), 30)
        self.assertEqual(codes[0], "EUR")
        self.assertEqual(codes[1:], sorted(codes[1:]))
        self.assertTrue(all(row["name"] for row in self.data["currencies"]))
        settings = {item["code"]: item for item in self.data["run_settings"]}
        self.assertEqual(settings["ReportingCcy"]["choices"], codes)
        self.assertIn(settings["ReportingCcy"]["value"], codes)

    def test_check_fails_on_a_stale_file_and_passes_on_the_right_one(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            (root / tool.TEMPLATE).parent.mkdir(parents=True)
            shutil.copyfile(ROOT / tool.TEMPLATE, root / tool.TEMPLATE)
            (root / tool.OUTPUT).parent.mkdir(parents=True)
            with redirect_stdout(io.StringIO()):
                self.assertEqual(tool.main(["--root", str(root), "--check"]), 1)
                self.assertEqual(tool.main(["--root", str(root)]), 0)
                self.assertEqual(tool.main(["--root", str(root), "--check"]), 0)
            stale = json.loads((root / tool.OUTPUT).read_text(encoding="utf-8"))
            stale["parameters"][0]["value"] = 1.5
            (root / tool.OUTPUT).write_text(tool.render(stale), encoding="utf-8")
            with redirect_stdout(io.StringIO()):
                self.assertEqual(tool.main(["--root", str(root), "--check"]), 1)


if __name__ == "__main__":
    unittest.main()
