"""The .xlsx report at bank scale (#1055): no call to Excel per cell, one input fingerprint."""

from __future__ import annotations

import re
import unittest
from pathlib import Path

from test_phase_clock import procedures

ROOT = Path(__file__).resolve().parent.parent
MAIN = ROOT / "src" / "workbook" / "M_Main.bas"


def code(body: str) -> str:
    """A procedure without its comment lines."""
    return "\n".join(line for line in body.splitlines() if not line.lstrip().startswith("'"))


class ReportSpeedTests(unittest.TestCase):
    def setUp(self) -> None:
        self.bodies = procedures(MAIN.read_text(encoding="cp1252"))

    def test_column_a_is_not_wrapped_one_cell_at_a_time(self) -> None:
        # Counting the values of each entire row, cell by cell, took 160 s for the trade
        # reconciliation of 100,000 legs (benchmark of fdab177).
        fit = code(self.bodies["FitReportColumns"])
        self.assertNotIn("CountA", fit)
        self.assertIn("WrapReportFirstColumn ReportSheet.UsedRange", fit)
        wrap = code(self.bodies["WrapReportFirstColumn"])
        self.assertIn("Values = UsedArea.Value2", wrap)
        self.assertNotRegex(wrap, r"For Each \w+ In ")

    def test_ratio_formats_are_not_set_one_cell_at_a_time(self) -> None:
        # One NumberFormat per cell took 99 s for the same reconciliation.
        table = code(self.bodies["WriteReportTable"])
        self.assertNotRegex(table, r"\.Cells\(i, c\)\.NumberFormat")
        self.assertIn("FormatReportRatios Block, Kinds, IsRatio", table)
        ratios = code(self.bodies["FormatReportRatios"])
        self.assertIn("Const MAX_ADDRESS   As Long = 255", ratios)
        self.assertEqual(len(re.findall(r"\.NumberFormat = RatioFormat", ratios)), 2)

    def test_the_export_holds_the_input_fingerprint_on_every_exit(self) -> None:
        # The checks and the Run sheet of the report fingerprinted the inputs twice: 17 s at
        # 100,000 legs. Every way out after the hold lets it go.
        for name in ("ExportReport", "ExportReport_Silent"):
            body = code(self.bodies[name])
            hold = body.index("CORE_Engine.HoldInputFingerprint")
            self.assertLess(hold, body.index("ReportProblem()"), name)
            lines = body[hold:].splitlines()
            for index, line in enumerate(lines):
                if re.match(r"\s+Exit (Sub|Function)\s*$", line):
                    self.assertIn("CORE_Engine.ReleaseInputFingerprint", lines[index - 1], name)
            handler = body[body.index("ErrorHandler:"):]
            self.assertIn("CORE_Engine.ReleaseInputFingerprint", handler, name)


if __name__ == "__main__":
    unittest.main()
