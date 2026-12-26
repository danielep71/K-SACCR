"""The .xlsx report at bank scale (#1055): no call to Excel per cell, one input fingerprint."""

from __future__ import annotations

import re
import unittest
from pathlib import Path

from test_phase_clock import procedures

ROOT = Path(__file__).resolve().parent.parent
MAIN = ROOT / "src" / "workbook" / "M_Main.bas"
REPORT_TESTS = ROOT / "tests" / "modules" / "TEST_Report.bas"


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

    def test_the_export_holds_the_fingerprints_on_every_exit(self) -> None:
        # The checks and the Run sheet of the report fingerprinted the inputs and the outputs
        # twice: 17 s of the Run sheet at 100,000 legs (benchmark of fdab177), 14 s still after
        # the input fingerprint alone was held (benchmark of 26f681f). Every way out after the
        # hold lets them go.
        for name in ("ExportReport", "ExportReport_Silent"):
            body = code(self.bodies[name])
            hold = body.index("HoldReportFingerprints")
            self.assertLess(hold, body.index("ReportProblem()"), name)
            lines = body[hold:].splitlines()
            for index, line in enumerate(lines):
                if re.match(r"\s+Exit (Sub|Function)\s*$", line):
                    self.assertIn("ReleaseReportFingerprints", lines[index - 1], name)
            handler = body[body.index("ErrorHandler:"):]
            self.assertIn("ReleaseReportFingerprints", handler, name)

    def test_both_fingerprints_are_held_and_let_go_together(self) -> None:
        hold = code(self.bodies["HoldReportFingerprints"])
        release = code(self.bodies["ReleaseReportFingerprints"])
        self.assertIn("CORE_Engine.HoldInputFingerprint", hold)
        self.assertIn("mHoldOutputs = True", hold)
        self.assertIn("CORE_Engine.ReleaseInputFingerprint", release)
        self.assertIn("mHoldOutputs = False", release)
        output = code(self.bodies["OutputFingerprint"])
        # The held value is given before the sheets are read, and kept once computed.
        self.assertLess(output.index("OutputFingerprint = mHeldOutputs"), output.index("OutputTableLines()"))
        self.assertIn("If mHoldOutputs Then mHeldOutputs = OutputFingerprint", output)


class ReconciliationReportCaseTests(unittest.TestCase):
    def test_the_bank_inputs_come_back_when_the_case_raises(self) -> None:
        # The case clears and rewrites the first ten BankTrades rows and the scale and
        # tolerances, which TEST_CaseRunner does not restore: an error in the export or the
        # read-back must not leave them changed (Codex review of #1063).
        body = code(procedures(REPORT_TESTS.read_text(encoding="cp1252"))["CheckReconciliationReport"])
        handler_at = body.index("On Error GoTo RestoreBank")
        self.assertLess(body.index("SavedSettings = Array("), handler_at)
        self.assertLess(handler_at, body.index(".ClearContents"))
        handler = body[body.index("\nRestoreBank:"):]
        for restored in ("BT_NCOLS).Formula = SavedTable", "NamedCell(NM_BT_SCALE).Formula = SavedSettings(0)",
                         "NamedCell(NM_BT_ABSTOL).Formula = SavedSettings(1)",
                         "NamedCell(NM_BT_RELTOL).Formula = SavedSettings(2)", "Report.Close SaveChanges:=False"):
            self.assertIn(restored, handler)
        self.assertIn("Err.Raise ErrorNumber, ErrorSource, ErrorText", handler)
        # Nothing between the hold and the handler turns it off.
        self.assertNotIn("On Error GoTo 0", body[handler_at:body.index("\nRestoreBank:")])
        # The way out without an error leaves before the handler.
        self.assertRegex(body[:body.index("\nRestoreBank:")], r"\n\s+Exit Sub\s*$")


if __name__ == "__main__":
    unittest.main()
