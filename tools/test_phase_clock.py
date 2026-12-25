"""The phase clock of Run SA-CCR (#917, #1054) marks phases inside ExecuteOperation only."""

from __future__ import annotations

import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
MAIN = ROOT / "src" / "workbook" / "M_Main.bas"


def procedures(text: str) -> dict[str, str]:
    """The body of each procedure of a module, by name."""
    pattern = re.compile(
        r"^(?:Public |Private |Friend )?(?:Static )?(Sub|Function|Property (?:Get|Let|Set)) (\w+)(.*?)^End \1",
        re.MULTILINE | re.DOTALL)
    return {match.group(2): match.group(0) for match in pattern.finditer(text)}


class PhaseClockTests(unittest.TestCase):
    def setUp(self) -> None:
        self.bodies = procedures(MAIN.read_text(encoding="cp1252"))

    def test_only_execute_operation_ends_a_phase(self) -> None:
        # A helper that other macros call too, such as RestoreSettings, would write a phase of
        # Run SA-CCR into the benchmark lines of the imports and of Record run.
        callers = sorted(name for name, body in self.bodies.items()
                         if name != "MarkPhase" and re.search(r"^\s+MarkPhase ", body, re.MULTILINE))
        self.assertEqual(callers, ["ExecuteOperation"])

    def test_the_end_of_an_operation_is_timed_in_parts(self) -> None:
        body = self.bodies["ExecuteOperation"]
        marks = re.findall(r'^\s+MarkPhase "([\w-]+)"', body, re.MULTILINE)
        self.assertEqual(marks[-5:], ["finish-filters", "finish-progress", "finish-status",
                                      "finish-calculation", "finish"])
        # The fingerprints are held around the status cells and the return of the settings.
        clean_up = body[body.index("CleanUp:"):]
        # After the return of automatic calculation, the inputs are compared with the held ones
        # before the hold ends (a volatile input may have changed, Codex on #1060).
        order = [clean_up.index(step) for step in ("HoldStatusFingerprints", "RefreshResultsStatus",
                                                   "RestoreSettings(", 'MarkPhase "finish-calculation"',
                                                   "RecheckStatusFingerprints SavedCalculation",
                                                   "ReleaseStatusFingerprints")]
        self.assertEqual(order, sorted(order))


    def test_the_recheck_runs_only_when_a_fingerprint_is_held(self) -> None:
        # Validate inputs and Clear outputs ask for no fingerprint: comparing would compute the
        # input fingerprint twice for nothing (4.2 s at 100,000 legs, benchmark of e6e904d).
        body = self.bodies["RecheckStatusFingerprints"]
        guard = body.index("If Not CORE_Engine.InputFingerprintHeld() Then Exit Sub")
        self.assertLess(guard, body.index("HeldInputs = CORE_Engine.InputFingerprint()"))

    def test_the_recheck_refreshes_the_status_cells_in_manual_calculation(self) -> None:
        # Back in automatic calculation, Range.Calculate left Results C5 with the stale held
        # fingerprint (traced on the runner, full quick check of 559e351): the refresh runs in
        # manual calculation and automatic calculation returns after it.
        body = self.bodies["RecheckStatusFingerprints"]
        branch = body[body.index("If Changed Then"):]
        order = [branch.index(step) for step in ("Application.Calculation = xlCalculationManual",
                                                 "RefreshResultsStatus",
                                                 "Application.Calculation = SavedCalculation")]
        self.assertEqual(order, sorted(order))
        failed = body[body.index("Failed:"):]
        self.assertIn("Application.Calculation = SavedCalculation", failed)


if __name__ == "__main__":
    unittest.main()
