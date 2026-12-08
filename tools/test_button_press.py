"""The pressed look of the sheet buttons and the suite that clicks them (#928).

Every macro a shape of the template runs starts with M_Main.PressFeedback and M_Main.ClickDeferred, which move the
clicked shape for an instant and run the command once Excel has drawn it back. TEST_Buttons simulates the clicks by
calling the macro by name, never through the OnAction text, and only for a shape bound to this workbook. These tests
hold the source to those rules, the offset to 2 px, and the suite's tables and counts to the template and the policy.
"""

from __future__ import annotations

import json
import re
import unittest
import zipfile
from pathlib import Path

import test_template_buttons as template_buttons

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
MODULES = {"M_Main": ROOT / "src" / "workbook" / "M_Main.bas",
           "M_FormulaTest": ROOT / "src" / "workbook" / "M_FormulaTest.bas"}
WORKBOOK_EVENTS = ROOT / "src" / "workbook" / "ThisWorkbook.cls"
SUITE = ROOT / "tests" / "modules" / "TEST_Buttons.bas"
POLICY = ROOT / ".github" / "excel-evidence-policy.json"
PX_TO_POINTS = 0.75  # 96 dpi
# The button macros a simulated click may not run: each opens a file dialog first.
DIALOG_MACROS = {"ImportNettingSetsCsv", "ImportTradesCsv", "ImportCounterpartiesCsv", "ImportBankNettingSetsCsv",
                 "ImportBankTradesCsv", "ExportCounterpartiesCsvTemplate", "ExportBankNettingSetsCsvTemplate",
                 "ExportBankTradesCsvTemplate", "ExportImportSpecification"}


def read(path: Path) -> str:
    return path.read_text(encoding="cp1252")


def procedure(source: str, kind: str, name: str) -> str:
    """The text of a procedure, from its signature to its End line."""
    body = re.search(rf"(?ms)^(?:Public |Private )?{kind} {name}\(.*?^End {kind}", source)
    assert body is not None, f"no {kind} {name}"
    return body.group(0)


def code_lines(text: str) -> list[str]:
    """The statements of a procedure, without comments and blank lines."""
    return [line.strip() for line in text.splitlines() if line.strip() and not line.lstrip().startswith("'")]


def template_macros() -> set[str]:
    """Every macro a shape of the template runs."""
    with zipfile.ZipFile(TEMPLATE) as package:
        found: set[str] = set()
        for part in package.namelist():
            if re.fullmatch(r"xl/drawings/drawing\d+\.xml", part):
                found.update(re.findall(r'macro="\[0\]!(\w+)"', package.read(part).decode("utf-8")))
    return found


def module_of(macro: str) -> str:
    for module, path in MODULES.items():
        if re.search(rf"(?m)^Public Sub {macro}\(\)", read(path)):
            return module
    raise AssertionError(f"no button macro {macro}")


def constant(source: str, name: str) -> float:
    found = re.search(rf"Private Const {name}\s+As Double = ([\d.]+)", source)
    assert found is not None, name
    return float(found.group(1))


class ButtonMacroTests(unittest.TestCase):
    def test_every_button_macro_presses_before_its_command(self) -> None:
        macros = template_macros()
        self.assertGreaterEqual(len(macros), 20)
        for macro in sorted(macros):
            with self.subTest(macro=macro):
                module = module_of(macro)
                lines = [line for line in code_lines(procedure(read(MODULES[module]), "Sub", macro))[1:-1]
                         if not line.startswith(("Dim ", "Const ", "On Error GoTo "))]
                prefix = "" if module == "M_Main" else "M_Main."
                self.assertEqual(lines[:2], ["PressFeedback",
                                             f'If {prefix}ClickDeferred("{module}.{macro}") Then Exit Sub'])

    def test_press_feedback_is_silent_safe_and_releases_on_error(self) -> None:
        body = procedure(read(MODULES["M_Main"]), "Sub", "PressFeedback")
        lines = code_lines(body)
        self.assertIn("If Not gSilent And VBA.LenB(mDeferredMacro) = 0 Then", lines)
        self.assertIn("On Error GoTo ErrorHandler", lines)
        handler = lines[lines.index("ErrorHandler:"):]
        self.assertIn("ReleaseShape", handler)
        self.assertNotIn("Err.Raise", body)
        press = lines.index("PressShape Target")
        self.assertEqual(lines[press:press + 6], ["PressShape Target", "HoldFor PRESS_HOLD_SECONDS", "ReleaseShape",
                                                  "RestoreSavedAfterPress WasSaved, ChangesBefore",
                                                  "Application.ScreenRefresh", "HoldFor PRESS_REDRAW_SECONDS"])

    def test_release_forgets_the_shape_before_restoring_it(self) -> None:
        lines = code_lines(procedure(read(MODULES["M_Main"]), "Sub", "ReleaseShape"))
        self.assertLess(lines.index("Set mPressedShape = Nothing"), lines.index("Target.Left = mPressedLeft"))
        press = code_lines(procedure(read(MODULES["M_Main"]), "Sub", "PressShape"))
        self.assertEqual(press[2], "ReleaseShape")

    def test_clicked_shape_ignores_whole_groups_and_other_callers(self) -> None:
        body = procedure(read(MODULES["M_Main"]), "Function", "ClickedShape")
        self.assertIn("Item.GroupItems(ShapeName)", body)
        self.assertIn("If Found.Type <> msoGroup Then Set ClickedShape = Found", body)
        self.assertIn("If VBA.LenB(ShapeName) = 0 Then Exit Function", body)

    def test_press_feedback_keeps_the_saved_state(self) -> None:
        # Moving the shape marks the workbook as changed; the press gives back the state it had before.
        # A cell changed during the press keeps its mark: the state comes back only when no change was counted (#956).
        source = read(MODULES["M_Main"])
        lines = code_lines(procedure(source, "Sub", "PressFeedback"))
        self.assertLess(lines.index("WasSaved = ThisWorkbook.Saved"), lines.index("PressShape Target"))
        self.assertLess(lines.index("ChangesBefore = mSheetChanges"), lines.index("PressShape Target"))
        self.assertNotIn("If WasSaved Then ThisWorkbook.Saved = True", lines)
        restores = [index for index, line in enumerate(lines)
                    if line == "RestoreSavedAfterPress WasSaved, ChangesBefore"]
        self.assertEqual(len(restores), 2)
        self.assertEqual(lines[restores[0] - 1], "ReleaseShape")
        self.assertEqual(lines[restores[1] - 1], "ReleaseShape")
        restore = code_lines(procedure(source, "Sub", "RestoreSavedAfterPress"))
        self.assertIn("If WasSaved And mSheetChanges = ChangesBefore Then ThisWorkbook.Saved = True", restore)
        event = code_lines(procedure(read(WORKBOOK_EVENTS), "Sub", "Workbook_SheetChange"))
        self.assertEqual(event[1], "M_Main.NoteSheetChange")

    def test_click_deferred_runs_the_macro_of_this_workbook_once(self) -> None:
        body = procedure(read(MODULES["M_Main"]), "Function", "ClickDeferred")
        # OnTime rounds its time to the nearest second: the first whole second at least the delay ahead.
        self.assertIn("RunSecond = -VBA.Int(-(VBA.Timer + CLICK_DELAY_SECONDS))", body)
        self.assertIn("Application.OnTime VBA.Date + RunSecond / 86400#", body)
        self.assertIn("ThisWorkbook.Name", body)
        lines = code_lines(body)
        self.assertLess(lines.index("If VBA.LenB(mDeferredMacro) > 0 Then"), lines.index("mDeferredMacro = MacroName"))

    def test_help_shows_no_message_box_in_silent_mode(self) -> None:
        lines = code_lines(procedure(read(MODULES["M_Main"]), "Sub", "ShowSheetHelp"))
        self.assertLess(lines.index("PressFeedback"), lines.index("Set Sheet = ActiveSheet"))
        box = [index for index, line in enumerate(lines) if line.startswith("MsgBox ")]
        self.assertEqual(len(box), 1)
        self.assertEqual(lines[box[0] - 3:box[0]], ["If gSilent Then", "Notify HelpText, vbInformation", "Else"])

    def test_the_offset_is_two_pixels_in_production_and_in_the_suite(self) -> None:
        offset = constant(read(MODULES["M_Main"]), "PRESS_OFFSET_POINTS")
        self.assertEqual(offset, 2 * PX_TO_POINTS)
        self.assertEqual(constant(read(SUITE), "PRESS_OFFSET_POINTS"), offset)


class ButtonSuiteTests(unittest.TestCase):
    def setUp(self) -> None:
        self.suite = read(SUITE)

    def test_a_click_never_runs_the_on_action_text(self) -> None:
        self.assertNotIn("Application.Run", "\n".join(code_lines(self.suite)))
        lines = code_lines(procedure(self.suite, "Sub", "ClickButton"))
        self.assertLess(lines.index("If Not BoundHere(Button) Then"), lines.index("RunMacro MacroOf(Button)"))
        self.assertLess(lines.index("Sheet.Activate"), lines.index("RunMacro MacroOf(Button)"))

    def test_the_simulated_clicks_are_button_macros_without_a_file_dialog(self) -> None:
        body = procedure(self.suite, "Sub", "RunMacro")
        calls = re.findall(r'Case "(\w+)"\r?\n\s*(M_\w+)\.(\w+)\r?\n', body)
        self.assertTrue(calls)
        macros = template_macros()
        for name, module, called in calls:
            with self.subTest(macro=name):
                self.assertEqual(name, called)
                self.assertIn(name, macros)
                self.assertNotIn(name, DIALOG_MACROS)
                self.assertEqual(module, module_of(name))
        self.assertEqual({name for name, _, _ in calls}, macros - DIALOG_MACROS)

    def test_the_command_table_is_the_template_s(self) -> None:
        table = re.search(r'Private Const COMMANDS As String = _\r?\n(.*?)\r?\n\r?\n', self.suite, re.S)
        assert table is not None
        text = "".join(re.findall(r'"([^"]*)"', table.group(1)))
        found = dict(entry.split("=", 1) for entry in text.split("|"))
        expected = {}
        for sheet, buttons in template_buttons.EXPECTED.items():
            commands = [f"{name}:{macro}" for name, macro, _, _ in buttons if name != "btn_Help"]
            if commands:
                expected[sheet] = ",".join(commands)
        self.assertEqual(found, expected)

    def test_the_help_place_is_the_template_s(self) -> None:
        self.assertEqual(constant(self.suite, "HELP_LEFT_POINTS"), template_buttons.HELP_LEFT_PX * PX_TO_POINTS)
        self.assertEqual(constant(self.suite, "HELP_TOP_POINTS"), template_buttons.HELP_TOP_PX * PX_TO_POINTS)

    def test_the_counts_match_the_source_the_usage_and_the_policy(self) -> None:
        cases = int(re.search(r"EXPECTED_CASES\s+As Long = (\d+)", self.suite).group(1))  # type: ignore[union-attr]
        checks = int(re.search(r"EXPECTED_CHECKS\s+As Long = (\d+)", self.suite).group(1))  # type: ignore[union-attr]
        lines = code_lines(self.suite)
        self.assertEqual(sum(line.startswith("TEST_Kit.BeginCase ") for line in lines), cases)
        self.assertEqual(sum(line.startswith("TEST_Kit.Check ") for line in lines), checks)
        self.assertIn(f"RESULT=PASS; cases={cases}; checks={checks}; failures=0; restore=PASS.", self.suite)
        policy = json.loads(POLICY.read_text(encoding="utf-8"))
        spec = next(item for item in policy["suites"] if item["entry_point"] == "TEST_Buttons.RunButtonTests")
        self.assertEqual((spec["cases"], spec["checks"]["64-bit"], spec["checks"]["32-bit"]), (cases, checks, checks))

    def test_no_check_runs_inside_a_loop(self) -> None:
        depth = 0
        for line in code_lines(self.suite):
            if re.match(r"(For|Do)\b", line):
                depth += 1
            elif re.match(r"(Next|Loop)\b", line):
                depth -= 1
            elif line.startswith("TEST_Kit.Check "):
                self.assertEqual(depth, 0, line)


if __name__ == "__main__":
    unittest.main()
