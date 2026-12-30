"""Offline tests of tools/Build-SACCR-Example.ps1, the pseudo-real example workbook (#1093): its expected figures
are those of the run of the files the pseudo-real README records, it drives only the public silent entry points
of the production workbook in the README's order, and it refuses to build over a file. The PowerShell tests run in
PowerShell 7 (pwsh) and are skipped where it is not installed; no Excel is needed."""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
ROOT = TOOLS.parent
SCRIPT = TOOLS / "Build-SACCR-Example.ps1"
README = ROOT / "examples" / "pseudo-real" / "README.md"
PWSH = shutil.which("pwsh")


def script_text() -> str:
    return SCRIPT.read_text(encoding="utf-8-sig")


def expected_figures() -> dict[str, str]:
    """The $Expected table of the script, name to value as written (quotes removed)."""
    block = re.search(r"^\$Expected = \[ordered\]@\{\n(.*?)^\}", script_text(), re.M | re.S)
    assert block, "no $Expected table"
    return {name: value.strip('"') for name, value in re.findall(r"^\s+(\w+)\s+=\s+(\S+)\s*$", block[1], re.M)}


def readme_row(figure: str) -> str:
    """The value of a row of the table "A run of the files" of the pseudo-real README."""
    section = README.read_text(encoding="utf-8").split("## 📊 A run of the files", 1)[1].split("\n## ", 1)[0]
    match = re.search(r"^\| " + re.escape(figure) + r" \| (.+) \|$", section, re.M)
    assert match, figure
    return re.sub(r"(?<=\d),(?=\d{3})", "", match[1])


class ExpectedFiguresTests(unittest.TestCase):
    def test_the_figures_are_those_of_the_recorded_run_of_the_files(self) -> None:
        figures = expected_figures()
        rows = readme_row("Rows imported")
        for name, label in (("Counterparties", "counterparties"), ("NettingSets", "netting sets"),
                            ("Trades", "legs"), ("BankNettingSets", "bank netting sets"), ("BankTrades", "bank legs"),
                            ("RunHistory", "`RunHistory`"), ("ResultsHistory", "`ResultsHistory`")):
            with self.subTest(figure=name):
                self.assertRegex(rows, r"(?:^|[;,] |and )" + figures[name] + " " + re.escape(label) + r"(?:[,;]| and| rows|$)")
        used = readme_row("Legs and economic trades used")
        self.assertEqual(used, f"{figures['Trades']} of {figures['Trades']}; "
                               f"{figures['EconomicTrades']} of {figures['EconomicTrades']}")
        self.assertEqual(readme_row("Netting sets"),
                         f"{figures['CrrNettingSets']} CRR and {figures['BcbsNettingSets']} BCBS, none incomplete")
        self.assertEqual(readme_row("Total EAD"), f"CRR {figures['TotalEadCrr']}; BCBS {figures['TotalEadBcbs']} (EUR)")
        checks = readme_row("Checks, after Validate inputs and after the run")
        self.assertTrue(checks.startswith(f"{figures['Errors']} errors; {figures['Warnings']} warnings"), checks)
        self.assertIn(f"; {figures['Infos']} INFO lines", checks)

    def test_the_history_and_the_reporting_date_are_those_of_the_files(self) -> None:
        figures = expected_figures()
        text = README.read_text(encoding="utf-8")
        # Four recorded quarters of both regimes in the file, and the run of the reporting date as the fifth CRR period.
        self.assertIn("a history of four\nrecorded quarters", text)
        self.assertEqual(int(figures["RunHistory"]), 2 * 4)
        self.assertEqual(int(figures["CrrPeriods"]), 4 + 1)
        self.assertIn(f"(**{figures['ReportingDate']}**) and regime (**CRR**)", text)


class StepsTests(unittest.TestCase):
    def test_the_files_are_loaded_in_the_order_of_the_readme_then_run_and_recorded(self) -> None:
        text = script_text()
        build = text[text.index("# 2. A copy of the release workbook"):]
        order = ['@("Counterparties")', '@("NettingSets", "Trades")',
                 '"M_Main.ValidateStaging_Silent"', '"M_Main.CommitStaging_Silent"', '"M_Main.ClearStaging_Silent"',
                 '@("BankNettingSets", "BankTrades")', '"M_Main.ImportRunHistory_Silent"',
                 '"M_Main.ImportResultsHistory_Silent"', '"M_Main.RunSACCR_Silent"', '"M_Main.RecordRun_Silent"',
                 'Save-OnCover $excel $book -Private']
        positions = [build.index(item) for item in order]
        self.assertEqual(positions, sorted(positions))
        # The detail of a history needs its totals (README, step 4), and the record needs a current run.
        self.assertLess(build.index("ImportRunHistory_Silent"), build.index("ImportResultsHistory_Silent"))

    def test_only_the_public_entry_points_of_the_production_workbook_are_run(self) -> None:
        macros = set(re.findall(r'"(\w+\.\w+)"', script_text()))
        called = {macro for macro in macros if macro.startswith(("M_", "TEST_", "CORE_", "SACCR_"))}
        self.assertTrue(called)
        self.assertEqual({macro for macro in called if not macro.startswith("M_Main.")}, set())
        public = set(re.findall(r"^Public Function (\w+)\(",
                                (ROOT / "src" / "workbook" / "M_Main.bas").read_text(encoding="cp1252"), re.M))
        for macro in sorted(called):
            with self.subTest(macro=macro):
                self.assertIn(macro.split(".", 1)[1], public)

    def test_the_example_is_saved_without_personal_information_after_the_checks(self) -> None:
        text = script_text()
        self.assertIn("$Workbook.RemovePersonalInformation = $true", text)
        self.assertIn('$cover = $Workbook.Worksheets.Item("Cover")', text)
        # The save comes only when every check passed, and the release workbook is copied, never saved over.
        self.assertIn("if ($script:failures -eq 0) {\n        Save-OnCover $excel $book -Private", text)
        self.assertIn("Copy-Item -LiteralPath $WorkbookPath -Destination $OutputPath", text)


def run_script(*arguments: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run([str(PWSH), "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), *arguments],
                          capture_output=True, text=True, check=False, env={**os.environ})


@unittest.skipUnless(PWSH, "PowerShell 7 (pwsh) is not installed")
class ScriptTests(unittest.TestCase):
    def test_the_script_parses_and_no_variable_shadows_a_parameter_in_another_case(self) -> None:
        body = r"""
$found = @()
$errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($env:BUILD_SCRIPT, [ref]$null, [ref]$errors)
foreach ($e in $errors) { $found += $e.Message }
$names = @($ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
foreach ($v in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
    $name = $v.VariablePath.UserPath
    foreach ($p in $names) {
        if ($name -ieq $p -and $name -cne $p) { $found += ('$' + $name + ' / $' + $p) }
    }
}
$found -join "`n"
"""
        completed = subprocess.run([str(PWSH), "-NoProfile", "-NonInteractive", "-Command", body],
                                   capture_output=True, text=True, check=False,
                                   env={**os.environ, "BUILD_SCRIPT": str(SCRIPT)})
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(completed.stdout.strip(), "")

    def test_an_existing_output_is_refused_before_excel_starts(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            release = Path(folder) / "K-SACCR_1.3.7.xlsm"
            example = Path(folder) / "K-SACCR_1.3.7_pseudo-real_example.xlsm"
            release.write_bytes(b"release")
            example.write_bytes(b"older example")
            completed = run_script("-WorkbookPath", str(release), "-OutputPath", str(example),
                                   "-DataFolder", str(README.parent))
            self.assertNotEqual(completed.returncode, 0)
            self.assertIn("The output exists already", completed.stdout + completed.stderr)
            self.assertEqual(example.read_bytes(), b"older example")
            self.assertEqual(release.read_bytes(), b"release")

    def test_a_missing_data_folder_is_refused_before_excel_starts(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            release = Path(folder) / "K-SACCR_1.3.7.xlsm"
            release.write_bytes(b"release")
            completed = run_script("-WorkbookPath", str(release), "-OutputPath", str(Path(folder) / "missing.xlsm"),
                                   "-DataFolder", str(Path(folder) / "no-data"))
            self.assertNotEqual(completed.returncode, 0)
            self.assertFalse((Path(folder) / "missing.xlsm").exists())
            self.assertEqual(release.read_bytes(), b"release")


if __name__ == "__main__":
    unittest.main()
