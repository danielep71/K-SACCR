"""Offline tests of tools/Build-SACCR-Example.ps1, the pseudo-real example workbook (#1093): its expected figures
are those of the run of the files the pseudo-real README records, it drives only the public silent entry points
of the production workbook in the README's order, and it refuses to build over a file. The PowerShell tests run in
PowerShell 7 (pwsh) and are skipped where it is not installed; no Excel is needed."""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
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
                 'Save-OnCover $excel $book', '$cleaned = Clear-PackagePersonalInformation']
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

    def test_the_example_is_saved_on_cover_after_the_checks_and_then_cleaned(self) -> None:
        text = script_text()
        self.assertIn('$cover = $Workbook.Worksheets.Item("Cover")', text)
        # The save comes only when every check passed, and the release workbook is copied, never saved over.
        self.assertIn("if ($script:failures -eq 0) {\n        Save-OnCover $excel $book\n        $saved = $true", text)
        self.assertIn("Copy-Item -LiteralPath $WorkbookPath -Destination $OutputPath", text)
        # Excel's own setting makes the save of a workbook with macros wait on a privacy warning (#1093): the
        # package is cleaned once Excel has let go of it instead.
        self.assertNotIn("RemovePersonalInformation = $true", text)
        self.assertLess(text.rindex("Unregister-ExcelBusyRetry"), text.index("$cleaned = Clear-PackagePersonalInformation"))


CORE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" \
xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" \
xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>Jane Roe</dc:creator>\
<cp:lastModifiedBy>Jane Roe</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-12-30T10:00:00Z\
</dcterms:created></cp:coreProperties>"""
APP = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">\
<Application>Microsoft Excel</Application><Company>Example Ltd</Company><Manager/></Properties>"""
ABS_PATH = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice Requires="x15"><x15ac:absPath url="C:\\work\\folder\\" '
            'xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/></mc:Choice>'
            '</mc:AlternateContent>')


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

    def test_the_package_is_left_with_no_person_and_no_folder(self) -> None:
        # A package as Excel saves it: the template's parts, with an author, a company and the save folder.
        sys.path.insert(0, str(TOOLS))
        try:
            import check_package_privacy as privacy
        finally:
            sys.path.pop(0)
        with tempfile.TemporaryDirectory() as folder:
            book = Path(folder) / "K-SACCR_1.3.7_pseudo-real_example.xlsm"
            with zipfile.ZipFile(ROOT / "src" / "workbook" / "SACCR_Template.xlsx") as source, \
                    zipfile.ZipFile(book, "w", zipfile.ZIP_DEFLATED) as target:
                for item in source.infolist():
                    data = source.read(item.filename)
                    if item.filename == "xl/workbook.xml":
                        text = data.decode("utf-8")
                        data = re.sub(r"(<workbookPr\b[^>]*/>)", lambda m: ABS_PATH + m[1], text, count=1).encode("utf-8")
                        self.assertIn(b"absPath", data)
                    target.writestr(item, data)
                target.writestr("docProps/core.xml", CORE)
                target.writestr("docProps/app.xml", APP)
                target.writestr("xl/vbaProject.bin", b"\xd0\xcf\x11\xe0 not touched")
            found = [finding for _, finding in privacy.check_package(book, frozenset({"K-SACCR"}))]
            self.assertIn("absPath records the folder the file was saved from", found)
            self.assertIn("property creator is not empty", found)
            self.assertIn("property Company is not empty", found)
            body = (
                "$ErrorActionPreference = 'Stop'\n"
                "$utf8NoBom = New-Object System.Text.UTF8Encoding($false)\n"
                "$ast = [System.Management.Automation.Language.Parser]::ParseFile($env:BUILD_SCRIPT, [ref]$null, [ref]$null)\n"
                "$function = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst]"
                " -and $node.Name -eq 'Clear-PackagePersonalInformation' }, $true)\n"
                ". ([scriptblock]::Create($function.Extent.Text))\n"
                "(Clear-PackagePersonalInformation $env:BOOK) -join ','\n"
                "(Clear-PackagePersonalInformation $env:BOOK).Count\n")
            completed = subprocess.run([str(PWSH), "-NoProfile", "-NonInteractive", "-Command", body],
                                       capture_output=True, text=True, check=False,
                                       env={**os.environ, "BUILD_SCRIPT": str(SCRIPT), "BOOK": str(book)})
            self.assertEqual(completed.returncode, 0, completed.stderr)
            # Each part changed once; a second pass finds nothing left.
            self.assertEqual(completed.stdout.split(), ["docProps/core.xml,docProps/app.xml,xl/workbook.xml", "0"])
            self.assertEqual(privacy.check_package(book, frozenset({"K-SACCR"})), [])
            with zipfile.ZipFile(book) as package:
                self.assertEqual(package.read("xl/vbaProject.bin"), b"\xd0\xcf\x11\xe0 not touched")
                core = package.read("docProps/core.xml").decode("utf-8")
                self.assertIn("<dcterms:created", core)
                self.assertNotIn("Jane Roe", core)
                self.assertIn("<Application>Microsoft Excel</Application>", package.read("docProps/app.xml").decode())
                self.assertIn("<workbookPr", package.read("xl/workbook.xml").decode("utf-8"))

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
