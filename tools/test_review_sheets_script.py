"""Offline tests for functions of tools/Review-SACCR-Sheets.ps1 that need no
Excel (#706). They run in PowerShell 7 (pwsh) and are skipped where pwsh is
not installed; fake objects stand in for Excel's ranges."""
from __future__ import annotations

import os
import shutil
import subprocess
import unittest
from pathlib import Path

SCRIPT = Path(__file__).resolve().parent / "Review-SACCR-Sheets.ps1"
PWSH = shutil.which("pwsh")


def run(body: str) -> str:
    code = "$ErrorActionPreference = 'Stop'\n. $env:REVIEW_SCRIPT\n" + body
    completed = subprocess.run([str(PWSH), "-NoProfile", "-NonInteractive", "-Command", code],
                               capture_output=True, text=True, check=False,
                               env={**os.environ, "REVIEW_SCRIPT": str(SCRIPT),
                                    "VERIFY_SCRIPT": str(SCRIPT.parent / "Verify-SACCR-Branch.ps1")})
    if completed.returncode:
        raise AssertionError(completed.stdout + completed.stderr)
    return completed.stdout.strip()


@unittest.skipUnless(PWSH, "PowerShell 7 (pwsh) is not installed")
class ReviewScriptTests(unittest.TestCase):
    def test_reports_at_scale_pass_only_with_the_whole_log(self) -> None:
        # The reconciliations and switches pass only when reports-scale.log was written whole (review of #1057).
        whole = "RESULT=PASS; reconciliations=8; switches=6; failures=0; write_errors=0"
        self.assertEqual(run(f"Get-ScaleOutcome '{whole}'"), whole)
        lost = run("Get-ScaleOutcome 'RESULT=PASS; reconciliations=8; failures=0; write_errors=2'")
        self.assertTrue(lost.startswith("RESULT=FAIL; reconciliations=8;"), lost)
        self.assertTrue(lost.endswith("write_errors=2; reports-scale.log is incomplete"), lost)
        self.assertTrue(run("Get-ScaleOutcome 'RESULT=PASS; reconciliations=8'").startswith("RESULT=FAIL;"))
        for kept in ("RESULT=FAIL; reconciliations=7; failures=1; write_errors=0", "not run; no data"):
            self.assertEqual(run(f"Get-ScaleOutcome '{kept}'"), kept)
        script = SCRIPT.read_text(encoding="utf-8-sig")
        body = script[script.index("function Invoke-ReportsAtScale {"):]
        self.assertLess(body.index("$outcome = Get-ScaleOutcome ("), body.index("$folder = Join-Path $Bundle"))

    def test_colors_convert_both_ways(self) -> None:
        self.assertEqual(run("ConvertTo-ExcelColor 'BF9000'"), str(0xBF + 256 * 0x90))
        self.assertEqual(run("ConvertTo-HexColor (ConvertTo-ExcelColor '2E75B6')"), "2E75B6")
        self.assertEqual(run("ConvertTo-HexColor 0"), "000000")

    def test_blank_values(self) -> None:
        self.assertEqual(run("(Test-Blank $null), (Test-Blank ''), (Test-Blank ([System.DBNull]::Value)), "
                             "(Test-Blank 0), (Test-Blank 'x') -join ','"), "True,True,True,False,False")

    def test_content_bounds_ignore_formatted_empty_cells(self) -> None:
        body = r"""
$a = [System.Array]::CreateInstance([object], @(4, 3), @(1, 1))
$a.SetValue('Header', 1, 1); $a.SetValue('=1+1', 3, 2); $a.SetValue('', 4, 3)
$used = [pscustomobject]@{ Row = 2; Column = 3; Formula = $a }
$sheet = [pscustomobject]@{ UsedRange = $used }
(Get-ContentBound $sheet) -join ','
$one = [pscustomobject]@{ UsedRange = [pscustomobject]@{ Row = 1; Column = 1; Formula = '' } }
(Get-ContentBound $one) -join ','
"""
        self.assertEqual(run(body).splitlines(), ["4,4", "0,0"])

    def test_mixed_cells_are_listed_through_cells_item(self) -> None:
        # A used range whose fonts differ: the column is read as a range of the
        # sheet and each cell through Cells.Item(row, column) (#675).
        body = r"""
function New-Cell([string]$font, [int]$align, [string]$address) {
    $cell = [pscustomobject]@{ Font = [pscustomobject]@{ Name = $font }; VerticalAlignment = $align }
    $cell | Add-Member -MemberType ScriptMethod -Name Address -Value { param($a, $b) $address }.GetNewClosure()
    return $cell
}
$cells = @{ '1,1' = (New-Cell 'Aptos' -4108 'C1'); '2,1' = (New-Cell 'Calibri' -4107 'C2') }
$items = [pscustomobject]@{}
$items | Add-Member -MemberType ScriptMethod -Name Item -Value { param($r, $c) $cells["$r,$c"] }.GetNewClosure()
$used = [pscustomobject]@{ Font = [pscustomobject]@{ Name = [System.DBNull]::Value }
                           VerticalAlignment = [System.DBNull]::Value
                           Rows = [pscustomobject]@{ Count = 2 }; Columns = [pscustomobject]@{ Count = 1 }
                           Cells = $items }
$column = [pscustomobject]@{ Font = [pscustomobject]@{ Name = [System.DBNull]::Value }
                             VerticalAlignment = [System.DBNull]::Value }
$sheet = [pscustomobject]@{ UsedRange = $used }
$sheet | Add-Member -MemberType ScriptMethod -Name Range -Value { param($a, $b) $column }.GetNewClosure()
$found = Test-CellStyle $sheet 'Aptos'
($found.Fonts -join ';') + '|' + ($found.Aligns -join ';')
"""
        self.assertEqual(run(body), "C2 Calibri|C2 bottom")

    def test_listing_is_capped(self) -> None:
        body = r"""
$items = New-Object System.Collections.Generic.List[string]
1..11 | ForEach-Object { $items.Add("A$_") }
Format-Listed $items
"""
        self.assertEqual(run(body), "A1, A2, A3, A4, A5, A6, A7, A8 and 3 more")


    def test_print_area_is_read_from_the_sheet_names(self) -> None:
        # The Cover's mosaic is cell fills with no value: it is pictured by its
        # print area, the sheet-level name Print_Area (#1038).
        body = r"""
function New-Name([string]$name, [string]$address) {
    $range = [pscustomobject]@{}
    $range | Add-Member -MemberType ScriptMethod -Name Address -Value { $address }.GetNewClosure()
    [pscustomobject]@{ Name = $name; RefersToRange = $range }
}
$cover = [pscustomobject]@{ Names = @((New-Name 'Cover!Cover_Notice' 'C2'), (New-Name 'Cover!Print_Area' '$A$1:$DP$58')) }
$other = [pscustomobject]@{ Names = @((New-Name 'Home!Other' 'A1')) }
$none = [pscustomobject]@{ Names = @() }
(Get-PrintArea $cover), ($null -eq (Get-PrintArea $other)), ($null -eq (Get-PrintArea $none)) -join ','
"""
        self.assertEqual(run(body), "$A$1:$DP$58,True,True")

    def test_no_variable_shadows_a_parameter_in_another_case(self) -> None:
        # PowerShell names are case-insensitive: a "$style" in a function with a
        # "$Style" parameter is the parameter, overwritten (#706, review).
        body = r"""
$found = @()
foreach ($path in @($env:REVIEW_SCRIPT, $env:VERIFY_SCRIPT)) {
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
    $functions = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)
    foreach ($f in $functions) {
        $names = @()
        if ($null -ne $f.Body.ParamBlock) { $names = @($f.Body.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath }) }
        foreach ($v in $f.Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
            $name = $v.VariablePath.UserPath
            foreach ($p in $names) {
                if ($name -ieq $p -and $name -cne $p) { $found += ($f.Name + ': $' + $name + ' / $' + $p) }
            }
        }
    }
}
$found -join "`n"
"""
        self.assertEqual(run(body), "")


class ReviewScriptTextTests(unittest.TestCase):
    """Checks of the script's text that need no PowerShell."""

    def test_the_netting_set_view_at_scale_is_pictured_with_its_selection(self) -> None:
        # RunAtScale (#839) leaves the largest netting set chosen, and the scale step
        # fails when none is chosen, so its picture of the Netting set view shows
        # figures and not the prompt to choose one.
        text = SCRIPT.read_text(encoding="utf-8")
        body = text[text.index("function Invoke-ReportsAtScale {"):]
        body = body[:body.index("\n}")]
        self.assertIn('$Workbook.Names.Item("Reports_NettingSetId")', body)
        self.assertLess(body.index('Names.Item("Reports_NettingSetId")'), body.index("Save-ReportViewPictures"))
        self.assertIn("no netting set chosen", body)
        module = (SCRIPT.parents[1] / "tests" / "modules" / "TEST_ReportViews.bas").read_text(encoding="cp1252")
        scale = module[module.index("Public Function RunAtScale("):]
        scale = scale[:scale.index("\nEnd Function")]
        self.assertNotIn("ChooseInView GetSheet(SH_REPORTS), vbNullString, vbNullString", scale)
        self.assertIn("ChooseInView Sheet, vbNullString, LargestSet(OverviewRegime())", scale)

    def test_the_checks_counts_at_scale_reach_the_summary(self) -> None:
        # RunAtScale prints a CHECKS line after Validate inputs and after the run (#864, #916), and a BANK line
        # per reconciliation with the bank's figures; the summary of the quick check keeps them.
        verify = (SCRIPT.parent / "Verify-SACCR-Branch.ps1").read_text(encoding="utf-8")
        self.assertIn("'^(STEP|CHECKS|SCALE|BANK|RECON|SWITCH|PICTURE|RESULT=|FAILURE)'", verify)
        module = (SCRIPT.parents[1] / "tests" / "modules" / "TEST_ReportViews.bas").read_text(encoding="cp1252")
        self.assertIn('ChecksLine = "CHECKS=" & After & "; "', module)
        self.assertIn('BankLine = "BANK=" & Label & "; rows=" & Total', module)

    def test_a_sheet_with_a_print_area_is_pictured_by_it(self) -> None:
        # The Cover (#1038) prints A1:DP58 but holds values only up to column P:
        # the content bound alone cut its picture at P.
        text = SCRIPT.read_text(encoding="utf-8")
        self.assertIn("function Get-PrintArea {", text)
        self.assertIn('EndsWith("!Print_Area")', text)
        self.assertRegex(text, r"\$printArea = Get-PrintArea \$sheet\s+if \(\$null -ne \$printArea\) \{\s+"
                               r"\$range = \$sheet\.Range\(\$printArea\)")
        self.assertLess(text.index("$range = $sheet.Range($printArea)"),
                        text.index("$attempts = Save-SheetPicture $sheet $range"))

    def test_the_print_area_is_returned_as_an_address(self) -> None:
        # PowerShell unrolls a Range returned by a function into its cells: the
        # full run of f2b8fb8 then failed every picture of the Cover (#1038).
        text = SCRIPT.read_text(encoding="utf-8")
        body = text[text.index("function Get-PrintArea {"):]
        body = body[:body.index("\n}")]
        self.assertIn("return [string]$item.RefersToRange.Address()", body)
        self.assertNotRegex(body, r"return \$item\.RefersToRange\s")


if __name__ == "__main__":
    unittest.main()
