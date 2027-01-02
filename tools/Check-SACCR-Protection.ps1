<#
.SYNOPSIS
Run the manual protection checks of docs\workbook\WORKBOOK_PROTECTION.md on a
production workbook built from the checked-out commit, without a person at
the keyboard (#535).
.DESCRIPTION
tools\Certify-SACCR.ps1 runs this script after the Excel suites; it can also
be run on its own. It:
1. builds a production workbook from the template and the source of the
   checkout (tools\Sync-SACCR-VBA.ps1 -Mode Production -FromTemplate) in
   OutputDir\protection, and writes the import specification's example files
   next to it (tools\import_spec.py --examples);
2. opens the workbook with its macros disabled. Without the macros nothing
   protects the sheets for the user interface only, so Excel refuses an
   automation write to a locked cell as it refuses a user's typing. Checks 2,
   3, 4, 6 and 14 write, paste and add sheets this way; check 5 reads the
   protection settings Excel enforces for filtering, inserting rows, copying
   and formula display; the row groups are checked under 1;
3. opens it again following the Trust Center macro setting, as
   Certify-SACCR.ps1 -Attended does, or with -Unattended with its macros enabled for
   that Excel session only (AutomationSecurity Low, no prompt; the Trust
   Center is not changed), as Certify-SACCR.ps1 without -Attended and
   Verify-SACCR-Branch.ps1 -Quick run it (#618);
   runs its Auto_Open, and runs checks 1 and 7 to 13
   through the macros' silent entry points (M_Main.RunSACCR_Silent,
   ValidateInputs_Silent, ClearOutputs_Silent, ImportCsv_Silent,
   ValidateStaging_Silent, CommitStaging_Silent, ExportEvidence_Silent and
   ExportImportSpecification_Silent), saving, closing and reopening it where a
   check says so;
4. writes one line per check to OutputDir\protection-checks.txt and returns 0
   only when all 14 pass.
Between two sessions it releases every Excel object it holds and waits until
the Excel it closed has exited; a workbook that opens read-only, or a save
that does not reach the file, stops the checks with a message naming it; and
every Excel it started that still runs is ended when it finishes, on success
and on failure (#869).
It never changes the macro setting or VBA-project access. Two steps of the
manual checks stay with a person if one wants them: the confirmation dialog of
Commit import, which the silent entry point does not show, and the sheet-tab
menu, whose effect, a protected workbook structure, check 6 tests.
OutputDir must exist and hold no protection folder: create an empty one first.
.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Check-SACCR-Protection.ps1 -OutputDir ..\saccr-protection
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$OutputDir,
    [Parameter(Mandatory = $false)]
    [string]$Python = "python",
    [Parameter(Mandatory = $false)]
    [string]$RepoRoot,
    [Parameter(Mandatory = $false)]
    [switch]$Unattended
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Calls Excel rejects while it is busy are retried for up to two minutes
# (#773); see tools\Excel-BusyRetry.ps1.
. (Join-Path $PSScriptRoot "Excel-BusyRetry.ps1")
[void](Register-ExcelBusyRetry)

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $scriptPath = $MyInvocation.MyCommand.Path
    if ([string]::IsNullOrWhiteSpace($scriptPath)) {
        throw "Cannot determine the script path. Supply -RepoRoot explicitly."
    }
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $scriptPath)
}
$RepoRoot = (Resolve-Path -LiteralPath $RepoRoot).Path
$OutputDir = (Resolve-Path -LiteralPath $OutputDir).Path

$msoAutomationSecurityLow = 1
$msoAutomationSecurityByUI = 2
$msoAutomationSecurityForceDisable = 3
$xlAutoOpen = 1
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

$script:results = New-Object System.Collections.Generic.List[string]
$script:failures = 0
$script:stops = New-Object System.Collections.Generic.List[string]
$script:lastWriteError = ""
$script:excel = $null
$script:workbook = $null
# The Excel processes this script started, ended at the end if still running
# (#869), and the seconds an Excel is given to exit after Quit.
$script:excelProcesses = New-Object System.Collections.Generic.List[uint32]
$ExcelExitSeconds = 30
# Seconds Excel is left idle before a workbook is closed, so that what it has
# scheduled with Application.OnTime runs first (#869).
$IdleSecondsBeforeClose = 5

function Add-Result {
    param([int]$Number, [bool]$Passed, [string]$Detail)
    $verdict = "FAIL"
    if ($Passed) {
        $verdict = "PASS"
    }
    else {
        $script:failures++
    }
    $line = "{0} {1} - {2}" -f $Number, $verdict, $Detail
    $script:results.Add($line)
    Write-Host $line
}

function Add-Stop {
    # A session that stopped: its remaining checks are reported as not run.
    param([string]$Detail)
    $script:stops.Add($Detail)
    Write-Host ("STOPPED: " + $Detail)
}

function Get-SheetNames {
    $matrix = [System.IO.File]::ReadAllText((Join-Path $RepoRoot "docs\workbook\protection.json"), $utf8NoBom) |
        ConvertFrom-Json
    # The sheets that must be protected: a sheet of the role Working is never protected (#720).
    $names = New-Object System.Collections.Generic.List[string]
    $never = New-Object System.Collections.Generic.List[string]
    foreach ($property in $matrix.sheets.PSObject.Properties) {
        if ([string]$property.Value.role -eq "Working") {
            $never.Add([string]$property.Name)
        }
        else {
            $names.Add([string]$property.Name)
        }
    }
    Write-Host ("Sheets that must be protected: " + $names.Count + "; never protected (role Working): [" +
        ($never -join ", ") + "]")
    return , @($names.ToArray())
}

function Get-BarLinks {
    # The hyperlinks of the shapes of a sheet's navigation bar (#615), read
    # from the groups NavBarTop and NavBar; a shape without a link is skipped.
    param($Sheet)
    $links = New-Object System.Collections.Generic.List[object]
    foreach ($shape in $Sheet.Shapes) {
        if ([string]$shape.Name -notlike "NavBar*") {
            continue
        }
        foreach ($item in $shape.GroupItems) {
            try {
                $link = $item.Hyperlink
                if ($null -ne $link -and [string]$link.SubAddress) {
                    $links.Add($link)
                }
            }
            catch {
            }
        }
    }
    return , $links
}

function Get-Unprotected {
    # The sheets not protected, and "workbook structure" when it is not.
    param($Workbook)
    $open = New-Object System.Collections.Generic.List[string]
    foreach ($name in $script:sheetNames) {
        if (-not $Workbook.Worksheets.Item($name).ProtectContents) {
            $open.Add($name)
        }
    }
    if (-not $Workbook.ProtectStructure) {
        $open.Add("workbook structure")
    }
    return , $open
}

function Test-Write {
    # True when Excel accepts the value; a refused write throws. The property
    # is set through reflection: PowerShell's own COM binding of one
    # assignment keeps the type of its first value, so a number or an array
    # written after a string would be refused as a failed cast to a string.
    param($Range, $Value)
    try {
        $arguments = New-Object 'object[]' 1
        $arguments[0] = $Value.PSObject.BaseObject
        [void][System.__ComObject].InvokeMember("Value2", [System.Reflection.BindingFlags]::SetProperty, $null,
                                                $Range.PSObject.BaseObject, $arguments)
        return $true
    }
    catch {
        $script:lastWriteError = $_.Exception.Message
        return $false
    }
}

function Get-StopDetail {
    # The message of an error record and the script line that raised it.
    param($Record)
    return ("{0} (line {1}: {2})" -f $Record.Exception.Message, $Record.InvocationInfo.ScriptLineNumber,
            $Record.InvocationInfo.Line.Trim())
}

function Invoke-Macro {
    param($Excel, $Workbook, [string]$Name, [object[]]$Arguments = @())
    $qualified = "'" + $Workbook.Name + "'!" + $Name
    switch ($Arguments.Count) {
        0 { return [string]$Excel.Run($qualified) }
        1 { return [string]$Excel.Run($qualified, $Arguments[0]) }
        2 { return [string]$Excel.Run($qualified, $Arguments[0], $Arguments[1]) }
        3 { return [string]$Excel.Run($qualified, $Arguments[0], $Arguments[1], $Arguments[2]) }
        default { throw "Invoke-Macro takes at most three arguments." }
    }
}

function Register-ExcelProcess {
    # Remember the process of an Excel this script started (#869).
    param($Excel)
    $processId = Get-ExcelProcessId $Excel
    if ($processId -ne 0 -and -not $script:excelProcesses.Contains($processId)) {
        $script:excelProcesses.Add($processId)
    }
}

function Assert-NotReadOnly {
    # A workbook opened read-only is still open in an Excel that has not
    # exited: its saves would not reach the file (#869).
    param($Workbook)
    if ([bool]$Workbook.ReadOnly) {
        # Name what the Excel sessions this script started still show: a
        # dialog there is what holds the file.
        $windows = @(foreach ($processId in $script:excelProcesses) {
            if ($null -ne (Get-Process -Id $processId -ErrorAction SilentlyContinue)) {
                "process " + $processId + ": " + (Get-ExcelWindowsSummary $processId)
            }
        })
        throw ("The production workbook opened read-only: another Excel still holds " + $script:workbookPath +
               ". Close every Excel window and run the checks again. Earlier Excel sessions still running: [" +
               ($windows -join "; ") + "]")
    }
}

function Save-ProductionWorkbook {
    # Save the workbook and confirm the save reached the file: Excel reports
    # it saved and the file's time stamp moved (#869).
    param($Workbook)
    Assert-NotReadOnly $Workbook
    $before = [System.IO.File]::GetLastWriteTimeUtc($script:workbookPath)
    [void]$Workbook.Save()
    $after = [System.IO.File]::GetLastWriteTimeUtc($script:workbookPath)
    if (-not [bool]$Workbook.Saved -or $after -le $before) {
        throw ("The save did not reach the file " + $script:workbookPath + " (saved: " + [bool]$Workbook.Saved +
               "; time stamp " + $before.ToString("o") + " before, " + $after.ToString("o") + " after).")
    }
}

function Clear-ComReferences {
    # Set to $null every script variable that holds an Excel object, directly
    # or in an array or list (two levels deep), and clear the error records,
    # whose target can be one: Excel does not exit while PowerShell still
    # holds one of its objects (#869). Every check takes its objects again
    # from the workbook it opens. The values are only tested with -is: a COM
    # object is never enumerated (a Range would yield its cells) nor passed
    # to a function.
    $fixed = [System.Management.Automation.ScopedItemOptions]::ReadOnly -bor
             [System.Management.Automation.ScopedItemOptions]::Constant
    foreach ($variable in @(Get-Variable -Scope Script)) {
        try {
            if (($variable.Options -band $fixed) -ne 0) {
                continue
            }
            $value = $variable.Value
            $holds = $value -is [System.__ComObject]
            if (-not $holds -and $value -is [System.Collections.IList]) {
                foreach ($item in $value) {
                    if ($item -is [System.__ComObject]) {
                        $holds = $true
                    }
                    elseif ($item -is [System.Collections.IList]) {
                        foreach ($inner in $item) {
                            if ($inner -is [System.__ComObject]) {
                                $holds = $true
                            }
                        }
                    }
                }
            }
            $value = $null
            $item = $null
            $inner = $null
            if ($holds) {
                Set-Variable -Scope Script -Name $variable.Name -Value $null
            }
        }
        catch {
            Write-Host ("The variable " + $variable.Name + " could not be cleared: " + $_.Exception.Message)
        }
    }
    $Error.Clear()
}

function Close-Excel {
    # Close the workbook without saving and quit Excel; then drop every
    # reference the script holds to Excel's objects, release both and wait
    # until that Excel has exited, so that the next session opens a free file
    # (#869). An Excel that does not exit is left running and ended only when
    # the script finishes: ending it during the run made the next
    # Workbooks.Open fail. A failure here never hides the outcome of a check
    # and never stops the script; it is written to the log.
    param($Excel, $Workbook)
    try {
        $processId = [uint32]0
        if ($null -ne $Excel) {
            $processId = Get-ExcelProcessId $Excel
        }
        if ($null -ne $Workbook) {
            # Let Excel run, while the workbook is still open, what it has
            # scheduled with Application.OnTime: a cell written by the checks
            # schedules a refresh of the K-SACCR tab (Workbook_SheetChange).
            # Closed first, the workbook was reopened by Excel to run it,
            # under the Trust Center setting, which asked to enable macros on
            # the desktop and kept the file open (#869).
            Start-Sleep -Seconds $IdleSecondsBeforeClose
            try {
                [void]$Workbook.Close($false)
            }
            catch {
                Write-Host ("Excel (process " + $processId + "): the workbook could not be closed: " + $_.Exception.Message)
            }
        }
        if ($null -ne $Excel) {
            try {
                [void]$Excel.Quit()
            }
            catch {
                Write-Host ("Excel (process " + $processId + "): Quit failed: " + $_.Exception.Message)
            }
        }
        # The script's own references go first, so that no variable is left
        # pointing to a released object.
        Clear-ComReferences
        foreach ($item in @($Workbook, $Excel)) {
            if ($null -ne $item) {
                try {
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($item)
                }
                catch {
                }
            }
        }
        $item = $null
        $Workbook = $null
        $Excel = $null
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        if (-not (Wait-ExcelExit $processId $ExcelExitSeconds)) {
            Write-Host ("Excel (process " + $processId + ") had not exited " + $ExcelExitSeconds +
                        " s after Quit; it is ended when the checks finish")
        }
    }
    catch {
        Write-Host ("Closing Excel failed: " + $_.Exception.Message)
    }
}

function Stop-StartedExcel {
    # End every Excel this script started that is still running once every
    # check has finished (#869).
    foreach ($processId in $script:excelProcesses) {
        if (Wait-ExcelExit $processId $ExcelExitSeconds) {
            continue
        }
        if (Stop-ExcelProcess $processId) {
            Write-Host ("Excel (process " + $processId + ") was still running at the end; ended")
        }
    }
}

function Open-WithMacros {
    # Open the workbook in $script:excel and $script:workbook following the
    # Trust Center setting, wait until its macros run, then run Auto_Open as
    # Excel does when a user opens it. With -Unattended the macros are
    # enabled for this Excel session only, and a workbook whose macros still
    # do not run stops the checks instead of asking.
    $script:excel = New-Object -ComObject Excel.Application
    Register-ExcelProcess $script:excel
    $script:excel.Visible = $true
    $script:excel.DisplayAlerts = $false
    if ($Unattended) {
        $script:excel.AutomationSecurity = $msoAutomationSecurityLow
    }
    else {
        $script:excel.AutomationSecurity = $msoAutomationSecurityByUI
    }
    $script:workbook = $script:excel.Workbooks.Open($script:workbookPath)
    Assert-NotReadOnly $script:workbook
    $ready = $false
    while (-not $ready) {
        try {
            [void](Invoke-Macro $script:excel $script:workbook "M_Main.ResultsStatus")
            $ready = $true
        }
        catch {
            if ($Unattended) {
                throw ("The production workbook's macros did not run although they were enabled for this " +
                       "Excel session: " + $_.Exception.Message)
            }
            Write-Host ""
            Write-Host "The production workbook's macros are disabled. In the Excel window, click Enable"
            Write-Host "Content in the message bar (or File > Info > Enable Content), then press Enter here."
            $answer = Read-Host "Press Enter to try again, or type Q to stop"
            if ($answer -match '^\s*q') {
                throw "Stopped by the operator: the macros were not enabled."
            }
        }
    }
    [void]$script:workbook.RunAutoMacros($xlAutoOpen)
}

function Close-Workbook {
    # Close $script:workbook without saving and quit $script:excel.
    Close-Excel $script:excel $script:workbook
    $script:excel = $null
    $script:workbook = $null
}

function Get-NamedCell {
    # The first cell of a workbook name. The checks find their cells from the
    # names the VBA code reads, so that rows moved in the template need no
    # edit here (#756).
    param($Book, [string]$Name)
    # The comma keeps PowerShell from enumerating the Range into its cells.
    return , $Book.Names.Item($Name).RefersToRange.Cells.Item(1, 1)
}

function Get-CellLabel {
    # Sheet!A1 of a cell, for the messages.
    param($Cell)
    return $Cell.Worksheet.Name + "!" + $Cell.Address($false, $false)
}

function Get-HeaderColumn {
    # The column of Header in row Row of Sheet, or 0.
    param($Sheet, [int]$Row, [string]$Header)
    $last = $Sheet.Cells.Item($Row, $Sheet.Columns.Count).End(-4159).Column
    for ($column = 1; $column -le $last; $column++) {
        if ([string]$Sheet.Cells.Item($Row, $column).Value2 -eq $Header) {
            return $column
        }
    }
    return 0
}

function Test-Run {
    param([string]$Result)
    return $Result.StartsWith("RESULT=OK;") -and $Result.Contains("; cleanup=PASS")
}

# ----------------------------------------------------------------------------
# Build the production workbook and the example files
# ----------------------------------------------------------------------------
$script:sheetNames = Get-SheetNames
$work = Join-Path $OutputDir "protection"
if (Test-Path -LiteralPath $work) {
    throw "The folder exists already: $work. A check is never repeated into the same folder."
}
New-Item -ItemType Directory -Path $work | Out-Null
$script:workbookPath = Join-Path $work "K-SACCR_Production.xlsm"
Write-Host "Building the production workbook: tools\Sync-SACCR-VBA.ps1 -Mode Production -FromTemplate"
$syncOutput = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $RepoRoot "tools\Sync-SACCR-VBA.ps1") `
    -WorkbookPath $script:workbookPath -Mode Production -FromTemplate -NoBackup -RepoRoot $RepoRoot 2>&1
$syncCode = $LASTEXITCODE
foreach ($line in $syncOutput) {
    Write-Host ("  sync: " + $line)
}
if ($syncCode -ne 0 -or -not (Test-Path -LiteralPath $script:workbookPath)) {
    throw "The production workbook could not be built (Sync-SACCR-VBA exited with code $syncCode)."
}
& $Python (Join-Path $RepoRoot "tools\import_spec.py") --root $RepoRoot --examples $work
if ($LASTEXITCODE -ne 0) {
    throw "The example files could not be written."
}
$nettingSetsCsv = Join-Path $work "NettingSets.csv"
$tradesCsv = Join-Path $work "Trades.csv"

# ----------------------------------------------------------------------------
# Macros disabled: the protection as a user meets it (checks 14, 2 to 6)
# ----------------------------------------------------------------------------
$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    Register-ExcelProcess $excel
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = $msoAutomationSecurityForceDisable
    $workbook = $excel.Workbooks.Open($script:workbookPath)

    # 14: every sheet and the structure protected; no macro runs. The
    # workbook opens on the Cover, whose macro notice shows and whose links
    # reach their sheets without a macro (#1038); the cell links of Home reach
    # every other sheet (#330), and the navigation bar of every sheet but the
    # Cover, which carries none, links every other sheet, also without a
    # macro, on the protected sheets (#615). Only the cell links (Type 0) of
    # Home and the Cover count as their links.
    $open = Get-Unprotected $workbook
    $macroRan = $true
    try {
        [void](Invoke-Macro $excel $workbook "M_Main.ResultsStatus")
    }
    catch {
        $macroRan = $false
    }
    $opensOn = [string]$workbook.ActiveSheet.Name
    $noticeShown = -not [bool]$workbook.Names.Item("Cover_Notice").RefersToRange.EntireRow.Hidden
    $coverSheet = $workbook.Worksheets.Item("Cover")
    $coverLinks = @($coverSheet.Hyperlinks | Where-Object { [int]$_.Type -eq 0 })
    $coverBroken = New-Object System.Collections.Generic.List[string]
    foreach ($link in $coverLinks) {
        $target = ([string]$link.SubAddress) -replace "^'?([^'!]+)'?!.*$", '$1'
        try {
            $link.Follow()
            if ([string]$workbook.ActiveSheet.Name -ne $target) {
                $coverBroken.Add($target)
            }
        }
        catch {
            $coverBroken.Add($target)
        }
    }
    $homeSheet = $workbook.Worksheets.Item("Home")
    $homeLinks = @($homeSheet.Hyperlinks | Where-Object { [int]$_.Type -eq 0 })
    $linkCount = $homeLinks.Count
    $broken = New-Object System.Collections.Generic.List[string]
    foreach ($link in $homeLinks) {
        $target = ([string]$link.SubAddress) -replace "^'?([^'!]+)'?!.*$", '$1'
        try {
            $link.Follow()
            if ([string]$workbook.ActiveSheet.Name -ne $target) {
                $broken.Add($target)
            }
        }
        catch {
            $broken.Add($target)
        }
    }
    # A hidden sheet, such as Lists (#863), has neither a Home link nor a bar.
    $workbookSheetNames = @(foreach ($sheet in $workbook.Worksheets) {
        if ([int]$sheet.Visible -eq -1) { [string]$sheet.Name }
    })
    $expectedLinks = $workbookSheetNames.Count - 1
    # The Cover carries no bar (#1038); every other bar links it.
    $barSheetNames = @($workbookSheetNames | Where-Object { $_ -ne "Cover" })
    $coverBars = (Get-BarLinks $workbook.Worksheets.Item("Cover")).Count
    $barWrong = New-Object System.Collections.Generic.List[string]
    $barBroken = New-Object System.Collections.Generic.List[string]
    foreach ($sheetName in $barSheetNames) {
        $barLinks = Get-BarLinks $workbook.Worksheets.Item($sheetName)
        $targets = @(foreach ($link in $barLinks) {
            ([string]$link.SubAddress) -replace "^'?([^'!]+)'?!.*$", '$1'
        })
        $expected = @($workbookSheetNames | Where-Object { $_ -ne $sheetName })
        if ((($targets | Sort-Object) -join "|") -ne (($expected | Sort-Object) -join "|")) {
            $barWrong.Add($sheetName)
        }
        foreach ($link in $barLinks) {
            $target = ([string]$link.SubAddress) -replace "^'?([^'!]+)'?!.*$", '$1'
            try {
                $link.Follow()
                if ([string]$workbook.ActiveSheet.Name -ne $target) {
                    $barBroken.Add($sheetName + ">" + $target)
                }
            }
            catch {
                $barBroken.Add($sheetName + ">" + $target)
            }
        }
    }
    Add-Result 14 ($open.Count -eq 0 -and -not $macroRan -and $opensOn -eq "Cover" -and $noticeShown -and
                   $coverLinks.Count -eq 4 -and $coverBroken.Count -eq 0 -and $coverBars -eq 0 -and
                   $linkCount -eq $expectedLinks -and $broken.Count -eq 0 -and
                   $barWrong.Count -eq 0 -and $barBroken.Count -eq 0) `
        ("Opened with macros disabled: unprotected [" + ($open -join ", ") + "]; a macro ran: $macroRan; opens on " +
         $opensOn + "; macro notice shown: $noticeShown; Cover links " + $coverLinks.Count + " of 4, not reaching " +
         "their sheet [" + ($coverBroken -join ", ") + "], bar links on the Cover " + $coverBars + "; Home links " +
         $linkCount + " of " + $expectedLinks + ", not reaching their sheet [" +
         ($broken -join ", ") + "]; navigation bar on " + ($barSheetNames.Count - $barWrong.Count) + " of " +
         $barSheetNames.Count + " sheets, wrong [" + ($barWrong -join ", ") + "], links not reaching their sheet [" +
         ($barBroken -join ", ") + "]")

    # 2: typing into a header, a grey Params value, an output cell, a
    # staging metadata cell and Home is refused.
    $targets = @(
        (Get-NamedCell $workbook "Trades_Header"), (Get-NamedCell $workbook "Alpha"),
        (Get-NamedCell $workbook "Results_Header").Offset(1, 8), (Get-NamedCell $workbook "ImportTR_File"),
        $workbook.Worksheets.Item("Home").Range("D6")
    )
    $accepted = @($targets | Where-Object { Test-Write $_ "x" } | ForEach-Object { Get-CellLabel $_ })
    Add-Result 2 ($accepted.Count -eq 0) `
        ("Writes to " + (($targets | ForEach-Object { Get-CellLabel $_ }) -join ", ") + "; accepted [" +
         ($accepted -join ", ") + "]")

    # 3: inputs, Params configuration, an FX rate, a bank figure and a bank
    # tolerance are accepted, also thousands of rows down.
    $trade = Get-NamedCell $workbook "Trades_Header"
    $targets = @(
        @($trade.Offset(1, 0), "T-CHECK"), @($trade.Offset(3996, 0), "T-CHECK"),
        @((Get-NamedCell $workbook "NettingSets_Header").Offset(1, 0), "NS-CHECK"),
        @((Get-NamedCell $workbook "AsOfDate"), 46022), @((Get-NamedCell $workbook "FX_Table").Offset(1, 2), 1),
        @((Get-NamedCell $workbook "BankNettingSets_Header").Offset(1, 0), "NS-CHECK"),
        @((Get-NamedCell $workbook "BankNS_AbsTol"), 0.5)
    )
    $refused = @($targets | Where-Object { -not (Test-Write $_[0] $_[1]) } | ForEach-Object { Get-CellLabel $_[0] })
    $reason = ""
    if ($refused.Count -gt 0) {
        $reason = "; last error: " + $script:lastWriteError
    }
    Add-Result 3 ($refused.Count -eq 0) `
        ("Writes to " + (($targets | ForEach-Object { Get-CellLabel $_[0] }) -join ", ") + "; refused [" +
         ($refused -join ", ") + "]" + $reason)

    # 4: several rows of values pasted into the input columns, then cleared.
    $block = New-Object 'object[,]' 3, 3
    for ($row = 0; $row -lt 3; $row++) {
        for ($column = 0; $column -lt 3; $column++) {
            $block[$row, $column] = "P" + $row + $column
        }
    }
    $pasteRange = (Get-NamedCell $workbook "Trades_Header").Offset(76, 0).Resize(3, 3)
    $pasted = Test-Write $pasteRange $block
    $reason = ""
    if (-not $pasted) {
        $reason = " (" + $script:lastWriteError + ")"
    }
    $cleared = $true
    try {
        [void]$pasteRange.ClearContents()
    }
    catch {
        $cleared = $false
    }
    Add-Result 4 ($pasted -and $cleared) ("Three rows pasted into " + (Get-CellLabel $pasteRange) +
        ": $pasted$reason; cleared: $cleared")

    # 5: what each sheet allows, as Excel enforces it, and formulas visible.
    $problems = New-Object System.Collections.Generic.List[string]
    $trades = $workbook.Worksheets.Item("Trades")
    if (-not ($trades.Protection.AllowFiltering -and $trades.AutoFilterMode)) {
        $problems.Add("Trades cannot be filtered from its header")
    }
    # The five output sheets are filtered from their header too (#754).
    foreach ($name in @("Results", "HedgingSets", "Buckets", "TradeCalc", "Checks")) {
        $output = $workbook.Worksheets.Item($name)
        if (-not ($output.Protection.AllowFiltering -and $output.AutoFilterMode)) {
            $problems.Add("$name cannot be filtered from its header")
        }
    }
    foreach ($name in @("Trades", "NettingSets")) {
        if (-not $workbook.Worksheets.Item($name).Protection.AllowInsertingRows) {
            $problems.Add("$name does not allow inserting rows")
        }
    }
    $summary = (Get-NamedCell $workbook "Results_Header").Offset(-1, 0)
    if ($summary.FormulaHidden) {
        $problems.Add("the formula of " + (Get-CellLabel $summary) + " is hidden")
    }
    # Copied into a new workbook rather than the clipboard, which a hidden
    # Excel may not reach.
    $scratch = $null
    try {
        $scratch = $excel.Workbooks.Add()
        [void]$summary.Resize(3, 3).Copy($scratch.Worksheets.Item(1).Range("A1"))
    }
    catch {
        $problems.Add("output cells cannot be copied: " + $_.Exception.Message)
    }
    if ($null -ne $scratch) {
        try {
            [void]$scratch.Close($false)
        }
        catch {
        }
    }
    Add-Result 5 ($problems.Count -eq 0) `
        ("Filtering, inserting rows, copying, formulas visible; the README row groups are checked under 1 with the macros; problems [" +
         ($problems -join "; ") + "]")

    # 6: the structure: no sheet can be added, renamed or deleted.
    $changed = New-Object System.Collections.Generic.List[string]
    try {
        [void]$workbook.Worksheets.Add()
        $changed.Add("a sheet was added")
    }
    catch {
    }
    try {
        $workbook.Worksheets.Item("Checks").Name = "ChecksRenamed"
        $changed.Add("Checks was renamed")
    }
    catch {
    }
    try {
        $workbook.Worksheets.Item("Basel_vs_CRR").Delete()
        $changed.Add("Basel_vs_CRR was deleted")
    }
    catch {
    }
    Add-Result 6 ($changed.Count -eq 0) `
        ("Add, rename and delete a sheet (the tab menu's Delete, Rename, Move, Hide); done [" + ($changed -join "; ") + "]")
}
catch {
    Add-Stop ("The macros-disabled checks stopped: " + (Get-StopDetail $_))
}
finally {
    Close-Excel $excel $workbook
    $excel = $null
    $workbook = $null
}

# ----------------------------------------------------------------------------
# Macros enabled: the operations a user runs (checks 1, 7 to 13)
# ----------------------------------------------------------------------------
try {
    Open-WithMacros
    $excel = $script:excel
    $workbook = $script:workbook

    # 1: every sheet and the structure protected once Auto_Open has run, the
    # README row groups usable.
    $open = Get-Unprotected $workbook
    $outlining = [bool]$workbook.Worksheets.Item("README").EnableOutlining
    Add-Result 1 ($open.Count -eq 0 -and $outlining) `
        ("Opened with macros enabled: unprotected [" + ($open -join ", ") + "]; README row groups open and close: $outlining")

    # 7: Run SA-CCR, Validate inputs, Clear outputs, then Run SA-CCR again.
    $steps = @(
        @("Run SA-CCR", "M_Main.RunSACCR_Silent"), @("Validate inputs", "M_Main.ValidateInputs_Silent"),
        @("Clear outputs", "M_Main.ClearOutputs_Silent"), @("Run SA-CCR", "M_Main.RunSACCR_Silent")
    )
    $problems = New-Object System.Collections.Generic.List[string]
    foreach ($step in $steps) {
        $result = Invoke-Macro $excel $workbook $step[1]
        if (-not (Test-Run $result)) {
            $problems.Add($step[0] + ": " + $result)
        }
        $open = Get-Unprotected $workbook
        if ($open.Count -gt 0) {
            $problems.Add($step[0] + " left [" + ($open -join ", ") + "] unprotected")
        }
    }
    Add-Result 7 ($problems.Count -eq 0) ("Run, Validate inputs, Clear outputs, Run; problems [" + ($problems -join "; ") + "]")

    # 10: a changed Alpha after a maintenance unlock makes the run WHAT-IF;
    # the run protects Params again; the value is restored.
    $params = $workbook.Worksheets.Item("Params")
    $alpha = Get-NamedCell $workbook "Alpha"
    $alphaFormula = [string]$alpha.Formula
    $params.Unprotect()
    $alpha.Value2 = 1.5
    $whatIf = Invoke-Macro $excel $workbook "M_Main.RunSACCR_Silent"
    $protectedAgain = [bool]$params.ProtectContents
    $params.Unprotect()
    $alpha.Formula = $alphaFormula
    $regular = Invoke-Macro $excel $workbook "M_Main.RunSACCR_Silent"
    Add-Result 10 ((Test-Run $whatIf) -and $whatIf.Contains("; run_class=WHAT-IF;") -and $protectedAgain -and
                   $regular.Contains("; run_class=REGULATORY;") -and [bool]$params.ProtectContents) `
        ("Alpha 1.5: $whatIf; Params protected again: $protectedAgain; restored: $regular")

    # 11: an output cell changed after a maintenance unlock refuses the
    # export as EDITED; a run rebuilds Results and protects it again.
    $resultsSheet = $workbook.Worksheets.Item("Results")
    $evidence = Join-Path $work "evidence-edited.csv"
    $resultsSheet.Unprotect()
    $resultsHeader = Get-NamedCell $workbook "Results_Header"
    $resultsHeader.Offset(1, 8).Value2 = 12345
    $refused = Invoke-Macro $excel $workbook "M_Main.ExportEvidence_Silent" @($evidence)
    $rebuilt = Invoke-Macro $excel $workbook "M_Main.RunSACCR_Silent"
    $status = Invoke-Macro $excel $workbook "M_Main.ResultsStatus"
    Add-Result 11 ($refused.StartsWith("RESULT=REFUSED;") -and $refused.Contains("changed after the run") -and
                   (Test-Run $rebuilt) -and [bool]$resultsSheet.ProtectContents -and $status -eq "CURRENT") `
        ("Export after an edit: $refused; run: $rebuilt; Results protected again: $($resultsSheet.ProtectContents); status $status")

    # 9: bank figures entered, a run reconciles them, the export succeeds.
    $bank = $workbook.Worksheets.Item("BankNettingSets")
    $eadColumn = Get-HeaderColumn $resultsSheet $resultsHeader.Row "EAD"
    $bankRow = (Get-NamedCell $workbook "BankNettingSets_Header").Offset(1, 0)
    # Cast, so that Excel receives a plain string and number.
    $bankRow.Value2 = [string]$resultsHeader.Offset(1, 0).Value2
    $bankRow.Offset(0, 1).Value2 = [string]$resultsHeader.Offset(1, 2).Value2
    if ($eadColumn -gt 0) {
        $bankRow.Offset(0, 2).Value2 = [double]$resultsSheet.Cells.Item($resultsHeader.Row + 1, $eadColumn).Value2
    }
    $reconciled = Invoke-Macro $excel $workbook "M_Main.RunSACCR_Silent"
    $exported = Invoke-Macro $excel $workbook "M_Main.ExportEvidence_Silent" @((Join-Path $work "evidence.csv"))
    Add-Result 9 ($eadColumn -gt 0 -and (Test-Run $reconciled) -and $reconciled.Contains("; reconciliation=DONE;") -and
                  $exported.StartsWith("RESULT=OK;")) ("Run with bank figures: $reconciled; export: $exported")
    [void]$bankRow.Resize(1, 3).ClearContents()

    # 8: Export import specifications, Import CSV on both staging sheets, a
    # staged value corrected, Validate staging, Commit import, Run SA-CCR.
    $specification = Invoke-Macro $excel $workbook "M_Main.ExportImportSpecification_Silent" @((Join-Path $work "specification.html"))
    $loadedNs = Invoke-Macro $excel $workbook "M_Main.ImportCsv_Silent" @("NettingSets", $nettingSetsCsv, $true)
    $loadedTr = Invoke-Macro $excel $workbook "M_Main.ImportCsv_Silent" @("Trades", $tradesCsv, $true)
    $staged = $workbook.Worksheets.Item("Import_Trades")
    $stagedHeader = Get-NamedCell $workbook "ImportTrades_Header"
    $stagedRow = $stagedHeader.Row + 1
    $commentColumn = Get-HeaderColumn $staged $stagedHeader.Row "Comment"
    $editable = $commentColumn -gt 0 -and (Test-Write ($staged.Cells.Item($stagedRow, $commentColumn)) "Corrected in the check")
    $lineLocked = [bool]$stagedHeader.Offset(1, 0).Locked -and -not [bool]$stagedHeader.Offset(1, 1).Locked
    $validated = Invoke-Macro $excel $workbook "M_Main.ValidateStaging_Silent"
    $committed = Invoke-Macro $excel $workbook "M_Main.CommitStaging_Silent"
    $ran = Invoke-Macro $excel $workbook "M_Main.RunSACCR_Silent"
    $open = Get-Unprotected $workbook
    Add-Result 8 ($specification.StartsWith("RESULT=OK;") -and $loadedNs.StartsWith("RESULT=LOADED;") -and
                  $loadedTr.StartsWith("RESULT=LOADED;") -and $editable -and $lineLocked -and
                  $validated.StartsWith("RESULT=VALID;") -and $committed.StartsWith("RESULT=COMMITTED;") -and
                  (Test-Run $ran) -and $ran.Contains("; errors=0;") -and $ran.Contains("; trades_used=5;") -and
                  $open.Count -eq 0) `
        ("Specification: $specification; NettingSets: $loadedNs; Trades: $loadedTr; staged value editable: $editable; " +
         "CSV line locked, values unlocked: $lineLocked; validation: $validated; commit: $committed; run: $ran; " +
         "unprotected [" + ($open -join ", ") + "]. The commit's confirmation dialog is not shown by the silent entry point")

    # 12: save, close and reopen, then Run SA-CCR.
    Save-ProductionWorkbook $workbook
    Close-Workbook
    Open-WithMacros
    $excel = $script:excel
    $workbook = $script:workbook
    $open = Get-Unprotected $workbook
    $ran = Invoke-Macro $excel $workbook "M_Main.RunSACCR_Silent"
    Add-Result 12 ($open.Count -eq 0 -and (Test-Run $ran) -and $ran.Contains("; trades_used=5;")) `
        ("After save and reopen: unprotected [" + ($open -join ", ") + "]; run: $ran")

    # 13: a VALID staging validation stays current across save and reopen;
    # an edit saved and reopened refuses Commit import.
    $loadedNs = Invoke-Macro $excel $workbook "M_Main.ImportCsv_Silent" @("NettingSets", $nettingSetsCsv, $true)
    $loadedTr = Invoke-Macro $excel $workbook "M_Main.ImportCsv_Silent" @("Trades", $tradesCsv, $true)
    $validated = Invoke-Macro $excel $workbook "M_Main.ValidateStaging_Silent"
    Save-ProductionWorkbook $workbook
    Close-Workbook
    Open-WithMacros
    $excel = $script:excel
    $workbook = $script:workbook
    $statusNs = [string](Get-NamedCell $workbook "ImportNS_Status").Value2
    $statusTr = [string](Get-NamedCell $workbook "ImportTR_Status").Value2
    $current = [bool]$excel.Run("'" + $workbook.Name + "'!M_Main.StagingValidationCurrent")
    $staged = $workbook.Worksheets.Item("Import_Trades")
    $staged.Cells.Item($stagedRow, $commentColumn).Value2 = "Changed before saving"
    Save-ProductionWorkbook $workbook
    Close-Workbook
    Open-WithMacros
    $excel = $script:excel
    $workbook = $script:workbook
    $edited = [string](Get-NamedCell $workbook "ImportTR_Status").Value2
    $refused = Invoke-Macro $excel $workbook "M_Main.CommitStaging_Silent"
    Add-Result 13 ($loadedNs.StartsWith("RESULT=LOADED;") -and $loadedTr.StartsWith("RESULT=LOADED;") -and
                   $validated.StartsWith("RESULT=VALID;") -and $statusNs -eq "VALID" -and $statusTr -eq "VALID" -and
                   $current -and $edited -eq "EDITED" -and $refused.StartsWith("RESULT=REFUSED;")) `
        ("Validation: $validated; after reopening: $statusNs and $statusTr, current: $current; after an edit, " +
         "save and reopen: $edited, commit: $refused")
}
catch {
    Add-Stop ("The macros-enabled checks stopped: " + (Get-StopDetail $_))
}
finally {
    Close-Workbook
    Stop-StartedExcel
    Unregister-ExcelBusyRetry
}

# ----------------------------------------------------------------------------
# Record
# ----------------------------------------------------------------------------
$numbers = @($script:results | ForEach-Object { [int]($_.Split(" ")[0]) } | Sort-Object -Unique)
$missing = @(1..14 | Where-Object { $numbers -notcontains $_ })
foreach ($number in $missing) {
    Add-Result $number $false "Not run: an earlier step stopped"
}
$ordered = @($script:results | Sort-Object { [int]($_.Split(" ")[0]) })
$ordered += @($script:stops | ForEach-Object { "STOPPED - " + $_ })
$text = "Manual protection checks of docs/workbook/WORKBOOK_PROTECTION.md, run by tools/Check-SACCR-Protection.ps1`r`n" +
        "Workbook: production build of " + (& git -C $RepoRoot rev-parse HEAD).Trim() + "`r`n" +
        (($ordered | ForEach-Object { $_ }) -join "`r`n") + "`r`n"
$verdict = "RESULT=FAIL"
if ($script:failures -eq 0 -and $script:stops.Count -eq 0) {
    $verdict = "RESULT=PASS"
}
$text += "$verdict; checks=14; failed=$($script:failures)`r`n"
[System.IO.File]::WriteAllText((Join-Path $OutputDir "protection-checks.txt"), $text, $utf8NoBom)
Write-Host "$verdict; checks=14; failed=$($script:failures)"
if ($verdict -eq "RESULT=PASS") {
    exit 0
}
exit 1
