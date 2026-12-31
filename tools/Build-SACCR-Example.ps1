<#
.SYNOPSIS
Build the pseudo-real example workbook (#1093) from a release workbook: the
files of examples\pseudo-real imported, run, recorded and saved on Cover.
.DESCRIPTION
The release workbook is never changed: it is copied to -OutputPath, and only
the copy is opened and saved. In one Excel session, with the macros enabled
for that session only (AutomationSecurity Low; the Trust Center is not
changed), the script:
1. with -Prepare, first makes the release workbook from a fresh production
   build (tools\Sync-SACCR-VBA.ps1 -Mode Production -FromTemplate), as step 7
   of RELEASING.md does: Auto_Open, Debug > Compile VBAProject (a watchdog
   closes this Excel when the compile has not returned after 60 seconds, as
   when a compile error opens a dialog in the VBE), Run SA-CCR on the
   demonstration portfolio, Clear outputs, saved on Cover;
2. copies the release workbook to -OutputPath, opens the copy and runs its
   Auto_Open;
3. imports the pseudo-real files in the order of examples\pseudo-real\README.md
   through the workbook's public silent entry points (M_Main): Counterparties
   (ImportBankCsv_Silent), NettingSets and Trades (ImportCsv_Silent),
   ValidateStaging_Silent, CommitStaging_Silent, then both staging sheets
   cleared (ClearStaging_Silent, #1091), so that no cell keeps the folder of
   a file; the bank figures (ImportBankCsv_Silent); RunHistory and
   ResultsHistory (ImportRunHistory_Silent, ImportResultsHistory_Silent);
4. runs SA-CCR (RunSACCR_Silent) and records the run of the reporting date
   (RecordRun_Silent);
5. checks the figures against the run of the files that the full Excel
   check records, the table "A run of the files" of
   examples\pseudo-real\README.md (test_build_example_script.py keeps the
   figures below in step with it): the rows of each import, the legs and
   economic trades used, the netting sets of each regime, the total EAD of
   both regimes, the ERROR, WARNING and INFO lines of Checks, five CRR
   periods on RunHistory, both staging sheets EMPTY with no file, Results
   CURRENT, and no cell the build wrote holding the Windows or Excel user
   name;
6. activates Cover, saves and closes Excel;
7. removes from the saved package what names a person or a folder: the
   author and the last author of docProps/core.xml, the company and the
   manager of docProps/app.xml, and the folder Excel records on saving in
   xl/workbook.xml (x15ac:absPath). Excel's own setting, Remove personal
   information from file properties on save, is not used: on a workbook
   with macros it makes the save wait on a privacy warning that
   DisplayAlerts does not suppress.
Each step's result goes to -ReportPath (default: example-build.txt next to
the output); the last line is RESULT=PASS or RESULT=FAIL. The exit code is
0 only on RESULT=PASS. The VBA project is not touched: the source round
trip of the output (tools\Export-SACCR-VBA.ps1, tools\compare_vba_export.py
--mode production) and tools\check_package_privacy.py --allow-author K-SACCR
are run on it afterwards, by tools\Verify-SACCR-Branch.ps1 -Example on the
runner or by hand as RELEASING.md describes. Needs Windows desktop Excel and,
with -Prepare, Trust access to the VBA project object model.
.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Build-SACCR-Example.ps1 -WorkbookPath .\K-SACCR_1.3.7.xlsm -OutputPath .\K-SACCR_1.3.7_pseudo-real_example.xlsm
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$WorkbookPath,
    [Parameter(Mandatory = $true)]
    [string]$OutputPath,
    [Parameter(Mandatory = $false)]
    [string]$DataFolder,
    [Parameter(Mandatory = $false)]
    [string]$ReportPath,
    [Parameter(Mandatory = $false)]
    [string]$RepoRoot,
    [Parameter(Mandatory = $false)]
    [switch]$Prepare
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Calls Excel rejects while it is busy are retried for up to two minutes
# (#773); see tools\Excel-BusyRetry.ps1.
. (Join-Path $PSScriptRoot "Excel-BusyRetry.ps1")
[void](Register-ExcelBusyRetry)

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent $PSScriptRoot
}
if ([string]::IsNullOrWhiteSpace($DataFolder)) {
    $DataFolder = Join-Path $RepoRoot "examples\pseudo-real"
}
$WorkbookPath = (Resolve-Path -LiteralPath $WorkbookPath).Path
$DataFolder = (Resolve-Path -LiteralPath $DataFolder).Path
$OutputPath = [System.IO.Path]::GetFullPath($OutputPath)
if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $ReportPath = Join-Path (Split-Path -Parent $OutputPath) "example-build.txt"
}
$ReportPath = [System.IO.Path]::GetFullPath($ReportPath)

$msoAutomationSecurityLow = 1
$xlAutoOpen = 1
$xlUp = -4162
$xlValues = -4163
$xlPart = 2
$compileControlId = 578
$compileSeconds = 60
# The longest the whole Excel session may take: a dialog that waits for a person would otherwise hold
# the runner until the workflow's timeout. The pseudo-real run takes a few minutes.
$sessionSeconds = 600
# Seconds Excel is left idle before a save or a close, so that what it has
# scheduled with Application.OnTime runs first (#869).
$idleSeconds = 5
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# The run of the pseudo-real files that the full Excel check records: the table "A run of the files"
# of examples\pseudo-real\README.md (test_build_example_script.py checks that they agree). The CRR
# periods are the four recorded quarters of the files and the run of the reporting date.
$Expected = [ordered]@{
    Counterparties  = 623
    NettingSets     = 738
    Trades          = 18181
    BankNettingSets = 732
    BankTrades      = 4799
    RunHistory      = 8
    ResultsHistory  = 2720
    EconomicTrades  = 9611
    CrrNettingSets  = 737
    BcbsNettingSets = 1
    TotalEadCrr     = "752990806.78"
    TotalEadBcbs    = "1557878.10"
    Errors          = 0
    Warnings        = 15
    Infos           = 33
    CrrPeriods      = 5
    ReportingDate   = "2026-09-30"
}

$script:report = New-Object System.Collections.Generic.List[string]
$script:failures = 0

function Write-Report {
    # One line of the report, written to the file at once, so that a session the watchdog ends leaves its
    # last step there, and on the console.
    param([string]$Text)
    $script:report.Add($Text)
    [System.IO.File]::AppendAllText($ReportPath, $Text + "`r`n", $utf8NoBom)
    Write-Host $Text
}

function Start-SessionWatchdog {
    # A job that ends the Excel of this build when the marker file has not appeared after Seconds.
    param([uint32]$ProcessId, [int]$Seconds, [string]$Marker)
    if ($ProcessId -eq 0) {
        return $null
    }
    return Start-Job -ArgumentList $ProcessId, $Seconds, $Marker -ScriptBlock {
        param([uint32]$ProcessId, [int]$Seconds, [string]$Marker)
        $deadline = (Get-Date).AddSeconds($Seconds)
        while ((Get-Date) -lt $deadline) {
            if (Test-Path -LiteralPath $Marker) {
                return "released"
            }
            Start-Sleep -Milliseconds 500
        }
        Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue
        return "closed"
    }
}

function Stop-SessionWatchdog {
    # Release a watchdog and return what it did: "released", "closed", or "none" without one.
    param($Job, [string]$Marker)
    if ($null -eq $Job) {
        return "none"
    }
    [System.IO.File]::WriteAllText($Marker, "done", $utf8NoBom)
    $outcome = [string](Receive-Job -Job $Job -Wait -AutoRemoveJob)
    Remove-Item -LiteralPath $Marker -Force -ErrorAction SilentlyContinue
    return $outcome
}

function Add-Check {
    # One check of a figure: CHECK=Name; expected=E; got=G; PASS or FAIL.
    param([string]$Name, [string]$Want, [string]$Got)
    $verdict = "PASS"
    if ($Want -ne $Got) {
        $verdict = "FAIL"
        $script:failures++
    }
    Write-Report ("CHECK={0}; expected={1}; got={2}; {3}" -f $Name, $Want, $Got, $verdict)
}

function Get-Field {
    # The value of "name=value" in a result line of the workbook, or "" when it is not there.
    param([string]$Result, [string]$Name)
    foreach ($field in ($Result -split '; ')) {
        if ($field.StartsWith($Name + "=")) {
            return $field.Substring($Name.Length + 1)
        }
    }
    return ""
}

function Format-Amount {
    # A total of a result line (Str$ of a Double) rounded to cents, as the README writes it without
    # its thousands separators; "" when it is not a number.
    param([string]$Text)
    $value = 0.0
    $style = [System.Globalization.NumberStyles]::Float
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    if (-not [double]::TryParse($Text.Trim(), $style, $culture, [ref]$value)) {
        return ""
    }
    return ([Math]::Round($value, 2)).ToString("0.00", $culture)
}

function Invoke-Macro {
    # Run a public macro of the workbook through Application.Run and return its result line.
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

function Invoke-Step {
    # One step of the build: the macro's result line goes to the report, with the folder of the
    # data replaced; a result that does not start with Want stops the build.
    param($Excel, $Workbook, [string]$Label, [string]$Name, [object[]]$Arguments, [string]$Want)
    $started = Get-Date
    $result = Invoke-Macro $Excel $Workbook $Name $Arguments
    $seconds = [Math]::Round(((Get-Date) - $started).TotalSeconds, 1)
    $shown = $result.Replace($DataFolder + "\", "")
    Write-Report ("STEP={0}; seconds={1}; {2}" -f $Label,
                  $seconds.ToString([System.Globalization.CultureInfo]::InvariantCulture), $shown)
    if (-not $result.StartsWith($Want)) {
        throw ("The step " + $Label + " gave " + $shown)
    }
    return $result
}

function Get-DataFile {
    # The pseudo-real file of a kind.
    param([string]$Kind)
    $path = Join-Path $DataFolder ("K-SACCR_" + $Kind + "_example.csv")
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "The data folder has no K-SACCR_${Kind}_example.csv."
    }
    return $path
}

function Get-TableBlock {
    # The rows of a table below its header cell (a workbook name in column C), Width columns wide, up
    # to the last row with a value in column C; a list of object arrays, one per row.
    param($Workbook, [string]$HeaderName, [int]$Width)
    $header = $Workbook.Names.Item($HeaderName).RefersToRange.Cells.Item(1, 1)
    $sheet = $header.Worksheet
    $first = [int]$header.Row + 1
    $column = [int]$header.Column
    $last = [int]$sheet.Cells.Item($sheet.Rows.Count, $column).End($xlUp).Row
    $rows = New-Object System.Collections.Generic.List[object]
    if ($last -lt $first) {
        return , $rows
    }
    $values = $sheet.Range($sheet.Cells.Item($first, $column), $sheet.Cells.Item($last, $column + $Width - 1)).Value2
    for ($r = 1; $r -le ($last - $first + 1); $r++) {
        $row = New-Object object[] $Width
        for ($c = 1; $c -le $Width; $c++) {
            if ($Width -eq 1 -and $last -eq $first) {
                $row[0] = $values
            }
            else {
                $row[$c - 1] = $values[$r, $c]
            }
        }
        if (-not [string]::IsNullOrWhiteSpace([string]$row[0])) {
            $rows.Add($row)
        }
    }
    return , $rows
}

function Get-DateText {
    # A reference date of RunHistory as yyyy-mm-dd, whether the cell holds a serial or a text.
    param($Value)
    if ($Value -is [double]) {
        return [DateTime]::FromOADate($Value).ToString("yyyy-MM-dd", [System.Globalization.CultureInfo]::InvariantCulture)
    }
    return ([string]$Value).Trim()
}

function Find-PersonalText {
    # The cells, as Sheet!A1, of every sheet whose value holds one of Texts as a word; the texts
    # themselves are never written to the report.
    param($Workbook, [string[]]$Texts)
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($text in $Texts) {
        $word = New-Object System.Text.RegularExpressions.Regex(
            ("(?<![A-Za-z0-9])" + [regex]::Escape($text) + "(?![A-Za-z0-9])"),
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        foreach ($sheet in @($Workbook.Worksheets)) {
            $hit = $sheet.UsedRange.Find($text, [Type]::Missing, $xlValues, $xlPart)
            if ($null -eq $hit) {
                continue
            }
            $firstAddress = [string]$hit.Address($false, $false)
            for ($count = 0; $count -lt 1000; $count++) {
                if ($word.IsMatch([string]$hit.Text)) {
                    $found.Add([string]$sheet.Name + "!" + [string]$hit.Address($false, $false))
                }
                $hit = $sheet.UsedRange.FindNext($hit)
                if ($null -eq $hit -or [string]$hit.Address($false, $false) -eq $firstAddress) {
                    break
                }
            }
        }
    }
    return , $found
}

function Invoke-ProjectCompile {
    # Debug > Compile VBAProject, as tools\Verify-SACCR-Branch.ps1 runs it: a job closes this Excel
    # when the compile has not returned after $compileSeconds, as when a compile error opens a dialog
    # in the VBE that the command waits on.
    param($Excel, $Workbook)
    $marker = $OutputPath + ".compile.marker"
    $job = Start-SessionWatchdog ([uint32](Get-ExcelProcessId $Excel)) $compileSeconds $marker
    $compiled = $false
    $failure = ""
    try {
        $vbe = $Excel.VBE
        $vbe.MainWindow.Visible = $true
        $vbe.ActiveVBProject = $Workbook.VBProject
        $control = $vbe.CommandBars.FindControl(1, $compileControlId)
        if ($null -eq $control) {
            throw "Debug > Compile VBAProject was not found in the VBE."
        }
        if ($control.Enabled) {
            [void]$control.Execute()
        }
        for ($attempt = 0; $attempt -lt 10 -and -not $compiled; $attempt++) {
            Start-Sleep -Milliseconds 500
            $compiled = -not $vbe.CommandBars.FindControl(1, $compileControlId).Enabled
        }
        $vbe.MainWindow.Visible = $false
    }
    catch {
        $failure = $_.Exception.Message
    }
    finally {
        $outcome = Stop-SessionWatchdog $job $marker
    }
    if ($outcome -eq "closed") {
        throw "Debug > Compile VBAProject did not return in $compileSeconds s, as when a compile error opens a dialog; Excel was closed."
    }
    if ($failure -ne "") {
        throw ("The compile could not be run: " + $failure)
    }
    if (-not $compiled) {
        throw "Debug > Compile VBAProject did not complete on its own."
    }
    Write-Report "STEP=Compile; Debug > Compile VBAProject completed with no error"
}

function Open-WithMacros {
    # Open a workbook with its macros enabled for this Excel session, check that they run and run its
    # Auto_Open, as Excel does when a user opens it.
    param($Excel, [string]$Path)
    $book = $Excel.Workbooks.Open($Path)
    if ([bool]$book.ReadOnly) {
        throw "The workbook opened read-only: another Excel holds it."
    }
    $status = ""
    try {
        $status = Invoke-Macro $Excel $book "M_Main.ResultsStatus"
    }
    catch {
        throw ("The workbook's macros did not run although they were enabled for this Excel session: " +
               $_.Exception.Message)
    }
    [void]$book.RunAutoMacros($xlAutoOpen)
    Write-Report ("OPENED=" + [System.IO.Path]::GetFileName($Path) + "; results=" + $status)
    return $book
}

function Save-OnCover {
    # Cover active with its first cell selected, a moment of idle for what Excel scheduled, then the save.
    param($Excel, $Workbook)
    $cover = $Workbook.Worksheets.Item("Cover")
    [void]$cover.Activate()
    try {
        [void]$cover.Range("A1").Select()
        $Excel.ActiveWindow.ScrollRow = 1
        $Excel.ActiveWindow.ScrollColumn = 1
    }
    catch {
        Write-Report ("NOTE=Cover A1 could not be selected: " + $_.Exception.Message)
    }
    Start-Sleep -Seconds $idleSeconds
    $path = [string]$Workbook.FullName
    $before = [System.IO.File]::GetLastWriteTimeUtc($path)
    [void]$Workbook.Save()
    $after = [System.IO.File]::GetLastWriteTimeUtc($path)
    if (-not [bool]$Workbook.Saved -or $after -le $before) {
        throw ("The save did not reach the file " + [System.IO.Path]::GetFileName($path) + ".")
    }
    Write-Report ("SAVED=" + [System.IO.Path]::GetFileName($path) + "; sheet=" + [string]$Workbook.ActiveSheet.Name)
}

function Clear-PackagePersonalInformation {
    # Remove from a saved package the properties that name a person, and the folder it was saved from: the
    # author and the last author (docProps/core.xml), the company and the manager (docProps/app.xml), and
    # x15ac:absPath (xl/workbook.xml). Every other part, the VBA project among them, is left as it is.
    # Returns the parts changed.
    param([string]$Path)
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $rules = [ordered]@{
        "docProps/core.xml" = @('<dc:creator>[^<]*</dc:creator>', '<dc:creator\s*/>',
                                '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy\s*/>')
        "docProps/app.xml"  = @('<Company>[^<]*</Company>', '<Company\s*/>', '<Manager>[^<]*</Manager>', '<Manager\s*/>')
        "xl/workbook.xml"   = @('<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<x15ac:absPath\b[^>]*/>\s*</mc:Choice>\s*</mc:AlternateContent>',
                                '<x15ac:absPath\b[^>]*/>')
    }
    $changed = New-Object System.Collections.Generic.List[string]
    $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        foreach ($part in $rules.Keys) {
            $entry = $zip.GetEntry($part)
            if ($null -eq $entry) {
                continue
            }
            $reader = New-Object System.IO.StreamReader($entry.Open(), $utf8NoBom, $true)
            try {
                $text = $reader.ReadToEnd()
            }
            finally {
                $reader.Dispose()
            }
            $clean = $text
            foreach ($pattern in $rules[$part]) {
                $clean = [regex]::Replace($clean, $pattern, "")
            }
            if ($clean -cne $text) {
                $bytes = $utf8NoBom.GetBytes($clean)
                $stream = $entry.Open()
                try {
                    $stream.SetLength(0)
                    $stream.Write($bytes, 0, $bytes.Length)
                }
                finally {
                    $stream.Dispose()
                }
                $changed.Add($part)
            }
        }
    }
    finally {
        $zip.Dispose()
    }
    return , $changed
}

function Close-Book {
    # Close a workbook without saving again, after a moment of idle.
    param($Workbook)
    if ($null -eq $Workbook) {
        return
    }
    Start-Sleep -Seconds $idleSeconds
    try {
        [void]$Workbook.Close($false)
    }
    catch {
        Write-Report ("NOTE=the workbook could not be closed: " + $_.Exception.Message)
    }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Workbook)
}

# ----------------------------------------------------------------------------
# Build
# ----------------------------------------------------------------------------
if (Test-Path -LiteralPath $OutputPath) {
    throw "The output exists already: $OutputPath. An example is never built over another file."
}
if ($OutputPath -eq $WorkbookPath) {
    throw "The output must be another file than the release workbook."
}
$outputFolder = Split-Path -Parent $OutputPath
if (-not (Test-Path -LiteralPath $outputFolder -PathType Container)) {
    New-Item -ItemType Directory -Path $outputFolder | Out-Null
}
[System.IO.File]::WriteAllText($ReportPath, "", $utf8NoBom)
Write-Report ("EXAMPLE=" + [System.IO.Path]::GetFileName($OutputPath) + "; from=" +
              [System.IO.Path]::GetFileName($WorkbookPath) + "; started=" + (Get-Date).ToString("yyyy-MM-ddTHH:mm:sszzz"))

$excel = $null
$book = $null
$processId = [uint32]0
$sessionMarker = $OutputPath + ".session.marker"
$sessionJob = $null
$saved = $false
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    $processId = [uint32](Get-ExcelProcessId $excel)
    $sessionJob = Start-SessionWatchdog $processId $sessionSeconds $sessionMarker
    $excel.AutomationSecurity = $msoAutomationSecurityLow

    # 1. The release workbook from a fresh production build, as step 7 of RELEASING.md makes it.
    if ($Prepare) {
        $book = Open-WithMacros $excel $WorkbookPath
        Invoke-ProjectCompile $excel $book
        [void](Invoke-Step $excel $book "RunSACCR demonstration" "M_Main.RunSACCR_Silent" @() "RESULT=OK;")
        [void](Invoke-Step $excel $book "ClearOutputs" "M_Main.ClearOutputs_Silent" @() "RESULT=OK;")
        Save-OnCover $excel $book
        Close-Book $book
        $book = $null
    }

    # 2. A copy of the release workbook, which is not changed.
    Copy-Item -LiteralPath $WorkbookPath -Destination $OutputPath
    $book = Open-WithMacros $excel $OutputPath

    # The cells that name the Windows user or Excel's user name in the release workbook itself, so that
    # only those the build adds count: a short name can be an ordinary word of the sheets' text.
    $personal = @(@([string]$env:USERNAME, [string]$excel.UserName) |
                  Where-Object { $_.Trim().Length -ge 3 } | ForEach-Object { $_.Trim() } | Select-Object -Unique)
    $baseline = Find-PersonalText $book $personal

    # 3. The files, in the order of examples\pseudo-real\README.md; the staging sheets cleared after the commit.
    $loaded = @{}
    foreach ($kind in @("Counterparties")) {
        $loaded[$kind] = Invoke-Step $excel $book ("ImportBankCsv " + $kind) "M_Main.ImportBankCsv_Silent" `
            @($kind, (Get-DataFile $kind), $true) "RESULT=LOADED;"
    }
    foreach ($kind in @("NettingSets", "Trades")) {
        $loaded[$kind] = Invoke-Step $excel $book ("ImportCsv " + $kind) "M_Main.ImportCsv_Silent" `
            @($kind, (Get-DataFile $kind), $true) "RESULT=LOADED;"
    }
    $validated = Invoke-Step $excel $book "ValidateStaging" "M_Main.ValidateStaging_Silent" @() "RESULT=VALID;"
    $committed = Invoke-Step $excel $book "CommitStaging" "M_Main.CommitStaging_Silent" @() "RESULT=COMMITTED;"
    foreach ($kind in @("NettingSets", "Trades")) {
        [void](Invoke-Step $excel $book ("ClearStaging " + $kind) "M_Main.ClearStaging_Silent" @($kind) "RESULT=CLEARED;")
    }
    foreach ($kind in @("BankNettingSets", "BankTrades")) {
        $loaded[$kind] = Invoke-Step $excel $book ("ImportBankCsv " + $kind) "M_Main.ImportBankCsv_Silent" `
            @($kind, (Get-DataFile $kind), $true) "RESULT=LOADED;"
    }
    $loaded["RunHistory"] = Invoke-Step $excel $book "ImportRunHistory" "M_Main.ImportRunHistory_Silent" `
        @((Get-DataFile "RunHistory"), $true) "RESULT=LOADED;"
    $loaded["ResultsHistory"] = Invoke-Step $excel $book "ImportResultsHistory" "M_Main.ImportResultsHistory_Silent" `
        @((Get-DataFile "ResultsHistory"), $true) "RESULT=LOADED;"

    # 4. The run, and its record.
    $run = Invoke-Step $excel $book "RunSACCR" "M_Main.RunSACCR_Silent" @() "RESULT=OK;"
    $recorded = Invoke-Step $excel $book "RecordRun" "M_Main.RecordRun_Silent" @($false) "RESULT=RECORDED;"

    # 5. The figures.
    foreach ($kind in @("Counterparties", "NettingSets", "Trades", "BankNettingSets", "BankTrades", "RunHistory",
                        "ResultsHistory")) {
        Add-Check ("rows " + $kind) ([string]$Expected[$kind]) (Get-Field $loaded[$kind] "records")
    }
    Add-Check "staged netting sets" ([string]$Expected.NettingSets) (Get-Field $validated "nettingsets")
    Add-Check "staged legs" ([string]$Expected.Trades) (Get-Field $validated "trades")
    Add-Check "committed netting sets" ([string]$Expected.NettingSets) (Get-Field $committed "nettingsets")
    Add-Check "committed legs" ([string]$Expected.Trades) (Get-Field $committed "trades")
    Add-Check "legs used" ([string]$Expected.Trades) (Get-Field $run "trades_used")
    Add-Check "legs read" ([string]$Expected.Trades) (Get-Field $run "trades_read")
    Add-Check "economic trades used" ([string]$Expected.EconomicTrades) (Get-Field $run "economic_trades_used")
    Add-Check "incomplete netting sets" "0" (Get-Field $run "incomplete")
    Add-Check "total EAD CRR" $Expected.TotalEadCrr (Format-Amount (Get-Field $run "total_ead_crr"))
    Add-Check "total EAD BCBS" $Expected.TotalEadBcbs (Format-Amount (Get-Field $run "total_ead_bcbs"))
    Add-Check "run errors" ([string]$Expected.Errors) (Get-Field $run "errors")
    Add-Check "run warnings" ([string]$Expected.Warnings) (Get-Field $run "warnings")
    Add-Check "recorded date" $Expected.ReportingDate (Get-Field $recorded "date")
    Add-Check "recorded regimes" "2" (Get-Field $recorded "rows")
    Add-Check "recorded netting sets" ([string]($Expected.CrrNettingSets + $Expected.BcbsNettingSets)) (Get-Field $recorded "detail")
    Add-Check "replaced rows" "0" (Get-Field $recorded "replaced")

    # Checks: the lines of each severity, column C of the table (CK_CODE_COL is its seventh column).
    $counts = @{ ERROR = 0; WARNING = 0; INFO = 0 }
    foreach ($row in (Get-TableBlock $book "Checks_Header" 1)) {
        $severity = ([string]$row[0]).Trim()
        if ($counts.ContainsKey($severity)) {
            $counts[$severity]++
        }
    }
    Add-Check "Checks ERROR lines" ([string]$Expected.Errors) ([string]$counts["ERROR"])
    Add-Check "Checks WARNING lines" ([string]$Expected.Warnings) ([string]$counts["WARNING"])
    Add-Check "Checks INFO lines" ([string]$Expected.Infos) ([string]$counts["INFO"])

    # RunHistory: date, regime, EAD, RC, PFE, netting sets and legs (RH_DATE to RH_LEGS).
    $periods = New-Object System.Collections.Generic.HashSet[string]
    $sets = @{ CRR = ""; BCBS = "" }
    $legs = @{ CRR = ""; BCBS = "" }
    $historyRows = 0
    foreach ($row in (Get-TableBlock $book "RunHistory_Header" 7)) {
        $historyRows++
        $date = Get-DateText $row[0]
        $regime = ([string]$row[1]).Trim()
        if ($regime -eq "CRR") {
            [void]$periods.Add($date)
        }
        if ($date -eq $Expected.ReportingDate -and $sets.ContainsKey($regime)) {
            $sets[$regime] = [string]$row[5]
            $legs[$regime] = [string]$row[6]
        }
    }
    Add-Check "RunHistory rows" ([string]($Expected.RunHistory + 2)) ([string]$historyRows)
    Add-Check "RunHistory CRR periods" ([string]$Expected.CrrPeriods) ([string]$periods.Count)
    Add-Check "netting sets CRR" ([string]$Expected.CrrNettingSets) $sets["CRR"]
    Add-Check "netting sets BCBS" ([string]$Expected.BcbsNettingSets) $sets["BCBS"]
    $legsTotal = ""
    $crrLegs = 0
    $bcbsLegs = 0
    if ([int]::TryParse($legs["CRR"], [ref]$crrLegs) -and [int]::TryParse($legs["BCBS"], [ref]$bcbsLegs)) {
        $legsTotal = [string]($crrLegs + $bcbsLegs)
    }
    Add-Check "legs of the recorded netting sets" ([string]$Expected.Trades) $legsTotal
    $detailRows = (Get-TableBlock $book "ResultsHistory_Header" 1).Count
    Add-Check "ResultsHistory rows" ([string]($Expected.ResultsHistory + $Expected.CrrNettingSets + $Expected.BcbsNettingSets)) `
        ([string]$detailRows)

    # The staging sheets as the template ships them, with no file named; the results current.
    foreach ($prefix in @("ImportNS", "ImportTR")) {
        Add-Check ($prefix + " status") "EMPTY" ([string]$book.Names.Item($prefix + "_Status").RefersToRange.Cells.Item(1, 1).Value2)
        Add-Check ($prefix + " file") "" ([string]$book.Names.Item($prefix + "_File").RefersToRange.Cells.Item(1, 1).Value2)
    }
    Add-Check "Results status" "CURRENT" (Invoke-Macro $excel $book "M_Main.ResultsStatus")

    # No cell the build wrote names the Windows user or Excel's user name.
    $named = Find-PersonalText $book $personal
    $added = @($named | Where-Object { -not $baseline.Contains($_) })
    Add-Check "cells naming the user" "" ($added -join ",")
    if ($baseline.Count -gt 0) {
        Write-Report ("NOTE=" + $baseline.Count + " cell(s) of the release workbook hold a word equal to a user name")
    }

    # 6. Saved on Cover.
    if ($script:failures -eq 0) {
        Save-OnCover $excel $book
        $saved = $true
    }
}
catch {
    $script:failures++
    Write-Report ("FAILURE=" + ($_.Exception.Message -replace '[\r\n]+', ' '))
}
finally {
    Close-Book $book
    $book = $null
    if ($null -ne $excel) {
        try {
            [void]$excel.Quit()
        }
        catch {
        }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        $excel = $null
    }
    if ((Stop-SessionWatchdog $sessionJob $sessionMarker) -eq "closed") {
        $script:failures++
        Write-Report "FAILURE=Excel closed by the watchdog after $sessionSeconds s; the step before is the last that ended"
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if (-not (Wait-ExcelExit $processId 60)) {
        Write-Report ("NOTE=Excel (process " + $processId + ") had not exited 60 s after Quit")
    }
    Unregister-ExcelBusyRetry
}

# 7. No person and no folder in the package, once Excel has let go of the file.
if ($saved -and $script:failures -eq 0) {
    try {
        $cleaned = Clear-PackagePersonalInformation $OutputPath
        Write-Report ("CLEANED=" + ($cleaned -join ", "))
    }
    catch {
        $script:failures++
        Write-Report ("FAILURE=the package could not be cleaned: " + ($_.Exception.Message -replace '[\r\n]+', ' '))
    }
}

$size = 0
if ($script:failures -eq 0 -and (Test-Path -LiteralPath $OutputPath)) {
    $size = (Get-Item -LiteralPath $OutputPath).Length
}
$verdict = "FAIL"
if ($script:failures -eq 0 -and $size -gt 0) {
    $verdict = "PASS"
}
Write-Report ("RESULT={0}; failures={1}; size_bytes={2}" -f $verdict, $script:failures, $size)
if ($verdict -eq "PASS") {
    exit 0
}
exit 1
