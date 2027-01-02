<#
.SYNOPSIS
Check out a branch of origin, certify it with tools\Certify-SACCR.ps1, or
run the quick pull-request check with -Quick, and print a short summary to
report.
.DESCRIPTION
For the branch of a pull request, with one command on the Windows host:
1. refuses a working tree with changes to tracked files, as
   Certify-SACCR.ps1 does, and never discards them;
2. fetches the branch from origin and checks it out: a local branch that
   tracks origin is created when there is none, and an existing one is
   fast-forwarded to origin. A local branch with commits origin does not
   have is refused;
3. without -Quick, runs tools\Certify-SACCR.ps1 of that branch, in its own
   PowerShell, with a new bundle folder next to the checkout:
   saccr-evidence-SHORTSHA, or saccr-evidence-SHORTSHA-yyyyMMdd-HHmmss when
   that folder exists already. Certification builds and compiles a
   development workbook, runs every suite on its own and Test_RunAll, runs
   the 14 protection checks and validates the bundle. It asks nothing; only
   tools\Certify-SACCR.ps1 -Attended asks the operator.
   With -Quick, runs the quick check of a pull request (#618) in the folder
   saccr-verify-SHORTSHA next to the checkout, unattended: it builds a
   development workbook, opens it with its macros enabled for that Excel
   session only (AutomationSecurity Low; the Trust Center is not changed),
   runs its Auto_Open as Excel does for a user, compiles it, runs
   Test_RunAll once (TEST_Suite.Verify, into summary.log),
   reviews every sheet (#706): Clear outputs, a picture of every sheet, a run
   of the demonstration portfolio, a second picture, and in both states the
   checks of tools\Review-SACCR-Sheets.ps1 against
   docs\workbook\sheet-style.json, into sheet-review.txt and the folder
   sheets; then, in the same Excel session, the reports at scale (#839):
   the pseudo-real portfolio of examples\pseudo-real loaded and run, the
   reconciliations of the Reports views and the time of each view switch,
   through TEST_Suite.ReportsAtScale into reports-scale.log, and a picture
   of each view; and runs the 14 protection checks with
   tools\Check-SACCR-Protection.ps1 -Unattended. No prompt is shown; a step
   that would need one stops the run. A compile error opens a dialog in the
   VBE, which the compile command waits on: a watchdog closes the Excel of
   this run when the compile has not returned after 60 seconds, and the run
   fails with that reason. The suites do not run on their own
   and no evidence record is written, so the folder is not an evidence
   bundle and tools\check_excel_evidence.py cannot validate it: a quick run
   is a pull-request check, never a release certification;
   With -Screenshots (#616), the smoke check followed by the documentation
   screenshots of tools\Take-SACCR-Screenshots.ps1, in the same Excel
   session, into the bundle's screenshots folder and screenshots.txt; the
   result is PASS only when the smoke check passed and every picture was
   taken. Run the script with this switch by hand: the Excel quick check
   workflow, which also started it, is disabled since 1.3.7;
   With -Benchmark (#917), the smoke check followed by the phase benchmark:
   the pseudo-real portfolio and the size ladder of 1,000, 10,000, 50,000
   and 100,000 legs, cut from it by tools\benchmark_portfolio.py, each in an Excel of its own
   opened on the workbook the smoke check built. TEST_Suite.Phases times
   every phase (the imports, the staging checks, Validate inputs, Run SA-CCR
   and its own phases, the views, Record run, the exports and a second run)
   into phases-LABEL.log, and the peak memory of each Excel process is read
   from outside into benchmark-phases.txt. The result is PASS only when the
   smoke check passed and every step of every portfolio gave its expected
   result and left Excel's state as it was. Run the script with this switch
   by hand, as with -Screenshots;
   With -Example (#1093), the pseudo-real example workbook, in the folder
   saccr-example-SHORTSHA, unattended and without the suites: the
   production workbook built from the commit (tools\Sync-SACCR-VBA.ps1
   -Mode Production -FromTemplate) and made the release workbook as step 7
   of RELEASING.md makes it, then the example built from it by
   tools\Build-SACCR-Example.ps1 -Prepare (the files of examples\pseudo-real
   imported, run, recorded, the staging sheets cleared, saved on Cover
   without personal information, its figures checked against the run the
   full check records), its source round trip in production mode
   (tools\Export-SACCR-VBA.ps1, tools\compare_vba_export.py) and
   tools\check_package_privacy.py --allow-author K-SACCR on it. The result
   is PASS only when the build, the round trip with binding=VERIFIED and
   the privacy check pass. Run the script with this switch by hand, as with
   -Screenshots, and open no other Excel until it ends: a step that exceeds
   its time is ended with every Excel started after it;
   With -Smoke, the smoke check of a pull request (#801), in the folder
   saccr-smoke-SHORTSHA: the quick check cut to the build, the Auto_Open,
   the compile and one pass of the harness and the calculation suites
   (TEST_Suite.Smoke, into summary.log), with no sheet review and no
   protection checks. It takes a few minutes; the full quick check and
   certification run before a release;
   With -Quick and -BenchmarkSizes, the quick run also runs the benchmark
   (TEST_Benchmark.RunBenchmark, #771) in the same Excel session after the
   sheet review, through TEST_Suite.Benchmark, into benchmark.log; its BENCH
   lines are added to the summary. The benchmark never changes the result of
   the quick check;
   With -DialogPictures, when a call to Excel is abandoned the log also
   pictures each dialog Excel shows into the bundle's sheets folder
   (busy-dialog-N.png). It is off by default: capturing another program's
   window is what an antivirus's behavioural protection may block;
   With -Commit the script checks nothing out: it verifies the commit the
   checkout already is at, and stops when HEAD is another commit. The
   automatic quick check of a pull request (#713), disabled since 1.3.7, used
   it, so that its result belonged to the commit that triggered it even when
   the branch had moved on while the run waited. -Branch then only names the branch in the summary;
4. writes verify-summary.txt in the bundle and prints it: the branch, the
   commit, the mode, the duration, the Test_RunAll summary, the sheet review
   and the reports at scale (quick run), the 14 protection checks and the
   result.
Without -Quick the exit code is that of Certify-SACCR.ps1: 0 only when the
bundle validates and the 14 protection checks pass. With -Quick it is 0 only
when the project compiled, Test_RunAll printed RESULT=PASS, the sheet review
passed, the reports at scale passed (a branch without them, or without the
pseudo-real files, is not held to them) and the 14 protection checks pass. The script never pushes and never changes the macro
setting or the access to the VBA project. Checks a person makes by eye, such
as the Ribbon's labels, stay with the person. A quick run needs the branch to
carry TEST_Suite.Verify and the -Unattended switch of
Check-SACCR-Protection.ps1; on an older branch it stops and says so.
.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Verify-SACCR-Branch.ps1 -Branch release/1.3.7
.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Verify-SACCR-Branch.ps1 -Branch main -Quick -Commit 0123456789abcdef0123456789abcdef01234567
.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Verify-SACCR-Branch.ps1 -Branch main -Quick
.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Verify-SACCR-Branch.ps1 -Branch main -Smoke
.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Verify-SACCR-Branch.ps1 -Branch main -Benchmark
.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Verify-SACCR-Branch.ps1 -Branch release/1.3.7 -Example
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Branch,
    [Parameter(Mandatory = $false)]
    [switch]$Quick,
    [Parameter(Mandatory = $false)]
    [switch]$Smoke,
    [Parameter(Mandatory = $false)]
    [switch]$Screenshots,
    [Parameter(Mandatory = $false)]
    [switch]$Benchmark,
    [Parameter(Mandatory = $false)]
    [switch]$Example,
    [Parameter(Mandatory = $false)]
    [string]$Python = "python",
    [Parameter(Mandatory = $false)]
    [string]$Operator,
    [Parameter(Mandatory = $false)]
    [string]$RepoRoot,
    [Parameter(Mandatory = $false)]
    [string]$Commit,
    [Parameter(Mandatory = $false)]
    [string]$BenchmarkSizes,
    [Parameter(Mandatory = $false)]
    [switch]$DialogPictures
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# The example workbook (#1093) is a mode of its own: it builds and checks a production workbook, and runs no suite.
if ($Example -and ($Quick -or $Smoke -or $Screenshots -or $Benchmark -or -not [string]::IsNullOrWhiteSpace($BenchmarkSizes))) {
    throw "-Example runs on its own, without -Quick, -Smoke, -Screenshots, -Benchmark or -BenchmarkSizes."
}
# The smoke check of a pull request (#801) is the quick check cut to the build, the compile and the
# calculation suites: -Smoke runs the quick check's steps up to its suites, through TEST_Suite.Smoke.
# The documentation screenshots (#616) follow the smoke check in its Excel session.
# The phase benchmark (#917) follows the smoke check too, each portfolio in an Excel of its own.
if ($Screenshots -or $Benchmark) {
    $Smoke = [switch]$true
}
if ($Smoke) {
    $Quick = [switch]$true
}

# Calls Excel rejects while it is busy are retried for up to two minutes
# (#773); see tools\Excel-BusyRetry.ps1.
. (Join-Path $PSScriptRoot "Excel-BusyRetry.ps1")
[void](Register-ExcelBusyRetry)
# Pictures of Excel's dialogs when a call is abandoned are off unless asked
# for: the capture of a window's image is what an antivirus may block.
if ($DialogPictures) {
    [void](Enable-ExcelDialogPictures)
}
# The process of the development workbook's Excel, for the log when Excel stops
# answering (#773); 0 until Excel is started.
$script:excelProcess = 0

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $scriptPath = $MyInvocation.MyCommand.Path
    if ([string]::IsNullOrWhiteSpace($scriptPath)) {
        throw "Cannot determine the script path. Supply -RepoRoot explicitly."
    }
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $scriptPath)
}
$RepoRoot = (Resolve-Path -LiteralPath $RepoRoot).Path
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

$msoAutomationSecurityLow = 1
$xlAutoOpen = 1
$compileControlId = 578
$compileSeconds = 60
$screenshotSeconds = 600   # the watchdog of the documentation screenshots (#616); seven states with six runs (#1015)
$phaseSeconds = 1800       # the watchdog of one portfolio of the phase benchmark (#917)
$benchmarkLadder = @(1000, 10000, 50000, 100000)   # legs of the size ladder (#917): up to the contract's Trades limit
$script:phaseLine = "Phase benchmark: NOT RUN"
$exampleChildSeconds = 600     # the longest a step of the example run may take (#1093), the build excepted
$exampleBuildSeconds = 1200    # the longest the example's build may take; its own watchdog ends its Excel at 600 s

function Invoke-GitRaw {
    # Run git in the checkout; returns its exit code and its output, stdout
    # and stderr, as text. Git writes progress and ordinary messages to
    # stderr; under Windows PowerShell 5.1 a redirected stderr line is an
    # error record, which the script's "Stop" preference would turn into a
    # terminating error, so the preference is "Continue" here and only the
    # exit code decides.
    param([string[]]$Arguments)
    $ErrorActionPreference = "Continue"
    $lines = @(& git -C $RepoRoot @Arguments 2>&1 | ForEach-Object { [string]$_ })
    $code = $LASTEXITCODE
    return [pscustomobject]@{ Code = $code; Output = ($lines -join [Environment]::NewLine).Trim() }
}

function Invoke-Git {
    # Run git in the checkout and stop on a failure; returns its output.
    param([string[]]$Arguments, [string]$Failure)
    $result = Invoke-GitRaw $Arguments
    if ($result.Code -ne 0) {
        throw ($Failure + " (git " + ($Arguments -join " ") + ": " + $result.Output + ")")
    }
    return $result.Output
}

function Get-FileText {
    # A bundle file's text, or a note when it was not written.
    param([string]$Path)
    if (Test-Path -LiteralPath $Path) {
        return ([System.IO.File]::ReadAllText($Path)).TrimEnd()
    }
    return "(not written)"
}

function Write-Log {
    # Print one timed line of the quick run and append it to verify.log.
    param([string]$Text)
    $line = "{0}  {1}" -f (Get-Date).ToString("HH:mm:ss"), $Text
    Write-Host $line
    [System.IO.File]::AppendAllText($script:verifyLog, $line + "`r`n", $script:utf8NoBom)
}

function Start-CompileWatchdog {
    # A job that closes the Excel process of this run when the marker file
    # has not appeared after the given seconds: a compile error opens a modal
    # dialog in the VBE, which Debug > Compile VBAProject waits on, so the
    # compile call would otherwise wait for an operator. Returns the job, or
    # $null when the process could not be told apart from other Excels.
    param($Excel, [int]$Seconds, [string]$Marker)
    $handle = [int64]$Excel.Hwnd
    $process = @(Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue |
                 Where-Object { [int64]$_.MainWindowHandle -eq $handle })
    if ($process.Count -ne 1) {
        return $null
    }
    return Start-Job -ArgumentList $process[0].Id, $Seconds, $Marker -ScriptBlock {
        param([int]$ProcessId, [int]$Seconds, [string]$Marker)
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

function Stop-CompileWatchdog {
    # Release the watchdog and return what it did: "released", "closed", or
    # "none" when there was no watchdog.
    param($Job, [string]$Marker)
    if ($null -eq $Job) {
        return "none"
    }
    [System.IO.File]::WriteAllText($Marker, "done", $script:utf8NoBom)
    $outcome = [string](Receive-Job -Job $Job -Wait -AutoRemoveJob)
    Remove-Item -LiteralPath $Marker -Force -ErrorAction SilentlyContinue
    return $outcome
}

function Start-ScreenshotWatchdog {
    # A job that, when the marker file has not appeared after the given
    # seconds, describes the windows of this run's Excel into Report, pictures
    # its dialogs into Folder and closes it: the documentation screenshots
    # (#616) would otherwise wait on a busy or blocked Excel until the
    # workflow's timeout. Returns the job, or $null without the process.
    param([uint32]$ProcessId, [int]$Seconds, [string]$Marker, [string]$Report, [string]$Helper, [string]$Folder)
    if ($ProcessId -eq 0) {
        return $null
    }
    return Start-Job -ArgumentList $ProcessId, $Seconds, $Marker, $Report, $Helper, $Folder -ScriptBlock {
        param([uint32]$ProcessId, [int]$Seconds, [string]$Marker, [string]$Report, [string]$Helper, [string]$Folder)
        $deadline = (Get-Date).AddSeconds($Seconds)
        while ((Get-Date) -lt $deadline) {
            if (Test-Path -LiteralPath $Marker) {
                return "released"
            }
            Start-Sleep -Milliseconds 500
        }
        $lines = @()
        try {
            . $Helper
            $lines += (Get-ExcelWindowsSummary $ProcessId)
            [void](Enable-ExcelDialogPictures)
            $lines += (Save-ExcelDialogPictures $ProcessId $Folder)
        }
        catch {
            $lines += ("Excel windows: not read (" + $_.Exception.Message + ")")
        }
        [System.IO.File]::WriteAllText($Report, (($lines -join [Environment]::NewLine) + [Environment]::NewLine))
        Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue
        return "closed"
    }
}

function Invoke-QuickRun {
    # The quick check of a pull request, unattended; returns 0 when the
    # project compiled, Test_RunAll passed, the sheet review passed and the
    # 14 protection checks pass. With -Smoke (#801), only the compile and
    # the calculation suites of TEST_Suite.Smoke: no sheet review and no
    # protection checks.
    param([string]$Bundle, [string]$Sha)

    New-Item -ItemType Directory -Path $Bundle | Out-Null
    $script:verifyLog = Join-Path $Bundle "verify.log"
    $script:compileLine = "Compile: NOT RUN"
    $script:reviewLine = "Sheet review: NOT RUN"
    $script:benchmarkLine = "Benchmark: NOT RUN"
    $script:scaleLine = "Reports at scale: NOT RUN"
    $script:screenshotLine = "Screenshots: NOT RUN"
    if ($Smoke) {
        $script:reviewLine = "Sheet review: not run (smoke check)"
        $script:scaleLine = "Reports at scale: not run (smoke check)"
        Write-Log "K-SACCR smoke verification of ${Sha}: a pull-request check, not a release certification"
    }
    else {
        Write-Log "K-SACCR quick verification of ${Sha}: a pull-request check, not a release certification"
    }
    Write-Log "Started at $((Get-Date).ToString('yyyy-MM-ddTHH:mm:sszzz')); folder $Bundle"
    $workbookPath = Join-Path $Bundle "K-SACCR_Verification.xlsm"
    $excel = $null
    $workbook = $null
    $suitesRan = $false
    try {
        # Build the development workbook from the template and the source.
        Write-Log "Building the development workbook: tools\Sync-SACCR-VBA.ps1 -Mode Development -FromTemplate"
        $syncScript = Join-Path $RepoRoot "tools\Sync-SACCR-VBA.ps1"
        # Under the script's "Stop" preference, Windows PowerShell 5.1 turns the first line the child
        # writes to stderr into a terminating error, cut at the console width; read every line as text
        # instead, and quote the whole message with its whitespace normalised (#708).
        $syncOutput = @(& {
            $ErrorActionPreference = "Continue"
            & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $syncScript `
                -WorkbookPath $workbookPath -Mode Development -FromTemplate -NoBackup -RepoRoot $RepoRoot 2>&1 |
                ForEach-Object { [string]$_ }
        })
        $syncCode = $LASTEXITCODE
        foreach ($line in $syncOutput) {
            Write-Log ("  sync: " + $line)
        }
        if ($syncCode -ne 0 -or -not (Test-Path -LiteralPath $workbookPath)) {
            $message = (($syncOutput | Select-Object -Last 12) -join " ") -replace '\s+', ' '
            throw ("The workbook could not be built (Sync-SACCR-VBA exited with code $syncCode): " + $message.Trim())
        }

        # Open it with its macros enabled for this Excel session only. The
        # Trust Center setting is read for the operator's information and
        # never changed.
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $true
        $script:excelProcess = Get-ExcelProcessId $excel
        $excel.AutomationSecurity = $msoAutomationSecurityLow
        $workbook = $excel.Workbooks.Open($workbookPath)
        $qualified = "'" + $workbook.Name + "'!"
        $ready = ""
        try {
            $ready = [string]$excel.Run($qualified + "TEST_Suite.CertificationReady")
        }
        catch {
            $ready = ""
        }
        if ($ready -ne "READY") {
            throw "The workbook's macros did not run although they were enabled for this Excel session."
        }
        Write-Log "Macros enabled for this Excel session; the workbook answered READY"
        # Excel runs Auto_Open when a user opens the workbook, or enables its
        # content, but not when automation opens it.
        [void]$workbook.RunAutoMacros($xlAutoOpen)
        Write-Log "Auto_Open run, as when a user opens the workbook"

        # Compile, as Certify-SACCR.ps1 does, but without asking the operator
        # when Debug > Compile VBAProject does not turn grey on its own, and
        # with a watchdog for the dialog a compile error opens.
        $marker = Join-Path $Bundle "compile.marker"
        $watchdog = Start-CompileWatchdog -Excel $excel -Seconds $compileSeconds -Marker $marker
        if ($null -eq $watchdog) {
            Write-Log "No compile watchdog: this run's Excel process was not found"
        }
        $vbe = $excel.VBE
        $vbe.MainWindow.Visible = $true
        try {
            $vbe.ActiveVBProject = $workbook.VBProject
        }
        catch {
            Write-Log ("The workbook's project could not be made the active one: " + $_.Exception.Message)
        }
        $compile = $vbe.CommandBars.FindControl(1, $compileControlId)
        if ($null -eq $compile) {
            $script:compileLine = "Compile: FAIL; Debug > Compile VBAProject was not found in the VBE"
            throw "Cannot find Debug > Compile VBAProject."
        }
        $compiled = $false
        $compileError = ""
        try {
            if ($compile.Enabled) {
                [void]$compile.Execute()
            }
            for ($attempt = 0; $attempt -lt 10 -and -not $compiled; $attempt++) {
                Start-Sleep -Milliseconds 500
                $compiled = -not $vbe.CommandBars.FindControl(1, $compileControlId).Enabled
            }
        }
        catch {
            # The call fails when the watchdog closed Excel under it.
            $compileError = $_.Exception.Message
        }
        finally {
            $outcome = Stop-CompileWatchdog -Job $watchdog -Marker $marker
        }
        if ($outcome -eq "closed") {
            $script:compileLine = ("Compile: FAIL; Debug > Compile VBAProject did not return in $compileSeconds s, " +
                                   "as when a compile error opens a dialog in the VBE; this run's Excel was closed")
            throw "The compile did not return; see the compile error in the VBE, or run tools\Certify-SACCR.ps1 -Attended."
        }
        if ($compileError -ne "") {
            $script:compileLine = "Compile: FAIL; Debug > Compile VBAProject could not be run: " + $compileError
            throw "The compile could not be run: $compileError"
        }
        if (-not $compiled) {
            $script:compileLine = ("Compile: FAIL; Debug > Compile VBAProject did not complete on its own. " +
                                   "Look at the VBE, or run tools\Certify-SACCR.ps1 -Attended, which asks")
            throw "The compile could not be confirmed without the operator."
        }
        $script:compileLine = "Compile: PASS; Debug > Compile VBAProject completed with no error"
        Write-Log "Compiled with no error"

        # One pass of the suites, into summary.log: every suite, or the smoke test's.
        $entry = "TEST_Suite.Verify"
        $what = "Test_RunAll once"
        $since = "the quick mode (#618)"
        if ($Smoke) {
            $entry = "TEST_Suite.Smoke"
            $what = "the harness and the calculation suites once"
            $since = "the smoke check (#801)"
        }
        Write-Log "Running ${entry}: $what, into summary.log"
        $verifyResult = ""
        try {
            $verifyResult = [string]$excel.Run($qualified + $entry, $Bundle, $Sha)
        }
        catch {
            throw ("$entry could not be run; the branch may predate ${since}: " + $_.Exception.Message)
        }
        Write-Log "Verify: $verifyResult"
        $suitesRan = $verifyResult.StartsWith("RESULT=DONE;")
        if (-not $suitesRan) {
            throw "The suites did not run: $verifyResult"
        }

        # The documentation screenshots (#616), when asked for, in the same Excel session.
        if ($Screenshots) {
            $screenshotScript = Join-Path $RepoRoot "tools\Take-SACCR-Screenshots.ps1"
            if (Test-Path -LiteralPath $screenshotScript) {
                . $screenshotScript
                Write-Log "Taking the documentation screenshots and the release checks, into screenshots and screenshots.txt"
                $watchMarker = Join-Path $Bundle "screenshots.marker"
                $watchReport = Join-Path $Bundle "screenshots-watchdog.txt"
                $watchJob = Start-ScreenshotWatchdog -ProcessId $script:excelProcess -Seconds $screenshotSeconds `
                    -Marker $watchMarker -Report $watchReport -Helper (Join-Path $RepoRoot "tools\Excel-BusyRetry.ps1") `
                    -Folder (Join-Path $Bundle "screenshots")
                try {
                    $script:screenshotLine = "Screenshots: " + (Invoke-DocumentationScreenshots -Excel $excel `
                        -Workbook $workbook -Bundle $Bundle -RepoRoot $RepoRoot)
                }
                catch {
                    $script:screenshotLine = "Screenshots: RESULT=FAIL; stopped: " + $_.Exception.Message
                }
                $watchOutcome = Stop-CompileWatchdog -Job $watchJob -Marker $watchMarker
                Write-Log (Get-ExcelBusyRetrySummary)
                if ($watchOutcome -eq "closed") {
                    $script:screenshotLine = ("Screenshots: RESULT=FAIL; Excel closed by the watchdog after {0} s; " +
                        "the last step is the end of screenshots.txt") -f $screenshotSeconds
                    if (Test-Path -LiteralPath $watchReport) {
                        Write-Log ((Get-Content -LiteralPath $watchReport) -join " | ")
                    }
                }
            }
            else {
                $script:screenshotLine = "Screenshots: RESULT=FAIL; this branch has no tools\Take-SACCR-Screenshots.ps1"
            }
            Write-Log $script:screenshotLine
        }

        # The sheet review (#706), in the same Excel session: Clear outputs,
        # pictures, a run of the demonstration portfolio, pictures, checks.
        # A smoke check does without it.
        $reviewScript = Join-Path $RepoRoot "tools\Review-SACCR-Sheets.ps1"
        if ($Smoke) {
            Write-Log $script:reviewLine
        }
        elseif (Test-Path -LiteralPath $reviewScript) {
            . $reviewScript
            Write-Log "Reviewing the sheets: Clear outputs, pictures, a run, pictures; into sheet-review.txt"
            try {
                $script:reviewLine = "Sheet review: " + (Invoke-SheetReview -Excel $excel -Workbook $workbook `
                    -Bundle $Bundle -RepoRoot $RepoRoot -Sha $Sha)
            }
            catch {
                $script:reviewLine = "Sheet review: RESULT=FAIL; stopped: " + $_.Exception.Message
            }
            Write-Log $script:reviewLine
            Write-Log (Get-ExcelBusyRetrySummary)
            if ([KSaccr.ExcelBusyRetry]::Abandoned -gt 0) {
                Write-Log (Get-ExcelWindowsSummary $script:excelProcess)
                Write-Log (Save-ExcelDialogPictures $script:excelProcess (Join-Path $Bundle "sheets"))
            }
        }
        else {
            $script:reviewLine = "Sheet review: RESULT=FAIL; this branch has no tools\Review-SACCR-Sheets.ps1"
            Write-Log $script:reviewLine
        }

        # The benchmark, when it was asked for (#771): its timings depend on the machine, so it runs
        # only on request, after everything the result depends on, and never changes the result.
        if (-not [string]::IsNullOrWhiteSpace($BenchmarkSizes)) {
            Write-Log "Running the benchmark: TEST_Suite.Benchmark, sizes $BenchmarkSizes, into benchmark.log"
            try {
                $script:benchmarkLine = "Benchmark: " + [string]$excel.Run($qualified + "TEST_Suite.Benchmark", `
                    $Bundle, $Sha, $BenchmarkSizes)
            }
            catch {
                $script:benchmarkLine = "Benchmark: not run; the branch may predate TEST_Suite.Benchmark: " + `
                    $_.Exception.Message
            }
            Write-Log $script:benchmarkLine
        }

        # The reports at scale (#839), after the sheet review and the benchmark, in their session: the pseudo-real
        # portfolio loaded and run, the reconciliations of the views and the time of each view switch.
        if (-not $Smoke) {
            $abandonedBefore = [KSaccr.ExcelBusyRetry]::Abandoned
            if (Get-Command Invoke-ReportsAtScale -ErrorAction SilentlyContinue) {
                Write-Log "Running the reports at scale: TEST_Suite.ReportsAtScale, into reports-scale.log"
                try {
                    $script:scaleLine = "Reports at scale: " + (Invoke-ReportsAtScale -Excel $excel -Workbook $workbook `
                        -Bundle $Bundle -RepoRoot $RepoRoot -Sha $Sha)
                }
                catch {
                    $suiteSource = Get-FileText (Join-Path $RepoRoot "tests\modules\TEST_Suite.bas")
                    if ($suiteSource -match 'Public Function ReportsAtScale\(') {
                        $script:scaleLine = "Reports at scale: RESULT=FAIL; stopped: " + $_.Exception.Message
                    }
                    else {
                        $script:scaleLine = "Reports at scale: not run; the branch predates TEST_Suite.ReportsAtScale"
                    }
                }
            }
            else {
                $script:scaleLine = "Reports at scale: not run; this branch's sheet review has no Invoke-ReportsAtScale"
            }
            Write-Log $script:scaleLine
            # As after the sheet review: the calls Excel kept busy, and what kept it so.
            Write-Log (Get-ExcelBusyRetrySummary)
            if ([KSaccr.ExcelBusyRetry]::Abandoned -gt $abandonedBefore) {
                Write-Log (Get-ExcelWindowsSummary $script:excelProcess)
                Write-Log (Save-ExcelDialogPictures $script:excelProcess (Join-Path $Bundle "sheets"))
            }
        }
    }
    catch {
        Write-Log ("Stopped: " + $_.Exception.Message)
    }
    finally {
        if ($null -ne $workbook) {
            try {
                [void]$workbook.Close($false)
                Write-Log "Development workbook closed without saving"
            }
            catch {
                Write-Log ("The development workbook could not be closed: " + $_.Exception.Message)
                Write-Log (Get-ExcelWindowsSummary $script:excelProcess)
            }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
        }
        if ($null -ne $excel) {
            try {
                [void]$excel.Quit()
            }
            catch {
            }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        # The protection checks start their own Excel next: let this one exit
        # first (#869). It is not ended: ending an Excel during a run made the
        # next Workbooks.Open fail.
        if (-not (Wait-ExcelExit $script:excelProcess 30)) {
            Write-Log ("Excel (process " + $script:excelProcess + ") had not exited 30 s after Quit")
        }
        Unregister-ExcelBusyRetry
    }

    # The 14 protection checks on a production workbook, unattended; not in a smoke check.
    $protectionCode = 1
    if ($Smoke) {
        Write-Log "Protection checks: not run (smoke check)"
    }
    elseif ($suitesRan) {
        Write-Log "Running the protection checks unattended: tools\Check-SACCR-Protection.ps1 -Unattended"
        try {
            & (Join-Path $RepoRoot "tools\Check-SACCR-Protection.ps1") -OutputDir $Bundle -Python $Python `
                -RepoRoot $RepoRoot -Unattended | Out-Host
            $protectionCode = $LASTEXITCODE
        }
        catch {
            Write-Log ("The protection checks stopped: " + $_.Exception.Message)
        }
        $protectionFile = Join-Path $Bundle "protection-checks.txt"
        if (Test-Path -LiteralPath $protectionFile) {
            Write-Log ("Protection checks: " + @(Get-Content -LiteralPath $protectionFile -Encoding UTF8)[-1])
        }
        else {
            Write-Log "Protection checks: no protection-checks.txt was written"
            $protectionCode = 1
        }
    }
    else {
        Write-Log "Protection checks not run: the suites did not run"
    }
    $summaryPassed = (Get-FileText (Join-Path $Bundle "summary.log")) -match '(?m)^RESULT=PASS; suites='
    Write-Log "Finished at $((Get-Date).ToString('yyyy-MM-ddTHH:mm:sszzz'))"
    $reviewPassed = $script:reviewLine.StartsWith("Sheet review: RESULT=PASS;")
    # A branch without the reports at scale, or without the pseudo-real files, is not held to them (#839).
    $scalePassed = $script:scaleLine.StartsWith("Reports at scale: RESULT=PASS;") -or
        $script:scaleLine.StartsWith("Reports at scale: not run;")
    if ($Smoke) {
        $screenshotsPassed = (-not $Screenshots) -or $script:screenshotLine.StartsWith("Screenshots: RESULT=PASS;")
        if ($suitesRan -and $summaryPassed -and $screenshotsPassed) {
            return 0
        }
        return 1
    }
    if ($suitesRan -and $summaryPassed -and $reviewPassed -and $scalePassed -and $protectionCode -eq 0) {
        return 0
    }
    return 1
}

function Get-ExcelMemory {
    # The memory of an Excel process in MB, read from outside the workbook
    # (#917: no Windows API in the macros): its working set now and at its
    # peak, and its peak paged memory, close to the peak of its private
    # bytes. Peaks are those of the process's whole life, so each portfolio
    # runs in an Excel of its own.
    param([uint32]$ProcessId)
    $process = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if ($null -eq $process) {
        return "working_set_mb=?; peak_working_set_mb=?; peak_paged_mb=?"
    }
    try {
        $process.Refresh()
        return ("working_set_mb={0}; peak_working_set_mb={1}; peak_paged_mb={2}" -f
            [int]($process.WorkingSet64 / 1MB), [int]($process.PeakWorkingSet64 / 1MB),
            [int]($process.PeakPagedMemorySize64 / 1MB))
    }
    finally {
        $process.Dispose()
    }
}

function Get-BenchmarkHost {
    # The machine of the phase benchmark (#917), for its record: Excel's version, build and bitness, the
    # processor, its cores and the memory. No name of the machine or of its user.
    param($Excel)
    $parts = @()
    try {
        $parts += ("excel_version=" + [string]$Excel.Version + "; excel_build=" + [string]$Excel.Build)
        $bits = "32"
        if ([string]$Excel.OperatingSystem -match '64-bit') {
            $bits = "64"
        }
        $parts += ("excel_bits=" + $bits + "; windows=" + [string]$Excel.OperatingSystem)
    }
    catch {
        $parts += "excel=?"
    }
    try {
        $cpu = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction Stop)[0]
        $system = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        $parts += ("cpu=" + ([string]$cpu.Name).Trim() + "; cores=" + [string]$cpu.NumberOfCores + "; logical=" +
            [string]$cpu.NumberOfLogicalProcessors + "; memory_gb=" + [int]($system.TotalPhysicalMemory / 1GB))
    }
    catch {
        $parts += "cpu=?"
    }
    return ($parts -join "; ")
}

function Get-PhaseOutcome {
    # The verdict of one portfolio of the phase benchmark (#917): TEST_Suite.Phases ends its outcome with
    # "; write_errors=N", the lines its log could not take. A PASS counts only with the whole log written, so a
    # PASS with lost lines, or with no count, becomes a FAIL that says why. A FAIL or a refusal is kept as it is.
    param([string]$Outcome)
    if (-not $Outcome.StartsWith("RESULT=PASS;")) {
        return $Outcome
    }
    $match = [regex]::Match($Outcome, '; write_errors=([0-9]+)$')
    if ($match.Success -and [int]$match.Groups[1].Value -eq 0) {
        return $Outcome
    }
    $label = [regex]::Match($Outcome, '; label=([A-Za-z0-9-]+);').Groups[1].Value
    return ($Outcome -replace '^RESULT=PASS;', 'RESULT=FAIL;') + "; phases-" + $label + ".log is incomplete"
}

function Invoke-PhaseBenchmark {
    # The phase benchmark (#917), after the smoke check: the pseudo-real
    # portfolio of examples\pseudo-real and the portfolios of the size ladder,
    # which tools\benchmark_portfolio.py cuts from it, each in an Excel of its
    # own opened on the workbook the smoke check built, so that the peak
    # memory of the process is that portfolio's. TEST_Suite.Phases times every
    # phase into BUNDLE\phases-LABEL.log; this function writes the portfolio
    # counts, the seconds of each Excel and its memory into
    # BUNDLE\benchmark-phases.txt. Returns "RESULT=PASS; portfolios=N; ..." when
    # every portfolio passed, "RESULT=FAIL; ..." otherwise.
    param([string]$Bundle, [string]$Sha)
    $workbookPath = Join-Path $Bundle "K-SACCR_Verification.xlsm"
    $report = Join-Path $Bundle "benchmark-phases.txt"
    $dataRoot = Join-Path $Bundle "benchmark-data"
    $generator = Join-Path $RepoRoot "tools\benchmark_portfolio.py"
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("CANDIDATE=$Sha")
    $lines.Add("LADDER=" + ($benchmarkLadder -join ","))
    $portfolios = @([pscustomobject]@{ Label = "pseudo-real"; Folder = (Join-Path $RepoRoot "examples\pseudo-real");
                                       Generated = $false })
    foreach ($legs in $benchmarkLadder) {
        $portfolios += [pscustomobject]@{ Label = [string]$legs; Folder = (Join-Path $dataRoot ([string]$legs));
                                          Generated = $true }
    }
    $passed = 0
    $failed = 0
    $slowestRun = 0.0
    $hostWritten = $false
    foreach ($portfolio in $portfolios) {
        $outcome = ""
        if ($portfolio.Generated) {
            $legs = $portfolio.Label
            Write-Log "Writing the portfolio of $legs legs: tools\benchmark_portfolio.py"
            $built = @(& {
                $ErrorActionPreference = "Continue"
                & $Python $generator --legs $legs --out $portfolio.Folder 2>&1 | ForEach-Object { [string]$_ }
            })
            if ($LASTEXITCODE -ne 0) {
                $outcome = "RESULT=FAIL; the portfolio could not be written: " + (($built -join " ") -replace '\s+', ' ')
            }
            else {
                $lines.Add("PORTFOLIO=" + $portfolio.Label + "; " + ($built -join " "))
            }
        }
        elseif (-not (Test-Path -LiteralPath $portfolio.Folder -PathType Container)) {
            $outcome = "RESULT=FAIL; this branch has no examples\pseudo-real"
        }
        $excel = $null
        $workbook = $null
        $processId = [uint32]0
        $watchJob = $null
        $watchMarker = Join-Path $Bundle ("phases-" + $portfolio.Label + ".marker")
        $started = Get-Date
        if ($outcome -eq "") {
            try {
                [void](Register-ExcelBusyRetry)
                $excel = New-Object -ComObject Excel.Application
                $excel.Visible = $true
                $processId = [uint32](Get-ExcelProcessId $excel)
                $excel.AutomationSecurity = $msoAutomationSecurityLow
                $workbook = $excel.Workbooks.Open($workbookPath)
                $qualified = "'" + $workbook.Name + "'!"
                if ([string]$excel.Run($qualified + "TEST_Suite.CertificationReady") -ne "READY") {
                    throw "The workbook's macros did not run although they were enabled for this Excel session."
                }
                [void]$workbook.RunAutoMacros($xlAutoOpen)
                if (-not $hostWritten) {
                    $lines.Add("HOST=" + (Get-BenchmarkHost $excel))
                    $hostWritten = $true
                }
                $lines.Add("OPENED=" + $portfolio.Label + "; " + (Get-ExcelMemory $processId))
                $watchJob = Start-ScreenshotWatchdog -ProcessId $processId -Seconds $phaseSeconds -Marker $watchMarker `
                    -Report (Join-Path $Bundle ("phases-" + $portfolio.Label + "-watchdog.txt")) `
                    -Helper (Join-Path $RepoRoot "tools\Excel-BusyRetry.ps1") -Folder (Join-Path $Bundle "sheets")
                Write-Log ("Timing the phases of the portfolio " + $portfolio.Label + ": TEST_Suite.Phases")
                $outcome = [string]$excel.Run($qualified + "TEST_Suite.Phases", $Bundle, $Sha, $portfolio.Folder,
                                              $portfolio.Label)
                $lines.Add("MEMORY=" + $portfolio.Label + "; " + (Get-ExcelMemory $processId))
            }
            catch {
                $outcome = "RESULT=FAIL; stopped: " + $_.Exception.Message
            }
            finally {
                $watchOutcome = Stop-CompileWatchdog -Job $watchJob -Marker $watchMarker
                if ($watchOutcome -eq "closed") {
                    $outcome = "RESULT=FAIL; Excel closed by the watchdog after $phaseSeconds s"
                }
                if ($null -ne $workbook) {
                    try {
                        [void]$workbook.Close($false)
                    }
                    catch {
                    }
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
                }
                if ($null -ne $excel) {
                    try {
                        [void]$excel.Quit()
                    }
                    catch {
                    }
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
                }
                [GC]::Collect()
                [GC]::WaitForPendingFinalizers()
                if (-not (Wait-ExcelExit $processId 60)) {
                    Write-Log ("Excel (process " + $processId + ") had not exited 60 s after Quit")
                }
                Unregister-ExcelBusyRetry
            }
        }
        $outcome = Get-PhaseOutcome $outcome
        $seconds = [Math]::Round(((Get-Date) - $started).TotalSeconds, 1)
        $lines.Add("EXCEL=" + $portfolio.Label + "; session_seconds=" +
            $seconds.ToString([System.Globalization.CultureInfo]::InvariantCulture) + "; " + $outcome)
        Write-Log ("Phases of " + $portfolio.Label + ": " + $outcome)
        if ($outcome.StartsWith("RESULT=PASS;")) {
            $passed++
            $match = [regex]::Match($outcome, '; run_seconds=([0-9.]+)')
            if ($match.Success) {
                $run = [double]::Parse($match.Groups[1].Value, [System.Globalization.CultureInfo]::InvariantCulture)
                if ($run -gt $slowestRun) {
                    $slowestRun = $run
                }
            }
        }
        else {
            $failed++
        }
        if ($portfolio.Generated -and (Test-Path -LiteralPath $portfolio.Folder)) {
            Remove-Item -LiteralPath $portfolio.Folder -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
    $verdict = "PASS"
    if ($failed -gt 0) {
        $verdict = "FAIL"
    }
    $result = ("RESULT={0}; portfolios={1}; passed={2}; failed={3}; slowest_run_seconds={4}" -f $verdict,
        $portfolios.Count, $passed, $failed, $slowestRun.ToString([System.Globalization.CultureInfo]::InvariantCulture))
    $lines.Add($result)
    [System.IO.File]::WriteAllText($report, (($lines -join "`r`n") + "`r`n"), $script:utf8NoBom)
    return $result
}

function Invoke-ExampleChild {
    # Run a script or program of the example run (#1093) in a process of its own, with an empty standard
    # input, so that a question it asks ends it instead of waiting, and at most Seconds: a child still
    # running then is ended, with every Excel started after it: in the workflow the job held the
    # runner lock, so no other job's Excel was among them; in a run by hand, open no Excel until it ends. Its output, stdout then stderr, goes to the log and, when OutFile
    # is given, to that file. Returns its exit code, or -1 when it was ended.
    param([string]$Label, [string]$Program, [string[]]$Arguments, [string]$OutFile, [int]$Seconds)
    $base = Join-Path $script:exampleBundle ("child-" + ($Label -replace '[^A-Za-z0-9]+', '-'))
    $stdin = Join-Path $script:exampleBundle "child-stdin.txt"
    [System.IO.File]::WriteAllText($stdin, "", $script:utf8NoBom)
    $quoted = @($Arguments | ForEach-Object {
        if ($_ -eq "" -or $_ -match '[\s"]') { '"' + $_.Replace('"', '\"') + '"' } else { $_ }
    })
    $started = Get-Date
    Write-Log ("  " + $Label + ": started, at most " + $Seconds + " s")
    $process = Start-Process -FilePath $Program -ArgumentList $quoted -NoNewWindow -PassThru `
        -RedirectStandardInput $stdin -RedirectStandardOutput ($base + ".out.txt") -RedirectStandardError ($base + ".err.txt")
    # Reading the handle now keeps the exit code readable once the process has exited.
    $handle = $process.Handle
    $exitCode = -1
    if ($process.WaitForExit($Seconds * 1000)) {
        $process.WaitForExit()
        $exitCode = [int]$process.ExitCode
    }
    else {
        Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue
        $ended = @()
        foreach ($excel in @(Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue)) {
            try {
                if ($excel.StartTime -ge $started -and (Stop-ExcelProcess ([uint32]$excel.Id))) {
                    $ended += $excel.Id
                }
            }
            catch {
            }
        }
        Write-Log ("  " + $Label + ": still running after " + $Seconds + " s; ended, with the Excel process(es) " +
                   "it started: " + ($ended -join ", "))
    }
    $handle = $null
    $lines = @()
    foreach ($stream in @(($base + ".out.txt"), ($base + ".err.txt"))) {
        if (Test-Path -LiteralPath $stream) {
            $lines += @([System.IO.File]::ReadAllLines($stream) | ForEach-Object { [string]$_ })
        }
    }
    foreach ($line in $lines) {
        Write-Log ("  " + $Label + ": " + $line)
    }
    Write-Log ("  " + $Label + ": exit code " + $exitCode + " after " +
               [int]((Get-Date) - $started).TotalSeconds + " s")
    if (-not [string]::IsNullOrWhiteSpace($OutFile)) {
        [System.IO.File]::WriteAllText($OutFile, (($lines -join "`r`n") + "`r`n"), $script:utf8NoBom)
    }
    return $exitCode
}

function Invoke-ExampleRun {
    # The pseudo-real example workbook (#1093): the production workbook of the commit made the release
    # workbook, the example built from it and checked (tools\Build-SACCR-Example.ps1 -Prepare), its
    # source round trip in production mode, and the package privacy check. Returns 0 only when the
    # build passed, the round trip printed RESULT=PASS with binding=VERIFIED and the privacy check
    # found nothing.
    param([string]$Bundle, [string]$Sha)
    New-Item -ItemType Directory -Path $Bundle | Out-Null
    $script:exampleBundle = $Bundle
    $script:verifyLog = Join-Path $Bundle "verify.log"
    $script:exampleLine = "Example build: NOT RUN"
    $script:roundTripLine = "Round trip: NOT RUN"
    $script:privacyLine = "Package privacy: NOT RUN"
    Write-Log "K-SACCR example workbook of ${Sha}: built by this script, a release asset only from the certified candidate"
    Write-Log "Started at $((Get-Date).ToString('yyyy-MM-ddTHH:mm:sszzz')); folder $Bundle"
    $built = $false
    try {
        $version = ([System.IO.File]::ReadAllText((Join-Path $RepoRoot "VERSION"))).Trim()
        if ($version -cnotmatch '^[0-9]+\.[0-9]+\.[0-9]+$') {
            throw "VERSION does not hold one X.Y.Z line."
        }
        $script:releaseWorkbook = Join-Path $Bundle ("K-SACCR_" + $version + ".xlsm")
        $script:exampleWorkbook = Join-Path $Bundle ("K-SACCR_" + $version + "_pseudo-real_example.xlsm")

        # The production workbook, from the template and the source of the commit.
        Write-Log "Building the production workbook: tools\Sync-SACCR-VBA.ps1 -Mode Production -FromTemplate"
        $syncCode = Invoke-ExampleChild "sync" "powershell.exe" @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
            (Join-Path $RepoRoot "tools\Sync-SACCR-VBA.ps1"), "-WorkbookPath", $script:releaseWorkbook, "-Mode",
            "Production", "-FromTemplate", "-NoBackup", "-RepoRoot", $RepoRoot) "" $exampleChildSeconds
        if ($syncCode -ne 0 -or -not (Test-Path -LiteralPath $script:releaseWorkbook)) {
            throw "The production workbook could not be built (Sync-SACCR-VBA exited with code $syncCode)."
        }

        # The release workbook made from it, and the example from that, with its figures checked.
        $buildScript = Join-Path $RepoRoot "tools\Build-SACCR-Example.ps1"
        if (-not (Test-Path -LiteralPath $buildScript)) {
            throw "This branch has no tools\Build-SACCR-Example.ps1."
        }
        Write-Log "Building the example workbook: tools\Build-SACCR-Example.ps1 -Prepare, into example-build.txt"
        $buildCode = Invoke-ExampleChild "build" "powershell.exe" @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
            $buildScript, "-WorkbookPath", $script:releaseWorkbook, "-OutputPath", $script:exampleWorkbook,
            "-ReportPath", (Join-Path $Bundle "example-build.txt"), "-RepoRoot", $RepoRoot, "-Prepare") "" $exampleBuildSeconds
        $buildText = Get-FileText (Join-Path $Bundle "example-build.txt")
        $buildResult = @($buildText -split "\r?\n" | Where-Object { $_ -match '^RESULT=' } | Select-Object -Last 1)
        if ($buildResult.Count -eq 1) {
            $script:exampleLine = "Example build: " + $buildResult[0]
        }
        else {
            $script:exampleLine = "Example build: RESULT=FAIL; no result line (exit code $buildCode)"
        }
        Write-Log $script:exampleLine
        $built = ($buildCode -eq 0) -and $script:exampleLine.StartsWith("Example build: RESULT=PASS;")
        if (-not $built) {
            throw "The example workbook was not built."
        }

        # Its VBA project is the commit's production source: the source round trip.
        $exportDir = Join-Path $Bundle "example-export"
        Write-Log "Exporting the example's VBA: tools\Export-SACCR-VBA.ps1"
        $exportCode = Invoke-ExampleChild "export" "powershell.exe" @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
            (Join-Path $RepoRoot "tools\Export-SACCR-VBA.ps1"), "-WorkbookPath", $script:exampleWorkbook, "-OutDir",
            $exportDir) "" $exampleChildSeconds
        if ($exportCode -ne 0) {
            $script:roundTripLine = "Round trip: RESULT=FAIL; the export exited with code $exportCode"
        }
        else {
            Write-Log "Comparing it with the source: tools\compare_vba_export.py --mode production, into round-trip.txt"
            [void](Invoke-ExampleChild "round trip" $Python @((Join-Path $RepoRoot "tools\compare_vba_export.py"),
                "--root", $RepoRoot, "--export", $exportDir, "--mode", "production", "--candidate-sha", $Sha,
                "--workbook", $script:exampleWorkbook) (Join-Path $Bundle "round-trip.txt") $exampleChildSeconds)
            $compared = @((Get-FileText (Join-Path $Bundle "round-trip.txt")) -split "\r?\n" |
                          Where-Object { $_ -match '^RESULT=' } | Select-Object -Last 1)
            if ($compared.Count -eq 1) {
                $script:roundTripLine = "Round trip: " + $compared[0]
            }
            else {
                $script:roundTripLine = "Round trip: RESULT=FAIL; no result line"
            }
        }
        Write-Log $script:roundTripLine

        # No person and no local folder in the package.
        Write-Log "Checking the package: tools\check_package_privacy.py --allow-author K-SACCR, into package-privacy.txt"
        [void](Invoke-ExampleChild "privacy" $Python @((Join-Path $RepoRoot "tools\check_package_privacy.py"),
            "--allow-author", "K-SACCR", $script:exampleWorkbook) (Join-Path $Bundle "package-privacy.txt") $exampleChildSeconds)
        $privacy = @((Get-FileText (Join-Path $Bundle "package-privacy.txt")) -split "\r?\n" |
                     Where-Object { $_ -match '^Package privacy: ' } | Select-Object -Last 1)
        if ($privacy.Count -eq 1) {
            $script:privacyLine = $privacy[0]
        }
        else {
            $script:privacyLine = "Package privacy: FAIL (no result line)"
        }
        Write-Log $script:privacyLine
    }
    catch {
        Write-Log ("Stopped: " + $_.Exception.Message)
    }
    Write-Log "Finished at $((Get-Date).ToString('yyyy-MM-ddTHH:mm:sszzz'))"
    $roundTripPassed = $script:roundTripLine.StartsWith("Round trip: RESULT=PASS;") -and
        $script:roundTripLine.EndsWith("binding=VERIFIED")
    if ($built -and $roundTripPassed -and $script:privacyLine.StartsWith("Package privacy: PASS ")) {
        return 0
    }
    return 1
}

# ----------------------------------------------------------------------------
# Branch
# ----------------------------------------------------------------------------
if ($Branch.StartsWith("-")) {
    throw "Not a branch name: $Branch"
}
if ((Invoke-GitRaw @("check-ref-format", "--branch", $Branch)).Code -ne 0) {
    throw "Not a valid branch name: $Branch"
}
$dirty = Invoke-Git @("status", "--porcelain", "--untracked-files=no") "Cannot read the working tree"
if (-not [string]::IsNullOrWhiteSpace($dirty)) {
    throw "The working tree has changes. Commit or stash them first; nothing was checked out."
}

if (-not [string]::IsNullOrWhiteSpace($BenchmarkSizes)) {
    # Sizes as TEST_Benchmark.RunBenchmark reads them: at most ten whole numbers, separated by commas.
    if (-not $Quick) {
        throw "-BenchmarkSizes needs -Quick."
    }
    if ($Smoke) {
        throw "-BenchmarkSizes needs the full quick check, -Quick without -Smoke."
    }
    if ($BenchmarkSizes -cnotmatch '^[0-9]{1,7}(,[0-9]{1,7}){0,9}$') {
        throw "Not a list of benchmark sizes: $BenchmarkSizes"
    }
}

if (-not [string]::IsNullOrWhiteSpace($Commit)) {
    # The commit the checkout is at, as the automatic quick check asks (#713): nothing is fetched or
    # checked out, so a branch that moved on cannot change what is verified.
    if ($Commit -cnotmatch '^[0-9a-f]{40}$') {
        throw "Not a full commit SHA: $Commit"
    }
    $sha = Invoke-Git @("rev-parse", "HEAD") "Cannot read the checked-out commit"
    if ($sha -ne $Commit) {
        throw "The checkout is at $sha, not at the commit asked for ($Commit); nothing was verified."
    }
    Write-Host "Verifying the checked-out commit $sha of $Branch."
}
else {
    Write-Host "Fetching $Branch from origin..."
    [void](Invoke-Git @("fetch", "origin", ("+refs/heads/" + $Branch + ":refs/remotes/origin/" + $Branch)) `
        "Cannot fetch the branch from origin")
    if ((Invoke-GitRaw @("show-ref", "--verify", "--quiet", ("refs/heads/" + $Branch))).Code -eq 0) {
        [void](Invoke-Git @("checkout", $Branch) "Cannot check out the branch")
        [void](Invoke-Git @("merge", "--ff-only", ("origin/" + $Branch)) `
            "The local branch has commits origin does not have; it was left as it is")
    }
    else {
        [void](Invoke-Git @("checkout", "-b", $Branch, "--track", ("origin/" + $Branch)) "Cannot check out the branch")
    }
    $sha = Invoke-Git @("rev-parse", "HEAD") "Cannot read the checked-out commit"
    $remoteSha = Invoke-Git @("rev-parse", ("origin/" + $Branch)) "Cannot read the branch on origin"
    if ($sha -ne $remoteSha) {
        throw "The checkout is at $sha, not at origin/$Branch ($remoteSha)."
    }
    Write-Host "Checked out $Branch at $sha."
}

# ----------------------------------------------------------------------------
# Certify, or the quick check
# ----------------------------------------------------------------------------
$parent = Split-Path -Parent $RepoRoot
$prefix = "saccr-evidence-"
if ($Example) {
    $prefix = "saccr-example-"
}
elseif ($Smoke) {
    $prefix = "saccr-smoke-"
}
elseif ($Quick) {
    $prefix = "saccr-verify-"
}
$bundle = Join-Path $parent ($prefix + $sha.Substring(0, 7))
if (Test-Path -LiteralPath $bundle) {
    $bundle = $bundle + "-" + (Get-Date).ToString("yyyyMMdd-HHmmss")
}
$started = Get-Date
Write-Host ""
if ($Example) {
    $mode = "example: the production workbook, then the pseudo-real example workbook (#1093)"
    $exampleResult = @(Invoke-ExampleRun -Bundle $bundle -Sha $sha)
    $code = [int]$exampleResult[-1]
}
elseif ($Quick) {
    $mode = "quick: a pull-request check, not a release certification"
    if ($Smoke) {
        $mode = "smoke: a pull-request check of the build, the compile and the calculation suites"
    }
    if ($Screenshots) {
        $mode = "smoke: the build, the compile and the calculation suites, then the documentation screenshots (#616)"
    }
    if ($Benchmark) {
        $mode = "smoke: the build, the compile and the calculation suites, then the phase benchmark (#917)"
    }
    $quickResult = @(Invoke-QuickRun -Bundle $bundle -Sha $sha)
    $code = [int]$quickResult[-1]
    # The phase benchmark (#917), on the workbook the smoke check built and only when it passed: a step that
    # fails, or leaves Excel's state changed, fails the run.
    if ($Benchmark) {
        if ($code -eq 0) {
            try {
                $script:phaseLine = "Phase benchmark: " + (Invoke-PhaseBenchmark -Bundle $bundle -Sha $sha)
            }
            catch {
                $script:phaseLine = "Phase benchmark: RESULT=FAIL; stopped: " + $_.Exception.Message
            }
        }
        else {
            $script:phaseLine = "Phase benchmark: not run; the smoke check failed"
        }
        Write-Log $script:phaseLine
        if (-not $script:phaseLine.StartsWith("Phase benchmark: RESULT=PASS;")) {
            $code = 1
        }
    }
}
else {
    $mode = "full: Certify-SACCR.ps1"
    $certify = Join-Path $RepoRoot "tools\Certify-SACCR.ps1"
    if (-not (Test-Path -LiteralPath $certify)) {
        throw "This branch has no tools\Certify-SACCR.ps1."
    }
    $arguments = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $certify, "-BundleDir", $bundle,
                   "-Python", $Python, "-RepoRoot", $RepoRoot)
    if (-not [string]::IsNullOrWhiteSpace($Operator)) {
        $arguments += @("-Operator", $Operator)
    }
    & powershell.exe @arguments
    $code = $LASTEXITCODE
}
$elapsed = (Get-Date) - $started

# ----------------------------------------------------------------------------
# Summary
# ----------------------------------------------------------------------------
$verdict = "FAIL"
if ($code -eq 0) {
    $verdict = "PASS"
}
$title = "K-SACCR branch verification"
$resultLine = "Result: " + $verdict + " (Certify-SACCR exit code " + $code + ")"
if ($Example) {
    $title = "K-SACCR example workbook (#1093): built by Verify-SACCR-Branch.ps1 -Example, not a release certification"
    $resultLine = "Result: " + $verdict + " (example workbook; its build and figures, the round trip and the package privacy)"
}
elseif ($Smoke) {
    $title = "K-SACCR branch verification (smoke): a pull-request check, not a release certification"
    $resultLine = "Result: " + $verdict + " (smoke run; compile and the calculation suites)"
    if ($Screenshots) {
        $resultLine = "Result: " + $verdict + " (smoke run and the documentation screenshots)"
    }
    if ($Benchmark) {
        $resultLine = "Result: " + $verdict + " (smoke run and the phase benchmark)"
    }
}
elseif ($Quick) {
    $title = "K-SACCR branch verification (quick): a pull-request check, not a release certification"
    $resultLine = "Result: " + $verdict + " (quick run; compile, Test_RunAll, the sheet review, the reports at scale " +
        "and the 14 protection checks)"
}
$lines = @(
    $title,
    ("Branch: " + $Branch),
    ("Commit: " + $sha),
    ("Mode: " + $mode),
    ("Bundle: " + $bundle),
    ("Duration: " + [int][Math]::Floor($elapsed.TotalMinutes) + " min " + $elapsed.Seconds + " s"),
    $resultLine
)
if ($Example) {
    $lines += @($script:exampleLine, $script:roundTripLine, $script:privacyLine,
                "", "Example build (example-build.txt):", (Get-FileText (Join-Path $bundle "example-build.txt")),
                "", "Round trip (round-trip.txt):", (Get-FileText (Join-Path $bundle "round-trip.txt")),
                "", "Package privacy (package-privacy.txt):", (Get-FileText (Join-Path $bundle "package-privacy.txt")))
}
elseif ($Smoke) {
    $lines += @($script:compileLine)
    if ($Screenshots) {
        $lines += @($script:screenshotLine)
    }
    if ($Benchmark) {
        $lines += @($script:phaseLine)
    }
    $lines += @("", "Suites (summary.log):", (Get-FileText (Join-Path $bundle "summary.log")))
    if ($Screenshots) {
        $lines += @("", "Screenshots (screenshots.txt; pictures in the folder screenshots):",
                    (Get-FileText (Join-Path $bundle "screenshots.txt")))
    }
    if ($Benchmark) {
        # The portfolios, sessions and memory, then the steps and phases of each portfolio (#917).
        $lines += @("", "Phase benchmark (benchmark-phases.txt and phases-LABEL.log):",
                    (Get-FileText (Join-Path $bundle "benchmark-phases.txt")))
        foreach ($phaseLog in @(Get-ChildItem -LiteralPath $bundle -Filter "phases-*.log" -File -ErrorAction SilentlyContinue |
                                Sort-Object Name)) {
            $phaseText = Get-FileText $phaseLog.FullName
            $lines += @("") + @($phaseText -split "\r?\n" | Where-Object { $_ -match '^(PORTFOLIO|STEP|PHASES|SCALE|RESULT=|FAILURE)' })
        }
    }
}
else {
    if ($Quick) {
        $lines += @($script:compileLine, $script:reviewLine, $script:scaleLine)
    }
    $lines += @(
        "",
        "Test_RunAll (summary.log):",
        (Get-FileText (Join-Path $bundle "summary.log")),
        "",
        "Protection checks (protection-checks.txt):",
        (Get-FileText (Join-Path $bundle "protection-checks.txt"))
    )
}
if ($Quick -and -not $Smoke) {
    # The review's failing lines, their details and its result line.
    $review = Get-FileText (Join-Path $bundle "sheet-review.txt")
    $failing = @($review -split "\r?\n" | Where-Object { $_ -match 'FAIL' -or $_ -match '^  [a-z]+: [0-9]' -or $_ -match '^  (gridlines|tab):' })
    $lines += @("", "Sheet review (sheet-review.txt; pictures in the folder sheets):") + $failing
    # The steps, the Checks counts (#864), the bank reconciliations (#916), reconciliations, switch times and pictures of the reports at scale (#839).
    $scale = Get-FileText (Join-Path $bundle "reports-scale.log")
    $scaleSteps = @($scale -split "\r?\n" | Where-Object { $_ -match '^(STEP|CHECKS|SCALE|BANK|RECON|SWITCH|PICTURE|RESULT=|FAILURE)' })
    $lines += @("", "Reports at scale (reports-scale.log; pictures NN-Reports-View-scale.png):", $script:scaleLine) +
        $scaleSteps
    if (-not [string]::IsNullOrWhiteSpace($BenchmarkSizes)) {
        # The BENCH lines, any failure, and the benchmark's own RESULT line.
        $bench = Get-FileText (Join-Path $bundle "benchmark.log")
        $timings = @($bench -split "\r?\n" | Where-Object { $_ -match '^(BENCH|RESULT=|FAILURE)' })
        $lines += @("", "Benchmark (benchmark.log; not part of the result):", $script:benchmarkLine) + $timings
    }
}
$summary = ($lines -join [Environment]::NewLine) + [Environment]::NewLine
if (Test-Path -LiteralPath $bundle) {
    [System.IO.File]::WriteAllText((Join-Path $bundle "verify-summary.txt"), $summary, $utf8NoBom)
}
Write-Host ""
Write-Host "----------------------------------------------------------------------"
Write-Host $summary
Write-Host "----------------------------------------------------------------------"
if (Test-Path -LiteralPath $bundle) {
    Write-Host ("Report the text above; it is also in " + (Join-Path $bundle "verify-summary.txt") + ".")
}
exit $code
