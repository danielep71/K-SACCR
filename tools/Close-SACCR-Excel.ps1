<#
.SYNOPSIS
End every Excel on the runner machine at the end of an Excel quick check (#999).
.DESCRIPTION
The last step but one of .github\workflows\excel-quick.yml. It runs whenever
the job took the Excel runner lock, also after a failure, and before the lock
is released, so no other Excel job is running; a job that could not take the
lock ends nothing, as the Excel running is then another job's (#1000). The scripts of the quick check quit the Excel
they started and wait for it to exit (#869); an Excel that did not exit stays
on the machine, with a window or hidden. This step leaves none.

Every Excel process is ended, not only the ones the job started, as decided
on 2026-12-14. An Excel opened by hand on the runner machine is ended
too, and its unsaved work is lost.

For each process the run log and the job summary give its ID, its start time
and whether it had a window. The window's title is not written: it names the
open workbook, and the log of a public repository is public.

Exit 0 when no Excel is running at the end, 1 when one still is (an Excel of
another user that this account may not end, for example); the message names
its ID.

ProcessName replaces EXCEL for the tests, which need neither a runner nor
Excel. SummaryPath replaces GITHUB_STEP_SUMMARY; empty writes no summary.

Do not run it on a PC in use: it ends every open Excel without asking. Its
workflow is disabled since 1.3.7.
.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Close-SACCR-Excel.ps1
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$ProcessName = "EXCEL",
    [Parameter(Mandatory = $false)]
    [int]$ExitSeconds = 30,
    [Parameter(Mandatory = $false)]
    [string]$SummaryPath = $env:GITHUB_STEP_SUMMARY
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$lines = New-Object System.Collections.Generic.List[string]

function Write-Line {
    # One line to the run log and to the job summary.
    param([string]$Text)
    Write-Host $Text
    $lines.Add($Text)
}

function Get-ProcessText {
    # The ID, the start time and whether the process had a window; never the title.
    param([System.Diagnostics.Process]$Process)
    $started = "start time unknown"
    try {
        $started = "started " + $Process.StartTime.ToString("yyyy-MM-dd HH:mm:ss")
    }
    catch {
    }
    $window = "hidden"
    try {
        if ($Process.MainWindowHandle -ne [IntPtr]::Zero) {
            $window = "with a window"
        }
    }
    catch {
        $window = "window unknown"
    }
    return ("process " + $Process.Id + ", " + $started + ", " + $window)
}

$found = @(Get-Process -Name $ProcessName -ErrorAction SilentlyContinue)
if ($found.Count -eq 0) {
    Write-Line ("No " + $ProcessName + " was running at the end of the check.")
}
else {
    Write-Line ($found.Count.ToString() + " " + $ProcessName + " still running at the end of the check; each is ended:")
    foreach ($process in $found) {
        $text = Get-ProcessText $process
        try {
            Stop-Process -Id $process.Id -Force -ErrorAction Stop
            if ($process.WaitForExit($ExitSeconds * 1000)) {
                Write-Line ("- ended: " + $text)
            }
            else {
                Write-Line ("- not exited " + $ExitSeconds + " s after it was ended: " + $text)
            }
        }
        catch {
            Write-Line ("- could not be ended (" + $_.Exception.Message + "): " + $text)
        }
        finally {
            $process.Dispose()
        }
    }
}

$left = @(Get-Process -Name $ProcessName -ErrorAction SilentlyContinue)
$code = 0
if ($left.Count -gt 0) {
    $ids = ($left | ForEach-Object { $_.Id }) -join ", "
    Write-Line ("FAIL: " + $ProcessName + " still running after this step: process " + $ids + ".")
    $code = 1
}
elseif ($found.Count -gt 0) {
    Write-Line ("No " + $ProcessName + " is running now.")
}

if (-not [string]::IsNullOrEmpty($SummaryPath)) {
    try {
        $summary = (@("", "### Excel on the runner at the end", "") + @($lines) + @("")) -join "`n"
        [System.IO.File]::AppendAllText($SummaryPath, $summary, (New-Object System.Text.UTF8Encoding($false)))
    }
    catch {
        Write-Host ("The job summary could not be written: " + $_.Exception.Message)
    }
}
exit $code
