# One Excel automation at a time on a machine shared by several runners.
#
# The owner's Windows PC hosts the self-hosted runners of more than one
# repository, and each may drive Excel through COM. Two runs that drive Excel
# at once break each other: a quick check stopped with RPC 0x800706BE ("The
# remote procedure call failed") while another runner had Excel open.
# Enter-ExcelMachineLock guards a run in two ways, within one time budget:
# 1. it takes a named mutex that every repository's script takes under the
#    same name. Windows releases a mutex whose holder dies, so a job that is
#    cancelled or killed never leaves a stale lock behind; the next run gets
#    the mutex as "abandoned" and goes on;
# 2. it then waits until no EXCEL.EXE runs on the machine, so that a run of a
#    repository that does not take the mutex yet, or an Excel opened by hand,
#    is waited for instead of being collided with. This check sees the Excel
#    of every session and user, which the mutex may not: a Global\ mutex
#    created by another Windows user cannot be opened, and then the run goes
#    on with this check alone and says so.
# When the budget runs out, the lock is released and the function throws:
# nothing was started. The script needs no administrator rights, starts no
# program and changes no machine setting.
#
# To reuse it in another repository, copy this file unchanged and keep the
# default name, so that all runners take the same mutex:
#   . (Join-Path $PSScriptRoot "Excel-MachineLock.ps1")
#   $lock = Enter-ExcelMachineLock -WaitMinutes 40
#   try { <drive Excel> } finally { Exit-ExcelMachineLock -Lock $lock }

$script:ExcelMachineLockDefaultName = "Global\ExcelRunners-ExcelAutomation"

function Get-OtherExcelProcess {
    # The Excel processes running on the machine, of any session or user.
    return @(Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue)
}

function Enter-ExcelMachineLock {
    # Take the machine's Excel lock, waiting up to WaitMinutes in all; return
    # the lock for Exit-ExcelMachineLock. Throws when Excel stayed busy.
    param(
        [string]$Name = $script:ExcelMachineLockDefaultName,
        [double]$WaitMinutes = 40,
        [int]$PollSeconds = 15,
        [bool]$WaitForOtherExcel = $true
    )
    $deadline = (Get-Date).AddMinutes($WaitMinutes)
    $lock = [pscustomobject]@{ Name = $Name; Mutex = $null; Held = $false }
    try {
        $lock.Mutex = New-Object System.Threading.Mutex($false, $Name)
    }
    catch [System.UnauthorizedAccessException] {
        # Another Windows user created it; the EXCEL.EXE check still guards the run.
        Write-Warning "The Excel mutex $Name belongs to another user; waiting on the running Excel only."
    }
    if ($null -ne $lock.Mutex) {
        try {
            $lock.Held = $lock.Mutex.WaitOne([TimeSpan]::FromMinutes($WaitMinutes))
        }
        catch [System.Threading.AbandonedMutexException] {
            # The holder stopped without releasing it; the mutex is ours now.
            $lock.Held = $true
        }
        if (-not $lock.Held) {
            Exit-ExcelMachineLock -Lock $lock
            throw "Excel stayed busy for $WaitMinutes minutes ($Name held by another run); nothing was run."
        }
        Write-Host "Excel mutex taken: $Name"
    }
    if ($WaitForOtherExcel) {
        $told = $false
        while ($true) {
            # @() again: a function returns an empty array as $null, which has no Count under StrictMode.
            $running = @(Get-OtherExcelProcess)
            if ($running.Count -eq 0) {
                break
            }
            $ids = ($running | ForEach-Object { [string]$_.Id }) -join ", "
            if ((Get-Date) -ge $deadline) {
                Exit-ExcelMachineLock -Lock $lock
                throw "Excel stayed open for $WaitMinutes minutes (EXCEL.EXE $ids); nothing was run. Close it and run again."
            }
            if (-not $told) {
                Write-Host "Another Excel is running (EXCEL.EXE $ids); waiting for it to close."
                $told = $true
            }
            Start-Sleep -Seconds $PollSeconds
        }
    }
    return $lock
}

function Exit-ExcelMachineLock {
    # Release a lock from Enter-ExcelMachineLock; safe to call more than once.
    param($Lock)
    if ($null -eq $Lock -or $null -eq $Lock.Mutex) {
        return
    }
    if ($Lock.Held) {
        $Lock.Mutex.ReleaseMutex()
        $Lock.Held = $false
    }
    $Lock.Mutex.Dispose()
    $Lock.Mutex = $null
}
