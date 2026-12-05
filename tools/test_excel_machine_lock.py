"""Tests of tools/Excel-MachineLock.ps1: the machine-wide lock that keeps the self-hosted runners of
the owner's repositories from driving Excel at once (a quick check crashed with RPC 0x800706BE while
another runner had Excel open). Run in PowerShell 7 (pwsh), with no Excel: a fake EXCEL.EXE is a
redefined Get-OtherExcelProcess."""

from __future__ import annotations

import shutil
import subprocess
import unittest
import uuid
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
HELPER = TOOLS / "Excel-MachineLock.ps1"
PWSH = shutil.which("pwsh")


def run(body: str, timeout: int = 60) -> subprocess.CompletedProcess[str]:
    """Dot-source the helper in a new pwsh and run the body; an exception becomes one ERROR line."""
    command = (f". '{HELPER}'; try {{ {body} }} catch {{ [Console]::Error.WriteLine('ERROR: ' + "
               "$_.Exception.Message); exit 1 }")
    return subprocess.run([str(PWSH), "-NoProfile", "-NonInteractive", "-Command", command],
                          capture_output=True, text=True, check=False, timeout=timeout)


def name() -> str:
    return "Local\\ExcelLockTest-" + uuid.uuid4().hex


class SourceTests(unittest.TestCase):
    """What the helper may and may not do, read from its source."""

    def test_it_starts_no_program_and_needs_no_rights(self) -> None:
        source = HELPER.read_text(encoding="ascii")
        for forbidden in ("Start-Process", "New-Object -ComObject", "Add-Type", "Invoke-Expression",
                          "ExecutionPolicy", "Stop-Process", "WScript", "Shell.Application"):
            self.assertNotIn(forbidden, source)
        self.assertIn('"Global\\ExcelRunners-ExcelAutomation"', source)

    def test_it_is_crlf(self) -> None:
        raw = HELPER.read_bytes()
        self.assertEqual(raw.count(b"\n"), raw.count(b"\r\n"))


@unittest.skipUnless(PWSH, "PowerShell 7 (pwsh) is not installed")
class LockTests(unittest.TestCase):

    def test_the_lock_is_taken_and_released(self) -> None:
        lock = name()
        done = run(f"$l = Enter-ExcelMachineLock -Name '{lock}' -WaitMinutes 1; "
                   "Write-Output ('held=' + $l.Held); Exit-ExcelMachineLock -Lock $l; "
                   "Exit-ExcelMachineLock -Lock $l; Write-Output ('after=' + $l.Held)")
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn("held=True", done.stdout)
        self.assertIn("after=False", done.stdout)
        self.assertIn("Excel mutex taken", done.stdout)

    def test_a_held_lock_makes_the_other_run_wait_then_give_up(self) -> None:
        lock = name()
        holder = subprocess.Popen(
            [str(PWSH), "-NoProfile", "-NonInteractive", "-Command",
             f". '{HELPER}'; $l = Enter-ExcelMachineLock -Name '{lock}' -WaitMinutes 1; "
             "Write-Output 'ready'; [Console]::Out.Flush(); Start-Sleep -Seconds 20; Exit-ExcelMachineLock -Lock $l"],
            stdout=subprocess.PIPE, text=True)
        try:
            assert holder.stdout is not None
            for line in holder.stdout:
                if "ready" in line:
                    break
            done = run(f"$l = Enter-ExcelMachineLock -Name '{lock}' -WaitMinutes 0.05")
        finally:
            holder.kill()
            holder.wait()
        self.assertEqual(done.returncode, 1, done.stdout + done.stderr)
        self.assertIn("held by another run); nothing was run.", done.stderr)

    def test_a_killed_holder_leaves_no_stale_lock(self) -> None:
        lock = name()
        holder = subprocess.Popen(
            [str(PWSH), "-NoProfile", "-NonInteractive", "-Command",
             f". '{HELPER}'; $l = Enter-ExcelMachineLock -Name '{lock}' -WaitMinutes 1; "
             "Write-Output 'ready'; [Console]::Out.Flush(); Start-Sleep -Seconds 60"],
            stdout=subprocess.PIPE, text=True)
        assert holder.stdout is not None
        for line in holder.stdout:
            if "ready" in line:
                break
        holder.kill()
        holder.wait()
        done = run(f"$l = Enter-ExcelMachineLock -Name '{lock}' -WaitMinutes 0.2; Write-Output ('held=' + $l.Held)")
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn("held=True", done.stdout)

    def test_another_excel_is_waited_for(self) -> None:
        # The fake Excel closes at the third look.
        done = run("$script:looks = 0; function Get-OtherExcelProcess { $script:looks++; "
                   "if ($script:looks -lt 3) { return @([pscustomobject]@{ Id = 4242 }) } return @() }; "
                   f"$l = Enter-ExcelMachineLock -Name '{name()}' -WaitMinutes 1 -PollSeconds 1; "
                   "Write-Output ('looks=' + $script:looks); Exit-ExcelMachineLock -Lock $l")
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn("Another Excel is running (EXCEL.EXE 4242)", done.stdout)
        self.assertIn("looks=3", done.stdout)

    def test_an_excel_that_stays_open_stops_the_run_and_frees_the_mutex(self) -> None:
        lock = name()
        done = run("function Get-OtherExcelProcess { return @([pscustomobject]@{ Id = 4242 }) }; "
                   f"try {{ Enter-ExcelMachineLock -Name '{lock}' -WaitMinutes 0.03 -PollSeconds 1 }} "
                   "catch { Write-Output ('stopped: ' + $_.Exception.Message) }; "
                   "function Get-OtherExcelProcess { return @() }; "
                   f"$l = Enter-ExcelMachineLock -Name '{lock}' -WaitMinutes 0.05; Write-Output ('again=' + $l.Held)")
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertIn("stopped: Excel stayed open for 0.03 minutes (EXCEL.EXE 4242); nothing was run.", done.stdout)
        self.assertIn("again=True", done.stdout)


if __name__ == "__main__":
    unittest.main()
