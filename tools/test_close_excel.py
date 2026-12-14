"""The last Excel step of the quick check: tools/Close-SACCR-Excel.ps1 ends every Excel left on the runner (#999).

The cases need PowerShell (pwsh) but neither a runner nor Excel: "Excel" is a copy of `sleep` under a name
of its own, so the script ends only the processes the test started. GitHub's Ubuntu runners have pwsh;
without it the cases are skipped.
"""

from __future__ import annotations

import os
import secrets
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "tools" / "Close-SACCR-Excel.ps1"
PWSH = shutil.which("pwsh")
SLEEP = shutil.which("sleep")


@unittest.skipUnless(PWSH and SLEEP and sys.platform.startswith("linux"),
                     "PowerShell 7 (pwsh) and a Linux sleep are needed")
class CloseExcelTests(unittest.TestCase):
    def setUp(self) -> None:
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        # A process name of at most 15 characters, which is what Linux keeps of it.
        self.name = "xl" + secrets.token_hex(5)
        self.fake = self.folder / self.name
        shutil.copy(SLEEP or "sleep", self.fake)
        self.fake.chmod(0o755)
        self.summary = self.folder / "summary.md"
        self.started: list[subprocess.Popen[bytes]] = []
        self.addCleanup(self.stop_all)

    def stop_all(self) -> None:
        for process in self.started:
            if process.poll() is None:
                process.kill()
            process.wait()

    def start(self, *argv: str) -> subprocess.Popen[bytes]:
        # Reaped as soon as it exits, as Excel is by the system: a child nobody waits for stays listed.
        process = subprocess.Popen(list(argv))
        self.started.append(process)
        threading.Thread(target=process.wait, daemon=True).start()
        return process

    def wait_for(self, count: int) -> None:
        deadline = time.monotonic() + 10
        while len(self.running()) < count and time.monotonic() < deadline:
            time.sleep(0.05)
        self.assertEqual(len(self.running()), count)

    def running(self) -> list[str]:
        out = subprocess.run(["ps", "-eo", "pid=,comm="], capture_output=True, text=True, check=True).stdout
        return [line.split()[0] for line in out.splitlines() if line.split()[-1] == self.name]

    def close(self, *extra: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run([PWSH or "pwsh", "-NoProfile", "-NonInteractive", "-File", str(SCRIPT),
                               "-ProcessName", self.name, "-SummaryPath", str(self.summary), *extra],
                              capture_output=True, text=True, timeout=120)

    def test_nothing_running_says_so_and_passes(self) -> None:
        result = self.close()
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn(f"No {self.name} was running at the end of the check.", result.stdout)
        summary = self.summary.read_text(encoding="utf-8")
        self.assertIn("### Excel on the runner at the end", summary)
        self.assertIn(f"No {self.name} was running", summary)

    def test_every_one_left_is_ended_and_listed_without_its_title(self) -> None:
        for _ in range(2):
            self.start(str(self.fake), "300")
        self.wait_for(2)
        ids = self.running()
        result = self.close()
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(self.running(), [])
        self.assertIn(f"2 {self.name} still running at the end of the check; each is ended:", result.stdout)
        for pid in ids:
            self.assertRegex(result.stdout, rf"- ended: process {pid}, started \d{{4}}-\d\d-\d\d [\d:]+, hidden")
        self.assertIn(f"No {self.name} is running now.", result.stdout)
        self.assertEqual(self.summary.read_text(encoding="utf-8").count("- ended: process "), 2)

    def test_one_that_does_not_go_fails_the_step_and_is_named(self) -> None:
        # A process that has exited but that its parent never waited for is still listed: it stands for an
        # Excel this account may not end.
        code = ("import os, sys, time\n"
                "if os.fork() == 0:\n"
                "    os.execv(sys.argv[1], [sys.argv[1], '0'])\n"
                "time.sleep(60)\n")
        self.start(sys.executable, "-c", code, str(self.fake))
        self.wait_for(1)
        pid = self.running()[0]
        result = self.close("-ExitSeconds", "1")
        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        self.assertIn(f"FAIL: {self.name} still running after this step: process {pid}.", result.stdout)
        self.assertIn(f"FAIL: {self.name} still running", self.summary.read_text(encoding="utf-8"))

    def test_without_a_summary_path_only_the_log_is_written(self) -> None:
        result = subprocess.run([PWSH or "pwsh", "-NoProfile", "-NonInteractive", "-File", str(SCRIPT),
                                 "-ProcessName", self.name, "-SummaryPath", ""],
                                capture_output=True, text=True, timeout=120,
                                env={**os.environ, "GITHUB_STEP_SUMMARY": ""})
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertFalse(self.summary.exists())


class ScriptTextTests(unittest.TestCase):
    def test_the_script_never_writes_a_window_title(self) -> None:
        # The title names the open workbook, and the run log of a public repository is public.
        text = SCRIPT.read_text(encoding="ascii")
        self.assertNotIn("MainWindowTitle", text)

    def test_the_script_is_ascii_with_windows_line_endings(self) -> None:
        data = SCRIPT.read_bytes()
        self.assertTrue(all(byte < 128 for byte in data))
        self.assertEqual(data.count(b"\n"), data.count(b"\r\n"))


if __name__ == "__main__":
    unittest.main()
