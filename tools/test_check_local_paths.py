"""The check that no tracked file names a workstation or home folder (#1015)."""
from __future__ import annotations

import subprocess
import tempfile
import unittest
from pathlib import Path

import check_local_paths as gate

ROOT = Path(__file__).resolve().parents[1]
# Built from parts, so that this file holds no local path of its own.
DRIVE = "C:" + "\\"


class LocalPathTests(unittest.TestCase):
    def test_a_workstation_or_home_folder_is_reported(self) -> None:
        for text in (DRIVE + "Dev\\RISK\\K-SACCR", DRIVE + "Users\\someone\\repo",
                     "C:" + "/users/someone/repo", "/" + "home/someone/repo", "/" + "Users/someone"):
            with self.subTest(text=text):
                self.assertEqual(len(gate.findings_in("docs/a.md", f"cd {text}\n")), 1)

    def test_a_generic_folder_or_an_api_route_is_not_reported(self) -> None:
        for text in (DRIVE + "path\\to\\K-SACCR", DRIVE + "ProgramData\\excel-runner-lock",
                     "https://api.github.com/users/owner", "D:\\runner\\_work", "$env:USERPROFILE"):
            with self.subTest(text=text):
                self.assertEqual(gate.findings_in("docs/a.md", f"cd {text}\n"), [])

    def test_the_allowlist_names_one_text_in_one_file(self) -> None:
        example = "(for example " + DRIVE + "Dev\\K-SACCR). It holds"
        self.assertEqual(gate.findings_in("src/workbook/M_Main.bas", example), [])
        self.assertEqual(len(gate.findings_in("src/workbook/M_Other.bas", example)), 1)
        other = DRIVE + "Dev\\Elsewhere"
        self.assertEqual(len(gate.findings_in("src/workbook/M_Main.bas", other)), 1)

    def test_the_check_fails_on_a_tracked_file_and_passes_without_it(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            subprocess.run(["git", "init", "-q"], cwd=root, check=True)
            (root / "README.md").write_text("cd " + DRIVE + "path\\to\\K-SACCR\n", encoding="utf-8")
            subprocess.run(["git", "add", "README.md"], cwd=root, check=True)
            self.assertEqual(gate.run_check(root)["status"], "pass")
            (root / "README.md").write_text("cd " + DRIVE + "Dev\\Desk\\K-SACCR\n", encoding="utf-8")
            report = gate.run_check(root)
            self.assertEqual(report["status"], "fail")
            self.assertIn("README.md:1:", report["findings"][0])

    def test_the_repository_names_no_local_folder(self) -> None:
        self.assertEqual(gate.run_check(ROOT)["findings"], [])


if __name__ == "__main__":
    unittest.main()
