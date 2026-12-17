#!/usr/bin/env python3
"""Tests of tools/sync_readme_counts.py (#1022): the README counts follow the evidence policy."""
from __future__ import annotations

import contextlib
import copy
import io
import json
import shutil
import tempfile
import unittest
from pathlib import Path
from typing import Any

import check_excel_evidence as evidence
import sync_readme_counts as sync

ROOT = Path(__file__).resolve().parents[1]


def run(arguments: list[str]) -> tuple[int, str]:
    """The exit code and the output of the tool."""
    out = io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(out):
        code = sync.main(arguments)
    return code, out.getvalue()


class SyncReadmeCountsTests(unittest.TestCase):
    def setUp(self) -> None:
        self.policy: dict[str, Any] = evidence.parse_policy((ROOT / evidence.POLICY).read_bytes())
        self.readme = (ROOT / "README.md").read_text(encoding="utf-8")

    def changed(self) -> dict[str, Any]:
        """The policy with three more cases and seven more 64-bit checks in TEST_Cases."""
        policy = copy.deepcopy(self.policy)
        for spec in policy["suites"]:
            if spec["entry_point"].startswith("TEST_Cases."):
                spec["cases"] += 3
                spec["checks"]["64-bit"] += 7
        return policy

    def root_with(self, policy: dict[str, Any], readme: bytes) -> Path:
        """A temporary root holding the policy and the README only."""
        root = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, root, True)
        (root / ".github").mkdir()
        (root / evidence.POLICY).write_text(json.dumps(policy), encoding="utf-8")
        (root / "README.md").write_bytes(readme)
        return root

    def test_the_repository_readme_matches_the_policy(self) -> None:
        self.assertEqual(sync.rewrite(self.readme, self.policy), self.readme)
        self.assertEqual(run(["--check"])[0], 0)

    def test_a_changed_suite_is_written_everywhere_the_readme_shows_it(self) -> None:
        policy = self.changed()
        rewritten = sync.rewrite(self.readme, policy)
        self.assertNotEqual(rewritten, self.readme)
        rows, suites, cases, checks = sync.counts(policy)
        self.assertEqual((cases, checks), (sync.counts(self.policy)[2] + 3, sync.counts(self.policy)[3] + 7))
        # The badge, the Testing row, the suite row, the total and the sample summary line.
        self.assertIn(f"Regression-{cases}_cases_%C2%B7_{checks}_checks", rewritten)
        self.assertIn(f"({cases} cases, {checks} checks)", rewritten)
        self.assertIn(f"| **{cases}** | **{checks}** |", rewritten)
        by_name = {name: (c, k) for name, c, k in rows}
        self.assertIn(f"| {by_name['TEST_Cases'][0]} | {by_name['TEST_Cases'][1]} |", rewritten)
        self.assertIn(f"cases={by_name['TEST_Cases'][0]}; checks={by_name['TEST_Cases'][1]};", rewritten)
        # What the checker of the evidence reads is then satisfied: no hand edit is left.
        root = self.root_with(policy, rewritten.encode("utf-8"))
        self.assertEqual(evidence.readme_problems(root, policy), [])

    def test_the_timings_and_the_prose_are_left_alone(self) -> None:
        rewritten = sync.rewrite(self.readme, self.changed())
        lines = self.readme.splitlines()
        after = rewritten.splitlines()
        self.assertEqual(len(lines), len(after))
        for old, new in zip(lines, after, strict=True):
            if old != new:
                # Only numbers change: with the digits removed the two lines are the same.
                self.assertEqual("".join(c for c in old if not c.isdigit()),
                                 "".join(c for c in new if not c.isdigit()), old)
        timing = next(line for line in after if line.lstrip().startswith("PASS  TEST_Cases"))
        self.assertTrue(timing.endswith("(7,4 s)"), timing)

    def test_the_number_of_suites_is_written_in_words(self) -> None:
        self.assertEqual(sync.words(16), "Sixteen")
        self.assertEqual(sync.words(21), "Twenty-one")
        self.assertEqual(sync.words(31), "31")
        policy = copy.deepcopy(self.policy)
        policy["suites"] = policy["suites"][:-1]
        rewritten = sync.rewrite(self.readme, policy)
        self.assertIn("Fifteen Excel suites (", rewritten)
        self.assertIn("badge/Excel_suites-15%2F15_PASS", rewritten)
        self.assertIn("RESULT=PASS; suites=15; passed=15; failed=0;", rewritten)

    def test_check_writes_nothing_and_the_default_writes_the_readme(self) -> None:
        policy = self.changed()
        root = self.root_with(policy, self.readme.encode("utf-8"))
        before = (root / "README.md").read_bytes()
        code, output = run(["--root", str(root), "--check"])
        self.assertEqual(code, 1)
        self.assertIn("sync_readme_counts.py", output)
        self.assertEqual((root / "README.md").read_bytes(), before)
        self.assertEqual(run(["--root", str(root)])[0], 0)
        self.assertEqual(run(["--root", str(root), "--check"])[0], 0)
        self.assertEqual(evidence.readme_problems(root, policy), [])

    def test_the_line_endings_of_the_file_are_kept(self) -> None:
        policy = self.changed()
        root = self.root_with(policy, self.readme.replace("\n", "\r\n").encode("utf-8"))
        self.assertEqual(run(["--root", str(root)])[0], 0)
        written = (root / "README.md").read_bytes()
        self.assertNotIn(b"\n", written.replace(b"\r\n", b""))
        self.assertEqual(written.decode("utf-8").replace("\r\n", "\n"), sync.rewrite(self.readme, policy))

    def test_a_suite_without_a_row_is_left_for_the_checker(self) -> None:
        """A new suite needs a description the tool cannot write: its row stays missing and the evidence checker says so."""
        policy = copy.deepcopy(self.policy)
        extra = copy.deepcopy(policy["suites"][-1])
        extra["entry_point"] = "TEST_Extra.RunExtraTests"
        policy["suites"].append(extra)
        rewritten = sync.rewrite(self.readme, policy)
        root = self.root_with(policy, rewritten.encode("utf-8"))
        problems = evidence.readme_problems(root, policy)
        self.assertTrue(any("suite table rows differ" in problem for problem in problems), problems)

    def test_a_missing_readme_or_policy_is_an_error(self) -> None:
        empty = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, empty, True)
        self.assertEqual(run(["--root", str(empty)])[0], 2)


if __name__ == "__main__":
    unittest.main()
