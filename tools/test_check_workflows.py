"""Tests for the workflow and Dependabot invariants (tools/check_workflows.py).

PyYAML is required. Without it these tests are skipped locally and fail in
GitHub Actions, where tools/requirements-quality-ci.txt installs it.
"""

from __future__ import annotations

import contextlib
import copy
import io
import json
import os
import re
import subprocess
import tempfile
import unittest
import unittest.mock
from collections.abc import Callable
from datetime import datetime, timezone
from email.message import Message
from pathlib import Path
from typing import Any
from urllib.error import HTTPError

try:
    import check_workflows as cw
except ModuleNotFoundError as error:  # pragma: no cover - depends on the environment
    if error.name != "yaml":
        raise
    if os.environ.get("GITHUB_ACTIONS"):
        raise RuntimeError("PyYAML is required in GitHub Actions; install "
                           "tools/requirements-quality-ci.txt before check.py") from error
    raise unittest.SkipTest("PyYAML is not installed") from error

ROOT = Path(__file__).resolve().parents[1]
GOVERNANCE = (ROOT / "docs" / "GOVERNANCE.md").read_text(encoding="utf-8")
BUG_FORM = (ROOT / ".github" / "ISSUE_TEMPLATE" / "bug.yml").read_text(encoding="utf-8")
WORKFLOWS = cw.load_workflows()
DEPENDABOT = cw.load_yaml(ROOT / ".github" / "dependabot.yml")


def mutated(change: Callable[[dict[str, Any]], None]) -> dict[str, Any]:
    workflows = copy.deepcopy(WORKFLOWS)
    change(workflows)
    return workflows


def job(workflows: dict[str, Any], name: str, job_id: str) -> dict[str, Any]:
    found: dict[str, Any] = workflows[name]["jobs"][job_id]
    return found


class RepositoryTests(unittest.TestCase):
    def test_repository_meets_every_invariant(self) -> None:
        self.assertEqual(cw.all_findings(), [])


class ViolationTests(unittest.TestCase):
    """Every check reports a deliberately introduced violation."""

    def assertFinds(self, findings: list[str], fragment: str) -> None:
        self.assertTrue(any(fragment in finding for finding in findings), findings)

    def test_unpinned_action(self) -> None:
        def change(w: dict[str, Any]) -> None:
            job(w, "labels-drift.yml", "fixtures")["steps"][0]["uses"] = "actions/checkout@v7"
        self.assertFinds(cw.check_pins(mutated(change)), "not pinned")

    def test_checkout_persisting_credentials(self) -> None:
        def change(w: dict[str, Any]) -> None:
            job(w, "daily-traffic.yml", "traffic")["steps"][0]["with"]["persist-credentials"] = True
        self.assertFinds(cw.check_pins(mutated(change)), "persist-credentials")

        def remove(w: dict[str, Any]) -> None:
            del job(w, "static-checks.yml", "repository-integrity")["steps"][0]["with"]["persist-credentials"]
        self.assertFinds(cw.check_pins(mutated(remove)), "persist-credentials")

    def test_missing_permissions_and_timeout(self) -> None:
        def change(w: dict[str, Any]) -> None:
            del w["issue-triage.yml"]["permissions"]
            del job(w, "labels-sync.yml", "validate")["timeout-minutes"]
        findings = cw.check_limits(mutated(change))
        self.assertFinds(findings, "issue-triage.yml: no top-level permissions")
        self.assertFinds(findings, "labels-sync.yml/validate: no timeout-minutes")

    def test_write_permission_outside_the_list(self) -> None:
        def change(w: dict[str, Any]) -> None:
            job(w, "labels-sync.yml", "reconcile")["permissions"]["contents"] = "write"
            job(w, "issue-triage.yml", "audit")["permissions"]["issues"] = "write"
            w["labels-drift.yml"]["permissions"] = "write-all"
        findings = cw.check_write_permissions(mutated(change))
        self.assertFinds(findings, "labels-sync.yml/reconcile: write permission ['contents']")
        self.assertFinds(findings, "issue-triage.yml/audit: write permission ['issues']")
        self.assertFinds(findings, "labels-drift.yml: workflow-level write")

    def test_integrity_job(self) -> None:
        cases: list[tuple[Callable[[dict[str, Any]], None], str]] = [
            (lambda w: job(w, "static-checks.yml", "repository-integrity").__setitem__("if", "false"), "'if'"),
            (lambda w: job(w, "static-checks.yml", "repository-integrity").__setitem__(
                "strategy", {"matrix": {"python": ["3.10"]}}), "'strategy'"),
            (lambda w: job(w, "static-checks.yml", "repository-integrity").__setitem__(
                "name", "Integrity"), "name is not"),
            (lambda w: cw.events(w["static-checks.yml"]).__setitem__(
                "pull_request", {"branches": ["main"]}), "pull_request has a filter"),
            (lambda w: cw.events(w["static-checks.yml"]).pop("pull_request"), "pull_request is missing"),
            (lambda w: cw.events(w["static-checks.yml"])["push"].__setitem__(
                "branches", ["main"]), "push branches"),
            (lambda w: cw.events(w["static-checks.yml"])["push"].__setitem__(
                "paths", ["src/**"]), "push has a filter"),
            (lambda w: w["static-checks.yml"]["concurrency"].__setitem__(
                "group", "static-checks-${{ github.workflow }}-${{ github.ref }}"), "concurrency"),
            (lambda w: w["static-checks.yml"]["concurrency"].__setitem__("cancel-in-progress", True), "concurrency"),
            (lambda w: w["static-checks.yml"].pop("concurrency"), "concurrency"),
        ]
        for change, fragment in cases:
            with self.subTest(fragment=fragment):
                self.assertFinds(cw.check_integrity_job(mutated(change), GOVERNANCE), fragment)
        self.assertFinds(cw.check_integrity_job(WORKFLOWS, GOVERNANCE.replace(
            "**Repository integrity** required", "**Integrity** required")), "GOVERNANCE")

    def test_codeql(self) -> None:
        def init(w: dict[str, Any], job_id: str) -> dict[str, Any]:
            found: dict[str, Any] = job(w, "codeql.yml", job_id)["steps"][1]["with"]
            return found

        cases: list[tuple[Callable[[dict[str, Any]], None], str]] = [
            (lambda w: w.pop("codeql.yml"), "codeql.yml is missing"),
            (lambda w: job(w, "codeql.yml", "analyze")["strategy"]["matrix"].__setitem__(
                "language", ["actions", "python"]), "languages"),
            (lambda w: job(w, "codeql.yml", "analyze-pr")["strategy"]["matrix"]["language"].pop(), "languages"),
            (lambda w: init(w, "analyze").__setitem__("queries", "security-and-quality"), "queries"),
            (lambda w: init(w, "analyze-pr").pop("queries"), "queries"),
            (lambda w: job(w, "codeql.yml", "analyze-pr")["steps"][2]["with"].pop("upload"), "must not upload"),
            (lambda w: job(w, "codeql.yml", "analyze-pr").__setitem__(
                "permissions", {"security-events": "write"}), "write permission"),
            (lambda w: job(w, "codeql.yml", "analyze").__setitem__(
                "if", "needs.availability.outputs.enabled == 'true'"), "condition"),
            (lambda w: job(w, "codeql.yml", "analyze-pr").pop("if"), "condition"),
            (lambda w: cw.events(w["codeql.yml"])["pull_request"].__setitem__("branches", ["main"]),
             "pull_request branches"),
            (lambda w: cw.events(w["codeql.yml"])["push"].__setitem__("branches", ["main", "release/**"]),
             "push branches"),
            (lambda w: job(w, "codeql.yml", "analyze").pop("strategy"), "languages"),
        ]
        for change, fragment in cases:
            with self.subTest(fragment=fragment):
                self.assertFinds(cw.check_codeql(mutated(change)), fragment)
        self.assertFinds(cw.check_write_permissions(mutated(
            lambda w: job(w, "codeql.yml", "analyze")["permissions"].__setitem__("contents", "write"))),
            "codeql.yml/analyze: write permission ['contents']")

    def test_settings_drift(self) -> None:
        cases: list[tuple[Callable[[dict[str, Any]], None], str]] = [
            (lambda w: w.pop("settings-drift.yml"), "settings-drift.yml is missing"),
            (lambda w: cw.events(w["settings-drift.yml"]).__setitem__("push", {"branches": ["main"]}),
             "events"),
            (lambda w: w["settings-drift.yml"].__setitem__("permissions", {"contents": "write"}),
             "top-level permissions"),
            (lambda w: job(w, "settings-drift.yml", "detect").__setitem__(
                "permissions", {"contents": "read", "administration": "read"}), "permissions"),
            (lambda w: job(w, "settings-drift.yml", "detect").pop("if"), "default branch"),
            (lambda w: job(w, "settings-drift.yml", "detect")["steps"][2].__setitem__(
                "run", "echo skipped"), "check_settings.py"),
            (lambda w: w["settings-drift.yml"]["jobs"].__setitem__(
                "other", w["settings-drift.yml"]["jobs"].pop("detect")), "job 'detect' is missing"),
        ]
        for change, fragment in cases:
            with self.subTest(fragment=fragment):
                self.assertFinds(cw.check_settings_drift(mutated(change)), fragment)

    def test_scorecard(self) -> None:
        name, analysis = "scorecard.yml", "analysis"

        def scan(w: dict[str, Any]) -> dict[str, Any]:
            found: dict[str, Any] = job(w, name, analysis)["steps"][1]
            return found

        cases: list[tuple[Callable[[dict[str, Any]], None], str]] = [
            (lambda w: w.pop(name), "scorecard.yml is missing"),
            (lambda w: cw.events(w[name]).__setitem__("pull_request", {"branches": ["main"]}), "events"),
            (lambda w: cw.events(w[name]).pop("schedule"), "events"),
            (lambda w: cw.events(w[name])["push"].__setitem__("branches", ["main", "release/**"]),
             "push is not limited to main"),
            (lambda w: w[name].__setitem__("permissions", "read-all"), "top-level permissions"),
            (lambda w: w[name].__setitem__("env", {"A": "b"}), "top-level 'env'"),
            (lambda w: w[name].__setitem__("defaults", {"run": {"shell": "bash"}}), "top-level 'defaults'"),
            (lambda w: job(w, name, analysis).pop("if"), "default branch"),
            (lambda w: job(w, name, analysis)["permissions"].__setitem__("security-events", "write"),
             "permissions are not"),
            (lambda w: job(w, name, analysis)["permissions"].pop("id-token"), "permissions are not"),
            (lambda w: job(w, name, analysis).__setitem__("runs-on", "windows-2025"), "Ubuntu runner"),
            (lambda w: job(w, name, analysis).__setitem__("env", {"A": "b"}), "has 'env'"),
            (lambda w: job(w, name, analysis).__setitem__("container", "alpine"), "has 'container'"),
            (lambda w: job(w, name, analysis)["steps"].append({"run": "echo done"}), "step 'run' is not one of"),
            (lambda w: job(w, name, analysis)["steps"].append({"uses": "actions/cache@" + "0" * 40}),
             "step 'actions/cache' is not one of"),
            (lambda w: scan(w)["with"].__setitem__("publish_results", False), "publish_results: true"),
            (lambda w: scan(w)["with"].pop("fail_on_publish_error"), "fail_on_publish_error: true"),
            (lambda w: job(w, name, analysis)["steps"].pop(1), "publish_results: true"),
            (lambda w: w[name]["jobs"].__setitem__("other", w[name]["jobs"].pop(analysis)),
             "job 'analysis' is missing"),
        ]
        for change, fragment in cases:
            with self.subTest(fragment=fragment):
                self.assertFinds(cw.check_scorecard(mutated(change)), fragment)
        self.assertEqual(cw.check_scorecard(WORKFLOWS), [])

    def test_no_pull_request_target(self) -> None:
        for trigger in ({"pull_request_target": {"types": ["opened"]}}, "pull_request_target",
                        ["push", "pull_request_target"]):
            with self.subTest(trigger=trigger):
                def change(w: dict[str, Any], value: Any = trigger) -> None:
                    w["labels-drift.yml"]["on"] = value
                self.assertFinds(cw.check_no_pull_request_target(mutated(change)),
                                 "labels-drift.yml: triggered by pull_request_target")

    def test_label_sync_outside_the_default_branch(self) -> None:
        guard = job(WORKFLOWS, "labels-sync.yml", "reconcile")["if"]
        for condition in ("github.event_name != 'pull_request'", guard.replace("&&", "||")):
            with self.subTest(condition=condition):
                def change(w: dict[str, Any]) -> None:
                    job(w, "labels-sync.yml", "reconcile")["if"] = condition
                self.assertFinds(cw.check_label_sync(mutated(change)), "default branch")

    def test_yaml_extension_is_checked(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            (Path(folder) / "extra.yaml").write_text(
                "on: push\njobs:\n  build:\n    steps:\n      - uses: actions/checkout@v7\n",
                encoding="utf-8")
            workflows = cw.load_workflows(Path(folder))
        self.assertEqual(list(workflows), ["extra.yaml"])
        self.assertFinds(cw.check_pins(workflows), "not pinned")
        self.assertFinds(cw.check_limits(workflows), "extra.yaml: no top-level permissions")

    def test_milestone_workflow(self) -> None:
        name = "pr-milestones.yml"
        scan = "labels-drift.yml"
        cases: list[tuple[Callable[[dict[str, Any]], None], str]] = [
            (lambda w: cw.events(w[name]).__setitem__("pull_request", None), "events changed"),
            (lambda w: cw.events(w[name]).__setitem__(
                "pull_request_target", {"types": ["opened"]}), "events changed"),
            (lambda w: w[name].__setitem__("permissions", {"contents": "read"}), "top-level permissions"),
            (lambda w: job(w, name, "reconcile")["permissions"].__setitem__("issues", "write"),
             "permissions must be"),
            (lambda w: job(w, name, "reconcile")["permissions"].pop("issues"), "permissions must be"),
            (lambda w: job(w, name, "reconcile")["permissions"].__setitem__("contents", "read"),
             "permissions must be"),
            (lambda w: w[name]["concurrency"].__setitem__(
                "group", "pr-milestones-${{ github.event.pull_request.number }}"), "concurrency"),
            (lambda w: w[name]["concurrency"].__setitem__("cancel-in-progress", True), "concurrency"),
            (lambda w: w[name].pop("concurrency"), "concurrency"),
            (lambda w: job(w, name, "reconcile").__setitem__("if", "true"), "condition changed"),
            (lambda w: job(w, name, "reconcile").__setitem__(
                "if", "github.event_name == 'pull_request_target' || " + cw.MILESTONE_GUARD),
             "condition changed"),
            (lambda w: job(w, name, "reconcile")["steps"].insert(
                0, {"uses": "actions/checkout@" + "0" * 40}), "one inline run step"),
            (lambda w: job(w, name, "reconcile")["steps"][0].__setitem__(
                "run", job(w, name, "reconcile")["steps"][0]["run"] + "\necho ${{ github.head_ref }}\n"),
             "contains '${{'"),
            (lambda w: job(w, name, "watch")["permissions"].__setitem__("pull-requests", "write"),
             "watch: permissions must be"),
            (lambda w: job(w, name, "watch").__setitem__("if", "true"), "watch: condition changed"),
            (lambda w: job(w, name, "watch")["steps"][0]["env"].__setitem__("WATCHED_WORKFLOW", "other.yml"),
             "watch: step variable WATCHED_WORKFLOW"),
            (lambda w: job(w, name, "watch")["steps"].append({"run": "echo"}), "watch: not exactly one"),
            (lambda w: w[name]["jobs"].pop("watch"), "jobs are not exactly"),
            (lambda w: w[name]["jobs"].__setitem__("extra", {"runs-on": "ubuntu-24.04"}), "jobs are not exactly"),
            (lambda w: w[scan]["jobs"].pop("milestone-scan"), "milestone-scan: job is missing"),
            (lambda w: job(w, scan, "milestone-scan")["permissions"].__setitem__("contents", "read"),
             "milestone-scan: permissions must be"),
            (lambda w: job(w, scan, "milestone-scan").__setitem__("if", "true"),
             "milestone-scan: condition changed"),
            (lambda w: job(w, scan, "milestone-scan")["steps"][0]["env"].pop("WATCHED_WORKFLOW"),
             "milestone-scan: step variable WATCHED_WORKFLOW"),
            (lambda w: job(w, scan, "milestone-scan")["steps"][0].__setitem__(
                "run", job(w, scan, "milestone-scan")["steps"][0]["run"].replace("hours=72", "hours=96")),
             "the script differs from pr-milestones.yml/watch"),
            (lambda w: job(w, scan, "milestone-scan")["steps"][0].__setitem__("run", "echo"),
             "no inline Python block"),
        ]
        for change, fragment in cases:
            with self.subTest(fragment=fragment):
                self.assertFinds(cw.check_milestones(mutated(change), GOVERNANCE), fragment)
        self.assertEqual(cw.check_milestones(WORKFLOWS, GOVERNANCE), [])
        # The schedule-only design is recorded in the governance, or the check fails.
        flat = " ".join(GOVERNANCE.split())
        self.assertIn(cw.MILESTONE_VARIANT, flat)
        self.assertFinds(cw.check_milestones(WORKFLOWS, flat.replace(cw.MILESTONE_VARIANT, "variant")),
                         "does not record that pr-milestones.yml is schedule-only")

    def test_self_hosted_job(self) -> None:
        name, quick = "excel-quick.yml", "quick"

        def events_of(w: dict[str, Any]) -> dict[str, Any]:
            found: dict[str, Any] = cw.events(w[name])
            return found

        cases: list[tuple[Callable[[dict[str, Any]], None], str]] = [
            (lambda w: job(w, "labels-sync.yml", "validate").__setitem__("runs-on", ["self-hosted", "excel"]),
             "labels-sync.yml/validate: runs on a self-hosted runner"),
            (lambda w: job(w, "labels-sync.yml", "validate").__setitem__("runs-on", "${{ inputs.runner }}"),
             "labels-sync.yml/validate: runs on a self-hosted runner"),
            (lambda w: events_of(w).__setitem__("pull_request_target", {"branches": ["main"]}),
             "event 'pull_request_target'"),
            (lambda w: events_of(w).__setitem__("push", {"branches": ["main"]}), "event 'push'"),
            (lambda w: events_of(w).__setitem__("pull_request", {}), "no branches filter"),
            (lambda w: w[name].__setitem__("permissions", {"contents": "read"}), "top-level permissions"),
            (lambda w: w[name]["concurrency"].__setitem__("cancel-in-progress", True), "cancel-in-progress: false"),
            (lambda w: w[name].pop("concurrency"), "cancel-in-progress: false"),
            (lambda w: job(w, name, quick).__setitem__("if", "github.event_name == 'pull_request'"),
             "condition does not limit"),
            (lambda w: job(w, name, quick).pop("if"), "condition does not limit"),
            (lambda w: job(w, name, quick)["permissions"].__setitem__("contents", "write"),
             "permissions must be contents: read"),
            (lambda w: job(w, name, quick)["permissions"].__setitem__("issues", "read"),
             "permissions must be contents: read"),
            (lambda w: job(w, name, quick).__setitem__("timeout-minutes", 600), "timeout-minutes must be at most"),
            (lambda w: job(w, name, quick).pop("timeout-minutes"), "timeout-minutes must be at most"),
            (lambda w: job(w, name, quick)["steps"][2].__setitem__(
                "run", "echo ${{ github.event.pull_request.head.ref }}"), "a run step contains"),
            (lambda w: job(w, name, quick)["steps"][2]["env"].__setitem__("TOKEN", "${{ secrets.PAT }}"),
             "uses a secret"),
            (lambda w: job(w, name, quick)["steps"][2].__setitem__("shell", "powershell"), "-ExecutionPolicy Bypass"),
            (lambda w: job(w, name, quick)["steps"][2].pop("shell"), "-ExecutionPolicy Bypass"),
        ]
        for change, fragment in cases:
            with self.subTest(fragment=fragment):
                self.assertFinds(cw.check_self_hosted(mutated(change)), fragment)

        def remove(w: dict[str, Any]) -> None:
            del w[name]
        self.assertFinds(cw.check_self_hosted(mutated(remove)), "excel-quick.yml is missing")

    def test_every_excel_is_closed_right_before_the_lock_is_released_by_its_holder(self) -> None:
        name, quick = "excel-quick.yml", "quick"

        def close_step(w: dict[str, Any]) -> dict[str, Any]:
            found: dict[str, Any] = next(step for step in job(w, name, quick)["steps"]
                                         if "Close-SACCR-Excel.ps1" in str(step.get("run", "")))
            return found

        def lock_step(w: dict[str, Any]) -> dict[str, Any]:
            found: dict[str, Any] = next(step for step in job(w, name, quick)["steps"]
                                         if "ExcelRunnerLock.ps1\" -Acquire" in str(step.get("run", "")))
            return found

        def move_last(w: dict[str, Any]) -> None:
            steps = job(w, name, quick)["steps"]
            steps.append(steps.pop(steps.index(close_step(w))))

        def move_first(w: dict[str, Any]) -> None:
            steps = job(w, name, quick)["steps"]
            steps.insert(1, steps.pop(steps.index(close_step(w))))

        def remove(w: dict[str, Any]) -> None:
            job(w, name, quick)["steps"].remove(close_step(w))

        cases: list[tuple[Callable[[dict[str, Any]], None], str]] = [
            (remove, "needs exactly one step that runs tools\\Close-SACCR-Excel.ps1"),
            (lambda w: close_step(w).pop("if"), "the step that closes every Excel must run if:"),
            (lambda w: close_step(w).__setitem__("if", "success()"), "must run if:"),
            # Without the lock, the Excel running is another job's (#1000).
            (lambda w: close_step(w).__setitem__("if", "always()"), "never when another job holds the lock"),
            (lambda w: lock_step(w).pop("id"), "the step that takes the lock needs the id 'lock'"),
            (move_last, "is not right before the lock is released"),
            (move_first, "is not right before the lock is released"),
        ]
        for change, fragment in cases:
            with self.subTest(fragment=fragment):
                self.assertFinds(cw.check_self_hosted(mutated(change)), fragment)

    def test_self_hosted_write_permission_is_listed(self) -> None:
        def change(w: dict[str, Any]) -> None:
            job(w, "excel-quick.yml", "quick")["permissions"]["issues"] = "write"
        self.assertFinds(cw.check_write_permissions(mutated(change)), "excel-quick.yml/quick: write permission ['issues']")

    def test_triage_runtimes_are_installed_and_exact(self) -> None:
        for name, job_id in (("issue-triage.yml", "audit"), (cw.INTEGRITY_FILE, cw.INTEGRITY_JOB)):
            for action, key in (("setup-node", "node-version"), ("setup-python", "python-version")):
                with self.subTest(name=name, action=action):
                    def change(w: dict[str, Any]) -> None:
                        step = next(s for s in job(w, name, job_id)["steps"] if action in s.get("uses", ""))
                        step["with"][key] = "latest"
                    self.assertFinds(cw.check_triage_runtimes(mutated(change)), "requires one")
                    def remove(w: dict[str, Any]) -> None:
                        configured = job(w, name, job_id)["steps"]
                        configured[:] = [s for s in configured if action not in s.get("uses", "")]
                    self.assertFinds(cw.check_triage_runtimes(mutated(remove)), "requires one")

    def test_supply_chain_violations(self) -> None:
        sources = {name: (ROOT / ".github/workflows" / name).read_text(encoding="utf-8") for name in WORKFLOWS}
        self.assertEqual(cw.check_supply_chain(WORKFLOWS, sources, DEPENDABOT, GOVERNANCE), [])
        self.assertFinds(cw.check_supply_chain({}, {}, DEPENDABOT, GOVERNANCE), "compatibility tests")
        bad_sources = {"extra.yml": "uses: owner/action@" + "0" * 40}
        self.assertFinds(cw.check_supply_chain({}, bad_sources, DEPENDABOT, GOVERNANCE), "version comment")
        config = copy.deepcopy(DEPENDABOT)
        config["updates"][0]["target-branch"] = "release/obsolete"
        self.assertFinds(cw.check_supply_chain({}, {}, config, GOVERNANCE), "target-branch")
        workflows: dict[str, Any]
        for command in ("pip install package", "python -m pip install package", "pip3 install package"):
            workflows = {"extra.yml": {"jobs": {"test": {"steps": [{"run": command}]}}}}
            self.assertFinds(cw.check_supply_chain(workflows, {}, DEPENDABOT, GOVERNANCE), "require-hashes")
        for action, key in (("setup-python", "python-version"), ("setup-node", "node-version")):
            workflows = {"extra.yml": {"jobs": {"test": {"steps": [
                {"uses": f"actions/{action}@" + "0" * 40, "with": {key: "latest"}}]}}}}
            self.assertFinds(cw.check_supply_chain(workflows, {}, DEPENDABOT, GOVERNANCE), "inconsistent")

    def test_dependabot(self) -> None:
        cases: list[tuple[Callable[[dict[str, Any]], None], str]] = [
            (lambda d: d["updates"].append(copy.deepcopy(d["updates"][0])), "2 blocks for 'github-actions'"),
            (lambda d: d["updates"].pop(), "0 blocks for 'pip'"),
            (lambda d: d["updates"][0].__setitem__("milestone", 3), "sets a milestone"),
            (lambda d: d["updates"][1].__setitem__("assignees", ["someone"]), "assignees"),
            (lambda d: d["updates"][0].__setitem__("labels", ["ci", "P2"]), "not ['P3']"),
            (lambda d: d["updates"][1].__setitem__("labels", ["ci", "P3", "P2"]), "not ['P3']"),
            (lambda d: d["updates"][0].pop("cooldown"), "github-actions: cooldown default-days is not 14"),
            (lambda d: d["updates"][1]["cooldown"].__setitem__("default-days", 7), "pip: cooldown default-days is not 14"),
        ]
        for change, fragment in cases:
            with self.subTest(fragment=fragment):
                config = copy.deepcopy(DEPENDABOT)
                change(config)
                self.assertTrue(any(fragment in f for f in cw.check_dependabot(config, BUG_FORM)),
                                cw.check_dependabot(config, BUG_FORM))


class TrafficAppTests(unittest.TestCase):
    def assertCredentialScope(self, workflow: dict[str, Any]) -> None:
        candidate = copy.deepcopy(workflow)
        traffic = candidate["jobs"]["traffic"]
        self.assertEqual(traffic["environment"], "analytics")
        all_steps = traffic["steps"]
        preflight = next(s for s in all_steps if s.get("name") == "Check the traffic App configuration")
        token = next(s for s in all_steps if s.get("id") == "app-token")
        fetch = next(s for s in all_steps if s.get("name") == "Fetch GitHub traffic API data")
        self.assertLess(all_steps.index(preflight), all_steps.index(token))
        self.assertLess(all_steps.index(token), all_steps.index(fetch))
        self.assertEqual(preflight.pop("env"), {
            "CLIENT_ID": "${{ vars.TRAFFIC_APP_CLIENT_ID }}",
            "HAS_KEY": "${{ secrets.TRAFFIC_APP_PRIVATE_KEY != '' }}",
        })
        self.assertEqual(token["uses"],
                         "actions/create-github-app-token@f418cff399f7aef4c2f0ad47e25ca7a6abbdd6fc")
        self.assertEqual(token.pop("with"), {
            "client-id": "${{ vars.TRAFFIC_APP_CLIENT_ID }}",
            "private-key": "${{ secrets.TRAFFIC_APP_PRIVATE_KEY }}",
            "permission-administration": "read",
        })
        self.assertEqual(fetch["env"].pop("TRAFFIC_TOKEN"), "${{ steps.app-token.outputs.token }}")
        # Inspect every remaining field, including workflow/job env and outputs.
        # Only the three exact bindings removed above may reference credentials.
        remaining = repr(candidate)
        for reference in ("secrets.", "secrets[", "steps.app-token.outputs", "steps['app-token']",
                          'steps["app-token"]', "toJSON(secrets)", "toJSON(steps)"):
            self.assertNotIn(reference, remaining)
        for step in all_steps:
            if step is not fetch:
                self.assertNotIn("TRAFFIC_TOKEN", repr(step))
        self.assertNotIn("GITHUB_ENV", fetch["run"])
        self.assertNotIn("GITHUB_OUTPUT", fetch["run"])

    def test_traffic_app_credentials_stay_in_their_steps(self) -> None:
        self.assertCredentialScope(WORKFLOWS["daily-traffic.yml"])

    def test_traffic_credential_leaks_are_rejected(self) -> None:
        mutations: list[Callable[[dict[str, Any]], None]] = [
            lambda w: w.__setitem__("env", {"KEY": "${{ secrets.TRAFFIC_APP_PRIVATE_KEY }}"}),
            lambda w: w["jobs"]["traffic"].__setitem__(
                "env", {"TOKEN": "${{ steps.app-token.outputs.token }}"}),
            lambda w: w["jobs"]["traffic"]["steps"].append(
                {"run": "echo unsafe", "env": {"KEY": "${{ secrets.TRAFFIC_APP_PRIVATE_KEY }}"}}),
            lambda w: w["jobs"]["traffic"]["steps"].append(
                {"run": "echo unsafe", "env": {"TOKEN": "${{ steps.app-token.outputs.token }}"}}),
        ]
        for index, change in enumerate(mutations):
            with self.subTest(index=index):
                workflow = copy.deepcopy(WORKFLOWS["daily-traffic.yml"])
                change(workflow)
                with self.assertRaises(AssertionError):
                    self.assertCredentialScope(workflow)

    def test_traffic_configuration_preflight(self) -> None:
        traffic_steps = WORKFLOWS["daily-traffic.yml"]["jobs"]["traffic"]["steps"]
        preflight = next(s for s in traffic_steps if s.get("name") == "Check the traffic App configuration")
        for client, has_key, expected in (("", "false", 1), ("", "true", 1),
                                          ("test-client", "false", 1), ("test-client", "true", 0)):
            with self.subTest(client=client, has_key=has_key):
                result = subprocess.run(["bash", "-c", preflight["run"]],
                                        env={**os.environ, "CLIENT_ID": client, "HAS_KEY": has_key},
                                        capture_output=True, text=True, check=False)
                self.assertEqual(result.returncode, expected)
                if expected:
                    self.assertIn("analytics environment", result.stdout)
                    self.assertIn("::error::", result.stdout)


def http_error(code: int, body: str, headers: dict[str, str] | None = None) -> HTTPError:
    """An HTTP error as urlopen raises it, with a JSON body and the given headers."""
    message = Message()
    for name, value in (headers or {}).items():
        message[name] = value
    return HTTPError("https://api.github.com/repos/owner/repo/issues/6", code, "refused", message,
                     io.BytesIO(json.dumps({"message": body}).encode()))


class FakeApi:
    """A GitHub API stand-in for the milestone script: pull requests and issues by number."""

    def __init__(self, items: dict[int, dict[str, Any]],
                 refuse: tuple[int, str, dict[str, str]] | None = None) -> None:
        self.items = items
        self.calls: list[tuple[str, str]] = []
        # Every PATCH is refused with this (status, message, headers).
        self.refuse = refuse

    def __call__(self, method: str, path: str, data: Any = None) -> Any:
        self.calls.append((method, path))
        number = re.search(r"/issues/(\d+)$", path)
        if number:
            item = self.items[int(number.group(1))]
            if method == "PATCH":
                if self.refuse:
                    raise http_error(*self.refuse)
                item["milestone"] = data["milestone"]
            return dict(item)
        # Read the page from page=, not from per_page=, which matches first.
        page = int(re.search(r"[?&]page=(\d+)", path).group(1))  # type: ignore[union-attr]
        pulls = [dict(item, number=n) for n, item in sorted(self.items.items()) if "pull_request" in item]
        return pulls[(page - 1) * 100:page * 100]


class MilestoneScriptTests(unittest.TestCase):
    def setUp(self) -> None:
        namespace: dict[str, Any] = {"__name__": "pr_milestones"}
        exec(compile(cw.milestone_script(WORKFLOWS["pr-milestones.yml"]), "pr-milestones", "exec"),
             namespace)
        script: Callable[[Any, str, dict[str, Any]], list[tuple[int, str]]] = namespace["reconcile"]
        self.run_all: Callable[[Any, str, dict[str, Any], Callable[[str], None]], None] = namespace["run"]

        def quiet(request: Any, repository: str, event: dict[str, Any]) -> list[tuple[int, str]]:
            with contextlib.redirect_stdout(io.StringIO()):
                return script(request, repository, event)
        self.reconcile = quiet

    def test_pull_request_event_clears_its_milestone(self) -> None:
        api = FakeApi({7: {"pull_request": {}, "milestone": {"title": "v1.1.0"}}})
        self.reconcile(api, "owner/repo", {"pull_request": {}, "number": 7})
        self.assertIsNone(api.items[7]["milestone"])
        # The pull request is read again after the write, for what GitHub keeps.
        self.assertEqual(api.calls, [("GET", "/repos/owner/repo/issues/7"),
                                     ("PATCH", "/repos/owner/repo/issues/7"),
                                     ("GET", "/repos/owner/repo/issues/7")])

    def test_a_milestone_that_stays_after_the_write_is_an_error(self) -> None:
        class Sticky(FakeApi):
            def __call__(self, method: str, path: str, data: Any = None) -> Any:
                if method == "PATCH":  # The response says it is gone; the object keeps it.
                    self.calls.append((method, path))
                    return {"milestone": None}
                return super().__call__(method, path, data)

        api = Sticky({4: {"pull_request": {}, "milestone": {"title": "v1.3.0"}}})
        with self.assertRaisesRegex(ValueError, "PR #4 still has a milestone after the change"):
            self.reconcile(api, "owner/repo", {"pull_request": {}, "number": 4})

    def test_the_summary_lists_each_removal_and_treats_the_title_as_data(self) -> None:
        api = FakeApi({3: {"pull_request": {}, "milestone": {"title": "v1|2\n# x\\"}},
                       5: {"pull_request": {}, "milestone": {"title": "v1.3.0"}},
                       6: {"pull_request": {}, "milestone": None}})
        written: list[str] = []
        with contextlib.redirect_stdout(io.StringIO()):
            self.run_all(api, "owner/repo", {}, written.append)
        text = "".join(written)
        self.assertIn("## Keep milestones issue-only", text)
        self.assertIn("Scope: every pull request.", text)
        self.assertIn("| #3 | v1\\|2 # x\\\\ |", text)  # pipe escaped, line break and backslash neutralised
        self.assertIn("| #5 | v1.3.0 |", text)
        self.assertNotIn("#6", text)
        quiet_api = FakeApi({8: {"pull_request": {}, "milestone": None}})
        written.clear()
        with contextlib.redirect_stdout(io.StringIO()):
            self.run_all(quiet_api, "owner/repo", {"pull_request": {}, "number": 8}, written.append)
        self.assertIn("Scope: pull request #8.", "".join(written))
        self.assertIn("nothing was removed", "".join(written))

    def test_scan_clears_every_page(self) -> None:
        items: dict[int, dict[str, Any]] = {n: {"pull_request": {}, "milestone": None} for n in range(1, 151)}
        for n in (3, 120, 150):
            items[n]["milestone"] = {"title": "v1.1.0"}
        api = FakeApi(items)
        self.reconcile(api, "owner/repo", {})
        self.assertTrue(all(item["milestone"] is None for item in items.values()))
        pages = [path for method, path in api.calls if "/pulls?" in path]
        self.assertEqual(len(pages), 2)
        self.assertEqual(sum(1 for method, _ in api.calls if method == "PATCH"), 3)

    def test_an_issue_is_never_changed(self) -> None:
        api = FakeApi({9: {"milestone": {"title": "v1.1.0"}}})
        with self.assertRaisesRegex(ValueError, "Refusing to change an issue"):
            self.reconcile(api, "owner/repo", {"pull_request": {}, "number": 9})
        self.assertEqual(api.items[9]["milestone"], {"title": "v1.1.0"})
        self.assertNotIn("PATCH", [method for method, _ in api.calls])


    def run_job(self, api: Any, event: dict[str, Any]) -> tuple[str, str]:
        """Run the job's logic; return the job summary and what it printed."""
        published: list[str] = []
        with contextlib.redirect_stdout(io.StringIO()) as out:
            self.run_all(api, "owner/repo", event, published.append)
        return "".join(published), out.getvalue()

    def test_an_http_error_is_annotated_with_its_kind(self) -> None:
        cases: list[tuple[tuple[int, str, dict[str, str]], str]] = [
            ((403, "API rate limit exceeded for installation", {}), "rate limit"),
            ((403, "Forbidden", {"X-RateLimit-Remaining": "0"}), "rate limit"),
            ((429, "Too many requests", {}), "rate limit"),
            ((401, "Bad credentials", {}), "authorization failure"),
            ((403, "Resource not accessible by integration", {}), "authorization failure"),
            ((500, "Server Error", {}), "request failure"),
        ]
        for refuse, kind in cases:
            with self.subTest(refuse=refuse):
                api = FakeApi({6: {"pull_request": {}, "milestone": {"title": "v1"}}}, refuse)
                out = io.StringIO()
                with contextlib.redirect_stdout(out), self.assertRaises(HTTPError):
                    self.run_all(api, "owner/repo", {}, lambda text: None)
                self.assertIn(f"::error title=Milestone change failed ({kind})::HTTP {refuse[0]} for ", out.getvalue())

    def test_no_refusal_is_accepted_on_a_scan(self) -> None:
        # The variant has no pull request event: a read-only token fails a scheduled or a manual scan.
        events: list[dict[str, Any]] = [{"schedule": "17 3 * * *"}, {"inputs": {}}]
        for event in events:
            with self.subTest(event=event):
                api = FakeApi({6: {"pull_request": {}, "milestone": {"title": "v1"}}},
                              (403, "Resource not accessible by integration", {}))
                with self.assertRaises(HTTPError):
                    self.run_job(api, event)

    def test_the_failure_annotation_is_one_line(self) -> None:
        api = FakeApi({6: {"pull_request": {}, "milestone": {"title": "v1"}}},
                      (500, "first\n::set-output name=x::y" + "z" * 400, {}))
        out = io.StringIO()
        with contextlib.redirect_stdout(out), self.assertRaises(HTTPError):
            self.run_all(api, "owner/repo", {}, lambda text: None)
        lines = out.getvalue().splitlines()
        self.assertEqual(len(lines), 1, lines)
        self.assertTrue(lines[0].startswith("::error "), lines)
        self.assertLess(len(lines[0]), 450, "the answer is bounded to 300 characters")

    def test_an_error_body_that_cannot_be_read_still_fails_with_the_status(self) -> None:
        api = FakeApi({6: {"pull_request": {}, "milestone": {"title": "v1"}}})

        def broken(method: str, path: str, data: Any = None) -> Any:
            if method == "PATCH":
                raise HTTPError(path, 403, "refused", Message(), None)
            return api(method, path, data)
        out = io.StringIO()
        with contextlib.redirect_stdout(out), self.assertRaises(HTTPError):
            self.run_all(broken, "owner/repo", {}, lambda text: None)
        self.assertIn("HTTP 403", out.getvalue())

    def test_a_scan_covers_closed_and_merged_pull_requests_and_is_idempotent(self) -> None:
        api = FakeApi({1: {"pull_request": {}, "state": "open", "milestone": {"title": "v1"}},
                       2: {"pull_request": {}, "state": "closed", "milestone": {"title": "v1"}},
                       3: {"pull_request": {}, "state": "closed", "merged_at": "2026-01-01T00:00:00Z",
                           "milestone": {"title": "v2"}},
                       4: {"pull_request": {}, "state": "open", "milestone": None}})
        text, log = self.run_job(api, {"schedule": "17 3 * * *"})
        patches = [path for method, path in api.calls if method == "PATCH"]
        self.assertEqual(len(patches), 3)
        self.assertIn("| #3 | v2 |", text)
        self.assertTrue(any("state=all" in path for _, path in api.calls))
        self.assertIn("Removed 3 pull request milestone(s); scope: every pull request", log)
        again, log = self.run_job(api, {"schedule": "17 3 * * *"})
        self.assertEqual(len([1 for method, _ in api.calls if method == "PATCH"]), 3, "a second scan changes nothing")
        self.assertIn("nothing was removed", again)
        self.assertIn("Removed 0 pull request milestone(s)", log)

    def test_a_scan_that_never_ends_fails(self) -> None:
        def endless(method: str, path: str, data: Any = None) -> Any:
            return [{"number": 1, "milestone": None}] * 100
        with self.assertRaisesRegex(ValueError, "exceeded 100 pages"):
            self.reconcile(endless, "owner/repo", {"schedule": "x"})

    def test_a_malformed_collection_fails(self) -> None:
        with self.assertRaisesRegex(ValueError, "Malformed"):
            self.reconcile(lambda method, path, data=None: {}, "owner/repo", {"schedule": "x"})


class FakeRuns:
    """The two reads of the watch job: the workflow, then its scheduled runs."""

    def __init__(self, runs: list[dict[str, Any]], **workflow: Any) -> None:
        self.workflow = dict({"state": "active", "created_at": "2026-01-01T00:00:00Z"}, **workflow)
        self.runs = runs
        self.requests: list[tuple[str, str]] = []

    def __call__(self, method: str, path: str) -> Any:
        self.requests.append((method, path))
        if "/runs?" in path:
            return {"workflow_runs": self.runs}
        return self.workflow


def scheduled_run(created_at: str, conclusion: str | None = "success", status: str = "completed",
                  number: int = 1) -> dict[str, Any]:
    return {"created_at": created_at, "status": status, "conclusion": conclusion,
            "html_url": f"https://github.com/owner/repo/actions/runs/{number}"}


class MilestoneWatchTests(unittest.TestCase):
    """The watch script of pr-milestones.yml, which labels-drift.yml runs too."""

    NOW = datetime(2026, 12, 18, 12, 0, tzinfo=timezone.utc)

    def namespace(self) -> dict[str, Any]:
        namespace: dict[str, Any] = {"__name__": "watch"}
        exec(compile(cw.inline_script(WORKFLOWS["pr-milestones.yml"], "watch"), "watch", "exec"), namespace)
        return namespace

    def check(self, runs: list[dict[str, Any]], **workflow: Any) -> tuple[tuple[list[str], list[str]], FakeRuns]:
        api = FakeRuns(runs, **workflow)
        return self.namespace()["check"](api, "owner/repo", "pr-milestones.yml", self.NOW), api

    def test_both_workflows_run_the_same_script(self) -> None:
        self.assertEqual(cw.inline_script(WORKFLOWS["pr-milestones.yml"], "watch"),
                         cw.inline_script(WORKFLOWS["labels-drift.yml"], "milestone-scan"))

    def test_a_recent_successful_run_passes(self) -> None:
        (problems, facts), api = self.check([scheduled_run("2026-12-18T03:20:00Z")])
        self.assertEqual(problems, [])
        self.assertIn("2026-12-18T03:20:00Z", facts[0])
        self.assertEqual(api.requests[1][1],
                         "/repos/owner/repo/actions/workflows/pr-milestones.yml/runs?event=schedule&per_page=20")

    def test_late_runs_and_one_dropped_run_still_pass(self) -> None:
        # The previous day's run late by hours; two runs 40 hours apart; one dropped run.
        for created in ("2026-12-17T05:30:00Z", "2026-12-16T20:00:00Z", "2026-12-16T03:20:00Z"):
            with self.subTest(created=created):
                (problems, _), _ = self.check([scheduled_run(created)])
                self.assertEqual(problems, [])

    def test_three_missing_days_fail(self) -> None:
        (problems, _), _ = self.check([scheduled_run("2026-12-14T03:20:00Z", number=7)])
        self.assertEqual(len(problems), 1)
        self.assertIn("more than 72 hours ago", problems[0])
        self.assertIn("actions/runs/7", problems[0])

    def test_no_scheduled_run_fails_only_in_an_old_workflow(self) -> None:
        (problems, _), _ = self.check([])
        self.assertEqual(len(problems), 1)
        self.assertIn("No scheduled run exists", problems[0])
        (problems, facts), _ = self.check([], created_at="2026-12-18T01:00:00Z")
        self.assertEqual(problems, [])
        self.assertIn("No scheduled run yet", facts[0])

    def test_an_unsuccessful_run_fails_with_its_conclusion(self) -> None:
        for conclusion in ("failure", "cancelled", "timed_out"):
            with self.subTest(conclusion=conclusion):
                (problems, _), _ = self.check([scheduled_run("2026-12-18T03:20:00Z", conclusion, number=9)])
                self.assertEqual(len(problems), 1)
                self.assertIn(f"ended {conclusion}", problems[0])
                self.assertIn("actions/runs/9", problems[0])

    def test_a_stale_and_unsuccessful_run_reports_both(self) -> None:
        (problems, _), _ = self.check([scheduled_run("2026-12-10T03:20:00Z", "failure")])
        self.assertEqual(len(problems), 2)

    def test_a_run_in_progress_is_judged_by_the_last_finished_one(self) -> None:
        runs = [scheduled_run("2026-12-18T03:20:00Z", None, "in_progress", 2),
                scheduled_run("2026-12-17T03:20:00Z", "success", "completed", 1)]
        (problems, _), _ = self.check(runs)
        self.assertEqual(problems, [])
        runs[1] = scheduled_run("2026-12-17T03:20:00Z", "failure", "completed", 1)
        (problems, _), _ = self.check(runs)
        self.assertEqual(len(problems), 1)

    def test_the_newest_run_counts_whatever_the_order_of_the_list(self) -> None:
        runs = [scheduled_run("2026-12-10T03:20:00Z", "failure", number=1),
                scheduled_run("2026-12-18T03:20:00Z", "success", number=2)]
        (problems, _), _ = self.check(runs)
        self.assertEqual(problems, [])

    def test_a_disabled_workflow_fails(self) -> None:
        for state in ("disabled_inactivity", "disabled_manually"):
            with self.subTest(state=state):
                (problems, _), api = self.check([scheduled_run("2026-12-18T03:20:00Z")], state=state)
                self.assertEqual(len(problems), 1)
                self.assertIn(state, problems[0])
                self.assertEqual(len(api.requests), 1, "no run is read for a disabled workflow")

    def test_main_reads_the_named_workflow_and_exits_nonzero_on_a_problem(self) -> None:
        namespace = self.namespace()
        calls: list[str] = []

        def urlopen(request: Any, timeout: float) -> io.BytesIO:
            calls.append(request.full_url)
            if "/runs?" in request.full_url:
                return io.BytesIO(json.dumps({"workflow_runs": []}).encode())
            return io.BytesIO(json.dumps({"state": "active", "created_at": "2020-01-01T00:00:00Z"}).encode())
        namespace["urlopen"] = urlopen
        with tempfile.TemporaryDirectory() as directory:
            summary = Path(directory) / "summary.md"
            env = {"GITHUB_REPOSITORY": "owner/repo", "GH_TOKEN": "token", "GITHUB_API_URL": "https://api.example",
                   "GITHUB_STEP_SUMMARY": str(summary), "WATCHED_WORKFLOW": "pr-milestones.yml",
                   # The calling workflow is not the one checked: labels-drift.yml runs this script too.
                   "GITHUB_WORKFLOW_REF": "owner/repo/.github/workflows/labels-drift.yml@refs/heads/main"}
            out = io.StringIO()
            with unittest.mock.patch.dict(os.environ, env), contextlib.redirect_stdout(out):
                with self.assertRaises(SystemExit) as raised:
                    namespace["main"]()
            text = summary.read_text(encoding="utf-8")
        self.assertEqual(raised.exception.code, 1)
        self.assertEqual(calls[0], "https://api.example/repos/owner/repo/actions/workflows/pr-milestones.yml")
        self.assertIn("::error title=Scheduled scan is not healthy::", out.getvalue())
        self.assertIn("No scheduled run exists", text)


if __name__ == "__main__":
    unittest.main()
