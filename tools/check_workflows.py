#!/usr/bin/env python3
"""Check the invariants of the GitHub workflows and the Dependabot configuration.

The files are read with a real YAML parser (PyYAML, hash-locked in
tools/requirements-quality-ci.txt). Each check returns a list of findings;
an empty list means the repository meets it. test_check_workflows.py runs
every check against the repository and against deliberate violations.
"""

from __future__ import annotations

import re
import sys
from collections.abc import Callable, Mapping
from pathlib import Path
from typing import Any

import yaml  # type: ignore[import-untyped]

ROOT = Path(__file__).resolve().parents[1]
WORKFLOWS = ROOT / ".github" / "workflows"

PINNED = re.compile(r"^[A-Za-z0-9_.-]+/[A-Za-z0-9_./-]+@[0-9a-f]{40}$")
DEFAULT_BRANCH_GUARD = "github.ref == format('refs/heads/{0}', github.event.repository.default_branch)"
# The only write permissions a job may hold: (workflow file, job id) -> scopes.
WRITE_ALLOWED: dict[tuple[str, str], set[str]] = {
    ("labels-sync.yml", "reconcile"): {"issues"},
    ("external-links.yml", "audit"): {"issues"},
    ("daily-traffic.yml", "traffic"): {"contents"},
    ("daily-traffic.yml", "alert"): {"issues"},
    ("pr-milestones.yml", "reconcile"): {"pull-requests"},
    ("release-signing.yml", "sign"): {"contents", "id-token"},
    ("excel-quick.yml", "quick"): {"pull-requests"},
    ("codeql.yml", "analyze"): {"security-events"},
    ("scorecard.yml", "analysis"): {"id-token"},
}
INTEGRITY_FILE = "static-checks.yml"
INTEGRITY_JOB = "repository-integrity"
INTEGRITY_NAME = "Repository integrity"
INTEGRITY_BRANCHES = ["main", "release/**"]
# A new commit on a pull request cancels the run it replaces; a push or a manual run has a group of its
# own, so it is never cancelled by another run, nor queues behind one.
INTEGRITY_CONCURRENCY = {
    "group": "static-checks-${{ github.event_name == 'pull_request' && "
             "format('pr-{0}', github.event.pull_request.number) || format('run-{0}', github.run_id) }}",
    "cancel-in-progress": "${{ github.event_name == 'pull_request' }}",
}
MILESTONE_FILE = "pr-milestones.yml"
MILESTONE_CONCURRENCY = {
    "group": "pr-milestones",
    "cancel-in-progress": False,
}
MILESTONE_EVENTS: dict[str, Any] = {
    "push": {"branches": ["main"], "paths": [".github/workflows/pr-milestones.yml"]},
    "schedule": [{"cron": "17 3 * * *"}],
    "workflow_dispatch": None,
}
LABEL_SYNC_GUARD = "github.event_name != 'pull_request' && " + DEFAULT_BRANCH_GUARD
# No pull_request_target: GitHub refuses it on public repositories by default (#967).
MILESTONE_GUARD = "github.event_name == 'schedule' || " + DEFAULT_BRANCH_GUARD
# The schedule-only milestone workflow (#1033): its scheduled scan is watched by a job of
# the workflow and by a daily job of labels-drift.yml, both with the same inline script and a read token.
MILESTONE_JOBS = ["reconcile", "watch"]
MILESTONE_WATCH_GUARD = "github.event_name != 'schedule' && " + DEFAULT_BRANCH_GUARD
MILESTONE_SCAN_FILE = "labels-drift.yml"
MILESTONE_SCAN_JOB = "milestone-scan"
MILESTONE_SCAN_GUARD = "github.event_name != 'pull_request'"
MILESTONE_VARIANT = "schedule-only, with no pull request event"
# The one job that may run on a self-hosted runner, and what keeps it safe (#713): the runner machine
# runs the code of the branch, so only a branch of this repository, or a run started by hand, may start it.
SELF_HOSTED_FILE = "excel-quick.yml"
SELF_HOSTED_JOB = "quick"
SELF_HOSTED_EVENTS = {"pull_request", "workflow_dispatch"}
SELF_HOSTED_GUARD = ("github.event_name == 'workflow_dispatch' || "
                     "github.event.pull_request.head.repo.full_name == github.repository")
SELF_HOSTED_PERMISSIONS = {"contents": "read", "pull-requests": "write"}
SELF_HOSTED_MAX_MINUTES = 220
CLOSE_EXCEL = "tools\\Close-SACCR-Excel.ps1"
RELEASE_LOCK = "ExcelRunnerLock.ps1\" -Release"
ACQUIRE_LOCK = "ExcelRunnerLock.ps1\" -Acquire"
CLOSE_EXCEL_IF = "always() && steps.lock.outcome == 'success'"
# Code scanning (advanced setup): the languages, the suite and the two analysis jobs.
CODEQL_FILE = "codeql.yml"
CODEQL_LANGUAGES = ["actions", "javascript-typescript", "python"]
CODEQL_SUITE = "security-extended"
CODEQL_PUSH_JOB = "analyze"
CODEQL_PR_JOB = "analyze-pr"
# OpenSSF Scorecard (#1096): the Scorecard service refuses a published result when the workflow or the
# job has anything outside these limits, so a violation would stop the public score, not only this check.
SCORECARD_FILE = "scorecard.yml"
SCORECARD_JOB = "analysis"
SCORECARD_ACTION = "ossf/scorecard-action"
SCORECARD_EVENTS = {"push", "schedule", "workflow_dispatch"}
SCORECARD_PERMISSIONS = {"contents": "read", "id-token": "write"}
SCORECARD_ACTIONS = {"actions/checkout", "actions/upload-artifact", SCORECARD_ACTION}
# The keys that the Scorecard service refuses at the top level of the workflow and in its job.
SCORECARD_REFUSED_TOP = ("env", "defaults")
SCORECARD_REFUSED_JOB = ("env", "defaults", "container", "services")
SETTINGS_FILE = "settings-drift.yml"
SETTINGS_JOB = "detect"
SETTINGS_EVENTS = {"schedule", "workflow_dispatch"}
SETTINGS_READ = {"contents": "read"}
# Every ecosystem whose versions the repository pins.
PINNED_ECOSYSTEMS = ("github-actions", "pip")
PRIORITIES = ("P1", "P2", "P3")
# A version update waits this many days after its release (Dependabot cooldown); security updates do not.
COOLDOWN_DAYS = 14

Docs = dict[str, Any]


def load_yaml(path: Path) -> Any:
    return yaml.safe_load(path.read_text(encoding="utf-8"))


def load_workflows(folder: Path = WORKFLOWS) -> Docs:
    # GitHub Actions runs both extensions.
    paths = sorted([*folder.glob("*.yml"), *folder.glob("*.yaml")])
    return {path.name: load_yaml(path) for path in paths}


def events(workflow: Mapping[Any, Any]) -> Any:
    # PyYAML reads the bare key `on` as the boolean True.
    return workflow.get("on", workflow.get(True))


def jobs(workflow: Mapping[str, Any]) -> dict[str, Any]:
    found = workflow.get("jobs")
    return found if isinstance(found, dict) else {}


def steps(job: Mapping[str, Any]) -> list[Any]:
    found = job.get("steps")
    return found if isinstance(found, list) else []


def check_pins(workflows: Docs) -> list[str]:
    """Every `uses:` is pinned to a 40-character SHA; every checkout persists no credentials."""
    findings = []
    for name, workflow in workflows.items():
        for job_id, job in jobs(workflow).items():
            uses = [job.get("uses")] + [step.get("uses") for step in steps(job)]
            for target in (u for u in uses if u is not None):
                if not PINNED.match(str(target)):
                    findings.append(f"{name}/{job_id}: '{target}' is not pinned to a 40-character SHA")
            for step in steps(job):
                if str(step.get("uses", "")).startswith("actions/checkout@"):
                    if (step.get("with") or {}).get("persist-credentials") is not False:
                        findings.append(f"{name}/{job_id}: actions/checkout without persist-credentials: false")
    return findings


def check_limits(workflows: Docs) -> list[str]:
    """Every workflow declares permissions and every job a timeout."""
    findings = []
    for name, workflow in workflows.items():
        if "permissions" not in workflow:
            findings.append(f"{name}: no top-level permissions")
        for job_id, job in jobs(workflow).items():
            if "timeout-minutes" not in job:
                findings.append(f"{name}/{job_id}: no timeout-minutes")
    return findings


def write_scopes(permissions: Any) -> set[str]:
    if permissions in ("write-all",):
        return {"*"}
    if isinstance(permissions, Mapping):
        return {str(scope) for scope, level in permissions.items() if level == "write"}
    return set()


def check_write_permissions(workflows: Docs) -> list[str]:
    """No write permission outside WRITE_ALLOWED; none at workflow level."""
    findings = []
    for name, workflow in workflows.items():
        top = write_scopes(workflow.get("permissions"))
        if top:
            findings.append(f"{name}: workflow-level write permission {sorted(top)}")
        for job_id, job in jobs(workflow).items():
            extra = write_scopes(job.get("permissions")) - WRITE_ALLOWED.get((name, job_id), set())
            if extra:
                findings.append(f"{name}/{job_id}: write permission {sorted(extra)} is not allowed")
    return findings


def check_integrity_job(workflows: Docs, governance: str) -> list[str]:
    """The required Repository integrity job always runs, on the documented branches."""
    workflow = workflows.get(INTEGRITY_FILE)
    if not isinstance(workflow, dict):
        return [f"{INTEGRITY_FILE} is missing"]
    findings = []
    job = jobs(workflow).get(INTEGRITY_JOB)
    if not isinstance(job, dict):
        return [f"{INTEGRITY_FILE}: job '{INTEGRITY_JOB}' is missing"]
    if job.get("name") != INTEGRITY_NAME:
        findings.append(f"{INTEGRITY_FILE}/{INTEGRITY_JOB}: name is not '{INTEGRITY_NAME}'")
    for key in ("if", "strategy"):
        if key in job:
            findings.append(f"{INTEGRITY_FILE}/{INTEGRITY_JOB}: has '{key}', so the required check can be skipped")
    on = events(workflow) or {}
    # A pull request is checked whatever its base (a stacked branch included); a push, where it lands.
    if on.get("pull_request"):
        findings.append(f"{INTEGRITY_FILE}: pull_request has a filter, so a pull request on another base is not checked")
    if "pull_request" not in on:
        findings.append(f"{INTEGRITY_FILE}: pull_request is missing")
    if ((on.get("push") or {}).get("branches")) != INTEGRITY_BRANCHES:
        findings.append(f"{INTEGRITY_FILE}: push branches are not {INTEGRITY_BRANCHES}")
    if (on.get("push") or {}).keys() - {"branches"}:
        findings.append(f"{INTEGRITY_FILE}: push has a filter besides branches")
    if workflow.get("concurrency") != INTEGRITY_CONCURRENCY:
        findings.append(f"{INTEGRITY_FILE}: concurrency must cancel only a superseded run of the same pull request")
    if f"**{INTEGRITY_NAME}** required" not in governance:
        findings.append(f"docs/GOVERNANCE.md does not name '{INTEGRITY_NAME}' as the required check")
    return findings


def check_label_sync(workflows: Docs) -> list[str]:
    """Live labels are reconciled from the default branch only."""
    job = jobs(workflows.get("labels-sync.yml") or {}).get("reconcile")
    if not isinstance(job, dict):
        return ["labels-sync.yml: job 'reconcile' is missing"]
    condition = " ".join(str(job.get("if", "")).split())
    if condition != LABEL_SYNC_GUARD:
        return ["labels-sync.yml/reconcile: condition does not limit it to the default branch"]
    return []


def inline_script(workflow: Mapping[str, Any], job_id: str = "reconcile") -> str:
    """The inline Python of a job's first step, between <<'PY' and PY."""
    run = str(steps(jobs(workflow)[job_id])[0].get("run", ""))
    match = re.search(r"<<'PY'\n(.*)\nPY\s*$", run, re.S)
    if not match:
        raise ValueError(f"{job_id}: no inline Python block")
    return match.group(1)


def milestone_script(workflow: Mapping[str, Any]) -> str:
    """The inline Python of the milestone workflow's reconcile job."""
    return inline_script(workflow, "reconcile")


def check_inline_job(label: str, job: Any, permissions: dict[str, str], guard: str,
                     env: dict[str, str]) -> list[str]:
    """A job of one inline run step, with exact permissions, condition and step variables."""
    if not isinstance(job, dict):
        return [f"{label}: job is missing"]
    findings = []
    if job.get("permissions") != permissions:
        shown = ", ".join(f"{scope}: {level}" for scope, level in permissions.items())
        findings.append(f"{label}: permissions must be {shown} only")
    if " ".join(str(job.get("if", "")).split()) != guard:
        findings.append(f"{label}: condition changed")
    job_steps = steps(job)
    if len(job_steps) != 1 or "uses" in job_steps[0] or "run" not in job_steps[0]:
        return findings + [f"{label}: not exactly one inline run step"]
    if "${{" in str(job_steps[0]["run"]):
        findings.append(f"{label}: the inline script contains '${{{{'")
    step_env = job_steps[0].get("env") or {}
    for key, value in env.items():
        if step_env.get(key) != value:
            findings.append(f"{label}: step variable {key} is not {value}")
    return findings


def check_milestones(workflows: Docs, governance: str) -> list[str]:
    """The milestone workflow keeps its events, permissions and inline steps; its scan is watched."""
    workflow = workflows.get(MILESTONE_FILE)
    if not isinstance(workflow, dict):
        return [f"{MILESTONE_FILE} is missing"]
    findings = []
    # Adding a pull request trigger leaves the documented variant (docs/GOVERNANCE.md).
    if events(workflow) != MILESTONE_EVENTS:
        findings.append(f"{MILESTONE_FILE}: events changed")
    if workflow.get("permissions") != {}:
        findings.append(f"{MILESTONE_FILE}: top-level permissions are not {{}}")
    if workflow.get("concurrency") != MILESTONE_CONCURRENCY:
        findings.append(f"{MILESTONE_FILE}: concurrency must be one group that never cancels a scan")
    if list(jobs(workflow)) != MILESTONE_JOBS:
        return findings + [f"{MILESTONE_FILE}: jobs are not exactly {MILESTONE_JOBS}"]
    findings += check_inline_job(f"{MILESTONE_FILE}/reconcile", jobs(workflow)["reconcile"],
                                 {"issues": "read", "pull-requests": "write"}, MILESTONE_GUARD, {})
    watched = {"WATCHED_WORKFLOW": MILESTONE_FILE}
    findings += check_inline_job(f"{MILESTONE_FILE}/watch", jobs(workflow)["watch"],
                                 {"actions": "read"}, MILESTONE_WATCH_GUARD, watched)
    scan = jobs(workflows.get(MILESTONE_SCAN_FILE) or {}).get(MILESTONE_SCAN_JOB)
    label = f"{MILESTONE_SCAN_FILE}/{MILESTONE_SCAN_JOB}"
    findings += check_inline_job(label, scan, {"actions": "read"}, MILESTONE_SCAN_GUARD, watched)
    if isinstance(scan, dict) and steps(scan) and steps(jobs(workflow)["watch"]):
        try:
            if inline_script(workflow, "watch") != inline_script(workflows[MILESTONE_SCAN_FILE], MILESTONE_SCAN_JOB):
                findings.append(f"{label}: the script differs from {MILESTONE_FILE}/watch")
        except ValueError as error:
            findings.append(f"{MILESTONE_FILE}: {error}")
    if MILESTONE_VARIANT not in " ".join(governance.split()):
        findings.append(f"docs/GOVERNANCE.md does not record that {MILESTONE_FILE} is {MILESTONE_VARIANT}")
    return findings


def check_no_pull_request_target(workflows: Docs) -> list[str]:
    """No workflow is triggered by pull_request_target (#967)."""
    findings = []
    for name, workflow in workflows.items():
        on = events(workflow)
        # A trigger is a mapping key, a list item or a single string.
        triggers = [on] if isinstance(on, str) else list(on or [])
        if "pull_request_target" in triggers:
            findings.append(f"{name}: triggered by pull_request_target")
    return findings


def check_codeql(workflows: Docs) -> list[str]:
    """CodeQL scans the three languages with security-extended; only pushes upload, pull requests do not."""
    workflow = workflows.get(CODEQL_FILE)
    if not isinstance(workflow, dict):
        return [f"{CODEQL_FILE} is missing"]
    findings = []
    on = events(workflow) or {}
    if (on.get("push") or {}).get("branches") != ["main"]:
        findings.append(f"{CODEQL_FILE}: push branches are not ['main']")
    if (on.get("pull_request") or {}).get("branches") != INTEGRITY_BRANCHES:
        findings.append(f"{CODEQL_FILE}: pull_request branches are not {INTEGRITY_BRANCHES}")
    for job_id, uploads in ((CODEQL_PUSH_JOB, True), (CODEQL_PR_JOB, False)):
        job = jobs(workflow).get(job_id)
        if not isinstance(job, dict):
            findings.append(f"{CODEQL_FILE}: job '{job_id}' is missing")
            continue
        if ((job.get("strategy") or {}).get("matrix") or {}).get("language") != CODEQL_LANGUAGES:
            findings.append(f"{CODEQL_FILE}/{job_id}: languages are not {CODEQL_LANGUAGES}")
        condition = str(job.get("if", ""))
        expected = "github.event_name != 'pull_request'" if uploads else "github.event_name == 'pull_request'"
        if expected not in condition:
            findings.append(f"{CODEQL_FILE}/{job_id}: condition lacks {expected!r}")
        init = [step for step in steps(job) if str(step.get("uses", "")).startswith("github/codeql-action/init@")]
        if len(init) != 1 or (init[0].get("with") or {}).get("queries") != CODEQL_SUITE:
            findings.append(f"{CODEQL_FILE}/{job_id}: needs one init step with queries: {CODEQL_SUITE}")
        analyze = [step for step in steps(job)
                   if str(step.get("uses", "")).startswith("github/codeql-action/analyze@")]
        if not uploads and (len(analyze) != 1 or (analyze[0].get("with") or {}).get("upload") != "never"):
            findings.append(f"{CODEQL_FILE}/{job_id}: a pull request analysis must not upload")
        if not uploads and write_scopes(job.get("permissions")):
            findings.append(f"{CODEQL_FILE}/{job_id}: a pull request analysis holds a write permission")
    return findings


def check_settings_drift(workflows: Docs) -> list[str]:
    """The settings-drift check stays read-only, scheduled and on the default branch (#978)."""
    workflow = workflows.get(SETTINGS_FILE)
    if not isinstance(workflow, dict):
        return [f"{SETTINGS_FILE} is missing"]
    findings = []
    on = events(workflow)
    if set(on if isinstance(on, (dict, list)) else [on]) != SETTINGS_EVENTS:
        findings.append(f"{SETTINGS_FILE}: events are not {sorted(SETTINGS_EVENTS)}")
    if workflow.get("permissions") != SETTINGS_READ:
        findings.append(f"{SETTINGS_FILE}: top-level permissions are not {SETTINGS_READ}")
    job = jobs(workflow).get(SETTINGS_JOB)
    if not isinstance(job, dict):
        return findings + [f"{SETTINGS_FILE}: job '{SETTINGS_JOB}' is missing"]
    if job.get("permissions") != SETTINGS_READ:
        findings.append(f"{SETTINGS_FILE}/{SETTINGS_JOB}: permissions are not {SETTINGS_READ}")
    if job.get("if") != DEFAULT_BRANCH_GUARD:
        findings.append(f"{SETTINGS_FILE}/{SETTINGS_JOB}: not limited to the default branch")
    if not any("tools/check_settings.py" in str(step.get("run", "")) for step in steps(job)):
        findings.append(f"{SETTINGS_FILE}/{SETTINGS_JOB}: does not run tools/check_settings.py")
    return findings


def check_scorecard_job(job: Mapping[str, Any]) -> list[str]:
    """The Scorecard job: its condition, permissions and steps, within what the service accepts."""
    where = f"{SCORECARD_FILE}/{SCORECARD_JOB}"
    findings = []
    if job.get("if") != DEFAULT_BRANCH_GUARD:
        findings.append(f"{where}: not limited to the default branch")
    if job.get("permissions") != SCORECARD_PERMISSIONS:
        findings.append(f"{where}: permissions are not {SCORECARD_PERMISSIONS}")
    if not str(job.get("runs-on", "")).startswith("ubuntu-"):
        findings.append(f"{where}: not on a GitHub-hosted Ubuntu runner")
    for key in SCORECARD_REFUSED_JOB:
        if key in job:
            findings.append(f"{where}: has '{key}', which the Scorecard service refuses")
    for step in steps(job):
        action = str(step.get("uses", "")).split("@")[0]
        if action not in SCORECARD_ACTIONS:
            findings.append(f"{where}: step '{action or 'run'}' is not one of {sorted(SCORECARD_ACTIONS)}")
    scans = [step for step in steps(job) if str(step.get("uses", "")).startswith(f"{SCORECARD_ACTION}@")]
    inputs = (scans[0].get("with") or {}) if len(scans) == 1 else {}
    for key in ("publish_results", "fail_on_publish_error"):
        if inputs.get(key) is not True:
            findings.append(f"{where}: needs one {SCORECARD_ACTION} step with {key}: true")
    return findings


def check_scorecard(workflows: Docs) -> list[str]:
    """OpenSSF Scorecard publishes from the default branch only, within the limits of its service (#1096)."""
    workflow = workflows.get(SCORECARD_FILE)
    if not isinstance(workflow, dict):
        return [f"{SCORECARD_FILE} is missing"]
    findings = []
    on = events(workflow)
    if not isinstance(on, dict) or set(on) != SCORECARD_EVENTS:
        findings.append(f"{SCORECARD_FILE}: events are not {sorted(SCORECARD_EVENTS)}")
    elif on["push"] != {"branches": ["main"]}:
        findings.append(f"{SCORECARD_FILE}: push is not limited to main")
    if workflow.get("permissions") != {"contents": "read"}:
        findings.append(f"{SCORECARD_FILE}: top-level permissions are not contents: read")
    for key in SCORECARD_REFUSED_TOP:
        if key in workflow:
            findings.append(f"{SCORECARD_FILE}: has a top-level '{key}', which the Scorecard service refuses")
    job = jobs(workflow).get(SCORECARD_JOB)
    if not isinstance(job, dict):
        return findings + [f"{SCORECARD_FILE}: job '{SCORECARD_JOB}' is missing"]
    return findings + check_scorecard_job(job)


def runs_on_self_hosted(job: Mapping[str, Any]) -> bool:
    """True when the job may run on a self-hosted runner; an expression or a group counts as one."""
    runs_on = job.get("runs-on")
    labels = runs_on if isinstance(runs_on, list) else [runs_on]
    return any(not isinstance(label, str) or label.lower() == "self-hosted" or "${{" in label for label in labels)


def check_self_hosted_workflow(workflow: Mapping[str, Any]) -> list[str]:
    """The events, permissions, concurrency and secrets of excel-quick.yml."""
    findings = []
    where = SELF_HOSTED_FILE
    on = events(workflow)
    if not isinstance(on, dict):
        findings.append(f"{where}: the events must be a mapping")
        on = {}
    for event in sorted(set(on) - SELF_HOSTED_EVENTS):
        findings.append(f"{where}: event '{event}' may start it; only pull_request and workflow_dispatch may")
    if not (on.get("pull_request") or {}).get("branches"):
        findings.append(f"{where}: pull_request has no branches filter")
    if workflow.get("permissions") != {}:
        findings.append(f"{where}: top-level permissions are not {{}}")
    concurrency = workflow.get("concurrency")
    if not isinstance(concurrency, dict) or concurrency.get("cancel-in-progress") is not False \
            or not concurrency.get("group"):
        findings.append(f"{where}: needs a concurrency group with cancel-in-progress: false")
    if "secrets." in repr(workflow):
        findings.append(f"{where}: uses a secret; the job's token is the only credential")
    return findings


def check_self_hosted_job(job: Mapping[str, Any]) -> list[str]:
    """The condition, permissions, time limit and run steps of the job on the self-hosted runner."""
    findings = []
    where = f"{SELF_HOSTED_FILE}/{SELF_HOSTED_JOB}"
    if " ".join(str(job.get("if", "")).split()) != SELF_HOSTED_GUARD:
        findings.append(f"{where}: the condition does not limit it to this repository's branches and runs by hand")
    if job.get("permissions") != SELF_HOSTED_PERMISSIONS:
        findings.append(f"{where}: permissions must be contents: read and pull-requests: write only")
    minutes = job.get("timeout-minutes")
    if not isinstance(minutes, int) or isinstance(minutes, bool) or minutes > SELF_HOSTED_MAX_MINUTES:
        findings.append(f"{where}: timeout-minutes must be at most {SELF_HOSTED_MAX_MINUTES}")
    for step in steps(job):
        if "${{" in str(step.get("run", "")):
            findings.append(f"{where}: a run step contains '${{{{'; pass it through env")
        if "run" in step and "-ExecutionPolicy Bypass" not in str(step.get("shell", "")):
            findings.append(f"{where}: a run step needs a shell with -ExecutionPolicy Bypass, as a Windows desktop's "
                            "default policy blocks the runner's step script")
    return findings + check_close_excel(job)


def check_close_excel(job: Mapping[str, Any]) -> list[str]:
    """The step that ends every Excel left on the runner (#999) runs whenever this job took the lock, also after
    a failure, and right before the lock is released: never when the lock is another job's."""
    where = f"{SELF_HOSTED_FILE}/{SELF_HOSTED_JOB}"
    runs = [str(step.get("run", "")) for step in steps(job)]
    close = [index for index, run in enumerate(runs) if CLOSE_EXCEL in run]
    release = [index for index, run in enumerate(runs) if RELEASE_LOCK in run]
    acquire = [index for index, run in enumerate(runs) if ACQUIRE_LOCK in run]
    if len(close) != 1:
        return [f"{where}: needs exactly one step that runs {CLOSE_EXCEL}"]
    findings = []
    if len(acquire) != 1 or steps(job)[acquire[0]].get("id") != "lock":
        findings.append(f"{where}: the step that takes the lock needs the id 'lock'")
    if " ".join(str(steps(job)[close[0]].get("if", "")).split()) != CLOSE_EXCEL_IF:
        findings.append(f"{where}: the step that closes every Excel must run if: {CLOSE_EXCEL_IF}, "
                        "after a failure too, and never when another job holds the lock")
    if len(release) != 1 or release[0] != close[0] + 1:
        findings.append(f"{where}: the step that closes every Excel is not right before the lock is released")
    return findings


def check_self_hosted(workflows: Docs) -> list[str]:
    """Only excel-quick.yml/quick runs on a self-hosted runner, and it stays guarded.

    The job starts for a branch of this repository or by hand, never for a fork, from no event that
    runs with the base's secrets; it holds only contents: read and pull-requests: write, cannot be
    cancelled in the middle of an Excel run, has a bounded time, uses no secret, never writes
    an expression into a command and runs its steps with the execution policy Bypass of the process."""
    findings = []
    for name, workflow in workflows.items():
        for job_id, job in jobs(workflow).items():
            if runs_on_self_hosted(job) and (name, job_id) != (SELF_HOSTED_FILE, SELF_HOSTED_JOB):
                findings.append(f"{name}/{job_id}: runs on a self-hosted runner; only "
                                f"{SELF_HOSTED_FILE}/{SELF_HOSTED_JOB} may")
    workflow = workflows.get(SELF_HOSTED_FILE)
    if not isinstance(workflow, dict):
        return findings + [f"{SELF_HOSTED_FILE} is missing"]
    findings += check_self_hosted_workflow(workflow)
    job = jobs(workflow).get(SELF_HOSTED_JOB)
    if not isinstance(job, dict):
        return findings + [f"{SELF_HOSTED_FILE}: job '{SELF_HOSTED_JOB}' is missing"]
    return findings + check_self_hosted_job(job)


def configured_assignee(bug_form: str) -> str:
    match = re.search(r"^assignees:\s*\[\s*\"?([^\"\],]+)\"?\s*\]", bug_form, re.M)
    return match.group(1).strip() if match else ""


def check_dependabot(config: Any, bug_form: str) -> list[str]:
    """One block per pinned ecosystem, assigned as bug.yml, with P3 and no milestone."""
    updates = (config or {}).get("updates") or []
    findings = []
    ecosystems = [str(block.get("package-ecosystem")) for block in updates]
    for ecosystem in PINNED_ECOSYSTEMS:
        if ecosystems.count(ecosystem) != 1:
            findings.append(f"dependabot.yml: {ecosystems.count(ecosystem)} blocks for '{ecosystem}', not 1")
    assignee = configured_assignee(bug_form)
    for block in updates:
        label = str(block.get("package-ecosystem"))
        if "milestone" in block:
            findings.append(f"dependabot.yml/{label}: sets a milestone")
        if not assignee or block.get("assignees") != [assignee]:
            findings.append(f"dependabot.yml/{label}: assignees are not ['{assignee}'] (bug.yml)")
        if (block.get("cooldown") or {}).get("default-days") != COOLDOWN_DAYS:
            findings.append(f"dependabot.yml/{label}: cooldown default-days is not {COOLDOWN_DAYS}")
        priorities = [p for p in block.get("labels") or [] if p in PRIORITIES]
        if priorities != ["P3"]:
            findings.append(f"dependabot.yml/{label}: priority labels are {priorities}, not ['P3']")
    return findings


def check_triage_runtimes(workflows: Docs) -> list[str]:
    """Triage and static checks use the same explicitly installed exact runtimes."""
    findings = []
    for name, job_id in (("issue-triage.yml", "audit"), (INTEGRITY_FILE, INTEGRITY_JOB)):
        for action, key, version in (("setup-python", "python-version", "3.10.19"),
                                      ("setup-node", "node-version", "22.21.1")):
            configured = [step for step in steps(jobs(workflows.get(name, {})).get(job_id, {}))
                          if str(step.get("uses", "")).startswith(f"actions/{action}@")]
            if len(configured) != 1 or (configured[0].get("with") or {}).get(key) != version:
                findings.append(f"{name}: requires one {action} step with {key}: {version}")
    return findings


def check_minimum_python(workflows: Docs) -> list[str]:
    findings = []
    minimum = jobs(workflows.get(INTEGRITY_FILE, {})).get("minimum-python", {})
    if not any("unittest discover" in str(step.get("run", "")) for step in steps(minimum)):
        findings.append("minimum-python: compatibility tests are missing")
    return findings


def check_supply_chain(workflows: Docs, sources: Mapping[str, str],
                       dependabot: Any, governance: str) -> list[str]:
    findings = []
    findings += check_minimum_python(workflows)
    active = re.search(r"The active release branch is `([^`]+)`", governance)
    for block in (dependabot or {}).get("updates", []):
        if not active or block.get("target-branch") != active.group(1):
            findings.append("dependabot.yml: target-branch differs from active release")
    for name, source in sources.items():
        for line in source.splitlines():
            if re.search(r"\buses:\s*[^#]+@[0-9a-f]{40}", line) and not re.search(
                    r"#\s*v[0-9]+\.[0-9]+\.[0-9]+(?:\s|$)", line):
                findings.append(f"{name}: action pin lacks version comment")
    for name, workflow in workflows.items():
        for job_id, job in jobs(workflow).items():
            for step in steps(job):
                run = str(step.get("run", "")).replace("\\\n", " ")
                for command in re.split(r"[\n;&|]", run):
                    if re.search(r"\bpip(?:3)?\s+install\b", command) and not re.search(
                            r"(?:^|\s)--require-hashes(?:\s|$)", command):
                        findings.append(f"{name}/{job_id}: pip install lacks --require-hashes")
                uses = str(step.get("uses", ""))
                for action, key, expected in (("setup-python", "python-version", "3.10.19"),
                                              ("setup-node", "node-version", "22.21.1")):
                    if uses.startswith(f"actions/{action}@"):
                        # This named compatibility job intentionally keeps the minimum version.
                        if job_id == "minimum-python" and action == "setup-python":
                            expected = "3.10.19"
                        if (step.get("with") or {}).get(key) != expected:
                            findings.append(f"{name}/{job_id}: inconsistent {key}")
    return findings


def all_findings(root: Path = ROOT) -> list[str]:
    workflows = load_workflows(root / ".github" / "workflows")
    governance = (root / "docs" / "GOVERNANCE.md").read_text(encoding="utf-8")
    bug_form = (root / ".github" / "ISSUE_TEMPLATE" / "bug.yml").read_text(encoding="utf-8")
    checks: list[Callable[[], list[str]]] = [
        lambda: check_pins(workflows),
        lambda: check_limits(workflows),
        lambda: check_write_permissions(workflows),
        lambda: check_integrity_job(workflows, governance),
        lambda: check_label_sync(workflows),
        lambda: check_milestones(workflows, governance),
        lambda: check_self_hosted(workflows),
        lambda: check_codeql(workflows),
        lambda: check_settings_drift(workflows),
        lambda: check_scorecard(workflows),
        lambda: check_no_pull_request_target(workflows),
        lambda: check_triage_runtimes(workflows),
        lambda: check_supply_chain(workflows,
                                   {name: (root / ".github/workflows" / name).read_text(encoding="utf-8")
                                    for name in workflows},
                                   load_yaml(root / ".github/dependabot.yml"), governance),
        lambda: check_dependabot(load_yaml(root / ".github" / "dependabot.yml"), bug_form),
    ]
    return [finding for check in checks for finding in check()]


def main() -> int:
    findings = all_findings()
    for finding in findings:
        print(f"FAIL: {finding}")
    print(f"workflow-invariants: {'PASS' if not findings else 'FAIL'}")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
