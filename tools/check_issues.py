#!/usr/bin/env python3
"""Check issue metadata and dependency status that issue forms cannot enforce.

Read-only: the check never changes an issue. It reports findings for
the maintainer to resolve by hand (docs/GOVERNANCE.md, Issue metadata and completion).
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.request
from collections.abc import Collection, Iterable, Mapping, Sequence
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

PRIORITIES = ("P1", "P2", "P3")
BLOCKED = "blocked"
FORM_PRIORITIES = {"bug.yml": "P2", "feature.yml": "P2", "documentation.yml": "P3"}
DEPENDENCY_STATUS_WORDS = re.compile(r"block|ready|waiting|depend|on[ -]hold|prerequisite", re.I)
HEADING = re.compile(r"^#{2,3}\s+(.*)$")
EXTERNAL = re.compile(r"^\s*(?:[-*]\s*)?external condition:\s*\S", re.I)
API = "https://api.github.com"
# Traffic alerts are opened by the daily traffic export; they carry the
# assignee and P3 but, by design, no milestone and no dependency section.
TRAFFIC_ALERT_AUTHOR = "github-actions[bot]"
TRAFFIC_ALERT_TITLE = "Traffic alert: "


@dataclass(frozen=True)
class Issue:
    number: int
    state: str  # "open" or "closed"
    labels: tuple[str, ...]
    assignees: tuple[str, ...]
    milestone: str | None
    body: str
    title: str = ""
    author: str = ""
    milestone_state: str | None = None
    milestone_due: str | None = None


@dataclass(frozen=True)
class Finding:
    number: int
    rule: str
    message: str


def issue_from_api(item: Mapping[str, Any]) -> Issue:
    milestone = item.get("milestone")
    return Issue(
        number=int(item["number"]),
        state=str(item["state"]).lower(),
        labels=tuple(str(label["name"]) for label in item.get("labels", [])),
        assignees=tuple(str(user["login"]) for user in item.get("assignees", [])),
        milestone=str(milestone["title"]) if milestone else None,
        milestone_state=milestone.get("state") if milestone else None,
        milestone_due=milestone.get("due_on") if milestone else None,
        body=str(item.get("body") or ""),
        title=str(item.get("title") or ""),
        author=str((item.get("user") or {}).get("login") or ""),
    )


def is_traffic_alert(issue: Issue) -> bool:
    return issue.author == TRAFFIC_ALERT_AUTHOR and issue.title.startswith(TRAFFIC_ALERT_TITLE)


def dependency_section(body: str) -> list[str] | None:
    """Return the lines of the issue's dependency section, or None if it has none."""
    lines = body.splitlines()
    for index, line in enumerate(lines):
        match = HEADING.match(line)
        if match and "dependencies" in match.group(1).lower():
            section = []
            for following in lines[index + 1:]:
                if HEADING.match(following):
                    break
                section.append(following)
            return section
    return None


def references(lines: Iterable[str], repository: str, own: int) -> set[int]:
    url = re.compile(rf"github\.com/{re.escape(repository)}/issues/(\d+)", re.I)
    found: set[int] = set()
    for line in lines:
        found.update(int(n) for n in re.findall(r"(?<![\w/&])#(\d+)\b", line))
        found.update(int(n) for n in url.findall(line))
    found.discard(own)
    return found


def metadata_findings(issue: Issue, assignee: str) -> list[Finding]:
    findings = []
    if assignee not in issue.assignees:
        findings.append(Finding(issue.number, "assignee", f"is not assigned to {assignee}"))
    priorities = [label for label in issue.labels if label in PRIORITIES]
    if len(priorities) != 1:
        found = ", ".join(priorities) or "none"
        findings.append(Finding(issue.number, "priority",
                                f"needs exactly one of P1/P2/P3 (found: {found})"))
    if "P1" in priorities and "bug" not in issue.labels:
        findings.append(Finding(issue.number, "p1-reserved",
                                "has P1 without bug: P1 is reserved for confirmed calculation bugs"))
    if not issue.milestone and not is_traffic_alert(issue):
        findings.append(Finding(issue.number, "milestone", "has no milestone"))
    return findings


TARGET_LABEL = re.compile(r"^(?:planned )?target(?: completion)? date$", re.I)
START_LABEL = re.compile(r"^(?:planned )?start date$", re.I)
ROME_SUFFIX = re.compile(r"\s*\(Europe/Rome\)$", re.I)
ISO_DATE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
# What GitHub writes for an issue form field left empty.
NO_RESPONSE = "_No response_"


def target_values(body: str) -> list[str]:
    """Read the form field and labelled legacy Planning dates entries."""
    return date_values(body, TARGET_LABEL)


def start_values(body: str) -> list[str]:
    """Read the start date as target_values reads the target date."""
    return date_values(body, START_LABEL)


def date_values(body: str, label_pattern: re.Pattern[str]) -> list[str]:
    """The values of a planning date: the issue form's field and the labelled entries under
    Planning dates. Dates elsewhere in the body are not planning fields."""
    values = []
    section = ""
    fenced = False
    for line in body.splitlines():
        if line.lstrip().startswith(("```", "~~~")):
            fenced = not fenced
            continue
        if fenced:
            continue
        heading = HEADING.match(line)
        if heading:
            title = ROME_SUFFIX.sub("", re.sub(r"^[^A-Za-z]+", "", heading.group(1)).strip())
            section = "field" if label_pattern.fullmatch(title) else (
                "planning" if title.lower() == "planning dates" else "")
            continue
        clean = line.strip().replace("**", "")
        if section == "planning":
            label, separator, value = clean.lstrip("-* ").partition(":")
            if separator and label_pattern.fullmatch(label.strip()):
                values.append(value.strip().strip("`"))
        elif section == "field" and clean:
            values.append(clean.strip("`"))
    return [value for value in values if value and value.lower() not in {"_no response_", "none", "n/a"}]


def iso_dates(values: Iterable[str], issue: Issue, rule: str, what: str) -> tuple[set[date], list[Finding]]:
    """The valid dates among values, and a finding for each that is not a real ISO date."""
    dates: set[date] = set()
    findings = []
    for value in values:
        try:
            if not ISO_DATE.fullmatch(value):
                raise ValueError("expected ISO date")
            dates.add(date.fromisoformat(value))
        except ValueError:
            findings.append(Finding(issue.number, rule, f"invalid {what} {value!r}; use YYYY-MM-DD"))
    return dates, findings


def start_date_findings(issue: Issue) -> list[Finding]:
    """The start date is required: one real ISO date, not after the target date when there is one."""
    values = start_values(issue.body)
    if not values:
        return [Finding(issue.number, "start-date",
                        "needs a start date (Europe/Rome): the Start date form field, or a "
                        "`- Planned start date:` line under Planning dates, as YYYY-MM-DD")]
    dates, findings = iso_dates(values, issue, "start-date", "start date")
    if len(dates) > 1:
        findings.append(Finding(issue.number, "start-date", "conflicting start dates in the issue body"))
    targets, _ = iso_dates(target_values(issue.body), issue, "target-date", "target date")
    for start in sorted(dates):
        for target in sorted(targets):
            if start > target:
                findings.append(Finding(issue.number, "start-date",
                                        f"start date {start} is after the target date {target}"))
    return findings


def planning_findings(issue: Issue) -> list[Finding]:
    """The target date is required, as the start date is: one real ISO date, not after the milestone's
    due date (the deadline is inclusive). A traffic alert, which the automation opens without a
    milestone or planning dates, is the one exception."""
    findings = []
    if issue.milestone_state == "closed":
        findings.append(Finding(issue.number, "milestone-closed", "open issue belongs to a closed milestone"))
    values = target_values(issue.body)
    if not values and not is_traffic_alert(issue):
        findings.append(Finding(issue.number, "target-date",
                                "needs a target date (Europe/Rome): the Target date form field, or a "
                                "`- Target date:` line under Planning dates, as YYYY-MM-DD"))
    dates, invalid = iso_dates(values, issue, "target-date", "target date")
    findings += invalid
    if len(dates) > 1:
        findings.append(Finding(issue.number, "target-date", "conflicting target dates in the issue body"))
    # A target on the due date itself is allowed: the deadline is inclusive (docs/GOVERNANCE.md).
    if dates and issue.milestone and not issue.milestone_due:
        findings.append(Finding(issue.number, "milestone-date",
                                f"milestone {issue.milestone!r} has no due date, so the target date "
                                "cannot be checked against it"))
    if dates and issue.milestone_due:
        try:
            due = date.fromisoformat(issue.milestone_due[:10])
        except ValueError:
            findings.append(Finding(issue.number, "milestone-date", "milestone due date is invalid"))
        else:
            for target in sorted(dates):
                if target > due:
                    findings.append(Finding(issue.number, "target-after-milestone",
                                            f"target {target} is after milestone due date {due}"))
    return findings


def dependency_findings(issue: Issue, states: Mapping[int, str], repository: str,
                        pulls: Collection[int] = ()) -> list[Finding]:
    """A named pull request is a known reference, never a prerequisite.

    A dependency section may also name related issues, so an open issue it
    names does not by itself require blocked; blocked requires an open
    prerequisite or an external condition."""
    if is_traffic_alert(issue):
        return []
    section = dependency_section(issue.body)
    if section is None:
        return [Finding(issue.number, "dependencies", "has no dependency section")]
    if not any(line.strip() not in ("", NO_RESPONSE) for line in section):
        return [Finding(issue.number, "dependencies",
                        "has an empty dependency section: write None, link each prerequisite "
                        "or add an External condition: line")]
    named = references(section, repository, issue.number)
    missing = sorted(n for n in named if n not in states and n not in pulls)
    open_prerequisites = sorted(n for n in named if states.get(n) == "open")
    external = any(EXTERNAL.match(line) for line in section)
    blocked = BLOCKED in issue.labels
    findings = [Finding(issue.number, "dependencies", f"names #{n}, which does not exist")
                for n in missing]
    if blocked and not open_prerequisites and not external:
        findings.append(Finding(issue.number, "blocked",
                                "is blocked but names no open prerequisite or external "
                                "condition: remove blocked or name the blocker"))
    if not blocked and external:
        findings.append(Finding(issue.number, "blocked",
                                "names an external condition but is not blocked"))
    return findings


def strongly_connected(graph: Mapping[int, Sequence[int]]) -> list[list[int]]:
    """The strongly connected components of a directed graph, by Tarjan's method.

    Iterative, so that a long chain of dependencies cannot exceed the recursion
    limit; nodes and edges are visited in ascending order, so the result is
    deterministic.
    """
    index: dict[int, int] = {}
    low: dict[int, int] = {}
    stack: list[int] = []
    on_stack: set[int] = set()
    components: list[list[int]] = []
    for start in sorted(graph):
        if start in index:
            continue
        work: list[tuple[int, int]] = [(start, 0)]
        while work:
            node, position = work.pop()
            if position == 0:
                index[node] = low[node] = len(index)
                stack.append(node)
                on_stack.add(node)
            successors = graph.get(node, ())
            for offset, successor in enumerate(successors[position:], start=position):
                if successor not in index:
                    work.append((node, offset + 1))
                    work.append((successor, 0))
                    break
                if successor in on_stack:
                    low[node] = min(low[node], index[successor])
            else:
                if low[node] == index[node]:
                    component = []
                    while True:
                        member = stack.pop()
                        on_stack.discard(member)
                        component.append(member)
                        if member == node:
                            break
                    components.append(sorted(component))
                if work:
                    parent = work[-1][0]
                    low[parent] = min(low[parent], low[node])
    return components


def cycle_findings(issues: Sequence[Issue], states: Mapping[int, str], repository: str) -> list[Finding]:
    """A finding for each open issue in a cycle of blocked issues.

    A dependency section may also name related issues, so only a `blocked` issue
    waits for the open issues its section names: an edge runs from it to each of
    them. Closed issues, pull requests, missing numbers, external conditions and
    references outside the section form none. Issues that wait for one another
    can never be unblocked by finishing work."""
    graph: dict[int, list[int]] = {}
    for issue in issues:
        if issue.state != "open":
            continue
        section = dependency_section(issue.body) if BLOCKED in issue.labels else None
        named = references(section, repository, issue.number) if section is not None else set()
        graph[issue.number] = sorted(n for n in named if states.get(n) == "open")
    open_numbers = set(graph)
    graph = {node: [n for n in edges if n in open_numbers] for node, edges in graph.items()}
    findings = []
    for component in strongly_connected(graph):
        if len(component) < 2:
            continue
        listed = ", ".join(f"#{n}" for n in component)
        findings += [Finding(number, "dependency-cycle",
                             f"is in a dependency cycle of blocked issues: {listed}; remove one of the "
                             "dependencies, or name what each waits for on an External condition: line")
                     for number in component]
    return sorted(findings, key=lambda finding: finding.number)


def audit(issues: Sequence[Issue], states: Mapping[int, str], repository: str,
          catalogue: set[str] | None = None, pulls: Collection[int] = (),
          *, assignee: str) -> list[Finding]:
    """Audit every open issue; ``states`` maps every known issue number to its state
    and ``pulls`` holds the numbers of the repository's pull requests."""
    findings = []
    for issue in sorted(issues, key=lambda item: item.number):
        if issue.state != "open":
            continue
        findings += metadata_findings(issue, assignee)
        findings += planning_findings(issue)
        if not is_traffic_alert(issue):
            findings += start_date_findings(issue)
        findings += dependency_findings(issue, states, repository, pulls)
        if catalogue is not None:
            findings += [Finding(issue.number, "catalogue", f"has label {label!r}, "
                                 "which is not in .github/labels.json")
                         for label in issue.labels if label not in catalogue]
    return findings + cycle_findings(issues, states, repository)


def catalogue_labels(root: Path) -> set[str]:
    # Use the same schema validator as synchronization, so an invalid manifest fails here too.
    result = subprocess.run(
        ["node", str(root / ".github/scripts/labels-sync.mjs"), "--mode", "validate",
         "--manifest", str(root / ".github/labels.json")],
        capture_output=True, text=True, check=False,
    )
    if result.returncode:
        raise ValueError(result.stderr.strip() or result.stdout.strip())
    data = json.loads((root / ".github" / "labels.json").read_text(encoding="utf-8"))
    return {str(label["name"]) for label in data["labels"]}


def configured_assignee(root: Path) -> str:
    """Read the required person from the issue form, not the repository owner."""
    text = (root / ".github/ISSUE_TEMPLATE/bug.yml").read_text(encoding="utf-8")
    assignees = flow_list(text, "assignees")
    if len(assignees) != 1:
        raise ValueError("bug.yml must configure exactly one assignee")
    return assignees[0]


def config_findings(root: Path) -> list[str]:
    """Check the label catalogue and the issue forms against the issue rules."""
    problems = []
    labels = catalogue_labels(root)
    assignee = configured_assignee(root)
    status_labels = sorted(n for n in labels if DEPENDENCY_STATUS_WORDS.search(n))
    if status_labels != [BLOCKED]:
        problems.append(f"the dependency status labels must be exactly ['blocked'], "
                        f"found {status_labels}")
    forms = root / ".github" / "ISSUE_TEMPLATE"
    for name, priority in sorted(FORM_PRIORITIES.items()):
        path = forms / name
        if not path.is_file():
            problems.append(f"{path.relative_to(root)} is missing")
            continue
        text = path.read_text(encoding="utf-8")
        form_labels = flow_list(text, "labels")
        if [label for label in form_labels if label in PRIORITIES] != [priority]:
            problems.append(f"{name} must set exactly the priority {priority}")
        problems += [f"{name} sets unknown label {label!r}"
                     for label in form_labels if label not in labels]
        if flow_list(text, "assignees") != [assignee]:
            problems.append(f"{name} must assign {assignee}")
        if not re.search(r"^\s*id:\s*target_date\s*$", text, re.M):
            problems.append(f"{name} has no target_date field")
        elif not re.search(r"^\s*id:\s*target_date\b(?:(?!^\s*- type:).)*?required:\s*true", text, re.M | re.S):
            problems.append(f"{name} must require the target_date field")
        if not re.search(r"^\s*id:\s*start_date\s*$", text, re.M):
            problems.append(f"{name} has no start_date field")
        elif not re.search(r"^\s*id:\s*start_date\b(?:(?!^\s*- type:).)*?required:\s*true", text, re.M | re.S):
            problems.append(f"{name} must require the start_date field")
        if not re.search(r"^\s*id:\s*dependencies\s*$", text, re.M):
            problems.append(f"{name} has no dependencies field")
    config = forms / "config.yml"
    if not config.is_file() or not re.search(r"^blank_issues_enabled:\s*false\s*$",
                                             config.read_text(encoding="utf-8"), re.M):
        problems.append("ISSUE_TEMPLATE/config.yml must set blank_issues_enabled: false")
    return problems


def flow_list(text: str, key: str) -> list[str]:
    match = re.search(rf"^{key}:\s*\[(.*)\]\s*$", text, re.M)
    if not match:
        return []
    return [item.strip().strip("\"'") for item in match.group(1).split(",") if item.strip()]


def fetch(url: str, token: str) -> Any:
    request = urllib.request.Request(url, headers={
        "Accept": "application/vnd.github+json",
        "Authorization": f"Bearer {token}",
        "X-GitHub-Api-Version": "2022-11-28",
    })
    with urllib.request.urlopen(request, timeout=30) as response:
        return json.load(response)


Loaded = tuple[list[Issue], dict[int, str], set[int]]


def split(items: Iterable[Mapping[str, Any]]) -> Loaded:
    """Return the issues, their states and the pull request numbers of REST items."""
    issues: list[Issue] = []
    pulls: set[int] = set()
    for item in items:
        if "pull_request" in item:
            pulls.add(int(item["number"]))
        else:
            issues.append(issue_from_api(item))
    return issues, {issue.number: issue.state for issue in issues}, pulls


def load_live(repository: str, token: str) -> Loaded:
    """Fetch every issue and pull request (open and closed) of the repository."""
    items: list[Mapping[str, Any]] = []
    for page in range(1, 101):
        batch = fetch(f"{API}/repos/{repository}/issues?state=all&per_page=100&page={page}",
                      token)
        items += batch
        if len(batch) < 100:
            break
    else:
        raise RuntimeError("10000 or more issues; refusing to audit a possibly partial list")
    return split(items)


def load_file(path: Path) -> Loaded:
    return split(json.loads(path.read_text(encoding="utf-8")))


def render(findings: Sequence[Finding], audited: int) -> str:
    status = "PASS" if not findings else "FAIL"
    lines = ["# Issue triage", "", f"Status: **{status}**; open issues audited: {audited}", ""]
    if findings:
        lines += ["| Issue | Rule | Finding |", "| --- | --- | --- |"]
        lines += [f"| #{f.number} | `{f.rule}` | {f.message} |" for f in findings]
        lines += ["", "Resolve each finding by hand; this check never changes an issue. "
                  "See docs/GOVERNANCE.md, Issue metadata and completion."]
    else:
        lines.append("Every open issue meets the triage rules.")
    return "\n".join(lines) + "\n"


def parse_args(argv: Sequence[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument("--repository", help="owner/name; reads GITHUB_TOKEN")
    source.add_argument("--input", type=Path, help="issues exported as GitHub REST JSON")
    source.add_argument("--check-config", action="store_true",
                        help="check the issue forms and label catalogue only (offline)")
    parser.add_argument("--repo-name",
                        help="repository used to resolve issue URLs with --input")
    parser.add_argument("--output", type=Path, help="write the findings as JSON")
    parser.add_argument("--summary", type=Path, help="append the Markdown report to this file")
    args = parser.parse_args(argv)
    if args.input and not args.repo_name:
        parser.error("--input requires --repo-name owner/name")
    repository = args.repository or args.repo_name
    if repository and not re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", repository):
        parser.error("repository must have the form owner/name")
    return args


def main(argv: Sequence[str] | None = None) -> int:
    args = parse_args(argv)
    root = args.root.resolve()
    try:
        if args.check_config:
            problems = config_findings(root)
            for problem in problems:
                print(f"FAIL: {problem}")
            print(f"issue-config: {'PASS' if not problems else 'FAIL'}")
            return 1 if problems else 0
        if args.repository:
            token = os.environ.get("GITHUB_TOKEN", "")
            if not token:
                raise RuntimeError("--repository requires GITHUB_TOKEN")
            issues, states, pulls = load_live(args.repository, token)
            repository = args.repository
        else:
            issues, states, pulls = load_file(args.input)
            repository = args.repo_name
        findings = audit(issues, states, repository, catalogue_labels(root), pulls,
                         assignee=configured_assignee(root))
    except (OSError, RuntimeError, ValueError, KeyError, urllib.error.URLError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2
    report = render(findings, sum(1 for issue in issues if issue.state == "open"))
    print(report, end="")
    if args.summary:
        with args.summary.open("a", encoding="utf-8") as handle:
            handle.write(report)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(
            {"status": "pass" if not findings else "fail",
             "findings": [vars(f) for f in findings]}, indent=2) + "\n", encoding="utf-8")
    return 1 if findings else 0


if __name__ == "__main__":
    raise SystemExit(main())
