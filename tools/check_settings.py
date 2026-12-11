#!/usr/bin/env python3
"""Compare the live rulesets and merge settings with docs/setup/repository-settings.json.

Read-only: it sends GET requests only and never changes a setting (#978). A
value the token cannot read is listed as not checked, never as a match: the
workflow's own token does not see the merge settings or the bypass lists,
which an administrator's token does. Exit codes: 0 no drift, 1 drift,
2 a manifest or API error.
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import urllib.error
import urllib.request
from collections.abc import Callable
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "docs" / "setup" / "repository-settings.json"
API = "https://api.github.com"
MERGE_SETTINGS = ("allow_merge_commit", "allow_squash_merge", "allow_rebase_merge",
                  "allow_auto_merge", "allow_update_branch", "delete_branch_on_merge")
RULESET_KEYS = ("name", "target", "enforcement", "conditions", "rules", "bypass_actors")
COMPARED = RULESET_KEYS[1:]

Json = Any
Get = Callable[[str], Json]


class Unreadable(Exception):
    """The token may not read this endpoint (401, 403 or 404)."""


def canonical(value: Json) -> Json:
    """Key order and the order of array items do not matter; values do."""
    if isinstance(value, dict):
        return {key: canonical(item) for key, item in sorted(value.items())}
    if isinstance(value, list):
        return sorted((canonical(item) for item in value),
                      key=lambda item: json.dumps(item, sort_keys=True))
    return value


def rule_spec(rules: Json) -> Json:
    """The rules without response metadata: each rule's type and parameters."""
    return canonical([{key: rule[key] for key in ("type", "parameters") if key in rule}
                      for rule in rules or []])


def load_manifest(path: Path) -> dict[str, Any]:
    """The manifest, or ValueError naming what is malformed."""
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict) or set(data) != {"schema_version", "repository", "rulesets"}:
        raise ValueError("the manifest has exactly schema_version, repository and rulesets")
    if data["schema_version"] != 1:
        raise ValueError("schema_version must be 1")
    repository = data["repository"]
    if (not isinstance(repository, dict) or set(repository) != set(MERGE_SETTINGS)
            or any(type(value) is not bool for value in repository.values())):
        raise ValueError("repository holds exactly the booleans " + ", ".join(MERGE_SETTINGS))
    names: set[str] = set()
    for ruleset in data["rulesets"]:
        if not isinstance(ruleset, dict) or set(ruleset) != set(RULESET_KEYS):
            raise ValueError("each ruleset holds exactly " + ", ".join(RULESET_KEYS))
        if ruleset["name"] in names:
            raise ValueError(f'ruleset "{ruleset["name"]}" appears twice')
        names.add(ruleset["name"])
    return data


def api_get(token: str | None) -> Get:
    def get(path: str) -> Json:
        headers = {"Accept": "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28",
                   "User-Agent": "K-SACCR-settings-check/1.0"}
        if token:
            headers["Authorization"] = "Bearer " + token
        request = urllib.request.Request(API + path, headers=headers)
        try:
            with urllib.request.urlopen(request, timeout=30) as response:
                return json.load(response)
        except urllib.error.HTTPError as error:
            if error.code in (401, 403, 404):
                raise Unreadable(f"{path}: HTTP {error.code}") from error
            raise
    return get


def ruleset_detail(repository: str, item: Json, get: Get) -> Json:
    """The ruleset with its rules; the listing's summary when the detail is unreadable.

    The summary has no conditions, rules or bypass list, so only those values
    are reported as not checked, and the rest is still compared.
    """
    try:
        return get(f"/repos/{repository}/rulesets/{item['id']}")
    except Unreadable:
        return {key: item[key] for key in ("name", "target", "enforcement") if key in item}


def live_rulesets(repository: str, get: Get) -> list[Json]:
    """Each ruleset defined on the repository itself, with its rules."""
    found: list[Json] = []
    page = 1
    while True:
        batch = get(f"/repos/{repository}/rulesets?includes_parents=false"
                    f"&per_page=100&page={page}")
        found += [ruleset_detail(repository, item, get) for item in batch]
        if len(batch) < 100:
            return found
        page += 1


def compare_repository(expected: dict[str, bool], live: Json,
                       drift: list[str], unchecked: list[str]) -> None:
    for key in MERGE_SETTINGS:
        if live is None or key not in live:
            unchecked.append(f"repository {key}")
        elif live[key] != expected[key]:
            drift.append(f"repository {key}: live {json.dumps(live[key])}, "
                         f"manifest {json.dumps(expected[key])}")


def compare_rulesets(expected: list[Json], live: list[Json] | None,
                     drift: list[str], unchecked: list[str]) -> None:
    if live is None:
        unchecked.append("rulesets: the token cannot list them")
        return
    by_name = {ruleset.get("name"): ruleset for ruleset in live}
    for name in sorted(set(by_name) - {ruleset["name"] for ruleset in expected}):
        drift.append(f'ruleset "{name}": on the repository, not in the manifest')
    for ruleset in expected:
        name = ruleset["name"]
        actual = by_name.get(name)
        if actual is None:
            drift.append(f'ruleset "{name}": in the manifest, missing on the repository')
            continue
        for key in COMPARED:
            if key not in actual:
                unchecked.append(f'ruleset "{name}" {key}')
                continue
            normalize = rule_spec if key == "rules" else canonical
            if normalize(actual[key]) != normalize(ruleset[key]):
                drift.append(f'ruleset "{name}": {key} differs; live '
                             f"{json.dumps(normalize(actual[key]))}, manifest "
                             f"{json.dumps(normalize(ruleset[key]))}")


def check(manifest: dict[str, Any], repository: str, get: Get) -> tuple[list[str], list[str]]:
    """The drift found and the values not checked."""
    drift: list[str] = []
    unchecked: list[str] = []
    try:
        repo: Json = get(f"/repos/{repository}")
    except Unreadable:
        repo = None
    compare_repository(manifest["repository"], repo, drift, unchecked)
    try:
        rulesets: list[Json] | None = live_rulesets(repository, get)
    except Unreadable:
        rulesets = None
    compare_rulesets(manifest["rulesets"], rulesets, drift, unchecked)
    return drift, unchecked


def render(repository: str, drift: list[str], unchecked: list[str]) -> str:
    lines = [f"## Settings drift: {repository}", "",
             f"Result: **{'DRIFT' if drift else 'no drift'}** in what the token can read.", ""]
    lines += ["### Drift", ""] + [f"- {item}" for item in drift or ["None."]] + [""]
    lines += ["### Not checked", ""]
    lines += [f"- {item}" for item in unchecked or ["None: every value was read."]]
    return "\n".join(lines) + "\n"


def main(argv: list[str] | None = None, get: Get | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repo", default=os.environ.get("GITHUB_REPOSITORY", ""),
                        help="owner/name; defaults to GITHUB_REPOSITORY")
    parser.add_argument("--manifest", type=Path, default=MANIFEST)
    parser.add_argument("--summary", type=Path, help="append the Markdown report to this file")
    parser.add_argument("--check-manifest", action="store_true",
                        help="validate the manifest only, offline")
    args = parser.parse_args(argv)
    try:
        manifest = load_manifest(args.manifest)
    except (OSError, ValueError) as error:
        print(f"FAIL: manifest: {error}")
        return 2
    if args.check_manifest:
        print(f"settings-manifest: PASS ({len(manifest['rulesets'])} rulesets)")
        return 0
    if not args.repo:
        print("FAIL: --repo or GITHUB_REPOSITORY is required")
        return 2
    token = os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN")
    try:
        drift, unchecked = check(manifest, args.repo, get or api_get(token))
    except (urllib.error.URLError, OSError, KeyError, TypeError) as error:
        print(f"FAIL: API: {error}")
        return 2
    report = render(args.repo, drift, unchecked)
    print(report, end="")
    if args.summary:
        with args.summary.open("a", encoding="utf-8") as handle:
            handle.write(report)
    return 1 if drift else 0


if __name__ == "__main__":
    sys.exit(main())
