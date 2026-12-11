"""Tests for the settings-drift check (tools/check_settings.py) on recorded API answers."""

from __future__ import annotations

import contextlib
import copy
import io
import json
import tempfile
import unittest
from collections.abc import Callable
from pathlib import Path
from typing import Any

import check_settings as cs

REPO = "danielep71/K-SACCR"
MANIFEST = cs.load_manifest(cs.MANIFEST)
# Response metadata as the API records it on 2026-12-11; ignored by the comparison.
IDS = {"Protect main": 24578198, "Protect release branches": 29225611,
       "Prevent release branch deletion": 25275734, "Protect release tags": 24603119,
       "Protect traffic history": 26137620, "Copilot review for default branch": 27154035}


def recorded(manifest: dict[str, Any] = MANIFEST, *, workflow_token: bool = False) -> dict[str, Any]:
    """The answers of the three endpoints, as an administrator's or the workflow's token sees them."""
    repo: dict[str, Any] = {"full_name": REPO, "default_branch": "main", "visibility": "public"}
    if not workflow_token:
        repo.update(manifest["repository"])
    answers: dict[str, Any] = {f"/repos/{REPO}": repo}
    listing = []
    for number, ruleset in enumerate(manifest["rulesets"]):
        ruleset_id = IDS.get(ruleset["name"], 90000000 + number)
        listing.append({"id": ruleset_id, "name": ruleset["name"], "target": ruleset["target"],
                        "source_type": "Repository", "source": REPO,
                        "enforcement": ruleset["enforcement"]})
        detail = copy.deepcopy(ruleset)
        detail.update({"id": ruleset_id, "source_type": "Repository", "source": REPO,
                       "node_id": f"RRS_{ruleset_id}", "current_user_can_bypass": "never",
                       "created_at": "2026-05-04T10:00:00Z", "updated_at": "2026-12-09T18:00:00Z",
                       "_links": {"self": {"href": f"https://api.github.com/repos/{REPO}"
                                                  f"/rulesets/{ruleset_id}"}}})
        detail["rules"] = [dict(rule, **({"ruleset_id": ruleset_id} if rule["type"] == "deletion"
                                         else {})) for rule in detail["rules"]]
        if workflow_token:
            del detail["bypass_actors"]
        answers[f"/repos/{REPO}/rulesets/{ruleset_id}"] = detail
    for page in range(1, len(listing) // 100 + 2):
        answers[f"/repos/{REPO}/rulesets?includes_parents=false&per_page=100&page={page}"] = \
            listing[(page - 1) * 100:page * 100]
    return answers


def getter(answers: dict[str, Any]) -> cs.Get:
    def get(path: str) -> Any:
        if path not in answers:
            raise AssertionError(f"unexpected request {path}")
        if answers[path] is cs.Unreadable:
            raise cs.Unreadable(path)
        return copy.deepcopy(answers[path])
    return get


def run(manifest: dict[str, Any], answers: dict[str, Any]) -> tuple[list[str], list[str]]:
    return cs.check(manifest, REPO, getter(answers))


def ruleset(manifest: dict[str, Any], name: str) -> dict[str, Any]:
    return next(item for item in manifest["rulesets"] if item["name"] == name)


class ManifestTests(unittest.TestCase):
    def test_versioned_manifest_is_valid(self) -> None:
        self.assertEqual(set(IDS), {item["name"] for item in MANIFEST["rulesets"]})
        self.assertFalse(MANIFEST["repository"]["allow_auto_merge"])  # #973

    def test_malformed_manifests_are_refused(self) -> None:
        cases: dict[str, Callable[[dict[str, Any]], Any]] = {
            "extra key": lambda m: m.update(visibility="public"),
            "flag not boolean": lambda m: m["repository"].update(allow_auto_merge="false"),
            "flag missing": lambda m: m["repository"].pop("allow_rebase_merge"),
            "ruleset key missing": lambda m: m["rulesets"][0].pop("bypass_actors"),
            "duplicate name": lambda m: m["rulesets"].append(copy.deepcopy(m["rulesets"][0])),
        }
        for label, change in cases.items():
            with self.subTest(label), tempfile.TemporaryDirectory() as folder:
                manifest = copy.deepcopy(MANIFEST)
                change(manifest)
                path = Path(folder) / "settings.json"
                path.write_text(json.dumps(manifest), encoding="utf-8")
                with self.assertRaises(ValueError):
                    cs.load_manifest(path)


class CompareTests(unittest.TestCase):
    def test_recorded_answers_match_the_manifest(self) -> None:
        self.assertEqual(run(MANIFEST, recorded()), ([], []))

    def test_order_of_rules_and_refs_does_not_matter(self) -> None:
        answers = recorded()
        for path, value in answers.items():
            if "/rulesets/" in path:
                value["rules"].reverse()
                value["conditions"]["ref_name"]["include"].reverse()
        self.assertEqual(run(MANIFEST, answers), ([], []))

    def test_workflow_token_lists_unreadable_values_as_not_checked(self) -> None:
        drift, unchecked = run(MANIFEST, recorded(workflow_token=True))
        self.assertEqual(drift, [])
        self.assertEqual(len(unchecked), len(cs.MERGE_SETTINGS) + len(IDS))
        self.assertIn("repository allow_auto_merge", unchecked)
        self.assertIn('ruleset "Protect main" bypass_actors', unchecked)

    def test_a_rule_removed_from_the_manifest_is_drift(self) -> None:
        manifest = copy.deepcopy(MANIFEST)
        ruleset(manifest, "Protect release branches")["rules"].pop()
        drift, _ = run(manifest, recorded())
        self.assertEqual(len(drift), 1)
        self.assertTrue(drift[0].startswith('ruleset "Protect release branches": rules differs'))

    def test_a_changed_live_answer_is_drift(self) -> None:
        answers = recorded()
        answers[f"/repos/{REPO}"]["allow_auto_merge"] = True
        detail = answers[f"/repos/{REPO}/rulesets/{IDS['Protect main']}"]
        detail["rules"][2]["parameters"]["allowed_merge_methods"] = ["merge", "squash"]
        detail["bypass_actors"] = [{"actor_id": 5, "actor_type": "RepositoryRole",
                                    "bypass_mode": "always"}]
        drift, _ = run(MANIFEST, answers)
        self.assertEqual(drift, [
            "repository allow_auto_merge: live true, manifest false",
            drift[1], drift[2]])
        self.assertTrue(drift[1].startswith('ruleset "Protect main": rules differs'))
        self.assertTrue(drift[2].startswith('ruleset "Protect main": bypass_actors differs'))

    def test_missing_and_extra_rulesets_are_drift(self) -> None:
        manifest = copy.deepcopy(MANIFEST)
        live = copy.deepcopy(MANIFEST)
        live["rulesets"] = [r for r in live["rulesets"] if r["name"] != "Protect release branches"]
        live["rulesets"].append(dict(copy.deepcopy(live["rulesets"][0]), name="Unexpected"))
        drift, _ = run(manifest, recorded(live))
        self.assertEqual(drift, ['ruleset "Unexpected": on the repository, not in the manifest',
                                 'ruleset "Protect release branches": in the manifest, '
                                 "missing on the repository"])

    def test_unreadable_endpoints_are_not_checked(self) -> None:
        answers = recorded()
        answers[f"/repos/{REPO}"] = cs.Unreadable
        answers[f"/repos/{REPO}/rulesets?includes_parents=false&per_page=100&page=1"] = \
            cs.Unreadable
        drift, unchecked = run(MANIFEST, answers)
        self.assertEqual(drift, [])
        self.assertIn("rulesets: the token cannot list them", unchecked)
        self.assertEqual(len(unchecked), len(cs.MERGE_SETTINGS) + 1)

    def test_an_unreadable_detail_keeps_the_other_rulesets(self) -> None:
        answers = recorded()
        answers[f"/repos/{REPO}/rulesets/{IDS['Protect main']}"]["enforcement"] = "disabled"
        answers[f"/repos/{REPO}/rulesets/{IDS['Protect release tags']}"] = cs.Unreadable
        drift, unchecked = run(MANIFEST, answers)
        self.assertEqual(len(drift), 1)
        self.assertTrue(drift[0].startswith('ruleset "Protect main": enforcement differs'))
        self.assertEqual(unchecked, [f'ruleset "Protect release tags" {key}'
                                     for key in ("conditions", "rules", "bypass_actors")])

    def test_listing_crosses_pages(self) -> None:
        manifest = copy.deepcopy(MANIFEST)
        template = manifest["rulesets"][0]
        manifest["rulesets"] += [dict(copy.deepcopy(template), name=f"Extra {n}")
                                 for n in range(100)]
        self.assertEqual(run(manifest, recorded(manifest)), ([], []))


class MainTests(unittest.TestCase):
    def test_exit_codes_and_summary(self) -> None:
        answers = recorded()
        with tempfile.TemporaryDirectory() as folder:
            summary = Path(folder) / "summary.md"
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(cs.main(["--repo", REPO, "--summary", str(summary)],
                                         getter(answers)), 0)
                answers[f"/repos/{REPO}"]["delete_branch_on_merge"] = False
                self.assertEqual(cs.main(["--repo", REPO, "--summary", str(summary)],
                                         getter(answers)), 1)
            text = summary.read_text(encoding="utf-8")
        self.assertIn("Result: **no drift**", text)
        self.assertIn("repository delete_branch_on_merge: live false, manifest true", text)

    def test_check_manifest_is_offline(self) -> None:
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            self.assertEqual(cs.main(["--check-manifest"], getter({})), 0)
        self.assertIn("settings-manifest: PASS (6 rulesets)", output.getvalue())


if __name__ == "__main__":
    unittest.main()
