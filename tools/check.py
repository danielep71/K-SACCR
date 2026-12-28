#!/usr/bin/env python3
"""Run the same portable source checks locally and in CI; no Office required."""
from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path
from typing import Any

from _gatelib import git_text, write_json, write_text


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--output-dir", type=Path, default=Path("test-results"))
    parser.add_argument("--ci", action="store_true", help="Check committed whitespace, not local edits")
    parser.add_argument("--base", help="PR base revision for committed whitespace")
    args = parser.parse_args()
    root = args.root.resolve()
    output = (root / args.output_dir).resolve()
    output.mkdir(parents=True, exist_ok=True)
    sha = git_text(root, "rev-parse", "HEAD", check=True).stdout.strip()
    dirty = bool(git_text(root, "status", "--porcelain", "--untracked-files=normal", check=True).stdout)
    commands = [
        ("tool-tests", [sys.executable, "-m", "unittest", "discover", "-s", "tools", "-p", "test_*.py"]),
    ]
    for name in ("check_committed_whitespace", "check_vba_jumps", "check_vba_conditionals",
                 "check_vba_public_api"):
        commands.append((name + "-fixtures", [sys.executable, f"tools/{name}.py", "--self-test"]))
    for name in ("check_source", "check_committed_whitespace", "check_vba_jumps",
                 "check_vba_conditionals", "check_vba_public_api", "check_test_cases",
                 "check_csv_contract", "check_workbook_protection", "check_links",
                 "check_vba_identifiers", "check_vba_dependencies", "check_diagnostics",
                 "check_derivations", "check_accuracy_contracts", "check_sheet_style",
                 "check_template_types", "check_local_paths"):
        command = [sys.executable, f"tools/{name}.py", "--root", str(root),
                   "--output", str(output / f"{name}.json")]
        if name == "check_committed_whitespace":
            command += ["--mode", "committed" if args.ci else "working-tree"]
            if args.ci and args.base:
                command += ["--base", args.base]
        commands.append((name, command))
    commands.append(("excel-evidence-policy",
                     [sys.executable, "tools/check_excel_evidence.py", "--root", str(root), "--check-policy"]))
    commands.append(("readme-counts",
                     [sys.executable, "tools/sync_readme_counts.py", "--root", str(root), "--check"]))
    commands.append(("generated-case-tests",
                     [sys.executable, "tools/generate_case_tests.py", "--root", str(root), "--check"]))
    commands.append(("settings-manifest",
                     [sys.executable, "tools/check_settings.py", "--manifest",
                      str(root / "docs" / "setup" / "repository-settings.json"), "--check-manifest"]))
    commands.append(("issue-config",
                     [sys.executable, "tools/check_issues.py", "--root", str(root), "--check-config"]))
    commands.append(("generated-csv-modules",
                     [sys.executable, "tools/generate_csv_vba.py", "--root", str(root), "--check"]))
    commands.append(("ribbon-icons",
                     [sys.executable, "tools/ribbon_icons.py", "--root", str(root)]))
    commands.append(("ribbon-template",
                     [sys.executable, "tools/ribbon_template.py", "--root", str(root)]))
    commands.append(("cover-sheet",
                     [sys.executable, "tools/cover_sheet.py", "--root", str(root)]))
    commands.append(("calculator-sheet",
                     [sys.executable, "tools/calculator_sheet.py", "--root", str(root)]))
    commands.append(("navigation-bar",
                     [sys.executable, "tools/navigation_bar.py", "--root", str(root)]))
    commands.append(("preview-params",
                     [sys.executable, "tools/preview_params.py", "--root", str(root), "--check"]))
    commands.append(("portfolio-schema",
                     [sys.executable, "tools/portfolio_schema.py", "--root", str(root), "--check"]))
    results = []
    for name, command in commands:
        try:
            result = subprocess.run(command, cwd=root, capture_output=True, text=True, check=False)
            code, log = result.returncode, result.stdout + result.stderr
        except OSError as error:
            code, log = 2, str(error)
        write_text(output / f"{name}.log", log)
        results.append({"name": name, "exit_code": code})
        print(f"{name}: {'PASS' if code == 0 else 'FAIL'}", flush=True)
        if code:
            print(log, flush=True)
    passed = all(r["exit_code"] == 0 for r in results) and (not args.ci or not dirty)
    if args.ci and dirty:
        print("working tree is dirty: --ci requires a clean checkout", flush=True)
    report: dict[str, Any] = {"schema_version": 1, "candidate_sha": sha, "dirty": dirty,
                              "mode": "committed" if args.ci else "working-tree",
                              "status": "pass" if passed else "fail", "checks": results,
                              "scope": "Static source and tooling checks only; Excel has not been executed."}
    write_json(output / "static-checks.json", report)
    summary = "# Static checks\n\n" + f"Status: **{report['status'].upper()}**\n\n"
    summary += f"Candidate: `{sha}`; dirty: `{dirty}`\n\n" + report["scope"] + "\n\n"
    summary += "\n".join(f"- {r['name']}: {'PASS' if r['exit_code'] == 0 else 'FAIL'}" for r in results) + "\n"
    write_text(output / "static-checks.md", summary)
    print(f"static-checks: {report['status'].upper()} ({report['scope']})", flush=True)
    return 0 if passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
