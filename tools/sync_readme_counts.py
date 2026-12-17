#!/usr/bin/env python3
"""Write the test counts of README.md from the Excel evidence policy (#1022).

The policy, .github/excel-evidence-policy.json, is the one source of the suite
counts. This tool writes them where the README shows them, so that a pull
request that changes a suite edits the policy and runs this tool, with no hand
edit of a number:

- the Excel suites and Regression badges;
- the Testing row of the capability table, with the number of suites in words;
- the cases and checks of each suite row, and the total row;
- the cases and checks of each line of the sample Test_RunAll summary, and its
  RESULT line. The timings of the sample are left as they are: they come from a
  run, not from the policy.

What the tool cannot write stays by hand: the description of a new suite, which
needs a row of its own, and the timings. ``--check`` fails, writing nothing,
when the README differs from what the policy gives; tools/check_excel_evidence.py
then names the first difference.
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from typing import Any

import check_excel_evidence as evidence

README = "README.md"
NUMBER_WORDS = ("zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten",
                "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen", "seventeen",
                "eighteen", "nineteen", "twenty", "twenty-one", "twenty-two", "twenty-three",
                "twenty-four", "twenty-five", "twenty-six", "twenty-seven", "twenty-eight",
                "twenty-nine", "thirty")


def counts(policy: dict[str, Any]) -> tuple[list[tuple[str, int, int]], int, int, int]:
    """The suite rows (name, cases, 64-bit checks) in policy order, and the number of suites, cases and checks.

    The harness comes first, with its cases and assertions, as the README lists it."""
    rows = [(policy["entry_point"].split(".")[0], len(policy["cases"]), policy["assertions"])]
    rows += [(spec["entry_point"].split(".")[0], spec["cases"], spec["checks"]["64-bit"])
             for spec in policy["suites"]]
    return rows, len(rows), sum(row[1] for row in rows), sum(row[2] for row in rows)


def words(number: int) -> str:
    """The number as the README writes it at the start of a sentence: Sixteen, or digits past thirty."""
    return NUMBER_WORDS[number].capitalize() if number < len(NUMBER_WORDS) else str(number)


def rewrite(text: str, policy: dict[str, Any]) -> str:
    """The README text with every count the policy gives."""
    rows, suites, cases, checks = counts(policy)
    by_name = {name: (row_cases, row_checks) for name, row_cases, row_checks in rows}
    # The two badges: Excel_suites-16%2F16_PASS and Regression-657_cases_%C2%B7_3078_checks.
    text = re.sub(r"(badge/Excel_suites-)[^-?)]+", rf"\g<1>{suites}%2F{suites}_PASS", text)
    text = re.sub(r"(badge/Regression-)[^-?)]+", rf"\g<1>{cases}_cases_%C2%B7_{checks}_checks", text)
    # The Testing row: "Sixteen Excel suites (657 cases, 3078 checks), ...".
    text = re.sub(r"^( {0,3}\|[ \t]*Testing[ \t]*\|[ \t]*)\w[\w-]*( Excel suites \()[^()\n]*(\))",
                  lambda m: f"{m.group(1)}{words(suites)}{m.group(2)}{cases} cases, {checks} checks{m.group(3)}",
                  text, flags=re.MULTILINE)
    # The rows of the suite table, then its total: only the two number columns change.
    text = re.sub(r"^( {0,3}\| `(TEST_\w+)` \|.*\| )(\d+)( \| )(\d+)( \|)$",
                  lambda m: (m.group(0) if m.group(2) not in by_name else
                             f"{m.group(1)}{by_name[m.group(2)][0]}{m.group(4)}{by_name[m.group(2)][1]}{m.group(6)}"),
                  text, flags=re.MULTILINE)
    text = re.sub(r"^( {0,3}\|[ \t]*\*\*Total\*\*[ \t]*\|)(.*)\|$",
                  lambda m: f"{m.group(1)} | **{cases}** | **{checks}** |", text, flags=re.MULTILINE)
    # The sample summary: each PASS line keeps its status, its other fields and its timing.
    text = re.sub(r"^(  PASS  (TEST_\w+) +)(.+?)(  \([0-9.,]+ s\)[ \t]*)$",
                  lambda m: (m.group(0) if m.group(2) not in by_name else
                             m.group(1) + re.sub(r"\bcases=\d+; (checks|assertions)=\d+;",
                                                 lambda f: f"cases={by_name[m.group(2)][0]}; "
                                                           f"{f.group(1)}={by_name[m.group(2)][1]};",
                                                 m.group(3), count=1) + m.group(4)),
                  text, flags=re.MULTILINE)
    return re.sub(r"^(RESULT=)\w+; suites=[^;]*; passed=[^;]*; failed=[^;]*;",
                  rf"\g<1>PASS; suites={suites}; passed={suites}; failed=0;", text, flags=re.MULTILINE)


def main(arguments: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--check", action="store_true", help="fail if the README differs, and write nothing")
    options = parser.parse_args(arguments)
    root = options.root.resolve()
    try:
        policy = evidence.parse_policy((root / evidence.POLICY).read_bytes())
        path = root / README
        current = path.read_bytes().decode("utf-8")
    except (OSError, ValueError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2
    # Compare on LF, keep the file's own line endings when writing.
    newline = "\r\n" if "\r\n" in current else "\n"
    expected = rewrite(current.replace("\r\n", "\n"), policy)
    if expected == current.replace("\r\n", "\n"):
        print("README test counts match the Excel evidence policy")
        return 0
    if options.check:
        print("README test counts differ from the Excel evidence policy; run python tools/sync_readme_counts.py")
        return 1
    path.write_bytes(expected.replace("\n", newline).encode("utf-8"))
    print(f"wrote {README}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
