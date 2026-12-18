#!/usr/bin/env python3
"""Check that no tracked text file names a workstation folder or a user's home folder (#1015)."""
from __future__ import annotations

import re
import sys
from pathlib import Path
from typing import Any

from _gatelib import parse_report_args, run_gate, tracked_files

# A Windows path whose first folder is a user's or a workstation's own
# (a Users or Dev folder at the root of a drive, either slash), or a Unix
# home folder. Generic folders such as a path\to checkout or ProgramData are
# not matched.
LOCAL_PATH = re.compile(
    r"\b[A-Za-z]:[\\/]+(?i:Users|Dev|Documents and Settings)[\\/]+[^\s\"'`<>|]*"
    r"|(?<![\w.])/(?:home|Users)/[A-Za-z0-9._-]+"
)
# Punctuation that ends a sentence is not part of the path.
TRAILING = ".,;:)"
# The legitimate cases found on 2026-12-16, by file: the text each may hold.
# A file is allowed only these exact matches; anything else in it is reported.
# The texts are built from parts so that this file names no local folder itself.
DRIVE = "C:"
ALLOWED: dict[str, tuple[str, ...]] = {
    # The example folder of the message that asks for the checkout folder.
    "src/workbook/M_Main.bas": (DRIVE + "\\Dev\\K-SACCR",),
    # Invented user paths of test fixtures.
    "tools/test_qt_import.py": (DRIVE + "\\Users\\Jane",),
    "tools/test_quick_check_script.py": (DRIVE + "\\Users\\bob\\Temp", DRIVE + "\\Users\\"),
    "tools/test_desktop_settings.py": (DRIVE + "/" + "Users/u/AppData/Roaming", "/" + "home/u"),
    # The comment that describes how the quick check masks user names.
    "tools/Run-SACCR-QuickCheck.ps1": (DRIVE + "\\Users\\name\\",),
}
# Binary files, and text that is not authored here, are not read.
SKIPPED_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".ico", ".pdf", ".xlsx", ".xlsm", ".xlsb",
                    ".xltx", ".xltm", ".zip", ".bin", ".frx", ".db", ".sqlite"}


def findings_in(path: str, text: str) -> list[str]:
    """Return one finding per local path in ``text`` that the allowlist does not name."""
    allowed = ALLOWED.get(path, ())
    found = []
    for number, line in enumerate(text.splitlines(), start=1):
        for match in LOCAL_PATH.finditer(line):
            local = match[0].rstrip(TRAILING)
            if local not in allowed:
                found.append(f"{path}:{number}: names a local folder ({local}); "
                             "use a generic one such as C:\\path\\to\\K-SACCR")
    return found


def run_check(root: Path) -> dict[str, Any]:
    findings: list[str] = []
    files = 0
    for path in sorted(tracked_files(root)):
        if Path(path).suffix.lower() in SKIPPED_SUFFIXES:
            continue
        try:
            raw = (root / path).read_bytes()
        except OSError:
            continue
        if b"\0" in raw:
            continue
        files += 1
        findings.extend(findings_in(path, raw.decode("utf-8", errors="replace")))
    return {"schema_version": 1, "status": "fail" if findings else "pass",
            "files": files, "findings": findings}


def markdown_report(report: dict[str, Any]) -> str:
    lines = [f"Local paths: {report['status'].upper()} ({report['files']} text file(s))"]
    lines.extend(report["findings"])
    return "\n".join(lines) + "\n"


def main() -> int:
    options = parse_report_args(sys.argv[1:], description=__doc__)
    return run_gate(options, build=lambda: run_check(options.root.resolve()),
                    markdown=markdown_report, errors=(OSError, RuntimeError, ValueError))


if __name__ == "__main__":
    raise SystemExit(main())
