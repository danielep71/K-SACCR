"""Start-up support of the desktop preview, with no dependency on PySide6 (#861).

The workbook's Ribbon command Desktop preview runs the preview's script with
``--check`` before it starts the preview: the check imports PySide6 and
looks for the demo data, and its exit code tells the workbook what is
missing. An error while the preview starts is written to a log in the temporary
folder, since the preview runs without a console.
"""
from __future__ import annotations

import importlib
import os
import tempfile
import traceback
from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from types import ModuleType

# The exit codes of --check; M_Main.OpenDesktopPreview maps each to its message.
EXIT_OK = 0
EXIT_NO_PYSIDE6 = 2
EXIT_NO_DATA = 3
EXAMPLES = range(1, 6)
LOG_NAME = "K-SACCR_desktop_preview.log"


def demo_files(root: Path) -> list[Path]:
    """The fixture and expected-result files of the five CRE99 examples the preview shows."""
    files: list[Path] = []
    for n in EXAMPLES:
        files.append(root / "tests" / "fixtures" / f"cre99-example-{n}.json")
        files.append(root / "tests" / "expected" / f"cre99-example-{n}.bcbs.json")
    return files


def check(root: Path, importer: Callable[[str], ModuleType] = importlib.import_module) -> tuple[int, str]:
    """The exit code of --check and a line that says why: PySide6 first, then the demo data."""
    try:
        importer("PySide6.QtWidgets")
    except ImportError as error:
        return EXIT_NO_PYSIDE6, f"PySide6 cannot be imported: {error}"
    missing = [str(path) for path in demo_files(root) if not path.is_file()]
    if missing:
        return EXIT_NO_DATA, "demo data missing: " + ", ".join(missing)
    return EXIT_OK, "ready"


def log_path() -> Path:
    return Path(tempfile.gettempdir()) / LOG_NAME


def log_error(context: str, error: BaseException) -> Path:
    """Append an error and its traceback to the log in the temporary folder, and return its path."""
    path = log_path()
    stamp = datetime.now().isoformat(timespec="seconds")
    lines = traceback.format_exception(type(error), error, error.__traceback__)
    with path.open("a", encoding="utf-8") as handle:
        handle.write(f"{stamp} {context} (process {os.getpid()})\n{''.join(lines)}\n")
    return path
