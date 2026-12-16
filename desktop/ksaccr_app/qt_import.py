"""Why PySide6 cannot be imported, in words (#1012).

The desktop application and the preview's ``--check`` both start by importing PySide6. A failed import used to
be reported as "PySide6 is not installed" whatever the cause: a damaged install, where an upgrade had left the
``PySide6`` folder without its ``__init__.py`` (Python then imports a namespace package and ``QtCore`` cannot
load), sent the user to install a package that was already there. This module tells the three cases apart and
names the Python that was used. It needs no Qt, and it imports Qt only through the importer it is given.
"""
from __future__ import annotations

import importlib
import importlib.util
import sys
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from importlib.machinery import ModuleSpec
from types import ModuleType

# The modules the application imports first; the first that fails is the one reported.
QT_MODULES = ("PySide6.QtCore", "PySide6.QtGui", "PySide6.QtWidgets")
# The packages of one PySide6 install, in the order pip removes them before a reinstall.
QT_PACKAGES = ("PySide6", "PySide6_Addons", "PySide6_Essentials", "shiboken6")

MISSING = "missing"    # the package is not there: install it
DAMAGED = "damaged"    # a folder named PySide6 without __init__.py: a broken upgrade, reinstall
FAILED = "failed"      # the package is there and an import still raises: reinstall too


@dataclass(frozen=True)
class QtImportProblem:
    """What went wrong with the import, and what was found of the package."""

    kind: str                  # MISSING, DAMAGED or FAILED
    module: str                # the module whose import raised
    error: str                 # the exception's type and message
    package_file: str | None   # PySide6's __init__.py, when the package is a regular one
    package_folders: tuple[str, ...]    # the folders Python takes for PySide6 when there is no __init__.py


Locator = Callable[[str], ModuleSpec | None]


def _find_spec(name: str) -> ModuleSpec | None:
    """Where Python would find a package, without importing it; ``None`` when it finds nothing."""
    try:
        return importlib.util.find_spec(name)
    except (ImportError, ValueError):
        return None


def diagnose(importer: Callable[[str], ModuleType] = importlib.import_module,
             locate: Locator = _find_spec,
             modules: Sequence[str] = QT_MODULES) -> QtImportProblem | None:
    """``None`` when every module imports, else the problem of the first that does not.

    Any exception of the import counts, not only ``ImportError``: a Qt library that loads badly can raise
    ``OSError`` or another error, and the user needs its text as much. The importer and the locator are
    parameters so that a test replaces them.
    """
    for module in modules:
        try:
            importer(module)
        except Exception as error:    # noqa: BLE001 - whatever the import raises is the finding
            return _problem(module, error, locate)
    return None


def _problem(module: str, error: Exception, locate: Locator) -> QtImportProblem:
    text = f"{type(error).__name__}: {error}"
    spec = locate("PySide6")
    if spec is None:
        return QtImportProblem(MISSING, module, text, None, ())
    if spec.origin and spec.origin not in ("namespace", "built-in", "frozen"):
        return QtImportProblem(FAILED, module, text, spec.origin, ())
    folders = tuple(str(folder) for folder in (spec.submodule_search_locations or ()))
    return QtImportProblem(DAMAGED, module, text, None, folders)


def command(executable: str) -> str:
    """The Python as a command to paste: bare when its path has no space, else quoted for PowerShell.

    PowerShell takes a quoted path followed by arguments for an expression and needs ``&`` before it; cmd.exe
    does not accept the ``&``, so the report says so when it is used.
    """
    return f'& "{executable}"' if any(char.isspace() for char in executable) else executable


def reinstall_commands(executable: str) -> tuple[str, str]:
    """The two commands that remove every Qt package of the Python and install PySide6 again."""
    python = command(executable)
    return (f"{python} -m pip uninstall -y {' '.join(QT_PACKAGES)}", f"{python} -m pip install PySide6")


def _cmd_note(executable: str) -> str:
    """A line for cmd.exe users when the commands start with ``&``, else nothing."""
    return "(In cmd.exe, leave out the leading &.)" if command(executable) != executable else ""


def report(problem: QtImportProblem, executable: str | None = None, version: str | None = None) -> str:
    """The text printed when PySide6 cannot be used: the Python in use, the error, what was found, the next step."""
    python = executable if executable is not None else sys.executable
    number = version if version is not None else sys.version.split()[0]
    lines = [f"PySide6 cannot be imported ({problem.module}).",
             f"Python in use: {python} (version {number})",
             f"Error: {problem.error}"]
    if problem.kind == MISSING:
        lines.append("PySide6 was not found by this Python.")
        lines.append("Next step: install it with this Python:")
        lines.append(f"  {command(python)} -m pip install PySide6")
        lines.append(_cmd_note(python))
        return "\n".join(line for line in lines if line)
    if problem.kind == DAMAGED:
        where = ", ".join(problem.package_folders) or "an unknown folder"
        lines.append(f"PySide6 is a folder without __init__.py ({where}): a damaged install, usually after an "
                     "upgrade that did not finish.")
    else:
        lines.append(f"PySide6 was found: {problem.package_file}")
    uninstall, install = reinstall_commands(python)
    lines.append("Next step: remove every Qt package of this Python, then install PySide6 again:")
    lines.append(f"  {uninstall}")
    lines.append(f"  {install}")
    lines.append(_cmd_note(python))
    return "\n".join(line for line in lines if line)


def check_and_report(importer: Callable[[str], ModuleType] = importlib.import_module,
                     locate: Locator = _find_spec) -> str | None:
    """The report to print when PySide6 cannot be used, or ``None`` when it can."""
    problem = diagnose(importer, locate)
    return None if problem is None else report(problem)
