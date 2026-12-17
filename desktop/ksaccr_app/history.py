"""The recorded runs of the window (#1014): the workbook's RunHistory and ResultsHistory, kept as their files.

The window records a run as the workbook's Record run does: the engine workbook wrote the run's records (its
totals per regime and the detail of its VALID netting sets, ``run_history`` and ``results_history`` of the
result), and recording them replaces the rows of the same reference date and regime in the files of the CSV
contract (version 7, #832 and #1011) that the portfolio file keeps. The files are what the workbook exports and
imports, so the history moves between the window and the workbook unchanged; before a run the window hands them
to the engine, whose report views compare the run with them. Nothing here calculates: every figure is the
engine's. No Qt.
"""
from __future__ import annotations

import sys
from pathlib import Path
from typing import Any, Mapping, Sequence

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "tools") not in sys.path:
    sys.path.insert(0, str(ROOT / "tools"))

import csv_contract  # noqa: E402  The contract's reference implementation, next to the application

from . import portfolio as pf  # noqa: E402

KINDS = ("RunHistory", "ResultsHistory")
TABLES = {"RunHistory": "run_history", "ResultsHistory": "results_history"}
FILE_NAMES = {"RunHistory": "run-history.csv", "ResultsHistory": "results-history.csv"}
RUN_KEY = ("reference_date", "regime")                 # the key of a RunHistory record
DETAIL_KEY = ("reference_date", "regime", "netting_set")

Rows = list[dict[str, str]]


def key(row: Mapping[str, Any], fields: Sequence[str] = RUN_KEY) -> tuple[str, ...]:
    """A record's key as the contract compares keys: folded to upper case."""
    return tuple(csv_contract.fold(str(row.get(name, ""))) for name in fields)


def parse(kind: str, data: bytes, contract: Mapping[str, Any]) -> tuple[Rows, list[pf.Problem]]:
    """The records of a history file, or none with the findings of the contract when it breaks it."""
    rows, findings = csv_contract.validate_records(data, kind, dict(contract))
    problems = [pf.Problem(f.code, kind, f.record, "", f.column, f"line {f.line}: {f.message}" if f.line else f.message)
                for f in findings]
    return ([dict(row) for _, row in rows] if not findings else []), problems


def load(documents: Mapping[str, str], contract: Mapping[str, Any]) -> tuple[dict[str, Rows], list[pf.Problem]]:
    """The recorded runs the portfolio file keeps, by kind; a kind never recorded has no row."""
    found: dict[str, Rows] = {kind: [] for kind in KINDS}
    problems: list[pf.Problem] = []
    for kind in KINDS:
        if documents.get(kind):
            found[kind], more = parse(kind, documents[kind].encode("utf-8"), contract)
            problems += more
    return found, problems


def _contract_row(row: Mapping[str, Any]) -> dict[str, str]:
    return {str(name): "" if value is None else str(value) for name, value in row.items()}


def record(history: Mapping[str, Rows], records: Mapping[str, Sequence[Mapping[str, Any]]]) -> dict[str, Rows]:
    """The history with a run's records: the rows of the run's reference dates and regimes are replaced, in both
    files together, and the rows are kept in date, regime and netting-set order."""
    runs = [_contract_row(row) for row in records.get(TABLES["RunHistory"], [])]
    detail = [_contract_row(row) for row in records.get(TABLES["ResultsHistory"], [])]
    replaced = {key(row) for row in runs}
    merged = {
        "RunHistory": [row for row in history.get("RunHistory", []) if key(row) not in replaced] + runs,
        "ResultsHistory": [row for row in history.get("ResultsHistory", []) if key(row) not in replaced] + detail,
    }
    merged["RunHistory"].sort(key=lambda row: key(row))
    merged["ResultsHistory"].sort(key=lambda row: key(row, DETAIL_KEY))
    return merged


def replaced_keys(history: Mapping[str, Rows], records: Mapping[str, Sequence[Mapping[str, Any]]]) -> list[str]:
    """The recorded runs a record would replace, as ``date regime``: the window asks before it does."""
    new = {key(_contract_row(row)) for row in records.get(TABLES["RunHistory"], [])}
    return [f"{row['reference_date']} {row['regime']}" for row in history.get("RunHistory", []) if key(row) in new]


def _amount(value: Any) -> float:
    try:
        return float(str(value).strip() or 0)
    except ValueError:
        return 0.0


def _agree(total_sum: float, total: float) -> bool:
    """As the workbook's AmountsAgree: within a cent, or within 1E-9 of a total above 10,000,000."""
    return abs(total_sum - total) <= max(0.01, abs(total) * 1e-9)


def detail_problem(history: Mapping[str, Rows]) -> str:
    """Why the ResultsHistory rows do not add up to RunHistory, or "" when they do: the check the workbook's
    import of a ResultsHistory file makes (CORE_Reports.HistoryDetailCheck, only the reference dates and regimes
    the detail holds). Every detail row has its RunHistory row, and for each such row the netting sets number
    its count and their EAD, RC and PFE sum to its totals."""
    totals: dict[tuple[str, ...], Mapping[str, str]] = {}
    for row in history.get("RunHistory", []):
        totals.setdefault(key(row), row)
    sums: dict[tuple[str, ...], list[float]] = {}
    for row in history.get("ResultsHistory", []):
        if key(row) not in totals:
            return f"no RunHistory row for {row.get('reference_date', '')} {row.get('regime', '')}"
        found = sums.setdefault(key(row), [0.0, 0.0, 0.0, 0.0])
        found[0] += 1
        for index, name in enumerate(("ead", "rc", "pfe"), start=1):
            found[index] += _amount(row.get(name))
    for run_key, found in sums.items():
        total = totals[run_key]
        label = f"{total.get('reference_date', '')} {total.get('regime', '')}"
        if found[0] != _amount(total.get("netting_sets")):
            return (f"the netting sets of {label} do not add up to RunHistory: {found[0]:.0f} rows against "
                    f"{total.get('netting_sets', '')} netting sets")
        for index, name in enumerate(("ead", "rc", "pfe"), start=1):
            if not _agree(found[index], _amount(total.get(name))):
                return (f"the netting sets of {label} do not add up to RunHistory: {name.upper()} "
                        f"{found[index]:.2f} against {_amount(total.get(name)):.2f}")
    return ""


def documents(history: Mapping[str, Rows], contract: Mapping[str, Any]) -> dict[str, str]:
    """The history as the text of its files; a kind without rows has an empty text (no file)."""
    return {kind: pf.csv_text(kind, history.get(kind, []), contract) if history.get(kind) else "" for kind in KINDS}


def write_folder(history: Mapping[str, Rows], folder: Path, contract: Mapping[str, Any]) -> dict[str, Path]:
    """Write the files of the history into a folder, for the workbook or for the engine; a kind without rows is
    not written, as the workbook refuses an empty file, and an older file of that kind is removed, so that the
    folder holds the history written and nothing else (Codex, #1031)."""
    written: dict[str, Path] = {}
    for kind, text in documents(history, contract).items():
        path = Path(folder) / FILE_NAMES[kind]
        if text:
            written[kind] = path
            pf._write(path, text)
        else:
            path.unlink(missing_ok=True)
    return written


def read_folder(folder: Path, contract: Mapping[str, Any]) -> tuple[dict[str, Rows] | None, list[pf.Problem]]:
    """The history of the two files of a folder, or None with the findings when a file breaks the contract.
    A folder with RunHistory alone gives a history without detail, as the workbook accepts it."""
    found: dict[str, Rows] = {kind: [] for kind in KINDS}
    problems: list[pf.Problem] = []
    for kind in KINDS:
        path = Path(folder) / FILE_NAMES[kind]
        if not path.is_file():
            continue
        try:
            data = path.read_bytes()
        except OSError as error:
            problems.append(pf.Problem("INPUT-FILE-UNREADABLE", kind, 0, "", "",
                                       f"{path.name} could not be read ({error.strerror or error})"))
            continue
        found[kind], more = parse(kind, data, contract)
        problems += [pf.Problem(p.code, p.kind, p.record, p.key, p.column, f"{path.name} {p.message}")
                     for p in more]
    if not found["RunHistory"] and not problems:
        problems.append(pf.Problem("HISTORY-EMPTY", "RunHistory", 0, "", "",
                                   f"{FILE_NAMES['RunHistory']} is missing or holds no recorded run"))
    # The pair must agree as the workbook's import checks it, or every later run would be refused (Codex, #1031)
    mismatch = "" if problems else detail_problem(found)
    if mismatch:
        problems.append(pf.Problem("HISTORY-DETAIL-MISMATCH", "ResultsHistory", 0, "", "",
                                   f"{FILE_NAMES['ResultsHistory']}: {mismatch}"))
    return (None if problems else found), problems


def detail_of(history: Mapping[str, Rows], reference_date: str, regime: str) -> Rows:
    """The netting sets recorded with one run and regime."""
    wanted = key({"reference_date": reference_date, "regime": regime})
    return [row for row in history.get("ResultsHistory", []) if key(row) == wanted]
