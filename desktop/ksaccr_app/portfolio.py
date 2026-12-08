"""The portfolio the input screens edit: counterparties, netting sets and trades as the CSV contract defines them (#697).

The portfolio is a folder of the contract's CSV files, the files a run reads. Every check is the contract's own,
made by its reference implementation (``tools/csv_contract.py`` on ``docs/csv/contract.json``), the same that pins
the workbook's reader: the fields, the rules between the fields of a record, the keys, and the rules between
records. Nothing here calculates an exposure, and no rule is written here a second time.

A file is imported as a whole or not at all. A record that breaks the contract is not stored. A netting set or a
counterparty that another record refers to is not deleted or renamed. The whole portfolio is checked on demand, and
its economic-trade rules, which only hold once every leg is in, are told there rather than at each record.
"""
from __future__ import annotations

import os
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Mapping, Sequence

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "tools") not in sys.path:
    sys.path.insert(0, str(ROOT / "tools"))

import csv_contract  # noqa: E402  The contract's reference implementation, next to the application

KINDS = ("Counterparties", "NettingSets", "Trades")
FILE_NAMES = {"NettingSets": "netting-sets.csv", "Trades": "trades.csv", "Counterparties": "counterparties.csv"}
TITLES = {"Counterparties": "Counterparties", "NettingSets": "Netting sets", "Trades": "Trades"}
ERROR, WARNING = "ERROR", "WARNING"
# A netting set naming a counterparty that is not on Counterparties: the engine's own warning, its EAD unaffected.
NS_COUNTERPARTY_UNKNOWN = "NS-COUNTERPARTY-UNKNOWN"


@dataclass(frozen=True)
class Problem:
    """A finding about the portfolio: a machine-readable code, where it is, and what to do, in words."""

    code: str
    kind: str
    record: int        # 1-based position in its file; 0 for the file itself
    key: str
    column: str
    message: str
    severity: str = ERROR

    def text(self, contract: Mapping[str, Any] | None = None) -> str:
        """The finding as one line: code, where, what is wrong."""
        where = TITLES.get(self.kind, self.kind)
        if self.key:
            where += f" {self.key}"
        elif self.record:
            where += f" record {self.record}"
        if self.column:
            where += f", {label(self.kind, self.column, contract)}"
        return f"{self.code}: {where}: {self.message}"


def load_contract() -> dict[str, Any]:
    return csv_contract.load_contract(ROOT)


def columns(kind: str, contract: Mapping[str, Any]) -> list[dict[str, Any]]:
    """The contract's columns of a file, in its order."""
    return list(contract["files"][kind]["columns"])


def label(kind: str, name: str, contract: Mapping[str, Any] | None = None) -> str:
    """The column's header on the workbook sheet, as users know it; the CSV name when it is unknown."""
    data = contract if contract is not None else load_contract()
    for column in data["files"].get(kind, {}).get("columns", []):
        if column["name"] == name:
            return str(column["sheet_header"])
    return name


def key_column(kind: str, contract: Mapping[str, Any]) -> str:
    return str(contract["files"][kind]["key"])


def explain(code: str, contract: Mapping[str, Any]) -> str:
    """What a code means, from the contract's list of errors."""
    return str(contract.get("errors", {}).get(code, ""))


def _encode_field(value: str) -> str:
    if any(char in value for char in ';"\r\n') or value != value.strip():
        return '"' + value.replace('"', '""') + '"'
    return value


def csv_text(kind: str, rows: Sequence[Mapping[str, str]], contract: Mapping[str, Any]) -> str:
    """A file of the contract: the header of its current version, then one record per row, LF line ends."""
    names = [column["name"] for column in columns(kind, contract)]
    lines = [csv_contract.DELIMITER.join(names)]
    lines += [csv_contract.DELIMITER.join(_encode_field(row.get(name, "")) for name in names) for row in rows]
    return "\n".join(lines) + "\n"


def _write(path: Path, text: str) -> None:
    """Through a temporary file, so that an interrupted write leaves the earlier file whole."""
    _write_bytes(path, text.encode("utf-8"))


def _write_bytes(path: Path, data: bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_bytes(data)
    os.replace(temporary, path)


class Portfolio:
    """The records of the three input files, as text keyed by the contract's column names."""

    def __init__(self, contract: Mapping[str, Any] | None = None) -> None:
        self.contract: Mapping[str, Any] = contract if contract is not None else load_contract()
        self.rows: dict[str, list[dict[str, str]]] = {kind: [] for kind in KINDS}

    # -- reading and writing ------------------------------------------------------------------------
    @classmethod
    def from_folder(cls, folder: Path, contract: Mapping[str, Any] | None = None,
                    strict: bool = True) -> tuple[Portfolio | None, list[Problem]]:
        """The portfolio of a folder, or ``None`` with the findings when a file breaks the contract.

        A missing file is an empty one. A file is read as the workbook reads it: accepted or rejected as a whole,
        an earlier version's header included, its missing columns blank. ``strict`` (an import) also rejects the
        folder when a rule between records fails; without it (the application's own folder, saved one record at a
        time) the portfolio opens with those findings, so that an entry in progress can be finished.
        """
        portfolio = cls(contract)
        problems: list[Problem] = []
        for kind in KINDS:
            path = Path(folder) / FILE_NAMES[kind]
            if not path.is_file():
                continue
            try:
                data = path.read_bytes()
            except OSError as error:
                problems.append(Problem("INPUT-FILE-UNREADABLE", kind, 0, "", "", f"{path.name} could not be read "
                                        f"({error.strerror or error})"))
                continue
            rows, findings = csv_contract.validate_records(data, kind, dict(portfolio.contract))
            problems += [Problem(f.code, kind, f.record, "", f.column,
                                 f"{path.name} line {f.line}: {f.message}" if f.line else f"{path.name}: {f.message}")
                         for f in findings]
            portfolio.rows[kind] = [dict(row) for _, row in rows]
        if any(p.severity == ERROR for p in problems):
            return None, problems
        problems += portfolio.relations()
        if strict and any(p.severity == ERROR for p in problems):
            return None, problems
        return portfolio, problems

    def write_folder(self, folder: Path) -> dict[str, Path]:
        """Write the three files of the contract; returns them by kind, as a run request names its inputs.

        All or none: every file is rendered first, and when writing one fails, the files already written are
        put back as they were (or removed, when there was none), so that the folder never mixes the old
        portfolio with the new. The error is then raised again.
        """
        paths = {kind: Path(folder) / FILE_NAMES[kind] for kind in KINDS}
        texts = {kind: csv_text(kind, self.rows[kind], self.contract) for kind in KINDS}
        before = {kind: path.read_bytes() if path.is_file() else None for kind, path in paths.items()}
        done: list[str] = []
        try:
            for kind in KINDS:
                _write(paths[kind], texts[kind])
                done.append(kind)
        except BaseException:
            for kind in reversed(done):
                try:
                    old = before[kind]
                    if old is None:
                        paths[kind].unlink(missing_ok=True)
                    else:
                        _write_bytes(paths[kind], old)
                except OSError:
                    pass    # the first error is the one to report
            raise
        return dict(paths)

    # -- records ------------------------------------------------------------------------------------
    def key_of(self, kind: str, row: Mapping[str, str]) -> str:
        return row.get(key_column(kind, self.contract), "")

    def blank_record(self, kind: str) -> dict[str, str]:
        return {column["name"]: "" for column in columns(kind, self.contract)}

    def find(self, kind: str, key: str) -> int | None:
        folded = csv_contract.fold(key)
        for index, row in enumerate(self.rows[kind]):
            if csv_contract.fold(self.key_of(kind, row)) == folded:
                return index
        return None

    def check_record(self, kind: str, row: Mapping[str, str], replacing: int | None = None) -> list[Problem]:
        """The findings about one record, judged among the other records of its file and, for a trade or a
        netting set, against the records it refers to. A record with an ERROR is not stored."""
        record = {column["name"]: str(row.get(column["name"], "")) for column in columns(kind, self.contract)}
        others = [r for i, r in enumerate(self.rows[kind]) if i != replacing]
        staged = [(0, r) for r in others] + [(0, record)]
        position = len(staged)
        findings = csv_contract.check_staged(kind, staged, dict(self.contract))
        key = self.key_of(kind, record)
        problems = [Problem(f.code, kind, position, key, f.column, f.message) for f in findings
                    if f.record == position or f.record == 0]
        if kind == "Trades" and record.get("netting_set_id") and \
                self.find("NettingSets", record["netting_set_id"]) is None:
            problems.append(Problem(self._portfolio_code("netting-set-known"), kind, position, key, "netting_set_id",
                                    f"netting set {record['netting_set_id']!r} is not on Netting sets: add it first"))
        if kind == "NettingSets" and record.get("counterparty_id") and \
                self.find("Counterparties", record["counterparty_id"]) is None:
            problems.append(Problem(NS_COUNTERPARTY_UNKNOWN, kind, position, key, "counterparty_id",
                                    f"counterparty {record['counterparty_id']!r} is not on Counterparties; "
                                    "the EAD is unaffected", WARNING))
        if replacing is not None:
            problems += self._rename_problems(kind, replacing, key, position)
        return problems

    def _portfolio_code(self, rule: str) -> str:
        for item in self.contract["portfolio_rules"]:
            if item["id"] == rule:
                return str(item["code"])
        raise KeyError(rule)

    def _referrers(self, kind: str, key: str) -> list[str]:
        """The keys of the records that refer to a netting set or a counterparty."""
        folded = csv_contract.fold(key)
        if kind == "NettingSets":
            return [r["trade_id"] for r in self.rows["Trades"] if csv_contract.fold(r["netting_set_id"]) == folded]
        if kind == "Counterparties":
            return [r["netting_set_id"] for r in self.rows["NettingSets"]
                    if r.get("counterparty_id") and csv_contract.fold(r["counterparty_id"]) == folded]
        return []

    def _rename_problems(self, kind: str, index: int, key: str, position: int) -> list[Problem]:
        old = self.key_of(kind, self.rows[kind][index])
        if csv_contract.fold(old) == csv_contract.fold(key):
            return []
        referrers = self._referrers(kind, old)
        if not referrers:
            return []
        what = "trades" if kind == "NettingSets" else "netting sets"
        return [Problem("INPUT-KEY-REFERENCED", kind, position, key, key_column(kind, self.contract),
                        f"{old!r} cannot be renamed: {len(referrers)} {what} refer to it "
                        f"({', '.join(referrers[:5])}{', ...' if len(referrers) > 5 else ''})")]

    def put(self, kind: str, row: Mapping[str, str], replacing: int | None = None) -> list[Problem]:
        """Store a record, new or in place of the one at ``replacing``, unless it has an ERROR; the findings."""
        problems = self.check_record(kind, row, replacing)
        if any(p.severity == ERROR for p in problems):
            return problems
        record = {column["name"]: str(row.get(column["name"], "")) for column in columns(kind, self.contract)}
        if replacing is None:
            self.rows[kind].append(record)
        else:
            self.rows[kind][replacing] = record
        return problems

    def delete(self, kind: str, index: int) -> str:
        """Delete a record unless another refers to it; the reason in words when it is kept."""
        key = self.key_of(kind, self.rows[kind][index])
        referrers = self._referrers(kind, key)
        if referrers:
            what = "trades" if kind == "NettingSets" else "netting sets"
            return (f"{key} is kept: {len(referrers)} {what} refer to it "
                    f"({', '.join(referrers[:5])}{', ...' if len(referrers) > 5 else ''}). "
                    f"Move or delete them first.")
        del self.rows[kind][index]
        return ""

    # -- the whole portfolio ------------------------------------------------------------------------
    def relations(self) -> list[Problem]:
        """The rules between records: each trade's netting set and the legs of economic trades (the contract's
        portfolio rules), and each netting set's counterparty (a warning, as the engine gives it)."""
        trades = [(0, row) for row in self.rows["Trades"]]
        known = [self.key_of("NettingSets", row) for row in self.rows["NettingSets"]]
        problems = [Problem(f.code, "Trades", f.record, trades[f.record - 1][1]["trade_id"] if f.record else "",
                            f.column, f.message)
                    for f in csv_contract.check_portfolio(trades, known, dict(self.contract))]
        for position, row in enumerate(self.rows["NettingSets"], start=1):
            if row.get("counterparty_id") and self.find("Counterparties", row["counterparty_id"]) is None:
                problems.append(Problem(NS_COUNTERPARTY_UNKNOWN, "NettingSets", position, row["netting_set_id"],
                                        "counterparty_id", f"counterparty {row['counterparty_id']!r} is not on "
                                        "Counterparties; the EAD is unaffected", WARNING))
        return problems

    def check(self) -> list[Problem]:
        """Every finding of the portfolio: each file's records and keys, then the rules between records."""
        problems: list[Problem] = []
        for kind in KINDS:
            staged = [(0, row) for row in self.rows[kind]]
            for f in csv_contract.check_staged(kind, staged, dict(self.contract)):
                key = self.key_of(kind, staged[f.record - 1][1]) if 0 < f.record <= len(staged) else ""
                problems.append(Problem(f.code, kind, f.record, key, f.column, f.message))
        return problems + self.relations()

    def counts(self) -> dict[str, int]:
        return {kind: len(self.rows[kind]) for kind in KINDS}
