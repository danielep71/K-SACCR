"""The portfolio database of the desktop application (#865): one SQLite file per portfolio.

The file holds the records of the CSV contract's files (counterparties, netting sets, trades and the bank's own
figures) and the runs made on them. Its tables, keys and foreign keys follow from the contract
(``docs/csv/contract.json``): one table per file, one text column per contract column, the file's key as primary
key, and a foreign key for every reference the contract marks ``"database": "enforced"``. The workbook, the CSV
files and the database therefore share one definition, and ``tools/portfolio_schema.py`` fails the gate when the
committed schema (``docs/desktop/portfolio-schema.sql``) differs from the one the contract gives.

Values are kept as the contract's text, exactly as a CSV file holds them, so that a portfolio moves between the
workbook, its CSV files and the database without loss. The contract's reference implementation checks each
value before it is stored; the database adds what it can enforce on its own: primary keys, enforced foreign keys
(``PRAGMA foreign_keys = ON`` on every connection), ``CHECK`` constraints on the required, coded, flag,
currency, country, LEI and date fields, and indexes on the referring columns. Keys compare as the contract
compares them, folded to upper case (``csv_contract.fold``): each table keeps its folded key next to the key as
given, and a reference points at the folded key.

The schema has a version (``PRAGMA user_version``). A file of an earlier version is copied aside and migrated
when it is opened; a file of a later version, or a file that is not a K-SACCR portfolio, is refused. A change of
the contract (a new column, a new allowed value) rebuilds the tables it touches with their records, under the
foreign keys, in one transaction.

No Qt and no SA-CCR arithmetic here.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import shutil
import sqlite3
import sys
import zlib
from pathlib import Path
from typing import Any, Callable, Mapping, Sequence

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "tools") not in sys.path:
    sys.path.insert(0, str(ROOT / "tools"))

import csv_contract  # noqa: E402  The contract's reference implementation, next to the application
from ksaccr_engine.contract import INPUT_KINDS, RunResult  # noqa: E402

from .run_service import FINAL_STATES, RunRecord  # noqa: E402

SCHEMA_VERSION = 2
APPLICATION_ID = 0x4B534352              # "KSCR" in the file header: the file is a K-SACCR portfolio
FORMAT = "ksaccr-portfolio"
SUFFIX = ".sqlite"
SQLITE_HEADER = b"SQLite format 3\x00"
# The contract's files kept in the database, parents before the files that refer to them, and their tables.
# RunHistory and ResultsHistory, the workbook's recorded run totals and their netting-set detail, have no table of
# their own: the database keeps each as the text of its CSV file (``history``, schema version 2, #1014).
TABLES = {"Counterparties": "counterparties", "NettingSets": "netting_sets", "Trades": "trades",
          "BankNettingSets": "bank_netting_sets", "BankTrades": "bank_trades"}
KINDS = tuple(TABLES)
POSITION = "position"                    # the record's place in its file, from 1: the order a CSV file keeps
KEY = "record_key"                       # the record's key folded, as the contract compares keys
META = "ksaccr_meta"
RUN_TABLES = ("runs", "run_inputs", "run_parameters", "history")
HISTORY_KINDS = ("RunHistory", "ResultsHistory")
PARAMETER_SOURCES = ("setting", "request", "used")
# The contract's patterns that a GLOB can state; any other pattern makes the schema fail, so that a change of
# the contract cannot pass unnoticed.
GLOBS = {
    "currency": ("^[A-Z]{3}$", "[A-Z][A-Z][A-Z]"),
    "country": ("^[A-Z]{2}$", "[A-Z][A-Z]"),
    "lei": ("^[A-Z0-9]{18}[0-9]{2}$", "[A-Z0-9]" * 18 + "[0-9][0-9]"),
}
DATE_GLOB = "[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]"
NUMBER_CHARACTERS = {"integer": "0-9-", "number": "0-9.eE+-"}
NOT_ASCII = "*[^ -~]*"                   # a text with a character outside printable ASCII

# Codes of the store's findings, as StoreError carries them.
STORE_NOT_PORTFOLIO = "STORE-NOT-PORTFOLIO"
STORE_NEWER = "STORE-NEWER-VERSION"
STORE_UNREADABLE = "STORE-UNREADABLE"
STORE_CONSTRAINT = "STORE-CONSTRAINT"
STORE_MIGRATION = "STORE-MIGRATION"
STORE_RUN = "STORE-RUN"


class _Retry(Exception):
    """An update of ``save`` collided with a key; the whole table is written instead."""


class StoreError(Exception):
    """The database refused an operation: a code and what happened, in words. Nothing was changed."""

    def __init__(self, code: str, message: str) -> None:
        super().__init__(f"{code}: {message}")
        self.code = code
        self.message = message


# -- the schema, from the contract ----------------------------------------------------------------------------
def quote(name: str) -> str:
    return '"' + name.replace('"', '""') + '"'


def literal(text: str) -> str:
    return "'" + text.replace("'", "''") + "'"


def reference_column(column: str) -> str:
    """The column that holds the folded key a referring column names."""
    return f"{column}_key"


def enforced_references(kind: str, contract: Mapping[str, Any]) -> list[dict[str, Any]]:
    """The references of a file that the database enforces with a foreign key."""
    return [reference for reference in contract["files"][kind].get("foreign_keys", [])
            if reference.get("database") == "enforced"]


def key_column(kind: str, contract: Mapping[str, Any]) -> str:
    key = contract["files"][kind]["key"]
    if not isinstance(key, str):
        raise ValueError(f"{kind}: a key of several columns has no table")
    return key


def column_checks(column: Mapping[str, Any], types: Mapping[str, Any]) -> list[str]:
    """The CHECK conditions of one contract column, stored as text."""
    name, kind, required = quote(column["name"]), column["type"], bool(column.get("required"))
    checks = [f"typeof({name}) = 'text'"]
    if required:
        checks.append(f"{name} <> ''")
    blank = "" if required else f"{name} = '' OR "
    limit = types.get(kind, {}).get("max_length")
    if limit is not None:
        checks.append(f"length({name}) <= {int(limit)}")
    if kind == "id":
        checks += [f"instr({name}, {literal(char)}) = 0" for char in types["id"]["forbidden"]]
    if kind in ("code", "flag"):
        allowed = list(column.get("allowed", types["flag"]["allowed"] if kind == "flag" else []))
        if allowed:
            values = ([] if required else [""]) + allowed
            checks.append(f"{name} IN ({', '.join(literal(value) for value in values)})")
    elif kind in GLOBS:
        pattern, glob = GLOBS[kind]
        if types[kind]["pattern"] != pattern:
            raise ValueError(f"the contract's {kind} pattern {types[kind]['pattern']!r} has no GLOB here")
        checks.append(f"({blank}{name} GLOB {literal(glob)})")
    elif kind == "date":
        limits = types["date"]
        checks.append(f"({blank}({name} GLOB {literal(DATE_GLOB)} AND {name} BETWEEN {literal(limits['min'])} "
                      f"AND {literal(limits['max'])}))")
    elif kind in NUMBER_CHARACTERS:
        checks.append(f"({blank}{name} NOT GLOB {literal('*[^' + NUMBER_CHARACTERS[kind] + ']*')})")
    return checks


def table_statements(kind: str, contract: Mapping[str, Any], table: str | None = None) -> list[str]:
    """The CREATE TABLE and CREATE INDEX statements of a contract file's table, under ``table`` when given."""
    spec, types = contract["files"][kind], contract["types"]
    name = table or TABLES[kind]
    key = key_column(kind, contract)
    reserved = [csv_contract.fold(word) for word in spec.get("reserved_keys", [])]
    key_check = f"typeof({KEY}) = 'text' AND {KEY} <> ''"
    if reserved:
        key_check += f" AND {KEY} NOT IN ({', '.join(literal(word) for word in reserved)})"
    lines = [f"{POSITION} INTEGER NOT NULL UNIQUE CHECK (typeof({POSITION}) = 'integer' AND {POSITION} > 0)",
             f"{KEY} TEXT NOT NULL PRIMARY KEY CHECK ({key_check})"]
    columns = {column["name"]: column for column in spec["columns"]}
    pairs = []
    for reference in enforced_references(kind, contract):
        column = reference["column"]
        target = TABLES[reference["references"]]
        null = " NOT NULL" if columns[column].get("required") else ""
        lines.append(f"{reference_column(column)} TEXT{null} REFERENCES {target} ({KEY})")
        pairs.append(column)
    for column in spec["columns"]:
        checks = " AND ".join(column_checks(column, types))
        lines.append(f"{quote(column['name'])} TEXT NOT NULL DEFAULT '' CHECK ({checks})")
    # The folded key is the key in upper case; SQLite's upper() folds ASCII only, so a key with another
    # character is left to csv_contract.fold, which the store calls.
    lines.append(f"CHECK ({KEY} = upper({quote(key)}) OR {quote(key)} GLOB {literal(NOT_ASCII)})")
    for column in pairs:
        folded = reference_column(column)
        lines.append(f"CHECK (({quote(column)} = '') = ({folded} IS NULL))")
        lines.append(f"CHECK ({folded} IS NULL OR {folded} = upper({quote(column)}) OR {quote(column)} GLOB "
                     f"{literal(NOT_ASCII)})")
    statements = [f"CREATE TABLE {name} (\n    " + ",\n    ".join(lines) + "\n)"]
    for column in pairs:
        statements.append(f"CREATE INDEX {name}_{reference_column(column)} ON {name} ({reference_column(column)})")
    return statements


def stored_columns(kind: str, contract: Mapping[str, Any]) -> list[str]:
    """Every column of a contract file's table, in its order."""
    return ([POSITION, KEY] + [reference_column(r["column"]) for r in enforced_references(kind, contract)]
            + [column["name"] for column in contract["files"][kind]["columns"]])


def meta_statement() -> str:
    return (f"CREATE TABLE {META} (\n    name TEXT NOT NULL PRIMARY KEY CHECK (name <> ''),\n"
            "    value TEXT NOT NULL\n)")


def run_statements() -> list[str]:
    """The tables of the runs: what each run was, the files it read and the parameters it used."""
    states = ", ".join(literal(state) for state in FINAL_STATES)
    kinds = ", ".join(literal(kind) for kind in INPUT_KINDS)
    sources = ", ".join(literal(source) for source in PARAMETER_SOURCES)
    return [
        "CREATE TABLE runs (\n"
        "    run_id TEXT NOT NULL PRIMARY KEY CHECK (typeof(run_id) = 'text' AND run_id <> ''),\n"
        f"    state TEXT NOT NULL CHECK (state IN ({states})),\n"
        "    started TEXT NOT NULL CHECK (started <> ''),\n"
        "    finished TEXT NOT NULL DEFAULT '',\n"
        "    engine TEXT NOT NULL DEFAULT '',\n"
        "    engine_version TEXT NOT NULL DEFAULT '',\n"
        "    fingerprint TEXT NOT NULL DEFAULT '',\n"
        "    error_code TEXT NOT NULL DEFAULT '',\n"
        "    document BLOB NOT NULL CHECK (typeof(document) = 'blob')\n"
        ")",
        "CREATE TABLE run_inputs (\n"
        "    run_id TEXT NOT NULL REFERENCES runs (run_id) ON DELETE CASCADE,\n"
        f"    kind TEXT NOT NULL CHECK (kind IN ({kinds})),\n"
        "    name TEXT NOT NULL CHECK (name <> ''),\n"
        "    size INTEGER NOT NULL CHECK (typeof(size) = 'integer' AND size >= 0),\n"
        "    sha256 TEXT NOT NULL CHECK (length(sha256) = 64 AND sha256 NOT GLOB '*[^0-9a-f]*'),\n"
        "    PRIMARY KEY (run_id, kind)\n"
        ")",
        "CREATE TABLE history (\n"
        f"    kind TEXT NOT NULL PRIMARY KEY CHECK (kind IN ({', '.join(literal(k) for k in HISTORY_KINDS)})),\n"
        "    document TEXT NOT NULL CHECK (typeof(document) = 'text'),\n"
        "    changed TEXT NOT NULL CHECK (changed <> '')\n"
        ")",
        "CREATE TABLE run_parameters (\n"
        "    run_id TEXT NOT NULL REFERENCES runs (run_id) ON DELETE CASCADE,\n"
        f"    source TEXT NOT NULL CHECK (source IN ({sources})),\n"
        "    code TEXT NOT NULL CHECK (code <> ''),\n"
        "    value TEXT NOT NULL,\n"
        "    PRIMARY KEY (run_id, source, code)\n"
        ")",
    ]


def digest(statements: Sequence[str]) -> str:
    return hashlib.sha256("\n".join(statements).encode("utf-8")).hexdigest()


def schema_statements(contract: Mapping[str, Any]) -> list[str]:
    """Every statement that creates an empty portfolio database of this schema version."""
    statements = [meta_statement()]
    for kind in KINDS:
        statements += table_statements(kind, contract)
    return statements + run_statements()


def schema_text(contract: Mapping[str, Any]) -> str:
    """The schema as ``docs/desktop/portfolio-schema.sql`` holds it."""
    head = [
        "-- K-SACCR portfolio database: one SQLite file per portfolio (#865).",
        "-- Generated from docs/csv/contract.json by tools/portfolio_schema.py --write; do not edit by hand.",
        f"-- PRAGMA application_id = {APPLICATION_ID};  -- 0x{APPLICATION_ID:08X}",
        f"-- PRAGMA user_version = {SCHEMA_VERSION};  -- the schema version",
        "-- PRAGMA foreign_keys = ON;  -- on every connection",
        f"-- Contract version {contract['contract_version']}; "
        + ", ".join(f"{kind} v{contract['files'][kind]['version']}" for kind in KINDS) + ".",
        "",
    ]
    return "\n".join(head) + "\n".join(statement + ";\n" for statement in schema_statements(contract))


# -- the store ------------------------------------------------------------------------------------------------
Migration = Callable[[sqlite3.Connection, Mapping[str, Any]], None]
# The step from each schema version to the next, applied in order when an earlier file is opened. Version 0 is
# a file without tables, which is created whole; version 1 is the first.
MIGRATIONS: dict[int, Migration] = {
    # Version 2 adds the table of the recorded runs (#1014), which the migration creates with the other run tables.
    1: lambda connection, contract: None,
}


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (dt.date, dt.datetime)):
        return value.isoformat()
    return str(value)


class PortfolioStore:
    """One open portfolio file. ``open`` creates, checks and migrates it; ``close`` releases it."""

    def __init__(self, connection: sqlite3.Connection, path: Path, contract: Mapping[str, Any]) -> None:
        self.connection = connection
        self.path = path
        self.contract = contract
        self.backup_path: Path | None = None      # the copy made before a migration, when one was made
        self._saved: dict[str, list[tuple[Any, ...]]] = {}    # each table as last read or written here

    # -- opening ----------------------------------------------------------------------------------------------
    @classmethod
    def open(cls, path: Path, contract: Mapping[str, Any] | None = None) -> PortfolioStore:
        """The portfolio file at ``path``, created when it does not exist.

        A file that is not a SQLite database or not a K-SACCR portfolio, or that a later version of the
        application made, raises ``StoreError`` and is left as it was. An earlier one is copied next to itself
        and migrated.
        """
        path = Path(path)
        data = contract if contract is not None else csv_contract.load_contract(ROOT)
        existed = path.is_file() and path.stat().st_size > 0
        if path.exists() and not path.is_file():
            raise StoreError(STORE_UNREADABLE, f"{path} is not a file")
        if existed:
            try:
                with path.open("rb") as handle:
                    header = handle.read(len(SQLITE_HEADER))
            except OSError as error:
                raise StoreError(STORE_UNREADABLE, f"{path} could not be read ({error.strerror or error})") from error
            if header != SQLITE_HEADER:
                raise StoreError(STORE_NOT_PORTFOLIO, f"{path} is not a K-SACCR portfolio file")
        else:
            try:
                path.parent.mkdir(parents=True, exist_ok=True)
            except OSError as error:
                raise StoreError(STORE_UNREADABLE, f"the folder of {path} could not be created "
                                                   f"({error.strerror or error})") from error
        try:
            connection = sqlite3.connect(str(path), isolation_level=None, timeout=5.0)
        except sqlite3.Error as error:
            raise StoreError(STORE_UNREADABLE, f"{path} could not be opened ({error})") from error
        store = cls(connection, path, data)
        try:
            connection.execute("PRAGMA foreign_keys = ON")
            store._prepare(existed)
        except sqlite3.DatabaseError as error:
            connection.close()
            raise StoreError(STORE_UNREADABLE, f"{path} could not be read as a portfolio ({error})") from error
        except BaseException:
            connection.close()
            if not existed:
                path.unlink(missing_ok=True)
            raise
        return store

    def close(self) -> None:
        self.connection.close()

    def __enter__(self) -> PortfolioStore:
        return self

    def __exit__(self, *_: object) -> None:
        self.close()

    def _pragma(self, name: str) -> int:
        return int(self.connection.execute(f"PRAGMA {name}").fetchone()[0])

    def _tables(self) -> set[str]:
        return {row[0] for row in self.connection.execute("SELECT name FROM sqlite_master WHERE type = 'table'")}

    def _prepare(self, existed: bool) -> None:
        version = self._pragma("user_version")
        tables = self._tables()
        if not tables and version == 0:
            self._create()
            return
        if self._pragma("application_id") != APPLICATION_ID or META not in tables:
            raise StoreError(STORE_NOT_PORTFOLIO, f"{self.path} is not a K-SACCR portfolio file")
        if version > SCHEMA_VERSION:
            raise StoreError(STORE_NEWER, f"{self.path} has schema version {version}, made by a later version of "
                                          f"K-SACCR; this version reads up to {SCHEMA_VERSION}")
        stale = [kind for kind in KINDS if self._meta(f"table:{TABLES[kind]}") != self._table_digest(kind)]
        if version == SCHEMA_VERSION and not stale:
            return
        if existed:
            self.backup_path = self._backup_before(version)
        self._migrate(version)

    def _table_digest(self, kind: str) -> str:
        return digest(table_statements(kind, self.contract))

    def _meta(self, name: str) -> str | None:
        row = self.connection.execute(f"SELECT value FROM {META} WHERE name = ?", (name,)).fetchone()
        return None if row is None else str(row[0])

    def _set_meta(self, name: str, value: str) -> None:
        self.connection.execute(f"INSERT INTO {META} (name, value) VALUES (?, ?) "
                                "ON CONFLICT (name) DO UPDATE SET value = excluded.value", (name, value))

    def _write_meta(self) -> None:
        self._set_meta("format", FORMAT)
        self._set_meta("schema_version", str(SCHEMA_VERSION))
        self._set_meta("contract_version", str(self.contract["contract_version"]))
        for kind in KINDS:
            self._set_meta(f"table:{TABLES[kind]}", self._table_digest(kind))
            self._set_meta(f"file:{kind}", str(self.contract["files"][kind]["version"]))

    def _create(self) -> None:
        connection = self.connection
        connection.execute("BEGIN IMMEDIATE")
        try:
            connection.execute(f"PRAGMA application_id = {APPLICATION_ID}")
            for statement in schema_statements(self.contract):
                connection.execute(statement)
            self._set_meta("created", dt.datetime.now().replace(microsecond=0).isoformat(sep=" "))
            self._write_meta()
            connection.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")
            connection.execute("COMMIT")
        except BaseException:
            connection.execute("ROLLBACK")
            raise

    def _backup_before(self, version: int) -> Path:
        """Copy the file next to itself before a migration changes it: the copy is the way back."""
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        target = self.path.with_name(f"{self.path.stem}.before-v{version}-{stamp}{self.path.suffix or SUFFIX}")
        try:
            shutil.copyfile(self.path, target)    # nothing is written yet: the copy is the file byte for byte
        except OSError as error:
            target.unlink(missing_ok=True)    # a partial copy is no way back
            raise StoreError(STORE_MIGRATION, f"{self.path} needs a migration, but its copy {target.name} could "
                                              f"not be made ({error.strerror or error}); the file is unchanged"
                             ) from error
        return target

    def _migrate(self, version: int) -> None:
        """Every step from ``version`` to the current one, then the tables the contract changed, in one
        transaction with the foreign keys checked at its end. Any failure leaves the file as it was."""
        connection = self.connection
        connection.execute("PRAGMA foreign_keys = OFF")
        try:
            connection.execute("BEGIN IMMEDIATE")
            try:
                for step in range(version, SCHEMA_VERSION):
                    if step not in MIGRATIONS:
                        raise StoreError(STORE_MIGRATION, f"no migration from schema version {step}")
                    MIGRATIONS[step](connection, self.contract)
                for kind in KINDS:
                    if self._meta(f"table:{TABLES[kind]}") != self._table_digest(kind):
                        self._rebuild(kind)
                for statement in run_statements():
                    table = statement.split()[2]
                    if table not in self._tables():
                        connection.execute(statement)
                broken = connection.execute("PRAGMA foreign_key_check").fetchall()
                if broken:
                    raise StoreError(STORE_MIGRATION, f"{len(broken)} records would lose the record they refer to "
                                                      f"(first in {broken[0][0]})")
                self._write_meta()
                connection.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")
                connection.execute("COMMIT")
            except sqlite3.IntegrityError as error:
                connection.execute("ROLLBACK")
                raise StoreError(STORE_MIGRATION, f"a record breaks the current contract ({error})") from error
            except BaseException:
                connection.execute("ROLLBACK")
                raise
        finally:
            connection.execute("PRAGMA foreign_keys = ON")

    def _rebuild(self, kind: str) -> None:
        """Rebuild a table to the contract's current definition, keeping its records: the columns it shares
        with the old table are copied, a new column is blank, and a new reference column is filled from the
        column it folds. A column the contract no longer has is dropped only when it is blank everywhere."""
        connection, table = self.connection, TABLES[kind]
        if table not in self._tables():
            for statement in table_statements(kind, self.contract):
                connection.execute(statement)
            return
        old = [row[1] for row in connection.execute(f"PRAGMA table_info({table})")]
        new = stored_columns(kind, self.contract)
        for column in old:
            if column not in new and connection.execute(
                    f"SELECT 1 FROM {table} WHERE {quote(column)} IS NOT NULL AND {quote(column)} <> '' LIMIT 1"
            ).fetchone():
                raise StoreError(STORE_MIGRATION, f"{kind}: column {column!r} is no longer in the contract and "
                                                  "holds values")
        sources = {column: quote(column) for column in new if column in old}
        added = []
        for reference in enforced_references(kind, self.contract):
            column, target = reference["column"], reference_column(reference["column"])
            if target not in old and column in old:
                # upper() folds ASCII; a value with another character is folded by csv_contract below.
                sources[target] = f"CASE WHEN {quote(column)} = '' THEN NULL ELSE upper({quote(column)}) END"
                added.append((column, target))
        staging = f"{table}__new"
        connection.execute(table_statements(kind, self.contract, staging)[0])
        names = ", ".join(quote(column) for column in sources)
        connection.execute(f"INSERT INTO {staging} ({names}) SELECT {', '.join(sources.values())} FROM {table}")
        for column, target in added:
            rows = connection.execute(f"SELECT {KEY}, {quote(column)} FROM {staging} WHERE {quote(column)} GLOB "
                                      f"{literal(NOT_ASCII)}").fetchall()
            connection.executemany(f"UPDATE {staging} SET {target} = ? WHERE {KEY} = ?",
                                   [(csv_contract.fold(value), key) for key, value in rows])
        connection.execute(f"DROP TABLE {table}")
        connection.execute(f"ALTER TABLE {staging} RENAME TO {table}")
        for statement in table_statements(kind, self.contract)[1:]:
            connection.execute(statement)

    # -- the records ------------------------------------------------------------------------------------------
    def load(self) -> dict[str, list[dict[str, str]]]:
        """The records of every contract file, as text keyed by the contract's column names, in file order."""
        rows: dict[str, list[dict[str, str]]] = {}
        for kind in KINDS:
            names = [column["name"] for column in self.contract["files"][kind]["columns"]]
            query = f"SELECT {', '.join(quote(n) for n in names)} FROM {TABLES[kind]} ORDER BY {POSITION}"
            rows[kind] = [dict(zip(names, record)) for record in self.connection.execute(query)]
            self._saved[kind] = [tuple(self._record(kind, i, r)) for i, r in enumerate(rows[kind], start=1)]
        return rows

    def counts(self) -> dict[str, int]:
        return {kind: int(self.connection.execute(f"SELECT count(*) FROM {TABLES[kind]}").fetchone()[0])
                for kind in KINDS}

    def _record(self, kind: str, position: int, row: Mapping[str, str]) -> list[str | int | None]:
        """A record as its table stores it, in the order of ``stored_columns``."""
        spec = self.contract["files"][kind]
        key = str(row.get(key_column(kind, self.contract), ""))
        values: list[str | int | None] = [position, csv_contract.fold(key)]
        for reference in enforced_references(kind, self.contract):
            value = str(row.get(reference["column"], ""))
            values.append(csv_contract.fold(value) if value else None)
        values += [str(row.get(column["name"], "")) for column in spec["columns"]]
        return values

    def replace(self, rows: Mapping[str, Sequence[Mapping[str, str]]]) -> None:
        """Put these records in place of the stored ones, all of them or none.

        A kind left out of ``rows`` keeps its records. A record that the database refuses (a duplicate key, an
        orphan reference, a value outside its column's CHECK) raises ``StoreError`` naming it, and nothing is
        changed.
        """
        plan = {kind: [tuple(self._record(kind, i, r)) for i, r in enumerate(rows[kind], start=1)]
                for kind in KINDS if kind in rows}
        self._write(plan, incremental=False)

    def save(self, rows: Mapping[str, Sequence[Mapping[str, str]]]) -> None:
        """Like ``replace``, but writing only what changed since the last ``load``, ``replace`` or ``save``: a
        changed record is updated in place, a record added at the end is inserted, and the records past the
        new end are deleted. A kind never read or written here is replaced whole."""
        plan = {}
        for kind in KINDS:
            if kind in rows:
                new = [tuple(self._record(kind, i, r)) for i, r in enumerate(rows[kind], start=1)]
                if self._saved.get(kind) != new:
                    plan[kind] = new
        if not plan:
            return
        try:
            self._write(plan, incremental=True)
        except _Retry:
            self._write(plan, incremental=False)    # an update collided with a key that a later one frees

    def _write(self, plan: Mapping[str, list[tuple[Any, ...]]], incremental: bool) -> None:
        connection = self.connection
        kinds = [kind for kind in KINDS if kind in plan]
        connection.execute("BEGIN IMMEDIATE")
        try:
            connection.execute("PRAGMA defer_foreign_keys = ON")
            if incremental:
                for kind in kinds:
                    self._write_changes(kind, self._saved.get(kind), plan[kind])
            else:
                for kind in reversed(kinds):
                    connection.execute(f"DELETE FROM {TABLES[kind]}")
                for kind in kinds:
                    self._insert(kind, plan[kind])
            broken = connection.execute("PRAGMA foreign_key_check").fetchall()
            if broken:
                raise StoreError(STORE_CONSTRAINT, self._orphan_message(broken))
            connection.execute("COMMIT")
        except BaseException:
            connection.execute("ROLLBACK")
            raise
        self._saved.update({kind: list(plan[kind]) for kind in kinds})

    def _refused(self, kind: str, record: Sequence[Any], error: sqlite3.IntegrityError) -> StoreError:
        names = stored_columns(kind, self.contract)
        key = record[names.index(key_column(kind, self.contract))]
        return StoreError(STORE_CONSTRAINT, f"{kind} record {record[0]} ({key!r}): {error}")

    def _insert(self, kind: str, records: Sequence[Sequence[Any]]) -> None:
        columns = stored_columns(kind, self.contract)
        insert = (f"INSERT INTO {TABLES[kind]} ({', '.join(quote(c) for c in columns)}) "
                  f"VALUES ({', '.join('?' for _ in columns)})")
        for record in records:
            try:
                self.connection.execute(insert, record)
            except sqlite3.IntegrityError as error:
                raise self._refused(kind, record, error) from error

    def _write_changes(self, kind: str, old: list[tuple[Any, ...]] | None, new: list[tuple[Any, ...]]) -> None:
        """The changes from ``old`` to ``new`` of one table; the whole table when ``old`` is unknown."""
        table = TABLES[kind]
        if old is None:
            self.connection.execute(f"DELETE FROM {table}")
            self._insert(kind, new)
            return
        columns = stored_columns(kind, self.contract)[1:]
        update = (f"UPDATE {table} SET {', '.join(quote(c) + ' = ?' for c in columns)} WHERE {POSITION} = ?")
        self.connection.execute(f"DELETE FROM {table} WHERE {POSITION} > ?", (len(new),))
        try:
            for index in range(min(len(old), len(new))):
                if old[index] != new[index]:
                    self.connection.execute(update, (*new[index][1:], new[index][0]))
            self._insert(kind, new[len(old):])
        except sqlite3.IntegrityError as error:
            raise _Retry() from error
        except StoreError as error:
            raise _Retry() from error

    def _orphan_message(self, broken: list[tuple[Any, ...]]) -> str:
        """Which record refers to what is not there, for the first of the broken references."""
        table, rowid = broken[0][0], broken[0][1]
        kind = next(k for k, t in TABLES.items() if t == table)
        key, position = self.connection.execute(
            f"SELECT {KEY}, {POSITION} FROM {table} WHERE rowid = ?", (rowid,)).fetchone()
        more = f"; {len(broken) - 1} more" if len(broken) > 1 else ""
        return f"{kind} record {position} ({key!r}) refers to a record that is not there{more}"

    # -- runs -------------------------------------------------------------------------------------------------
    def record_run(self, record: RunRecord, result: RunResult | None = None) -> None:
        """Keep a finished run: what it was, the files it read, the parameters it used and its document (the
        record and the engine's tables, as the JSON export writes them, compressed)."""
        # Imported here, so that opening a portfolio never loads the export.
        from .run_export import export_document

        if record.state not in FINAL_STATES:
            raise StoreError(STORE_RUN, f"run {record.run_id} is {record.state}, not finished")
        document = zlib.compress(json.dumps(export_document(record, result), ensure_ascii=False, sort_keys=True,
                                            default=_text).encode("utf-8"))
        engine = record.engine
        parameters: list[tuple[str, Any, Any]] = [("setting", code, value) for code, value in record.settings.items()]
        parameters += [("request", code, value) for code, value in record.parameter_overrides.items()]
        if result is not None:
            parameters += [("used", row.get("Code"), row.get("Value")) for row in result.tables.get("parameters", [])
                           if row.get("Code")]
        connection = self.connection
        connection.execute("BEGIN IMMEDIATE")
        try:
            connection.execute(
                "INSERT INTO runs (run_id, state, started, finished, engine, engine_version, fingerprint, error_code, "
                "document) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (record.run_id, record.state, _text(record.started), _text(record.finished),
                 engine.engine if engine is not None else record.engine_name,
                 engine.version if engine is not None else "", record.fingerprint, record.error_code, document))
            connection.executemany("INSERT INTO run_inputs (run_id, kind, name, size, sha256) VALUES (?, ?, ?, ?, ?)",
                                   [(record.run_id, s.kind, s.name, s.size, s.sha256) for s in record.inputs])
            connection.executemany("INSERT INTO run_parameters (run_id, source, code, value) VALUES (?, ?, ?, ?)",
                                   [(record.run_id, source, _text(code), _text(value))
                                    for source, code, value in parameters])
            connection.execute("COMMIT")
        except sqlite3.IntegrityError as error:
            connection.execute("ROLLBACK")
            raise StoreError(STORE_RUN, f"run {record.run_id} was not kept ({error})") from error
        except BaseException:
            connection.execute("ROLLBACK")
            raise

    def runs(self) -> list[dict[str, str]]:
        """The kept runs, the latest first: identifier, state, times, engine and fingerprint."""
        query = ("SELECT run_id, state, started, finished, engine, engine_version, fingerprint, error_code FROM runs "
                 "ORDER BY started DESC, run_id DESC")
        names = ("run_id", "state", "started", "finished", "engine", "engine_version", "fingerprint", "error_code")
        return [dict(zip(names, row)) for row in self.connection.execute(query)]

    def run_document(self, run_id: str) -> dict[str, Any] | None:
        """The document of a kept run, as the JSON export writes it, or None."""
        row = self.connection.execute("SELECT document FROM runs WHERE run_id = ?", (run_id,)).fetchone()
        if row is None:
            return None
        document: dict[str, Any] = json.loads(zlib.decompress(row[0]).decode("utf-8"))
        return document

    # -- the recorded runs (#1014) -----------------------------------------------------------------------------
    def history(self) -> dict[str, str]:
        """The files of the recorded runs by kind (RunHistory, ResultsHistory), as their CSV text; a kind never
        recorded is missing."""
        return {kind: document for kind, document in self.connection.execute("SELECT kind, document FROM history")}

    def set_history(self, documents: Mapping[str, str]) -> None:
        """Replace the files of the recorded runs, every kind given together; an empty text removes a kind."""
        changed = dt.datetime.now().replace(microsecond=0).isoformat(sep=" ")
        connection = self.connection
        connection.execute("BEGIN IMMEDIATE")
        try:
            for kind, document in documents.items():
                if kind not in HISTORY_KINDS:
                    raise StoreError(STORE_RUN, f"{kind} is not a file of the recorded runs")
                connection.execute("DELETE FROM history WHERE kind = ?", (kind,))
                if document:
                    connection.execute("INSERT INTO history (kind, document, changed) VALUES (?, ?, ?)",
                                       (kind, document, changed))
            connection.execute("COMMIT")
        except BaseException:
            connection.execute("ROLLBACK")
            raise

    def run_parameters(self, run_id: str) -> dict[str, dict[str, str]]:
        """The parameters of a kept run by source: the run settings, the request's parameters and, when the
        run gave a result, the parameter set read back from the engine."""
        found: dict[str, dict[str, str]] = {source: {} for source in PARAMETER_SOURCES}
        for source, code, value in self.connection.execute(
                "SELECT source, code, value FROM run_parameters WHERE run_id = ? ORDER BY source, code", (run_id,)):
            found[source][code] = value
        return found

    def delete_run(self, run_id: str) -> bool:
        connection = self.connection
        connection.execute("BEGIN IMMEDIATE")
        try:
            gone = connection.execute("DELETE FROM runs WHERE run_id = ?", (run_id,)).rowcount
            connection.execute("COMMIT")
        except BaseException:
            connection.execute("ROLLBACK")
            raise
        return bool(gone)

    # -- the file ---------------------------------------------------------------------------------------------
    def check(self) -> list[str]:
        """What is wrong with the file, in words: SQLite's integrity check, the foreign keys, and a table that
        the contract defines otherwise. Empty when the file is sound."""
        problems = [str(row[0]) for row in self.connection.execute("PRAGMA integrity_check") if row[0] != "ok"]
        broken = self.connection.execute("PRAGMA foreign_key_check").fetchall()
        if broken:
            problems.append(f"{len(broken)} records refer to records that are not there")
        problems += [f"table {TABLES[kind]} differs from the contract" for kind in KINDS
                     if self._meta(f"table:{TABLES[kind]}") != self._table_digest(kind)]
        return problems

    def backup(self, target: Path) -> Path:
        """A consistent copy of the whole file at ``target``, made while it is open (SQLite's backup)."""
        target = Path(target)
        target.parent.mkdir(parents=True, exist_ok=True)
        copy = sqlite3.connect(str(target))
        try:
            self.connection.backup(copy)
        finally:
            copy.close()
        return target
