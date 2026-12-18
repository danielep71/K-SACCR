#!/usr/bin/env python3
"""Keep the committed schema of the desktop application's portfolio database equal to the contract's (#865).

The schema is generated from the CSV contract by ``desktop/ksaccr_app/portfolio_store.py``: one table per file,
the file's key, its enforced references and the CHECK constraints of its coded fields. ``--write`` writes it to
``docs/desktop/portfolio-schema.sql``; ``--check`` (the gate) fails when the file differs, for example after a
change of the contract that the schema, its version or its migration do not follow yet. ``--check`` also builds
an empty database from the schema and confirms that SQLite accepts it and that its foreign keys hold.
"""
from __future__ import annotations

import argparse
import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCHEMA = Path("docs") / "desktop" / "portfolio-schema.sql"


def load(root: Path):  # type: ignore[no-untyped-def]
    for folder in (root / "desktop", root / "tools"):
        if str(folder) not in sys.path:
            sys.path.insert(0, str(folder))
    import csv_contract
    from ksaccr_app import portfolio_store

    return portfolio_store, csv_contract.load_contract(root)


def findings(root: Path) -> list[str]:
    store, contract = load(root)
    expected = store.schema_text(contract)
    path = root / SCHEMA
    problems = []
    if not path.is_file():
        problems.append(f"{SCHEMA} is missing; run python tools/portfolio_schema.py --write")
    elif path.read_text(encoding="utf-8") != expected:
        problems.append(f"{SCHEMA} differs from the schema of docs/csv/contract.json; run "
                        "python tools/portfolio_schema.py --write, and add a migration when a released schema changes")
    connection = sqlite3.connect(":memory:")
    try:
        connection.execute("PRAGMA foreign_keys = ON")
        for statement in store.schema_statements(contract):
            connection.execute(statement)
        tables = {row[0] for row in connection.execute("SELECT name FROM sqlite_master WHERE type = 'table'")}
        missing = [name for name in [store.META, *store.TABLES.values(), *store.RUN_TABLES] if name not in tables]
        if missing:
            problems.append(f"the schema lacks the tables {', '.join(missing)}")
        for kind in store.KINDS:
            for reference in store.enforced_references(kind, contract):
                links = connection.execute(f"PRAGMA foreign_key_list({store.TABLES[kind]})").fetchall()
                if not any(row[2] == store.TABLES[reference["references"]]
                           and row[3] == store.reference_column(reference["column"]) for row in links):
                    problems.append(f"{kind}: the enforced reference {reference['id']} has no foreign key")
    except (sqlite3.Error, ValueError) as error:
        problems.append(f"SQLite refuses the schema: {error}")
    finally:
        connection.close()
    return problems


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--root", type=Path, default=ROOT)
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--write", action="store_true", help=f"write {SCHEMA}")
    group.add_argument("--check", action="store_true", help=f"fail when {SCHEMA} is stale")
    args = parser.parse_args()
    root = args.root.resolve()
    if args.write:
        store, contract = load(root)
        (root / SCHEMA).write_text(store.schema_text(contract), encoding="utf-8", newline="\n")
        print(f"wrote {SCHEMA}")
        return 0
    problems = findings(root)
    for problem in problems:
        print(f"FAIL: {problem}")
    if not problems:
        print(f"portfolio schema: PASS ({SCHEMA} matches the contract)")
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
