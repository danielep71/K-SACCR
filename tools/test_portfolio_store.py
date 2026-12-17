"""Tests of the desktop application's portfolio database (#865): schema, constraints, round trip, migration, runs.

The database is SQLite through Python's own ``sqlite3``; no Qt. The tests pin that the schema follows the CSV
contract, that the database itself refuses an orphan, a duplicate key and a value outside a coded field, that the
pseudo-real examples go through it and come back byte for byte, that an earlier file is migrated and a later one
refused, and that a run is kept with what it read and used.
"""
from __future__ import annotations

import copy
import datetime as dt
import hashlib
import shutil
import sqlite3
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any, Callable
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))
sys.path.insert(0, str(ROOT / "tools"))

import csv_contract  # noqa: E402
import portfolio_schema  # noqa: E402
from ksaccr_app import portfolio as pf  # noqa: E402
from ksaccr_app import portfolio_store as ps  # noqa: E402
from ksaccr_app.run_export import export_document  # noqa: E402
from ksaccr_app.run_service import STATE_DONE, STATE_FAILED, InputSnapshot, RunRecord  # noqa: E402
from ksaccr_engine.contract import EngineVersion, RunResult  # noqa: E402

CONTRACT = csv_contract.load_contract(ROOT)
EXAMPLES = ROOT / "examples" / "pseudo-real"
EXAMPLE_FILES = {"Counterparties": "K-SACCR_Counterparties_example.csv",
                 "NettingSets": "K-SACCR_NettingSets_example.csv", "Trades": "K-SACCR_Trades_example.csv",
                 "BankNettingSets": "K-SACCR_BankNettingSets_example.csv",
                 "BankTrades": "K-SACCR_BankTrades_example.csv"}


def counterparty(cid: str = "CP-1") -> dict[str, str]:
    return {"counterparty_id": cid, "counterparty_name": "Synthetic Bank One", "report_category": "BANK"}


def netting_set(nid: str = "NS-1", cid: str = "CP-1") -> dict[str, str]:
    return {"netting_set_id": nid, "counterparty": "Synthetic Bank One", "margined": "N", "counterparty_id": cid}


def trade(tid: str = "T-1", nid: str = "NS-1", **extra: str) -> dict[str, str]:
    row = {"trade_id": tid, "netting_set_id": nid, "asset_class": "IR", "risk_factor": "EUR", "direction": "Long",
           "notional_amount": "1000000", "notional_currency": "EUR", "market_value_amount": "1000",
           "maturity_date": "2030-01-01"}
    row.update(extra)
    return row


def small() -> dict[str, list[dict[str, str]]]:
    return {"Counterparties": [counterparty()], "NettingSets": [netting_set()], "Trades": [trade()],
            "BankNettingSets": [], "BankTrades": []}


def file_hash(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class Base(unittest.TestCase):
    def setUp(self) -> None:
        holder = tempfile.TemporaryDirectory()
        self.addCleanup(holder.cleanup)
        self.tmp = Path(holder.name)
        self.path = self.tmp / "portfolio.sqlite"

    def open(self, path: Path | None = None, contract: Any = None) -> ps.PortfolioStore:
        store = ps.PortfolioStore.open(path or self.path, contract if contract is not None else CONTRACT)
        self.addCleanup(store.close)
        return store


class SchemaTest(Base):
    def test_a_new_file_is_a_k_saccr_portfolio_of_the_current_schema(self) -> None:
        store = self.open()
        pragma = store.connection.execute
        self.assertEqual(pragma("PRAGMA application_id").fetchone()[0], ps.APPLICATION_ID)
        self.assertEqual(pragma("PRAGMA user_version").fetchone()[0], ps.SCHEMA_VERSION)
        self.assertEqual(pragma("PRAGMA foreign_keys").fetchone()[0], 1)
        tables = {row[0] for row in pragma("SELECT name FROM sqlite_master WHERE type = 'table'")}
        self.assertEqual(tables, {ps.META, *ps.TABLES.values(), *ps.RUN_TABLES})
        self.assertEqual(store.check(), [])
        self.assertEqual(self.path.read_bytes()[:16], ps.SQLITE_HEADER)

    def test_every_enforced_reference_is_a_foreign_key_with_an_index(self) -> None:
        store = self.open()
        references = [(kind, r) for kind in ps.KINDS for r in ps.enforced_references(kind, CONTRACT)]
        self.assertEqual(sorted(r["id"] for _, r in references), ["netting-set-counterparty", "trade-netting-set"])
        for kind, reference in references:
            table, column = ps.TABLES[kind], ps.reference_column(reference["column"])
            links = store.connection.execute(f"PRAGMA foreign_key_list({table})").fetchall()
            self.assertIn((ps.TABLES[reference["references"]], column, ps.KEY), [(r[2], r[3], r[4]) for r in links])
            indexes = [row[1] for row in store.connection.execute(f"PRAGMA index_list({table})")]
            self.assertIn(f"{table}_{column}", indexes)

    def test_the_tables_follow_the_contract_columns(self) -> None:
        store = self.open()
        for kind in ps.KINDS:
            names = [row[1] for row in store.connection.execute(f"PRAGMA table_info({ps.TABLES[kind]})")]
            self.assertEqual(names, ps.stored_columns(kind, CONTRACT))
            self.assertEqual(names[-len(CONTRACT["files"][kind]["columns"]):],
                             [c["name"] for c in CONTRACT["files"][kind]["columns"]])

    def test_the_committed_schema_matches_the_contract_and_goes_stale_with_it(self) -> None:
        self.assertEqual(portfolio_schema.findings(ROOT), [])
        root = self.tmp / "root"
        (root / "docs" / "csv").mkdir(parents=True)
        (root / "docs" / "desktop").mkdir(parents=True)
        shutil.copy(ROOT / portfolio_schema.SCHEMA, root / portfolio_schema.SCHEMA)
        changed = copy.deepcopy(CONTRACT)
        changed["files"]["Trades"]["columns"][2]["allowed"].append("XX")
        import json

        (root / "docs" / "csv" / "contract.json").write_text(json.dumps(changed), encoding="utf-8")
        found = portfolio_schema.findings(root)
        self.assertEqual(len(found), 1)
        self.assertIn("differs from the schema", found[0])
        self.assertNotEqual(ps.schema_text(changed), ps.schema_text(CONTRACT))

    def test_a_contract_pattern_without_a_glob_fails_the_schema(self) -> None:
        changed = copy.deepcopy(CONTRACT)
        changed["types"]["currency"]["pattern"] = "^[A-Z]{3,4}$"
        with self.assertRaises(ValueError):
            ps.schema_statements(changed)


class RoundTripTest(Base):
    def test_the_pseudo_real_examples_come_back_byte_for_byte(self) -> None:
        rows = {}
        for kind, name in EXAMPLE_FILES.items():
            records, findings = csv_contract.validate_records((EXAMPLES / name).read_bytes(), kind, CONTRACT)
            self.assertEqual(findings, [], name)
            rows[kind] = [dict(row) for _, row in records]
        store = self.open()
        store.replace(rows)
        store.close()
        again = self.open()
        self.assertEqual(again.counts(), {kind: len(rows[kind]) for kind in ps.KINDS})
        back = again.load()
        for kind, name in EXAMPLE_FILES.items():
            with self.subTest(kind=kind):
                original = (EXAMPLES / name).read_bytes().replace(b"\r\n", b"\n")
                self.assertEqual(pf.csv_text(kind, back[kind], CONTRACT).encode("utf-8"), original)
        self.assertEqual(again.check(), [])

    def test_a_portfolio_folder_goes_through_the_file_unchanged(self) -> None:
        book, problems = pf.Portfolio.from_folder(ROOT / "tests" / "csv" / "valid", CONTRACT)
        assert book is not None, problems
        store = self.open()
        book.save_to(store)
        again, problems = pf.Portfolio.from_store(store)
        self.assertEqual(again.rows, book.rows)
        written = again.write_folder(self.tmp / "out")
        self.assertEqual(sorted(written), sorted(pf.STORED_KINDS))
        reread, _ = pf.Portfolio.from_folder(self.tmp / "out", CONTRACT)
        assert reread is not None
        self.assertEqual(reread.rows, book.rows)


class ConstraintTest(Base):
    def setUp(self) -> None:
        super().setUp()
        self.store = self.open()
        self.store.replace(small())

    def refused(self, rows: dict[str, list[dict[str, str]]], words: str) -> None:
        before = self.store.load()
        with self.assertRaises(ps.StoreError) as raised:
            self.store.replace(rows)
        self.assertEqual(raised.exception.code, ps.STORE_CONSTRAINT)
        self.assertIn(words, raised.exception.message)
        self.assertEqual(self.store.load(), before)

    def test_an_orphan_trade_is_refused(self) -> None:
        rows = small()
        rows["Trades"].append(trade("T-2", "NS-NONE"))
        self.refused(rows, "Trades record 2 ('T-2') refers to a record that is not there")

    def test_an_orphan_netting_set_reference_is_refused_and_a_blank_one_is_not_linked(self) -> None:
        rows = small()
        rows["NettingSets"].append(netting_set("NS-2", "CP-NONE"))
        self.refused(rows, "NettingSets record 2 ('NS-2') refers to a record that is not there")
        rows = small()
        rows["NettingSets"].append(netting_set("NS-2", ""))
        self.store.replace(rows)
        stored = self.store.connection.execute("SELECT counterparty_id_key FROM netting_sets WHERE record_key = 'NS-2'")
        self.assertIsNone(stored.fetchone()[0])

    def test_a_record_that_others_refer_to_cannot_be_removed(self) -> None:
        rows = small()
        rows["NettingSets"] = []
        self.refused(rows, "Trades record 1 ('T-1') refers to a record that is not there")
        rows = small()
        rows["Counterparties"] = []
        self.refused(rows, "NettingSets record 1 ('NS-1') refers to a record that is not there")

    def test_a_duplicate_key_is_refused_case_insensitively(self) -> None:
        rows = small()
        rows["Trades"].append(trade("t-1"))
        self.refused(rows, "UNIQUE constraint failed: trades.record_key")

    def test_a_reserved_key_and_a_value_outside_its_field_are_refused(self) -> None:
        cases = [("NettingSets", netting_set("total", ""), "record_key NOT IN"),
                 ("Trades", trade("T-2", asset_class="ZZ"), "asset_class"),
                 ("Trades", trade("T-2", direction=""), "direction"),
                 ("NettingSets", dict(netting_set("NS-2"), margined="y"), "margined"),
                 ("Trades", trade("T-2", notional_currency="eur"), "notional_currency"),
                 ("Trades", trade("T-2", maturity_date="01/01/2030"), "maturity_date"),
                 ("Trades", trade("T-2", notional_amount="1,000"), "notional_amount"),
                 ("Counterparties", dict(counterparty("CP-2"), country="gb"), "country"),
                 ("Counterparties", dict(counterparty("CP-2"), lei="5493001KJTIIGC8Y1R1"), "lei"),
                 ("Trades", trade("T#2"), "instr")]
        for kind, record, words in cases:
            with self.subTest(kind=kind, record=record):
                rows = small()
                rows[kind].append(record)
                self.refused(rows, words)

    def test_the_database_refuses_an_orphan_written_around_the_store(self) -> None:
        columns = ps.stored_columns("Trades", CONTRACT)
        values = self.store._record("Trades", 9, trade("T-9", "NS-NONE"))
        with self.assertRaises(sqlite3.IntegrityError):
            self.store.connection.execute(
                f"INSERT INTO trades ({', '.join(ps.quote(c) for c in columns)}) "
                f"VALUES ({', '.join('?' for _ in columns)})", values)
        with self.assertRaises(sqlite3.IntegrityError):
            self.store.connection.execute("DELETE FROM netting_sets")

    def test_keys_fold_as_the_contract_folds_them_beyond_ascii(self) -> None:
        rows = {"Counterparties": [counterparty("cp-ä")], "NettingSets": [netting_set("NS-1", "CP-Ä")],
                "Trades": [trade()]}
        self.store.replace(rows)
        self.assertEqual(self.store.load()["NettingSets"][0]["counterparty_id"], "CP-Ä")
        self.assertEqual(self.store.check(), [])


class SaveTest(Base):
    def test_save_writes_the_changes_and_ends_as_a_whole_write_would(self) -> None:
        store = self.open()
        rows = small()
        rows["Trades"] += [trade(f"T-{n}") for n in range(2, 6)]
        store.save(rows)
        steps: list[Callable[[dict[str, list[dict[str, str]]]], object]] = [
            lambda r: r["Trades"][2].update(comment="edited"),
            lambda r: r["Trades"].append(trade("T-NEW")),
            lambda r: r["Trades"].pop(1),
            lambda r: r["Counterparties"].append(counterparty("CP-2")),
            # Two keys swapped: the update collides and the table is written whole.
            lambda r: (r["Trades"][0].update(trade_id="T-3"), r["Trades"][1].update(trade_id="T-1")),
        ]
        for step in steps:
            step(rows)
            store.save(rows)
            again = self.open()
            blank = pf.Portfolio(CONTRACT)
            self.assertEqual(again.load(), {kind: [dict(blank.blank_record(kind), **row) for row in rows.get(kind, [])]
                                            for kind in ps.KINDS})
        with mock.patch.object(store, "_write") as write:
            store.save(rows)
        write.assert_not_called()

    def test_a_refused_save_changes_nothing_and_the_next_save_still_works(self) -> None:
        store = self.open()
        rows = small()
        store.save(rows)
        rows["Trades"].append(trade("T-2", "NS-NONE"))
        with self.assertRaises(ps.StoreError):
            store.save(rows)
        rows["Trades"].pop()
        rows["Trades"].append(trade("T-2"))
        store.save(rows)
        self.assertEqual([r["trade_id"] for r in self.open().load()["Trades"]], ["T-1", "T-2"])


def older_contract() -> dict[str, Any]:
    """The contract as it was with NettingSets version 2: no sector, no counterparty ID, so no reference."""
    contract = copy.deepcopy(CONTRACT)
    spec = contract["files"]["NettingSets"]
    spec["version"] = 2
    spec["columns"] = [c for c in spec["columns"] if c["name"] not in ("counterparty_sector", "counterparty_id")]
    spec["foreign_keys"] = []
    return contract


class MigrationTest(Base):
    def test_an_empty_sqlite_file_becomes_a_portfolio(self) -> None:
        sqlite3.connect(str(self.path)).close()
        store = self.open()
        self.assertEqual(store.check(), [])
        self.assertIsNone(store.backup_path)

    def test_a_file_of_an_earlier_contract_is_copied_aside_and_rebuilt_with_its_records(self) -> None:
        old = self.open(contract=older_contract())
        rows = small()
        rows["NettingSets"] = [{k: v for k, v in netting_set().items() if k != "counterparty_id"}]
        old.replace(rows)
        old.close()
        before = file_hash(self.path)
        store = self.open()
        assert store.backup_path is not None
        self.assertEqual(file_hash(store.backup_path), before)
        self.assertEqual(store.check(), [])
        loaded = store.load()
        self.assertEqual(loaded["NettingSets"][0]["counterparty_id"], "")
        self.assertEqual(loaded["NettingSets"][0]["netting_set_id"], "NS-1")
        self.assertEqual(loaded["Trades"], [dict(pf.Portfolio(CONTRACT).blank_record("Trades"), **trade())])
        self.assertEqual(store._meta("file:NettingSets"), "3")
        # The new reference is enforced from now on.
        rows = store.load()
        rows["NettingSets"][0]["counterparty_id"] = "CP-NONE"
        with self.assertRaises(ps.StoreError):
            store.replace(rows)

    def test_a_copy_that_cannot_be_made_stops_the_migration_and_keeps_the_file(self) -> None:
        self.open(contract=older_contract()).close()
        before = file_hash(self.path)
        full = OSError(28, "No space left on device")
        with mock.patch("ksaccr_app.portfolio_store.shutil.copyfile", side_effect=full):
            with self.assertRaises(ps.StoreError) as raised:
                ps.PortfolioStore.open(self.path, CONTRACT)
        self.assertEqual(raised.exception.code, ps.STORE_MIGRATION)
        self.assertIn("No space left on device", raised.exception.message)
        self.assertEqual(file_hash(self.path), before)
        self.assertEqual(sorted(p.name for p in self.tmp.glob("*.before-v*")), [])

    def test_a_record_that_the_current_contract_refuses_stops_the_migration_and_keeps_the_file(self) -> None:
        loose = copy.deepcopy(CONTRACT)
        loose["files"]["Trades"]["columns"][2]["allowed"].append("XX")
        old = self.open(contract=loose)
        old.replace({"Counterparties": [counterparty()], "NettingSets": [netting_set()],
                     "Trades": [trade(asset_class="XX")]})
        old.close()
        before = file_hash(self.path)
        with self.assertRaises(ps.StoreError) as raised:
            ps.PortfolioStore.open(self.path, CONTRACT)
        self.assertEqual(raised.exception.code, ps.STORE_MIGRATION)
        self.assertEqual(file_hash(self.path), before)

    def test_each_schema_step_runs_in_order_from_the_file_version(self) -> None:
        self.open().close()
        steps: list[int] = []
        current = ps.SCHEMA_VERSION

        def step(connection: sqlite3.Connection, _contract: Any) -> None:
            steps.append(current)
            connection.execute(f"INSERT INTO {ps.META} (name, value) VALUES ('step', 'one more')")

        with mock.patch.object(ps, "SCHEMA_VERSION", current + 1), mock.patch.dict(ps.MIGRATIONS, {current: step}):
            store = ps.PortfolioStore.open(self.path, CONTRACT)
            self.addCleanup(store.close)
            self.assertEqual(steps, [current])
            self.assertEqual(store._pragma("user_version"), current + 1)
            self.assertEqual(store._meta("step"), "one more")
            self.assertIsNotNone(store.backup_path)
        with mock.patch.object(ps, "SCHEMA_VERSION", current + 2), self.assertRaises(ps.StoreError) as raised:
            ps.PortfolioStore.open(self.tmp / "copy.sqlite", CONTRACT).close()
            shutil.copy(self.path, self.tmp / "copy.sqlite")
            ps.PortfolioStore.open(self.tmp / "copy.sqlite", CONTRACT)
        self.assertEqual(raised.exception.code, ps.STORE_MIGRATION)

    def test_a_version_1_file_gains_the_table_of_the_recorded_runs(self) -> None:
        store = self.open()
        store.connection.execute("DROP TABLE history")
        store.connection.execute("PRAGMA user_version = 1")
        store.close()
        store = ps.PortfolioStore.open(self.path, CONTRACT)
        self.addCleanup(store.close)
        self.assertEqual(store._pragma("user_version"), ps.SCHEMA_VERSION)
        self.assertIsNotNone(store.backup_path)
        self.assertEqual(store.history(), {})
        store.set_history({"RunHistory": "a;b\n1;2\n"})
        self.assertEqual(store.history(), {"RunHistory": "a;b\n1;2\n"})
        store.set_history({"RunHistory": ""})
        self.assertEqual(store.history(), {})
        with self.assertRaises(ps.StoreError):
            store.set_history({"Trades": "x"})

    def test_a_file_of_a_later_version_or_not_a_portfolio_is_refused_and_left_alone(self) -> None:
        store = self.open()
        store.connection.execute("PRAGMA user_version = 99")
        store.close()
        before = file_hash(self.path)
        with self.assertRaises(ps.StoreError) as raised:
            ps.PortfolioStore.open(self.path, CONTRACT)
        self.assertEqual(raised.exception.code, ps.STORE_NEWER)
        self.assertEqual(file_hash(self.path), before)
        other = self.tmp / "other.sqlite"
        connection = sqlite3.connect(str(other))
        connection.execute("CREATE TABLE notes (text TEXT)")
        connection.close()
        text = self.tmp / "text.sqlite"
        text.write_text("not a database", encoding="utf-8")
        for path in (other, text):
            with self.subTest(path=path.name), self.assertRaises(ps.StoreError) as raised:
                ps.PortfolioStore.open(path, CONTRACT)
            self.assertEqual(raised.exception.code, ps.STORE_NOT_PORTFOLIO)
        self.assertEqual(text.read_text(encoding="utf-8"), "not a database")
        # A folder that cannot be made, here because a file holds its name, is a store error too.
        with self.assertRaises(ps.StoreError) as raised:
            ps.PortfolioStore.open(text / "inside" / "book.sqlite", CONTRACT)
        self.assertEqual(raised.exception.code, ps.STORE_UNREADABLE)


class RunTest(Base):
    def record(self, run_id: str = "run-1", state: str = STATE_DONE) -> RunRecord:
        started = dt.datetime(2027, 1, 4, 17, 40, 12)
        return RunRecord(run_id=run_id, state=state, started=started, engine_name="Demo",
                         settings={"AsOfDate": "2026-09-30", "Regime": "CRR"},
                         parameter_overrides={"Alpha": "1.4"},
                         inputs=[InputSnapshot("Trades", "trades.csv", 120, "a" * 64),
                                 InputSnapshot("NettingSets", "netting-sets.csv", 80, "b" * 64)],
                         fingerprint="0123456789abcdef", finished=started + dt.timedelta(seconds=3),
                         engine=EngineVersion("Demo", "1.0", "host"), summary={"EAD": "1310000"})

    def result(self, run_id: str = "run-1") -> RunResult:
        started = dt.datetime(2027, 1, 4, 17, 40, 12)
        return RunResult(run_id=run_id, engine=EngineVersion("Demo", "1.0", "host"), status="OK",
                         summary={"EAD": "1310000"},
                         tables={"parameters": [{"Code": "Alpha", "Value": 1.4}, {"Code": "AsOfDate",
                                                                                  "Value": dt.date(2026, 9, 30)}],
                                 "netting_sets": [{"NettingSetID": "NS-1", "EAD": 1310000.0}]},
                         evidence=None, started=started, finished=started + dt.timedelta(seconds=3))

    def test_a_run_is_kept_with_its_inputs_parameters_and_document(self) -> None:
        store = self.open()
        record, result = self.record(), self.result()
        store.record_run(record, result)
        runs = store.runs()
        self.assertEqual([(r["run_id"], r["state"], r["engine"], r["engine_version"], r["fingerprint"])
                          for r in runs], [("run-1", STATE_DONE, "Demo", "1.0", "0123456789abcdef")])
        self.assertEqual(runs[0]["started"], "2027-01-04T17:40:12")
        self.assertEqual(store.run_parameters("run-1"),
                         {"setting": {"AsOfDate": "2026-09-30", "Regime": "CRR"}, "request": {"Alpha": "1.4"},
                          "used": {"Alpha": "1.4", "AsOfDate": "2026-09-30"}})
        inputs = store.connection.execute("SELECT kind, name, size, sha256 FROM run_inputs ORDER BY kind").fetchall()
        self.assertEqual(inputs, [("NettingSets", "netting-sets.csv", 80, "b" * 64),
                                  ("Trades", "trades.csv", 120, "a" * 64)])
        import json

        expected = json.loads(json.dumps(export_document(record, result), sort_keys=True, default=str))
        self.assertEqual(store.run_document("run-1"), expected)
        self.assertIsNone(store.run_document("run-none"))

    def test_a_failed_run_is_kept_a_running_or_repeated_one_refused_and_a_delete_cascades(self) -> None:
        store = self.open()
        store.record_run(self.record("run-2", STATE_FAILED))
        self.assertEqual(store.run_parameters("run-2")["used"], {})
        with self.assertRaises(ps.StoreError) as raised:
            store.record_run(self.record("run-2"))
        self.assertEqual(raised.exception.code, ps.STORE_RUN)
        with self.assertRaises(ps.StoreError):
            store.record_run(self.record("run-3", "RUNNING"))
        self.assertTrue(store.delete_run("run-2"))
        self.assertFalse(store.delete_run("run-2"))
        for table in ps.RUN_TABLES:
            self.assertEqual(store.connection.execute(f"SELECT count(*) FROM {table}").fetchone()[0], 0, table)


class BackupTest(Base):
    def test_a_copy_holds_the_records_and_the_runs(self) -> None:
        store = self.open()
        store.replace(small())
        store.record_run(RunTest.record(RunTest(), "run-1"))
        copy_path = store.backup(self.tmp / "copies" / "copy.sqlite")
        copied = self.open(copy_path)
        self.assertEqual(copied.load(), store.load())
        self.assertEqual(copied.runs(), store.runs())
        self.assertEqual(copied.check(), [])


if __name__ == "__main__":
    unittest.main()
