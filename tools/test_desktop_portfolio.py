"""Tests of the portfolio the input screens edit (#697): the contract's checks, import, export and relations.

Every check is the contract's reference implementation; these tests pin that the application calls it, stores
nothing it rejects, keeps the references between records whole, and writes files the contract reads back as they
were. No Qt.
"""
from __future__ import annotations

import copy
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "desktop"))
sys.path.insert(0, str(ROOT / "tools"))

import csv_contract  # noqa: E402
from ksaccr_app import portfolio as pf  # noqa: E402

LIVE = ROOT / "desktop" / "ksaccr_engine" / "live_fixtures"
VALID = ROOT / "tests" / "csv" / "valid"


def counterparty(cid: str = "CP-1", name: str = "Synthetic Bank One") -> dict[str, str]:
    return {"counterparty_id": cid, "counterparty_name": name, "report_category": "BANK", "country": "DE"}


def netting_set(nid: str = "NS-1", cid: str = "CP-1", **extra: str) -> dict[str, str]:
    row = {"netting_set_id": nid, "counterparty": "Synthetic Bank One", "margined": "N", "counterparty_id": cid}
    row.update(extra)
    return row


def ir_swap(tid: str = "T-IR", nid: str = "NS-1", **extra: str) -> dict[str, str]:
    row = {"trade_id": tid, "netting_set_id": nid, "asset_class": "IR", "risk_factor": "EUR", "instrument": "Linear",
           "direction": "Long", "notional_amount": "10000000", "notional_currency": "EUR",
           "market_value_amount": "250000", "start_date": "2026-10-01", "end_date": "2031-10-01",
           "maturity_date": "2031-10-01"}
    row.update(extra)
    return row


def fx_forward(tid: str = "T-FX", nid: str = "NS-1", **extra: str) -> dict[str, str]:
    row = {"trade_id": tid, "netting_set_id": nid, "asset_class": "FX", "risk_factor": "EUR/USD",
           "direction": "Short", "notional_amount": "5000000", "notional_currency": "EUR",
           "market_value_amount": "-12000.5", "maturity_date": "2027-06-30"}
    row.update(extra)
    return row


class Base(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.tmp = Path(self._tmp.name)
        self.contract = pf.load_contract()

    def filled(self) -> pf.Portfolio:
        book = pf.Portfolio(self.contract)
        for kind, row in (("Counterparties", counterparty()),
                          ("NettingSets", netting_set(margined="Y", remargin_period_business_days="1",
                                                      threshold_amount="0", minimum_transfer_amount="100000",
                                                      variation_margin_net_amount="-150000")),
                          ("NettingSets", netting_set("NS-CCP", "", clearing_role="CCP", qccp="Y",
                                                      ccp_retains_variation_margin="N")),
                          ("Trades", ir_swap()), ("Trades", fx_forward()),
                          ("Trades", ir_swap("T-STM", settlement_type="STM", next_reset_date="2027-01-15")),
                          ("Trades", ir_swap("T-LEG-1", economic_trade_id="E-1", mtm_leg="Y")),
                          ("Trades", fx_forward("T-LEG-2", economic_trade_id="E-1", mtm_leg="N",
                                                market_value_amount="0", comment='Leg; two "quoted"\nline'))):
            self.assertEqual([p for p in book.put(kind, row) if p.severity == pf.ERROR], [], row)
        return book


class RoundTripTest(Base):
    def test_fixture_folders_round_trip_byte_for_byte(self) -> None:
        for folder in (LIVE, VALID):
            with self.subTest(folder=folder.name):
                book, problems = pf.Portfolio.from_folder(folder, self.contract)
                assert book is not None, [p.text() for p in problems]
                written = book.write_folder(self.tmp / folder.name / "a")
                again, problems = pf.Portfolio.from_folder(self.tmp / folder.name / "a", self.contract)
                assert again is not None, [p.text() for p in problems]
                self.assertEqual(again.rows, book.rows)
                second = again.write_folder(self.tmp / folder.name / "b")
                for kind, path in written.items():
                    self.assertEqual(path.read_bytes(), second[kind].read_bytes(), kind)

    def test_entered_ir_and_fx_trades_and_netting_sets_round_trip(self) -> None:
        book = self.filled()
        self.assertEqual([p.text() for p in book.check()], [])
        files = book.write_folder(self.tmp)
        for kind, path in files.items():
            rows, findings = csv_contract.validate(path.read_bytes(), kind, self.contract)
            self.assertEqual(findings, [], kind)
            self.assertEqual(rows, book.rows[kind])
        again, problems = pf.Portfolio.from_folder(self.tmp, self.contract)
        assert again is not None
        self.assertEqual(again.rows, book.rows)
        self.assertEqual(problems, [])
        comment = next(r for r in again.rows["Trades"] if r["trade_id"] == "T-LEG-2")["comment"]
        self.assertEqual(comment, 'Leg; two "quoted"\nline')

    def test_an_earlier_version_is_read_and_written_in_the_current_one(self) -> None:
        shutil.copy(VALID / "netting-sets-v1.csv", self.tmp / pf.FILE_NAMES["NettingSets"])
        book, problems = pf.Portfolio.from_folder(self.tmp, self.contract)
        assert book is not None, problems
        self.assertEqual(book.rows["NettingSets"][0]["counterparty_id"], "")
        header = book.write_folder(self.tmp / "out")["NettingSets"].read_text(encoding="utf-8").splitlines()[0]
        self.assertTrue(header.endswith("counterparty_sector;counterparty_id"))

    def test_an_empty_folder_is_an_empty_portfolio(self) -> None:
        book, problems = pf.Portfolio.from_folder(self.tmp, self.contract)
        assert book is not None
        self.assertEqual(book.counts(), {"Counterparties": 0, "NettingSets": 0, "Trades": 0})
        self.assertEqual(problems, [])


class ImportTest(Base):
    def test_a_file_that_breaks_the_contract_rejects_the_whole_import(self) -> None:
        for name, kind in (("netting-sets-fields.csv", "NettingSets"), ("trades-fields-and-rules.csv", "Trades"),
                           ("counterparties-fields.csv", "Counterparties"), ("netting-sets-header.csv", "NettingSets"),
                           ("netting-sets-unclosed-quote.csv", "NettingSets")):
            with self.subTest(name=name):
                folder = self.tmp / name
                folder.mkdir()
                shutil.copy(LIVE / "counterparties.csv", folder / pf.FILE_NAMES["Counterparties"])
                shutil.copy(ROOT / "tests" / "csv" / "invalid" / name, folder / pf.FILE_NAMES[kind])
                book, problems = pf.Portfolio.from_folder(folder, self.contract)
                self.assertIsNone(book)
                self.assertTrue(problems)
                self.assertTrue(all(p.code.startswith("CSV-") for p in problems))
                self.assertTrue(all(p.kind == kind for p in problems))
                self.assertIn(pf.FILE_NAMES[kind], problems[0].message)

    def test_a_trade_on_an_unknown_netting_set_rejects_the_import(self) -> None:
        shutil.copy(LIVE / "trades.csv", self.tmp / pf.FILE_NAMES["Trades"])
        book, problems = pf.Portfolio.from_folder(self.tmp, self.contract)
        self.assertIsNone(book)
        self.assertEqual({p.code for p in problems}, {"CSV-NETTING-SET-UNKNOWN"})

    def test_an_unknown_counterparty_rejects_the_import_where_the_database_enforces_it(self) -> None:
        # #865: the contract marks the reference "enforced", so the import refuses an orphan that the workbook
        # would report as a warning; without that mark it is the engine's warning again.
        shutil.copy(LIVE / "netting-sets.csv", self.tmp / pf.FILE_NAMES["NettingSets"])
        book, problems = pf.Portfolio.from_folder(self.tmp, self.contract)
        self.assertIsNone(book)
        self.assertEqual({(p.code, p.severity) for p in problems}, {(pf.NS_COUNTERPARTY_UNKNOWN, pf.ERROR)})
        loose = copy.deepcopy(self.contract)
        loose["files"]["NettingSets"]["foreign_keys"][0]["database"] = "not enforced"
        book, problems = pf.Portfolio.from_folder(self.tmp, loose)
        self.assertIsNotNone(book)
        self.assertEqual({(p.code, p.severity) for p in problems}, {(pf.NS_COUNTERPARTY_UNKNOWN, pf.WARNING)})


class RecordTest(Base):
    def refused(self, kind: str, row: dict[str, str], book: pf.Portfolio | None = None,
                replacing: int | None = None) -> set[str]:
        book = book or self.filled()
        before = [dict(r) for r in book.rows[kind]]
        problems = book.put(kind, row, replacing)
        self.assertEqual(book.rows[kind], before, "a refused record must not be stored")
        return {p.code for p in problems if p.severity == pf.ERROR}

    def test_each_field_check_of_the_contract_refuses_the_record(self) -> None:
        self.assertEqual(self.refused("Trades", ir_swap("T-NEW", notional_amount="")), {"CSV-REQUIRED"})
        self.assertEqual(self.refused("Trades", ir_swap("T-NEW", asset_class="XX")), {"CSV-ALLOWED"})
        self.assertEqual(self.refused("Trades", ir_swap("T-NEW", notional_amount="-1")), {"CSV-RANGE"})
        self.assertEqual(self.refused("Trades", ir_swap("T-NEW", maturity_date="2027-02-30")), {"CSV-TYPE"})
        self.assertEqual(self.refused("Trades", ir_swap("T-NEW", comment="=SUM(A1)")), {"CSV-FORMULA"})
        self.assertEqual(self.refused("Counterparties", dict(counterparty("CP-2"), lei="5493001KJTIIGC8Y1R13")),
                         {"CSV-TYPE"})

    def test_a_rule_between_fields_refuses_the_record(self) -> None:
        self.assertEqual(self.refused("Trades", ir_swap("T-NEW", settlement_type="STM")), {"CSV-ROW-RULE"})
        self.assertEqual(self.refused("Trades", ir_swap("T-NEW", start_date="2032-01-01")), {"CSV-ROW-RULE"})
        self.assertEqual(self.refused("NettingSets", netting_set("NS-NEW", clearing_role="CCP")), {"CSV-ROW-RULE"})

    def test_a_key_is_unique_without_regard_to_case(self) -> None:
        self.assertEqual(self.refused("Trades", ir_swap("t-ir")), {"CSV-DUPLICATE-KEY"})
        self.assertEqual(self.refused("NettingSets", netting_set("ns-1")), {"CSV-DUPLICATE-KEY"})

    def test_a_trade_needs_its_netting_set_first(self) -> None:
        self.assertEqual(self.refused("Trades", ir_swap("T-NEW", "NS-NONE")), {"CSV-NETTING-SET-UNKNOWN"})

    def test_editing_a_record_in_place_is_checked_against_the_others(self) -> None:
        book = self.filled()
        index = book.find("Trades", "T-IR")
        assert index is not None
        self.assertEqual(book.put("Trades", ir_swap(notional_amount="20000000"), index), [])
        self.assertEqual(book.rows["Trades"][index]["notional_amount"], "20000000")
        self.assertEqual(self.refused("Trades", ir_swap("T-FX"), book, index), {"CSV-DUPLICATE-KEY"})

    def test_a_referenced_key_is_neither_renamed_nor_deleted(self) -> None:
        book = self.filled()
        ns = book.find("NettingSets", "NS-1")
        cp = book.find("Counterparties", "CP-1")
        assert ns is not None and cp is not None
        self.assertEqual(self.refused("NettingSets", netting_set("NS-RENAMED"), book, ns), {"INPUT-KEY-REFERENCED"})
        self.assertIn("refer to it", book.delete("NettingSets", ns))
        self.assertIn("NS-1 is kept", book.delete("NettingSets", ns))
        self.assertIn("1 netting set refers to it", book.delete("Counterparties", cp))
        # One reference is told in the singular.
        for index in [i for i, row in enumerate(book.rows["Trades"]) if row["netting_set_id"] == "NS-1"][:0:-1]:
            self.assertEqual(book.delete("Trades", index), "")
        self.assertIn("1 trade refers to it", book.delete("NettingSets", ns))
        self.assertEqual(book.counts()["NettingSets"], 2)
        # A netting set no trade refers to is deleted.
        ccp = book.find("NettingSets", "NS-CCP")
        assert ccp is not None
        self.assertEqual(book.delete("NettingSets", ccp), "")
        self.assertIsNone(book.find("NettingSets", "NS-CCP"))

    def test_a_netting_set_on_an_unknown_counterparty_is_refused_and_a_blank_one_kept(self) -> None:
        book = self.filled()
        problems = book.put("NettingSets", netting_set("NS-2", "CP-NONE"))
        self.assertEqual({(p.code, p.severity) for p in problems}, {(pf.NS_COUNTERPARTY_UNKNOWN, pf.ERROR)})
        self.assertIn("add it first", problems[0].message)
        self.assertIsNone(book.find("NettingSets", "NS-2"))
        self.assertEqual(book.put("NettingSets", netting_set("NS-2", "")), [])
        self.assertIsNotNone(book.find("NettingSets", "NS-2"))

    def test_economic_trade_rules_are_told_for_the_whole_portfolio(self) -> None:
        book = self.filled()
        index = book.find("Trades", "T-LEG-2")
        assert index is not None
        self.assertEqual(book.put("Trades", fx_forward("T-LEG-2", economic_trade_id="E-1", mtm_leg="Y",
                                                       market_value_amount="0"), index), [])
        self.assertIn("CSV-ECON-MTM-LEG", {p.code for p in book.check()})

    def test_a_failed_save_leaves_the_folder_as_it_was(self) -> None:
        # Writing the second file fails: the first is put back, so that old and new are never mixed (#959).
        old = pf.Portfolio(self.contract)
        old.put("Counterparties", counterparty())
        old.put("NettingSets", netting_set())
        old.write_folder(self.tmp)
        before = {kind: (self.tmp / pf.FILE_NAMES[kind]).read_bytes() for kind in pf.KINDS}
        new = pf.Portfolio(self.contract)
        new.put("Counterparties", counterparty("CP-2", "Synthetic Bank Two"))
        new.put("NettingSets", netting_set("NS-2", "CP-2"))
        real_write, calls = pf._write, []

        def failing(path: Path, text: str) -> None:
            calls.append(path.name)
            if len(calls) == 2:
                raise OSError(28, "No space left on device")
            real_write(path, text)

        with mock.patch.object(pf, "_write", side_effect=failing):
            with self.assertRaises(OSError):
                new.write_folder(self.tmp)
        self.assertEqual({kind: (self.tmp / pf.FILE_NAMES[kind]).read_bytes() for kind in pf.KINDS}, before)
        # Into an empty folder, the file already written is removed again.
        empty = self.tmp / "empty"
        calls.clear()
        with mock.patch.object(pf, "_write", side_effect=failing):
            with self.assertRaises(OSError):
                new.write_folder(empty)
        self.assertEqual(sorted(p.name for p in empty.iterdir() if not p.name.endswith(".tmp")), [])

    def test_a_saved_entry_in_progress_reopens_but_is_not_imported(self) -> None:
        book = pf.Portfolio(self.contract)
        book.put("Counterparties", counterparty())
        book.put("NettingSets", netting_set())
        # The leg without the MtM is entered first: until its MtM leg follows, the economic trade breaks a rule.
        self.assertEqual(book.put("Trades", ir_swap("T-LEG-2", economic_trade_id="E-1", mtm_leg="N",
                                                    market_value_amount="0")), [])
        book.write_folder(self.tmp)
        strict, problems = pf.Portfolio.from_folder(self.tmp)
        self.assertIsNone(strict)
        self.assertTrue(any(p.code.startswith("CSV-ECON") for p in problems))
        opened, problems = pf.Portfolio.from_folder(self.tmp, strict=False)
        assert opened is not None
        self.assertEqual(opened.rows, book.rows)
        self.assertTrue(any(p.code.startswith("CSV-ECON") for p in problems))
        # A file that breaks the contract keeps the folder closed either way.
        (self.tmp / "netting-sets.csv").write_text("netting_set_id\nNS-1\n", encoding="utf-8")
        self.assertIsNone(pf.Portfolio.from_folder(self.tmp, strict=False)[0])

    def test_a_problem_names_code_place_and_column_in_words(self) -> None:
        book = self.filled()
        problem = book.put("Trades", ir_swap("T-NEW", notional_amount=""))[0]
        self.assertEqual(problem.text(self.contract), "CSV-REQUIRED: Trades T-NEW, Notional: required field is blank")
        self.assertTrue(pf.explain("CSV-REQUIRED", self.contract))


if __name__ == "__main__":
    unittest.main()
