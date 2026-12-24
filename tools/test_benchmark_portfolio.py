"""Tests of tools/benchmark_portfolio.py (#917): the portfolios of the benchmark's size ladder."""

from __future__ import annotations

import sys
import tempfile
import unittest
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import benchmark_portfolio as bp  # noqa: E402
import csv_contract  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
KINDS = ("Counterparties", "NettingSets", "Trades", "BankNettingSets", "BankTrades")


def small_source(folder: Path) -> None:
    """Three netting sets, seven legs, one economic trade of three legs, in the files' format."""
    tables = {
        "Counterparties": bp.Table(["counterparty_id", "counterparty_name"],
                                   [{"counterparty_id": "CP-1", "counterparty_name": "One"},
                                    {"counterparty_id": "CP-2", "counterparty_name": "Two; \"B\""},
                                    {"counterparty_id": "CP-3", "counterparty_name": "Unused"}]),
        "NettingSets": bp.Table(["netting_set_id", "counterparty_id"],
                                [{"netting_set_id": "NS-A", "counterparty_id": "CP-1"},
                                 {"netting_set_id": "NS-B", "counterparty_id": "CP-2"},
                                 {"netting_set_id": "NS-C", "counterparty_id": "CP-1"},
                                 {"netting_set_id": "NS-EMPTY", "counterparty_id": "CP-3"}]),
        "Trades": bp.Table(["trade_id", "netting_set_id", "asset_class", "economic_trade_id"],
                           [{"trade_id": "T1", "netting_set_id": "NS-A", "asset_class": "IR", "economic_trade_id": ""},
                            {"trade_id": "T2", "netting_set_id": "NS-A", "asset_class": "FX", "economic_trade_id": ""},
                            {"trade_id": "E1-1", "netting_set_id": "NS-B", "asset_class": "IR",
                             "economic_trade_id": "E1"},
                            {"trade_id": "E1-2", "netting_set_id": "NS-B", "asset_class": "IR",
                             "economic_trade_id": "E1"},
                            {"trade_id": "T3", "netting_set_id": "NS-B", "asset_class": "CR", "economic_trade_id": ""},
                            {"trade_id": "E1-3", "netting_set_id": "NS-B", "asset_class": "FX",
                             "economic_trade_id": "E1"},
                            {"trade_id": "T4", "netting_set_id": "NS-C", "asset_class": "CO",
                             "economic_trade_id": ""}]),
        "BankNettingSets": bp.Table(["netting_set_id", "regime", "ead"],
                                    [{"netting_set_id": "NS-A", "regime": "CRR", "ead": "1"},
                                     {"netting_set_id": "NS-B", "regime": "CRR", "ead": "2"},
                                     {"netting_set_id": "NS-C", "regime": "CRR", "ead": "3"}]),
        "BankTrades": bp.Table(["trade_id", "notional"],
                               [{"trade_id": "T1", "notional": "10"}, {"trade_id": "E1-2", "notional": "20"},
                                {"trade_id": "T4", "notional": "30"}]),
    }
    for kind, table in tables.items():
        bp.write_table(folder / bp.FILE_NAME.format(kind), table)


class SmallSourceTests(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = Path(tempfile.mkdtemp())
        small_source(self.folder)

    def test_exact_legs_and_whole_economic_trades(self) -> None:
        for legs in range(1, 30):
            with self.subTest(legs=legs):
                portfolio = bp.build(legs, self.folder, {})
                self.assertEqual(legs, len(portfolio.trades.rows))
                ids = [leg["trade_id"] for leg in portfolio.trades.rows]
                self.assertEqual(len(ids), len(set(ids)), "trade IDs are unique")
                per_trade = Counter(leg["economic_trade_id"] for leg in portfolio.trades.rows
                                    if leg["economic_trade_id"])
                self.assertTrue(all(count == 3 for count in per_trade.values()), per_trade)

    def test_copies_get_suffixed_ids_and_keep_their_counterparty(self) -> None:
        portfolio = bp.build(16, self.folder, {})
        self.assertEqual(3, portfolio.copies)
        sets = [row["netting_set_id"] for row in portfolio.netting_sets.rows]
        self.assertEqual(len(sets), len(set(sets)))
        self.assertIn("NS-B-R2", sets)
        self.assertIn("NS-A-R3", sets)
        self.assertNotIn("NS-EMPTY", sets, "a netting set without legs is left out")
        copied = next(row for row in portfolio.netting_sets.rows if row["netting_set_id"] == "NS-B-R2")
        self.assertEqual("CP-2", copied["counterparty_id"])
        legs = {leg["trade_id"]: leg for leg in portfolio.trades.rows}
        self.assertEqual("E1-R2", legs["E1-1-R2"]["economic_trade_id"])
        self.assertEqual("NS-B-R2", legs["E1-1-R2"]["netting_set_id"])
        self.assertEqual({"CP-1", "CP-2"}, {row["counterparty_id"] for row in portfolio.counterparties.rows})

    def test_bank_rows_follow_what_was_taken(self) -> None:
        portfolio = bp.build(18, self.folder, {})
        taken = {leg["trade_id"] for leg in portfolio.trades.rows}
        self.assertTrue({row["trade_id"] for row in portfolio.bank_trades.rows} <= taken)
        whole = {row["netting_set_id"] for row in portfolio.netting_sets.rows} - set(portfolio.partial_sets)
        self.assertEqual(whole, {row["netting_set_id"] for row in portfolio.bank_netting_sets.rows})
        self.assertTrue(portfolio.partial_sets, "18 legs leave one netting set in part")

    def test_same_size_gives_the_same_files(self) -> None:
        first, second = Path(tempfile.mkdtemp()), Path(tempfile.mkdtemp())
        bp.write(bp.build(12, self.folder, {}), first)
        bp.write(bp.build(12, self.folder, {}), second)
        for kind in KINDS:
            name = bp.FILE_NAME.format(kind)
            self.assertEqual((first / name).read_bytes(), (second / name).read_bytes(), kind)

    def test_quoted_names_survive(self) -> None:
        out = Path(tempfile.mkdtemp())
        bp.write(bp.build(7, self.folder, {}), out)
        table = bp.read_table(out / bp.FILE_NAME.format("Counterparties"))
        self.assertIn("Two; \"B\"", [row["counterparty_name"] for row in table.rows])

    def test_limits_refuse(self) -> None:
        with self.assertRaisesRegex(ValueError, "Trades file may hold"):
            bp.build(8, self.folder, {"Trades": 7})
        with self.assertRaisesRegex(ValueError, "NettingSets would hold"):
            bp.build(7, self.folder, {"NettingSets": 2})
        with self.assertRaisesRegex(ValueError, "at least one leg"):
            bp.build(0, self.folder, {})

    def test_spread_order_is_a_permutation(self) -> None:
        for count in (0, 1, 5, 735):
            self.assertEqual(list(range(count)), sorted(bp.spread_order(count)))


class PseudoRealTests(unittest.TestCase):
    """The ladder cut from the committed pseudo-real files follows the CSV contract."""

    def test_ladder_sizes_follow_the_contract(self) -> None:
        contract = csv_contract.load_contract(ROOT)
        for legs in (1000, 25000):
            with self.subTest(legs=legs):
                portfolio = bp.build(legs, bp.SOURCE)
                folder = Path(tempfile.mkdtemp())
                bp.write(portfolio, folder)
                for kind in KINDS:
                    rows, findings = csv_contract.validate(
                        (folder / bp.FILE_NAME.format(kind)).read_bytes(), kind, contract)
                    self.assertEqual([], findings, kind)
                self.assertEqual(legs, len(portfolio.trades.rows))
                classes = {leg["asset_class"] for leg in portfolio.trades.rows}
                self.assertTrue({"IR", "FX", "CO"} <= classes, classes)
                sets = {row["netting_set_id"] for row in portfolio.netting_sets.rows}
                self.assertTrue({leg["netting_set_id"] for leg in portfolio.trades.rows} <= sets)

    def test_more_than_the_contract_is_refused(self) -> None:
        with self.assertRaisesRegex(ValueError, "100,000"):
            bp.build(100001, bp.SOURCE)

    def test_command_line(self) -> None:
        out = Path(tempfile.mkdtemp())
        self.assertEqual(0, bp.main(["--legs", "500", "--out", str(out)]))
        self.assertEqual(5, len(list(out.glob("K-SACCR_*_example.csv"))))
        self.assertEqual(1, bp.main(["--legs", "0", "--out", str(out)]))


if __name__ == "__main__":
    unittest.main()
