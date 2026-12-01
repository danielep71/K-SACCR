"""Tests of tools/example_portfolio.py (#847) on invented bank files."""

from __future__ import annotations

import csv
import io
import random
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import csv_contract  # noqa: E402
import example_portfolio as ep  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
EXAMPLES = ROOT / "examples" / "pseudo-real"
FILES = {"NettingSets": "K-SACCR_NettingSets_example.csv", "Trades": "K-SACCR_Trades_example.csv",
         "Counterparties": "K-SACCR_Counterparties_example.csv",
         "BankNettingSets": "K-SACCR_BankNettingSets_example.csv",
         "BankTrades": "K-SACCR_BankTrades_example.csv"}


def bank_files(folder: Path, margined_all: bool = False) -> tuple[Path, Path]:
    """A small invented bank portfolio in the contract's format, dated 2026-06-30."""
    rng = random.Random(1)
    ns_columns = ep.netting_set_columns()[:-1]
    trade_columns = ep.trade_columns()
    netting_sets, trades = [], []
    for index in range(60):
        margined = margined_all or index < 35
        ns_id = f"BANKNS{index:04d}"
        netting_sets.append({**{c: "" for c in ns_columns}, "netting_set_id": ns_id, "counterparty": ns_id,
                             "margined": "Y" if margined else "N", "clearing_role": "N",
                             "remargin_period_business_days": "1" if margined else "",
                             "variation_margin_net_amount": str(rng.randint(-5, 5) * 100000),
                             "minimum_transfer_amount": "250000" if margined else "0"})
        for leg in range(rng.randint(1, 30)):
            trades.append({**{c: "" for c in trade_columns}, "trade_id": f"BANKTR{index:04d}{leg:03d}",
                           "netting_set_id": ns_id, "asset_class": "IR", "risk_factor": "EUR",
                           "instrument": "Linear", "direction": rng.choice(("Long", "Short")),
                           "nature": "Standard", "notional_amount": str(rng.randint(1, 50) * 100000),
                           "market_value_amount": f"{rng.gauss(0, 20000):.2f}", "start_date": "2026-01-15",
                           "end_date": f"{2027 + leg % 10}-03-15", "maturity_date": f"{2027 + leg % 10}-03-15",
                           "comment": "REAL-BOOKING-REFERENCE"})
    trades.append({**{c: "" for c in trade_columns}, "trade_id": "BANKOPT1", "netting_set_id": "BANKNS0001",
                   "asset_class": "EQ", "sub_class": "INDEX", "risk_factor": "REALINDEX", "instrument": "Option",
                   "direction": "Long", "option_type": "Call", "nature": "Standard", "notional_amount": "1000000",
                   "market_value_amount": "1500", "end_date": "2027-06-30", "maturity_date": "2027-06-30",
                   "option_expiry_date": "2027-06-30", "underlying_price": "100", "strike_price": "110"})
    trades.append({**{c: "" for c in trade_columns}, "trade_id": "BANKCDS1", "netting_set_id": "BANKNS0002",
                   "asset_class": "CR", "sub_class": "CQS3", "risk_factor": "REALENTITY", "instrument": "Linear",
                   "direction": "Long", "nature": "Standard", "notional_amount": "1000000",
                   "market_value_amount": "-2500", "start_date": "2026-01-15", "end_date": "2029-06-30",
                   "maturity_date": "2029-06-30"})
    trades.append({**{c: "" for c in trade_columns}, "trade_id": "BANKBASIS1", "netting_set_id": "BANKNS0003",
                   "asset_class": "IR", "risk_factor": "EUR", "instrument": "Linear", "direction": "Long",
                   "nature": "Basis", "hedging_set_label": "REALLABEL", "notional_amount": "1000000",
                   "market_value_amount": "100", "start_date": "2026-01-15", "end_date": "2030-06-30",
                   "maturity_date": "2030-06-30"})
    ns_path, trade_path = folder / "ns.csv", folder / "trades.csv"
    ns_path.write_text(ep.csv_text(ns_columns, netting_sets), encoding="utf-8")
    trade_path.write_text(ep.csv_text(trade_columns, trades), encoding="utf-8")
    return ns_path, trade_path


class BuildTests(unittest.TestCase):
    def build(self, folder: Path, seed: int, out: str, margined_all: bool = False) -> tuple[int, Path]:
        ns_path, trade_path = bank_files(folder, margined_all)
        target = folder / out
        with redirect_stdout(io.StringIO()):
            code = ep.main(["build", "--trades", str(trade_path), "--netting-sets", str(ns_path),
                            "--seed", str(seed), "--out", str(target)])
        return code, target

    def test_files_are_valid_and_sanitized(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            code, out = self.build(Path(temp), 7, "out")
            self.assertEqual(code, 0)
            text = "".join((out / name).read_text(encoding="utf-8") for name in FILES.values())
            for real in ("BANKNS", "BANKTR", "BANKOPT", "BANKCDS", "BANKBASIS", "REAL-BOOKING-REFERENCE", "REALINDEX",
                         "REALENTITY", "REALLABEL"):
                self.assertNotIn(real, text)
            self.assertIn("K-SACCR_FX_rates_example.csv", {p.name for p in out.iterdir()})

    def test_portfolio_with_margined_sets_only_builds(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            code, out = self.build(Path(temp), 7, "out", margined_all=True)
            self.assertEqual(code, 0)
            self.assertTrue((out / FILES["Counterparties"]).is_file())

    def test_same_seed_same_files_other_seed_other_files(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            _, first = self.build(Path(temp), 7, "a")
            _, second = self.build(Path(temp), 7, "b")
            _, third = self.build(Path(temp), 8, "c")
            name = FILES["Trades"]
            self.assertEqual((first / name).read_bytes(), (second / name).read_bytes())
            self.assertNotEqual((first / name).read_bytes(), (third / name).read_bytes())

    def test_dates_are_alive_on_the_template_date(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            _, out = self.build(Path(temp), 7, "out")
            as_of = ep.template_context().as_of.isoformat()
            with (out / FILES["Trades"]).open(encoding="utf-8") as handle:
                for row in csv.DictReader(handle, delimiter=";"):
                    self.assertGreater(row["maturity_date"] or row["end_date"], as_of)

    def test_synthetic_lei_has_valid_check_digits(self) -> None:
        rng = random.Random(3)
        for _ in range(50):
            value = ep.lei(rng)
            self.assertTrue(value.startswith(ep.LEI_PREFIX))
            self.assertTrue(csv_contract.lei_checksum_ok(value))


@unittest.skipUnless((EXAMPLES / FILES["Trades"]).is_file(), "the example files are not in the repository yet")
class CommittedExamplesTests(unittest.TestCase):
    def test_each_file_is_valid(self) -> None:
        contract = csv_contract.load_contract(ROOT)
        for kind, name in FILES.items():
            _, findings = csv_contract.validate((EXAMPLES / name).read_bytes(), kind, contract)
            self.assertEqual(findings, [], f"{name}: {findings[:3]}")

    def test_netting_sets_name_known_counterparties(self) -> None:
        def ids(name: str, column: str) -> set[str]:
            with (EXAMPLES / name).open(encoding="utf-8") as handle:
                return {row[column] for row in csv.DictReader(handle, delimiter=";")}
        self.assertLessEqual(ids(FILES["NettingSets"], "counterparty_id"),
                             ids(FILES["Counterparties"], "counterparty_id"))


if __name__ == "__main__":
    unittest.main()
