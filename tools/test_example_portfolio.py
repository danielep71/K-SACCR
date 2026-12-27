"""Tests of tools/example_portfolio.py (#847, #916) on invented bank files, and of the committed example files."""

from __future__ import annotations

import contextlib
import csv
import io
import random
import sys
import tempfile
import unittest
from collections import Counter, defaultdict
from contextlib import redirect_stdout
from datetime import date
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
HISTORY = {"RunHistory": "K-SACCR_RunHistory_example.csv", "ResultsHistory": "K-SACCR_ResultsHistory_example.csv"}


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
            self.assertNotIn("K-SACCR_FX_rates_example.csv", {p.name for p in out.iterdir()})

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


class CompleteTests(unittest.TestCase):
    """The completion of #916 on example files built from invented bank files."""

    def complete(self, folder: Path, seed: int, out: str) -> tuple[int, Path, str]:
        target = folder / out
        printed = io.StringIO()
        with redirect_stdout(printed), contextlib.redirect_stderr(io.StringIO()):
            code = ep.main(["complete", "--source", str(folder / "built"), "--seed", str(seed), "--out", str(target)])
        return code, target, printed.getvalue()

    def built(self, folder: Path) -> Path:
        ns_path, trade_path = bank_files(folder)
        with redirect_stdout(io.StringIO()):
            ep.main(["build", "--trades", str(trade_path), "--netting-sets", str(ns_path), "--seed", "7",
                     "--out", str(folder / "built")])
        return folder / "built"

    def test_files_are_valid_and_the_history_adds_up(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            self.built(Path(temp))
            _, out, printed = self.complete(Path(temp), 3, "out")
            findings = [line for line in printed.splitlines() if line.startswith("FINDING")]
            # A small portfolio may leave a COREP cell empty; nothing else is a finding.
            self.assertEqual([line for line in findings if not line.startswith("FINDING C_34")], [])
            runs, results = (ep.read_rows(out / HISTORY[kind]) for kind in ("RunHistory", "ResultsHistory"))
            self.assertEqual(len(runs), 2 * ep.HISTORY_QUARTERS)   # CRR, and BCBS for its BCBS netting set
            self.assertEqual(ep.history_problems(runs, results), [])
            self.assertEqual(sorted({row["reference_date"] for row in runs}),
                             ["2025-09-30", "2025-12-31", "2026-03-31", "2026-06-30"])
            crr = [float(row["ead"]) for row in runs if row["regime"] == "CRR"]
            self.assertEqual(crr, sorted(crr))
            parties = ep.read_rows(out / FILES["Counterparties"])
            self.assertEqual(sum(1 for p in parties if p["report_category"] == "BANK" and p["intragroup"] == "Y"),
                             ep.INTRAGROUP_BANKS)

    def test_same_seed_same_files_and_no_second_completion(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            self.built(Path(temp))
            _, first, _ = self.complete(Path(temp), 3, "a")
            _, second, _ = self.complete(Path(temp), 3, "b")
            for name in (*FILES.values(), *HISTORY.values()):
                self.assertEqual((first / name).read_bytes(), (second / name).read_bytes(), name)
            with contextlib.redirect_stderr(io.StringIO()):
                code = ep.main(["complete", "--source", str(first), "--seed", "3", "--out", str(Path(temp) / "c")])
            self.assertEqual(code, 2)

    def test_amounts_move_onto_the_template_fx_table(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            built = self.built(Path(temp))
            rate = ep.template_context().rates["USD"]
            (built / ep.FX_FILE).write_text(ep.csv_text(["currency_code", "currency_description",
                                                         "units_per_reporting_currency"],
                                                        [{"currency_code": "EUR", "units_per_reporting_currency": "1"},
                                                         {"currency_code": "USD",
                                                          "units_per_reporting_currency": ep.fmt(rate * 1.25, 6)}]),
                                            encoding="utf-8")
            before = {row["trade_id"]: row for row in ep.read_rows(built / FILES["Trades"])}
            _, out, _ = self.complete(Path(temp), 3, "out")
            after = {row["trade_id"]: row for row in ep.read_rows(out / FILES["Trades"])}
            moved = [trade_id for trade_id, row in before.items() if row["notional_currency"] == "USD"]
            self.assertTrue(moved)
            for trade_id in moved:
                self.assertAlmostEqual(float(after[trade_id]["notional_amount"]),
                                       float(before[trade_id]["notional_amount"]) / 1.25, delta=0.01)
            euro = next(trade_id for trade_id, row in before.items() if (row["notional_currency"] or "EUR") == "EUR")
            self.assertEqual(after[euro]["notional_amount"], before[euro]["notional_amount"])

    def test_quarter_ends_and_hedging_keys(self) -> None:
        self.assertEqual(ep.quarter_ends(date(2026, 9, 30), 2), [date(2026, 3, 31), date(2026, 6, 30)])
        self.assertEqual(ep.quarter_ends(date(2026, 2, 15), 1), [date(2025, 12, 31)])
        self.assertEqual(ep.hedging_key("IR", "EUR", "EUR"), "IR|EUR|STD")
        self.assertEqual(ep.hedging_key("IR", "Basis:EUR-6M-3M", "EUR"), "IR|EUR|BASIS")
        self.assertEqual(ep.hedging_key("FX", "EUR/USD", "USD/EUR"), "FX|EUR/USD|STD")
        self.assertEqual(ep.hedging_key("CO", "ENERGY", "CRUDE-OIL"), "CO|ENERGY|STD")
        self.assertEqual(ep.hedging_key("EQ", "EQ", "EQ-1"), "EQ|STD")

    def test_class_add_ons_are_the_sums_of_the_hedging_sets(self) -> None:
        context = ep.template_context()
        ns = {**{c: "" for c in ep.netting_set_columns()}, "margined": "N", "clearing_role": "N"}
        legs = [{**{c: "" for c in ep.trade_columns()}, "trade_id": f"T{i}", "asset_class": asset,
                 "sub_class": sub, "risk_factor": factor, "instrument": "Linear", "direction": "Long",
                 "nature": "Standard", "notional_amount": "1000000", "notional_currency": "EUR",
                 "market_value_amount": "0", "start_date": "2026-09-30", "end_date": "2029-09-30",
                 "maturity_date": "2029-09-30"}
                for i, (asset, sub, factor) in enumerate((("IR", "", "EUR"), ("IR", "", "USD"),
                                                          ("CO", "OIL_GAS", "CRUDE-OIL"), ("CO", "METALS", "GOLD")))]
        figures = [ep.leg_figures(leg, ns, context, ep.mpor_days(ns)) for leg in legs]
        sets = ep.hedging_set_add_ons(figures, False)
        self.assertEqual(set(sets), {("IR", "EUR"), ("IR", "USD"), ("CO", "ENERGY"), ("CO", "METALS")})
        classes = ep.class_add_ons(figures, False)
        self.assertAlmostEqual(classes["IR"], sets[("IR", "EUR")] + sets[("IR", "USD")])
        self.assertAlmostEqual(classes["CO"], sets[("CO", "ENERGY")] + sets[("CO", "METALS")])


@unittest.skipUnless((EXAMPLES / FILES["Trades"]).is_file(), "the example files are not in the repository yet")
class RebalanceTests(unittest.TestCase):
    """The rebalance the owner asked for on reviewing the completed files (#916, 2026-12-26), on files built from
    invented bank files and completed."""

    def run_command(self, *args: str) -> tuple[int, str]:
        printed = io.StringIO()
        with redirect_stdout(printed), contextlib.redirect_stderr(io.StringIO()):
            code = ep.main(list(args))
        return code, printed.getvalue()

    def completed(self, folder: Path) -> Path:
        ns_path, trade_path = bank_files(folder)
        self.run_command("build", "--trades", str(trade_path), "--netting-sets", str(ns_path), "--seed", "7",
                         "--out", str(folder / "built"))
        self.run_command("complete", "--source", str(folder / "built"), "--seed", "3", "--out", str(folder / "done"))
        return folder / "done"

    def test_the_ccps_grow_the_moved_parties_keep_their_netting_sets_and_a_second_run_is_refused(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            done = self.completed(Path(temp))
            context = ep.template_context()
            before, _ = ep.read_example(done)
            old = {ns_id: item.result for ns_id, item in ep.portfolio_figures(before, context).items()}
            code, printed = self.run_command("rebalance", "--source", str(done), "--seed", "5", "--out", str(Path(temp) / "a"))
            self.assertEqual([line for line in printed.splitlines()
                              if line.startswith("FINDING") and not line.startswith("FINDING C_34")], [])
            after, _ = ep.read_example(Path(temp) / "a")
            figures = ep.portfolio_figures(after, context)
            shares = ep.category_ead(after, figures)
            self.assertGreaterEqual(shares["CCP"], ep.TARGET_SHARES["CCP"] * sum(shares.values()) - 1)
            self.assertEqual({ns_id: figures[ns_id].result for ns_id in old}, old)
            parties = {p.counterparty_id: p for p in after.counterparties}
            for ns in after.netting_sets:
                if ns["counterparty_id"]:
                    party = parties[ns["counterparty_id"]]
                    self.assertEqual((ns["counterparty"], ns["counterparty_sector"]), (party.name, ep.SECTOR[party.category]))
            self.assertEqual(self.run_command("rebalance", "--source", str(Path(temp) / "a"), "--seed", "5",
                                              "--out", str(Path(temp) / "b"))[0], 2)
            self.assertEqual(self.run_command("rebalance", "--source", str(Path(temp) / "built"), "--seed", "5",
                                              "--out", str(Path(temp) / "c"))[0], 2)

    def test_same_seed_same_files(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            done = self.completed(Path(temp))
            for out in ("a", "b"):
                self.run_command("rebalance", "--source", str(done), "--seed", "5", "--out", str(Path(temp) / out))
            for name in (*FILES.values(), *HISTORY.values()):
                self.assertEqual((Path(temp) / "a" / name).read_bytes(), (Path(temp) / "b" / name).read_bytes(), name)


class NationalCodeTests(unittest.TestCase):
    """The synthetic national codes hold digits that no register holds (#916, owner's review of 2026-12-27)."""

    @staticmethod
    def with_check(stem: str, valid: object) -> str:
        """The stem completed by the first check digit for which valid(digits) holds."""
        return next(stem + d for d in "0123456789" if valid(stem + d))  # type: ignore[operator]

    @staticmethod
    def registered(digits: str) -> bool:
        return ep.italian_vat_ok(digits) or ep.siren_ok(digits[2:]) or ep.french_vat_ok(digits)

    def test_the_checks_accept_what_they_should_and_refuse_a_wrong_check_digit(self) -> None:
        italian = self.with_check("1234567890", ep.italian_vat_ok)
        self.assertTrue(ep.italian_vat_ok(italian))
        self.assertFalse(ep.italian_vat_ok(italian[:10] + str((int(italian[10]) + 1) % 10)))
        siren = self.with_check("12345678", ep.siren_ok)
        self.assertTrue(ep.siren_ok(siren))
        self.assertFalse(ep.siren_ok(siren[:8] + str((int(siren[8]) + 1) % 10)))
        key = (12 + 3 * (int(siren) % 97)) % 97
        self.assertTrue(ep.french_vat_ok(f"{key:02d}{siren}"))
        self.assertFalse(ep.french_vat_ok(f"{(key + 1) % 97:02d}{siren}"))
        for wrong in ("", "1234", "1234567890A", "123456789012"):
            self.assertFalse(ep.italian_vat_ok(wrong) or ep.french_vat_ok(wrong) or ep.siren_ok(wrong[:9] + "X"))

    def test_a_code_valid_in_a_register_becomes_one_that_no_register_holds(self) -> None:
        italian = self.with_check("5125107089", ep.italian_vat_ok)
        code = ep.unreal_national_code("IT" + italian)
        self.assertEqual((code[:2], code[2:9], code[9:12]), ("IT", italian[:7], ep.NATIONAL_OFFICE))
        self.assertFalse(self.registered(code[2:]))
        self.assertEqual(ep.unreal_national_code(code), code)

    def test_no_drawn_code_is_valid_in_a_register_and_the_draw_is_unchanged(self) -> None:
        for seed in range(500):
            drawn, plain = random.Random(seed), random.Random(seed)
            code = ep.national_code(drawn, "FR")
            [plain.choice("0123456789") for _ in range(11)]
            self.assertFalse(self.registered(code[2:]), code)
            self.assertEqual(code[9:12], ep.NATIONAL_OFFICE)
            self.assertEqual(drawn.random(), plain.random())  # the other draws of build and complete do not move

    def test_recode_changes_only_the_national_codes_and_a_second_run_nothing(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            source, first, second = Path(temp) / "source", Path(temp) / "first", Path(temp) / "second"
            source.mkdir()
            for name in ep.EXAMPLE_FILES.values():
                (source / name).write_bytes((EXAMPLES / name).read_bytes())
            name = ep.EXAMPLE_FILES["Counterparties"]
            rows = ep.read_rows(source / name)
            for row in rows:
                if row["national_code"]:
                    row["national_code"] = "IT" + self.with_check(row["national_code"][2:12], ep.italian_vat_ok)
            columns = list(rows[0])
            (source / name).write_bytes(ep.csv_text(columns, rows).encode("utf-8"))
            with redirect_stdout(io.StringIO()):
                self.assertEqual(ep.main(["recode", "--source", str(source), "--out", str(first)]), 0)
                self.assertEqual(ep.main(["recode", "--source", str(first), "--out", str(second)]), 0)
            after = ep.read_rows(first / name)
            for old, new in zip(rows, after):
                self.assertEqual({k: v for k, v in old.items() if k != "national_code"},
                                 {k: v for k, v in new.items() if k != "national_code"})
                self.assertEqual(bool(old["national_code"]), bool(new["national_code"]))
                self.assertFalse(new["national_code"] and self.registered(new["national_code"][2:]))
            self.assertEqual((second / name).read_bytes(), (first / name).read_bytes())
            for other in ep.EXAMPLE_FILES.values():
                if other != name:
                    self.assertEqual((first / other).read_bytes(), (source / other).read_bytes())


class CommittedExamplesTests(unittest.TestCase):
    portfolio: ep.Portfolio
    figures: dict[str, ep.SetFigures]

    @classmethod
    def setUpClass(cls) -> None:
        cls.portfolio, _ = ep.read_example(EXAMPLES)
        cls.figures = ep.portfolio_figures(cls.portfolio, ep.template_context())

    def test_each_file_is_valid(self) -> None:
        contract = csv_contract.load_contract(ROOT)
        for kind, name in {**FILES, **HISTORY}.items():
            _, findings = csv_contract.validate((EXAMPLES / name).read_bytes(), kind, contract)
            self.assertEqual(findings, [], f"{name}: {findings[:3]}")

    def test_the_files_run_on_the_template_with_no_manual_step(self) -> None:
        # No FX table to copy: every currency, factor and date holds against the template's Params (#916).
        self.assertFalse((EXAMPLES / ep.FX_FILE).exists())
        files = {kind: (name, (EXAMPLES / name).read_text(encoding="utf-8")) for kind, name in FILES.items()}
        self.assertEqual(ep.check_files(files, ep.template_context()), [])

    def test_no_national_code_is_valid_in_a_register(self) -> None:
        # Synthetic national codes could match a real company's VAT number by chance (#916, owner's review).
        codes = [p.national_code for p in self.portfolio.counterparties if p.national_code]
        self.assertEqual(len(codes), len(set(codes)))
        for code in codes:
            self.assertEqual(code[9:12], ep.NATIONAL_OFFICE, code)
            self.assertFalse(NationalCodeTests.registered(code[2:]), code)

    def test_every_filled_corep_cell_has_content(self) -> None:
        self.assertEqual(ep.corep_gaps(ep.corep_run(self.portfolio, self.figures)), [])

    def test_each_category_moves_little_from_the_last_quarter(self) -> None:
        # The change against the previous period of the Counterparty type view stays plausible: no large netting set
        # is new in the history (#916), so no category jumps by a quarter or more.
        previous: dict[str, float] = defaultdict(float)
        for row in ep.read_rows(EXAMPLES / HISTORY["ResultsHistory"]):
            if row["regime"] == "CRR" and row["reference_date"] == "2026-06-30":
                previous[row["report_category"]] += float(row["ead"])
        for category, ead in ep.category_ead(self.portfolio, self.figures).items():
            self.assertLess(abs(ead / previous[category] - 1), 0.25, category)

    def test_the_history_adds_up_and_grows(self) -> None:
        runs, results = (ep.read_rows(EXAMPLES / HISTORY[kind]) for kind in ("RunHistory", "ResultsHistory"))
        self.assertEqual(ep.history_problems(runs, results), [])
        # The check of the desktop application, the one of the workbook's import (CORE_Reports.HistoryDetailCheck).
        sys.path.insert(0, str(ROOT / "desktop"))
        from ksaccr_app import history

        self.assertEqual(history.detail_problem({"RunHistory": runs, "ResultsHistory": results}), "")
        crr = [float(row["ead"]) for row in sorted(runs, key=lambda row: row["reference_date"]) if row["regime"] == "CRR"]
        self.assertEqual(len(crr), ep.HISTORY_QUARTERS)
        self.assertEqual(crr, sorted(crr))
        self.assertLess(crr[-1], sum(item.result["ead"] for item in self.figures.values() if item.regime == "CRR"))

    def test_the_report_views_have_content(self) -> None:
        parties = self.portfolio.counterparties
        ead = ep.counterparty_ead(self.figures)
        self.assertEqual({p.category for p in parties}, {"BANK", "NBFI", "CORPORATE", "CCP", "CLEARING_BROKER"})
        group = [p for p in parties if p.intragroup == "Y" and ead[p.counterparty_id] > 0]
        self.assertEqual({p.category for p in group}, {"BANK", "NBFI", "CORPORATE"})
        top = sorted(ead.values(), reverse=True)
        self.assertGreater(sum(top[:10]) / sum(top), 0.5)
        statuses = Counter(ep.band_of(ead[p.counterparty_id] / float(p.limit)) for p in parties
                           if p.limit.strip() and p.limit != "0")
        self.assertEqual({k: statuses[k] for k in ("EARLY WARNING", "BREACH", "ESCALATION")},
                         {"EARLY WARNING": 20, "BREACH": 10, "ESCALATION": 5})

    def test_the_shares_of_the_ead_are_those_the_owner_asked_for(self) -> None:
        # The owner's review of the completed files (#916, 2026-12-26): the profile of a universal bank.
        shares = ep.category_ead(self.portfolio, self.figures)
        whole = sum(shares.values())
        self.assertAlmostEqual(shares["BANK"] / whole, ep.TARGET_SHARES["BANK"], delta=0.01)
        self.assertAlmostEqual(shares["NBFI"] / whole, ep.TARGET_SHARES["NBFI"], delta=0.01)
        self.assertAlmostEqual(shares["CCP"] / whole, ep.TARGET_SHARES["CCP"], delta=0.01)
        self.assertAlmostEqual(shares["CORPORATE"] / whole, 0.31, delta=0.015)
        self.assertAlmostEqual(ep.intragroup_ead(self.portfolio, self.figures) / whole,
                               ep.TARGET_SHARES["INTRAGROUP"], delta=0.01)

    def test_netting_sets_name_known_counterparties(self) -> None:
        def ids(name: str, column: str) -> set[str]:
            with (EXAMPLES / name).open(encoding="utf-8") as handle:
                return {row[column] for row in csv.DictReader(handle, delimiter=";")}
        self.assertLessEqual(ids(FILES["NettingSets"], "counterparty_id"),
                             ids(FILES["Counterparties"], "counterparty_id"))

    def test_the_references_hold_together_as_the_scale_run_expects(self) -> None:
        # The quick check's run at scale fails on any reference line on Checks after Validate inputs and after
        # the run (#864, #916): the Python reference finds no orphan and no unreferenced row in these files, and
        # the codes the run counts are those of the contract.
        contract = csv_contract.load_contract(ROOT)
        tables = {}
        for kind in ("Counterparties", "NettingSets", "Trades"):
            with (EXAMPLES / FILES[kind]).open(encoding="utf-8") as handle:
                tables[kind] = list(csv.DictReader(handle, delimiter=";"))
        results = csv_contract.check_references(tables, contract)
        self.assertEqual(len(results), 2)
        for result in results:
            self.assertEqual((result.orphans, result.unreferenced), ([], []), result.reference)
        module = (ROOT / "tests" / "modules" / "TEST_ReportViews.bas").read_text(encoding="cp1252")
        line = next(line for line in module.splitlines() if "Private Const REFERENCE_CODES" in line)
        codes = set(line.split('"')[1].split("|"))
        declared = {"REF-SUMMARY"} | {reference[key] for _, reference in csv_contract.foreign_keys(contract)
                                      for key in ("orphan_code", "unreferenced_code")}
        self.assertEqual(codes, declared)
        scale = module[module.index("Public Function RunAtScale("):]
        scale = scale[:scale.index("\nEnd Function")]
        self.assertIn('"|ValidateInputs|RESULT=OK;"', scale)
        self.assertLess(scale.index('"|ValidateInputs|RESULT=OK;"'), scale.index('"|RunSACCR|RESULT=OK;"'))
        self.assertIn('If Parts(1) = "ValidateInputs" Or Parts(1) = "RunSACCR" Then', scale)


if __name__ == "__main__":
    unittest.main()
