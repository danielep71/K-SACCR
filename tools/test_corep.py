"""The COREP C 34 layout, its mapping and the reference of the filled cells (#666)."""
from __future__ import annotations

import copy
import math
import tempfile
import unittest
from pathlib import Path

import corep as cp
from corep import Counterparty, HedgingSet, Leg, NettingSet, Run

A1 = "C_34.02.a(0001)"
A2 = "C_34.02.a(0002)"
C3 = "C_34.03(0001)"


def portfolio() -> Run:
    """CRR: N1 (bank, margined, V 500), N2 (corporate, V -200), N3 (QCCP); BCBS and INVALID sets are left out."""
    sets = [
        NettingSet("N1", "CRR", "VALID", v=500.0, rc=300.0, pfe=700.0, ead=1400.0, ead_pre_crm=1500.0,
                   add_ons={"IR": 600.0, "FX": 100.0}, variation_margin=200.0, nica=-50.0,
                   sector="CI", counterparty_id="CP-A"),
        NettingSet("N2", "CRR", "VALID", v=-200.0, rc=0.0, pfe=400.0, ead=560.0, ead_pre_crm=600.0,
                   add_ons={"EQ": 300.0, "CO": 100.0}, variation_margin=-80.0, nica=30.0,
                   sector="NFC", counterparty_id="CP-B"),
        NettingSet("N3", "CRR", "VALID", v=100.0, rc=100.0, pfe=50.0, ead=210.0, ead_pre_crm=210.0,
                   add_ons={"CR": 50.0},
                   clearing_role="CCP", qccp="Y", sector="OFC", counterparty_id="CP-C"),
        NettingSet("N4", "BCBS", "VALID", v=900.0, rc=900.0, pfe=900.0, ead=2520.0, add_ons={"IR": 900.0}),
        NettingSet("N5", "CRR", "INVALID - clearing role MULTI", ead=0.0),
    ]
    legs = [
        Leg("T1", "N1", "IR", "OK", risk_factor="EUR", notional=1000.0, mtm=700.0),
        Leg("T2", "N1", "IR", "OK", risk_factor="USD", notional=-3000.0, mtm=-300.0),
        Leg("T3", "N1", "FX", "OK", risk_factor="EUR/USD", notional=2000.0, mtm=100.0, economic_trade="X1"),
        Leg("T4", "N1", "FX", "OK", risk_factor="EUR/USD", notional=2000.0, mtm=0.0, economic_trade="X1"),
        Leg("T5", "N2", "EQ", "OK", sub_class="SINGLE", notional=500.0, mtm=-150.0),
        Leg("T6", "N2", "EQ", "OK", sub_class="INDEX", notional=700.0, mtm=50.0),
        Leg("T7", "N2", "CO", "OK", sub_class="OIL_GAS", notional=300.0, mtm=-100.0),
        Leg("T8", "N3", "CR", "OK", sub_class="IG_INDEX", notional=800.0, mtm=100.0),
        Leg("T9", "N1", "IR", "EXCLUDED", risk_factor="GBP", notional=99999.0),
        Leg("T10", "N4", "IR", "OK", risk_factor="EUR", notional=99999.0, mtm=99999.0),
    ]
    hedging = [HedgingSet("N1", "IR", "EUR", 200.0), HedgingSet("N1", "IR", "USD", 400.0),
               HedgingSet("N1", "FX", "EUR/USD", 100.0), HedgingSet("N2", "CO", "ENERGY", 100.0),
               HedgingSet("N4", "IR", "EUR", 900.0)]
    counterparties = [Counterparty("CP-A", "Bank A", lei="529900T8BM49AURSDO55", country="IT"),
                      Counterparty("CP-B", "Corp B", national_code="NAT-1", country="DE"),
                      Counterparty("CP-C", "CCP C", lei="5299000J2N45DDNE4Y28", country="FR", investment_firm="N")]
    return Run(sets, legs, hedging, counterparties)


class LayoutAndMapping(unittest.TestCase):
    def setUp(self) -> None:
        self.layout = cp.load(cp.LAYOUT)
        self.mapping = cp.load(cp.MAPPING)

    def test_the_mapping_covers_every_cell_of_the_layout_once(self) -> None:
        self.assertEqual(cp.check(self.layout, self.mapping), [])

    def test_the_eight_sheets_and_their_source_are_recorded(self) -> None:
        self.assertEqual(tuple(s["sheet"] for s in self.layout["sheets"]), cp.SHEETS)
        self.assertIn("4.2", self.layout["source"]["framework"])

    def test_a_cell_left_out_or_with_a_wrong_datapoint_is_found(self) -> None:
        mapping = copy.deepcopy(self.mapping)
        removed = mapping["cells"].pop()
        mapping["cells"][0]["datapoint"] = "1"
        findings = cp.check(self.layout, mapping)
        self.assertTrue(any("not mapped" in f and removed["column"] in f for f in findings), findings)
        self.assertTrue(any("is not the layout's" in f for f in findings), findings)

    def test_simplified_and_original_exposure_cells_are_not_filled(self) -> None:
        found = {"Article 281": 0, "Article 282": 0}
        for entry in self.mapping["cells"]:
            in_part_a = entry["sheet"].startswith("C_34.02.a")
            if entry["sheet"] == "C_34.03(0002)" or (in_part_a and entry["row"] == "0020"):
                article = "Article 281"  # simplified SA-CCR
            elif in_part_a and entry["row"] == "0010":
                article = "Article 282"  # original exposure method
            else:
                article = ""
            if article:
                self.assertEqual(entry["status"], "NOT_FILLED", entry)
            for named in found:
                if f"({named} CRR) is not implemented" in entry.get("reason", ""):
                    self.assertEqual(named, article, entry)
                    found[named] += 1
        # The other cells of those rows: risk-weighted amounts, the SA/IRB split and the output floor.
        self.assertEqual(found, {"Article 281": 199, "Article 282": 19})

    def test_a_reason_that_promises_a_later_fill_is_found(self) -> None:
        for reason in ("Not yet: #850", "Simplified SA-CCR, filled after #107.", "Waiting for the OEM.",
                       "A flag on Trades (#858) would allow it.", "Planned for a later version."):
            mapping = copy.deepcopy(self.mapping)
            entry = next(e for e in mapping["cells"] if e["status"] == "NOT_FILLED")
            entry["reason"] = reason
            with self.subTest(reason=reason):
                findings = cp.check(self.layout, mapping)
                self.assertEqual(len(findings), 1, findings)
                self.assertIn("promises a later fill", findings[0])

    def test_a_status_other_than_filled_or_not_filled_is_found(self) -> None:
        mapping = copy.deepcopy(self.mapping)
        mapping["cells"][0]["status"] = "NOT_YET"
        findings = cp.check(self.layout, mapping)
        self.assertTrue(any("unknown status 'NOT_YET'" in f for f in findings), findings)

    def test_the_enumerated_cells_of_c_34_06_name_their_dpm_members(self) -> None:
        enumerations = self.mapping["enumerations"]
        self.assertEqual(enumerations["C_34.06/0050"]["hierarchy"], "qTE_5")
        self.assertEqual(enumerations["C_34.06/0040"]["members"], cp.SECTOR_MEMBERS)
        self.assertNotIn("eba_qSR:qx2042", enumerations["C_34.06/0040"]["members"].values())   # #873
        mapping = copy.deepcopy(self.mapping)
        mapping["enumerations"]["C_34.06/0030"]["members"]["LEI"] = "LEI"
        del mapping["enumerations"]["C_34.06/0060"]
        findings = cp.check(self.layout, mapping)
        self.assertTrue(any("C_34.06/0030: members" in f for f in findings), findings)
        self.assertTrue(any("are not the enumerated cells" in f for f in findings), findings)

    def test_risk_weighted_amounts_are_never_filled(self) -> None:
        for sheet in self.layout["sheets"]:
            rwea = {c["code"] for c in sheet["columns"] if c["label"].startswith("Risk weighted exposure amounts")}
            for entry in self.mapping["cells"]:
                if entry["sheet"] == sheet["sheet"] and entry["column"] in rwea:
                    self.assertEqual(entry["status"], "NOT_FILLED", entry)


class Figures(unittest.TestCase):
    def setUp(self) -> None:
        self.values = cp.compute(portfolio())

    def test_the_sa_ccr_row_of_c_34_02_a(self) -> None:
        v = self.values
        self.assertEqual(v[(A1, "0030", "0020")], 7)          # T1, T2, X1 (two legs), T5, T6, T7, T8
        self.assertEqual(v[(A1, "0030", "0030")], 8300.0)     # X1 counts its largest leg once
        self.assertEqual(v[(A1, "0030", "0040")], 600.0)      # N1 500 + N3 100
        self.assertEqual(v[(A1, "0030", "0050")], 200.0)      # N2, reported positive
        self.assertEqual((v[(A1, "0030", "0060")], v[(A1, "0030", "0070")]), (200.0, 80.0))
        self.assertEqual((v[(A1, "0030", "0080")], v[(A1, "0030", "0090")]), (30.0, 50.0))
        self.assertEqual((v[(A1, "0030", "0100")], v[(A1, "0030", "0110")]), (400.0, 1150.0))
        self.assertEqual(v[(A1, "0030", "0150")], 2310.0)     # pre-CRM: 1500 + 600 + 210
        for column in ("0160", "0170"):
            self.assertEqual(v[(A1, "0030", column)], 2170.0)

    def test_z_axis_0002_leaves_out_the_ccp(self) -> None:
        self.assertEqual(self.values[(A2, "0030", "0170")], 1960.0)
        self.assertEqual(self.values[(A2, "0030", "0040")], 500.0)
        self.assertEqual(self.values[(A2, "0030", "0150")], 2100.0)

    def test_c_34_03_rows(self) -> None:
        v = self.values
        self.assertEqual(v[(C3, "0010", "0070")], 1150.0)
        self.assertEqual(v[(C3, "0020", "0030")], 0)
        self.assertEqual((v[(C3, "0060", "0030")], v[(C3, "0130", "0030")]), (2, 1))  # single-class trades
        self.assertEqual((v[(C3, "0070", "0010")], v[(C3, "0070", "0070")]), ("EUR", 200.0))  # |MtM| 700 > USD 300
        self.assertEqual((v[(C3, "0080", "0010")], v[(C3, "0080", "0070")]), ("USD", 400.0))
        self.assertIsNone(v[(C3, "0090", "0010")])
        self.assertEqual((v[(C3, "0140", "0010")], v[(C3, "0140", "0020")]), ("EUR", "USD"))
        self.assertEqual(v[(C3, "0140", "0030")], 1)
        self.assertEqual((v[(C3, "0050", "0050")], v[(C3, "0050", "0060")]), (700.0, -300.0))
        self.assertEqual((v[(C3, "0250", "0030")], v[(C3, "0260", "0030")]), (1, 1))
        self.assertEqual((v[(C3, "0220", "0040")], v[(C3, "0210", "0040")]), (800.0, 0.0))
        self.assertEqual((v[(C3, "0290", "0040")], v[(C3, "0290", "0070")]), (300.0, 100.0))

    def test_a_transaction_with_legs_in_several_asset_classes(self) -> None:
        run = portfolio()
        run.legs[1].economic_trade = "X1"  # T2 (IR) joins the FX trade X1 (T3, T4)
        v = cp.compute(run)
        self.assertEqual(v[(C3, "0020", "0030")], 1)          # X1: IR and FX
        self.assertEqual(v[(C3, "0020", "0040")], 3000.0)     # its largest leg, once
        self.assertEqual((v[(C3, "0030", "0030")], v[(C3, "0040", "0030")]), (0, 0))
        self.assertEqual((v[(C3, "0050", "0030")], v[(C3, "0060", "0030")]), (2, 1))  # IR: T1 and X1; only T1
        self.assertEqual((v[(C3, "0120", "0030")], v[(C3, "0130", "0030")]), (1, 0))  # FX: X1; none only FX
        self.assertEqual(v[(C3, "0010", "0030")], 6)

    def test_inflation_is_ranked_with_its_currency(self) -> None:
        run = portfolio()
        run.legs.append(Leg("T11", "N1", "IR", "OK", risk_factor="eur-INFL", notional=500.0, mtm=10.0))
        run.hedging_sets.append(HedgingSet("N1", "IR", "EUR-INFL", 250.0))
        v = cp.compute(run)
        self.assertEqual((v[(C3, "0070", "0010")], v[(C3, "0070", "0070")]), ("EUR", 450.0))  # add-on 200 + 250
        self.assertEqual((v[(C3, "0070", "0030")], v[(C3, "0070", "0040")]), (2, 1500.0))
        self.assertEqual(v[(C3, "0080", "0010")], "USD")
        self.assertIsNone(v[(C3, "0090", "0010")])

    def test_engine_hedging_set_keys_give_the_same_cells(self) -> None:
        # HedgingSets holds the engine's keys (IR|EUR|STD, FX|EUR/USD|STD, CO|ENERGY|STD), and a leg may
        # name its FX pair in either order: the cells are those of the bare keys (Codex on #879).
        engine = portfolio()
        engine.hedging_sets = [HedgingSet(h.netting_set, h.asset_class, f"{h.asset_class}|{h.key}|STD", h.add_on)
                               for h in engine.hedging_sets]
        engine.hedging_sets.append(HedgingSet("N1", "IR", "IR|EUR|BASIS", 0.0))
        engine.legs[3].risk_factor = "USD/EUR"
        expected = cp.compute(portfolio())
        self.assertEqual(cp.compute(engine), expected)
        self.assertEqual((expected[(C3, "0070", "0010")], expected[(C3, "0070", "0070")]), ("EUR", 200.0))
        self.assertEqual((expected[(C3, "0140", "0010")], expected[(C3, "0140", "0020")]), ("EUR", "USD"))
        self.assertEqual(cp.bucket("FX", "FX|EUR/USD|STD"), cp.bucket("FX", "usdeur"))
        self.assertEqual(cp.bucket("IR", "IR|EUR-INFL|STD"), "EUR")

    def test_c_34_06_ranks_by_exposure_value(self) -> None:
        rows = cp.counterparty_rows(portfolio())
        self.assertEqual([r["id"] for r in rows], ["CP-A", "CP-B", "CP-C"])
        self.assertEqual((rows[0]["code_type"], rows[0]["sector"]), ("eba_qCO:qx2000", "eba_qSR:qx2023"))
        self.assertEqual((rows[0]["residency"], rows[2]["residency"]), ("eba_GA:IT", "eba_GA:FR"))
        self.assertEqual((rows[1]["code"], rows[1]["code_type"]), ("NAT-1", "eba_qCO:qx2001"))
        self.assertEqual(rows[1]["sector"], "eba_qSR:qx2040")
        self.assertEqual(rows[1]["cmv_negative"], 200.0)
        self.assertEqual(rows[2]["ccp_type"], cp.CCP_QUALIFYING)
        self.assertEqual((rows[1]["national_code"], rows[1]["notional"]), (None, 1500.0))  # 0035 only beside an LEI
        self.assertEqual(rows[0]["notional"], 6000.0)         # T1 1000 + T2 3000 + X1 2000 once

    def test_an_ofc_counterparty_takes_the_member_of_its_investment_firm_flag(self) -> None:
        # #873: Y is qTE:qx2024 Investment firms, N qES:qx2009, read as TryBool reads a flag; blank or not a
        # flag leaves the sector empty.
        for flag, member in (("N", "eba_qES:qx2009"), ("Y", "eba_qTE:qx2024"), (" y ", "eba_qTE:qx2024"),
                             ("YES", "eba_qTE:qx2024"), ("0", "eba_qES:qx2009"), ("", None), ("X", None)):
            run = portfolio()
            run.counterparties[2].investment_firm = flag
            self.assertEqual(cp.counterparty_rows(run)[2]["sector"], member, flag)
        run = portfolio()
        run.counterparties[1].investment_firm = "Y"                 # CP-B is NFC: the flag is not read
        self.assertEqual(cp.counterparty_rows(run)[1]["sector"], "eba_qSR:qx2040")

    def test_the_qccp_flag_is_read_as_the_run_reads_it(self) -> None:
        # #933: TRUE, YES or 0 is a valid QCCP flag for the engine (TryBool), so 0050 is filled for it too.
        for flag, member in (("TRUE", cp.CCP_QUALIFYING), (" yes ", cp.CCP_QUALIFYING), ("1", cp.CCP_QUALIFYING),
                             ("FALSE", cp.CCP_NON_QUALIFYING), ("no", cp.CCP_NON_QUALIFYING),
                             ("0", cp.CCP_NON_QUALIFYING), ("X", None)):
            run = portfolio()
            run.netting_sets[2].qccp = flag
            self.assertEqual(cp.counterparty_rows(run)[2]["ccp_type"], member, flag)

    def test_a_netting_set_without_an_identifier_is_not_ranked(self) -> None:
        run = portfolio()
        run.netting_sets[0].counterparty_id = ""
        self.assertEqual([r["id"] for r in cp.counterparty_rows(run)], ["CP-B", "CP-C"])


def issue_912() -> Run:
    """The portfolio of #912: one credit hedging set in NS-C with a single-name leg (notional 100, MtM +10) and an
    index leg (800, -5); one equity hedging set in NS-E with a single-name leg (500, -150) and an index leg
    (700, +50). Netted per hedging set, the credit row would show +5 and the equity row -100."""
    sets = [
        NettingSet("NS-C", "CRR", "VALID", v=5.0, rc=5.0, pfe=40.0, ead=63.0, ead_pre_crm=63.0, add_ons={"CR": 40.0},
                   sector="NFC", counterparty_id="CP1"),
        NettingSet("NS-E", "CRR", "VALID", v=-100.0, rc=0.0, pfe=200.0, ead=280.0, ead_pre_crm=280.0,
                   add_ons={"EQ": 250.0}, sector="NFC", counterparty_id="CP2"),
    ]
    legs = [
        Leg("C1", "NS-C", "CR", "OK", sub_class="SINGLE", notional=100.0, mtm=10.0),
        Leg("C2", "NS-C", "CR", "OK", sub_class="IG_INDEX", notional=800.0, mtm=-5.0),
        Leg("E1", "NS-E", "EQ", "OK", sub_class="SINGLE", notional=500.0, mtm=-150.0),
        Leg("E2", "NS-E", "EQ", "OK", sub_class="INDEX", notional=700.0, mtm=50.0),
    ]
    counterparties = [Counterparty("CP1", "Counterparty one", category="CORPORATE"),
                      Counterparty("CP2", "Counterparty two", category="CORPORATE")]
    return Run(sets, legs, [], counterparties)


def issue_903() -> Run:
    """The independent portfolio of #903. NS-A (CP1, no code; unmargined, NICA received 100, V 10, add-on 200):
    the economic trade CCS1, an IR EUR leg (notional 100, MtM +30), an IR USD leg (110, 0) and an FX EUR/USD leg
    (100, 0), and the IR EUR swap S2 (200, -20). NS-B (CP2, national code only): the IR USD swap S3 (50, -90)."""
    floor = cp.MULTIPLIER_FLOOR
    multiplier = floor + (1.0 - floor) * math.exp((10.0 - 100.0) / (2.0 * (1.0 - floor) * 200.0))
    sets = [
        NettingSet("NS-A", "CRR", "VALID", v=10.0, rc=0.0, pfe=multiplier * 200.0, ead=1.4 * multiplier * 200.0,
                   ead_pre_crm=cp.pre_crm_ead(10.0, 1.4, 200.0), add_ons={"IR": 150.0, "FX": 50.0}, nica=100.0,
                   sector="NFC", counterparty_id="CP1"),
        NettingSet("NS-B", "CRR", "VALID", v=-90.0, rc=0.0, pfe=5.0, ead=7.0, ead_pre_crm=7.0, add_ons={"IR": 5.0},
                   sector="NFC", counterparty_id="CP2"),
    ]
    legs = [
        Leg("CCS1-EUR", "NS-A", "IR", "OK", risk_factor="EUR", notional=100.0, mtm=30.0, economic_trade="CCS1"),
        Leg("CCS1-USD", "NS-A", "IR", "OK", risk_factor="USD", notional=110.0, mtm=0.0, economic_trade="CCS1"),
        Leg("CCS1-FX", "NS-A", "FX", "OK", risk_factor="EUR/USD", notional=100.0, mtm=0.0, economic_trade="CCS1"),
        Leg("S2", "NS-A", "IR", "OK", risk_factor="EUR", notional=200.0, mtm=-20.0),
        Leg("S3", "NS-B", "IR", "OK", risk_factor="USD", notional=50.0, mtm=-90.0),
    ]
    hedging = [HedgingSet("NS-A", "IR", "IR|EUR|STD", 100.0), HedgingSet("NS-A", "IR", "IR|USD|STD", 50.0),
               HedgingSet("NS-A", "FX", "FX|EUR/USD|STD", 50.0), HedgingSet("NS-B", "IR", "IR|USD|STD", 5.0)]
    counterparties = [Counterparty("CP1", "Counterparty one", category="CORPORATE"),
                      Counterparty("CP2", "Counterparty two", national_code="IT-123", category="CORPORATE")]
    return Run(sets, legs, hedging, counterparties)


class Issue903(unittest.TestCase):
    """The independent numerical tests of #903 and its cross-template identities."""

    def setUp(self) -> None:
        self.run_ = issue_903()
        self.values = cp.compute(self.run_)

    def test_transactions_and_notional_count_each_trade_once(self) -> None:
        self.assertEqual(self.values[(A1, "0030", "0020")], 3)
        self.assertEqual(self.values[(A1, "0030", "0030")], 360.0)   # CCS1 110 (largest leg) + S2 200 + S3 50

    def test_pre_crm_exposure_value_disregards_collateral_and_margining(self) -> None:
        self.assertAlmostEqual(self.run_.netting_sets[0].ead, 223.90, places=2)   # the EAD, multiplier 0.79966
        self.assertAlmostEqual(cp.pre_crm_ead(10.0, 1.4, 200.0), 294.00, places=10)   # 1.4 x (10 + 200)
        self.assertAlmostEqual(self.values[(A1, "0030", "0150")], 301.00, places=10)  # NS-A 294 + NS-B 7
        self.assertAlmostEqual(self.values[(A1, "0030", "0170")], 223.90 + 7.0, places=2)
        self.assertAlmostEqual(cp.pre_crm_ead(-1000.0, 1.0, 10.0), 0.05 * 10.0, places=10)  # the floor
        self.assertEqual(cp.pre_crm_ead(-5.0, 1.4, 0.0), 0.0)

    def test_cmv_is_netted_within_each_hedging_set(self) -> None:
        # IR hedging sets, split by category sub-set (#922, decision 19): NS-A EUR holds CCS1-EUR (+30, a trade in
        # two categories) and S2 (-20, in one), netted apart; NS-A USD 0, NS-B USD -90; 0060 negative as required.
        self.assertEqual((self.values[(C3, "0050", "0050")], self.values[(C3, "0050", "0060")]), (30.0, -110.0))
        self.assertEqual((self.values[(C3, "0010", "0050")], self.values[(C3, "0010", "0060")]), (30.0, -110.0))
        self.assertEqual((self.values[(C3, "0060", "0050")], self.values[(C3, "0060", "0060")]), (0.0, -110.0))
        self.assertEqual((self.values[(C3, "0020", "0050")], self.values[(C3, "0020", "0060")]), (30.0, 0.0))

    def test_currencies_rank_by_the_absolute_cmv_of_their_legs(self) -> None:
        self.assertEqual((self.values[(C3, "0070", "0010")], self.values[(C3, "0080", "0010")]), ("USD", "EUR"))
        # CCS1 counts in the row of its larger IR leg, USD 110, only (#922, decision 20)
        self.assertEqual((self.values[(C3, "0070", "0030")], self.values[(C3, "0070", "0040")]), (2, 160.0))  # CCS1, S3
        self.assertEqual((self.values[(C3, "0080", "0030")], self.values[(C3, "0080", "0040")]), (1, 200.0))  # S2
        # the CMV stays on the hedging sets: EUR holds CCS1-EUR +30 and S2 -20, in their category sub-sets
        self.assertEqual((self.values[(C3, "0080", "0050")], self.values[(C3, "0080", "0060")]), (30.0, -20.0))

    def test_c_34_06_code_and_national_code(self) -> None:
        rows = {r["id"]: r for r in cp.counterparty_rows(self.run_)}
        self.assertIsNone(rows["CP1"]["code"])
        self.assertEqual((rows["CP2"]["code"], rows["CP2"]["national_code"]), ("IT-123", None))
        codes = [(f["code"], f["reference"]) for f in cp.run_findings(self.run_)]
        self.assertEqual(codes, [(cp.FINDING_CODE_MISSING, "CP1")])

    def test_cross_template_identities(self) -> None:
        v = self.values
        classes = sum(v[(C3, row, "0030")] for row in cp.CLASS_ROWS)
        extra = v[(C3, "0020", "0030")] + 2 * v[(C3, "0030", "0030")]
        self.assertEqual(classes, v[(C3, "0010", "0030")] + extra)   # 4 = 3 + 1: IR 3, FX 1
        self.assertEqual(v[(C3, "0010", "0070")], sum(v[(C3, row, "0070")] for row in cp.CLASS_ROWS))
        whole = cp.compute(portfolio())
        ccp = sum(n.ead for n in portfolio().netting_sets if n.clearing_role == "CCP")
        self.assertEqual(whole[(A1, "0030", "0170")] - whole[(A2, "0030", "0170")], ccp)
        for run in (portfolio(), self.run_):
            total = cp.compute(run)[(A1, "0030", "0170")]
            self.assertAlmostEqual(sum(r["ead"] for r in cp.counterparty_rows(run)), total, places=10)
        for n in self.run_.netting_sets:
            self.assertAlmostEqual(n.ead, 1.4 * (n.rc + n.pfe), places=10)   # no cap: alpha x (RC + PFE)


class RunFindings(unittest.TestCase):
    def test_a_top_twenty_counterparty_without_a_single_sector(self) -> None:
        run = portfolio()
        run.netting_sets[2].sector = ""
        self.assertIn((cp.FINDING_SECTOR, "CP-C"), [(f["code"], f["reference"]) for f in cp.run_findings(run)])

    def test_a_top_twenty_ofc_counterparty_without_an_investment_firm_flag(self) -> None:
        run = portfolio()
        run.counterparties[2].investment_firm = ""
        findings = [(f["code"], f["reference"], f["message"]) for f in cp.run_findings(run)]
        self.assertEqual(findings, [(cp.FINDING_INVESTMENT_FIRM, "CP-C",
                                     "Counterparty ranked 3 in COREP C 34.06 has the sector OFC but Investment firm "
                                     "is not Y or N, so its detailed sector is left empty. The EAD is unaffected.")])
        run.netting_sets[2].sector = ""                             # no single sector: C34-SECTOR only
        self.assertEqual([f["code"] for f in cp.run_findings(run)], [cp.FINDING_SECTOR])

    def test_exposure_left_out_of_the_ranking_is_named(self) -> None:
        run = portfolio()
        run.netting_sets[1].counterparty_id = ""
        run.netting_sets[2].counterparty_id = "CP-UNKNOWN"
        findings = [f for f in cp.run_findings(run) if f["code"] == cp.FINDING_UNRANKED]
        self.assertEqual(len(findings), 1)
        self.assertEqual(findings[0]["reference"], "TOTAL CRR")
        self.assertIn("2 VALID CRR netting set(s)", findings[0]["message"])
        self.assertIn("EAD 770,", findings[0]["message"])         # N2 560 + N3 210
        for n in run.netting_sets:
            n.counterparty_id = ""
        self.assertEqual([f for f in cp.run_findings(run) if f["code"] == cp.FINDING_UNRANKED], [])  # input unused

    def test_a_bank_without_an_lei(self) -> None:
        run = portfolio()
        run.counterparties.append(Counterparty("CP-D", "Bank D", category="bank", national_code="NAT-9"))
        self.assertIn((cp.FINDING_BANK_LEI, "CP-D"), [(f["code"], f["reference"]) for f in cp.run_findings(run)])
        self.assertEqual(cp.run_findings(portfolio()), [])

    def test_withheld_netting_sets_are_counted_for_the_completeness_indicator(self) -> None:
        self.assertEqual(cp.completeness(portfolio()), {"valid": 3, "withheld": 1, "withheld_ids": ["N5"]})


class Classification(unittest.TestCase):
    def test_a_cdo_tranche_is_multi_name_whatever_its_sub_class(self) -> None:
        run = portfolio()
        run.legs[7].sub_class, run.legs[7].instrument = "SINGLE", "CDO"
        v = cp.compute(run)
        self.assertEqual((v[(C3, "0220", "0030")], v[(C3, "0210", "0030")]), (1, 0))

    def test_credit_and_equity_cmv_nets_per_single_and_multi_name_sub_set(self) -> None:
        # #912, decision 18 (option b): the single-name and multi-name legs of one hedging set net apart.
        v = cp.compute(issue_912())
        cells = {row: (v[(C3, row, "0050")], v[(C3, row, "0060")]) for row in ("0190", "0210", "0220")}
        self.assertEqual(cells, {"0190": (10.0, -5.0), "0210": (10.0, 0.0), "0220": (0.0, -5.0)})
        cells = {row: (v[(C3, row, "0050")], v[(C3, row, "0060")]) for row in ("0230", "0250", "0260")}
        self.assertEqual(cells, {"0230": (50.0, -150.0), "0250": (0.0, -150.0), "0260": (50.0, 0.0)})

    def test_the_additive_rules_of_the_credit_and_equity_rows_hold(self) -> None:
        # EBA rule v09821_m (Q&A 2022_6393): 0190 = 0210 + 0220 in columns 0030 to 0060; the same for equity.
        for run in (issue_912(), portfolio()):
            v = cp.compute(run)
            for total, single, multi in (("0190", "0210", "0220"), ("0230", "0250", "0260")):
                for col in ("0030", "0040", "0050", "0060"):
                    parts = [v[(C3, r, col)] or 0 for r in (single, multi)]
                    self.assertAlmostEqual(v[(C3, total, col)] or 0, sum(parts), places=10, msg=f"{total} {col}")

    def test_hedging_set_keys_without_tradecalc(self) -> None:
        self.assertEqual(cp.leg_hedging_set(Leg("a", "N", "FX", "OK", risk_factor="usd/eur")), "FX|EUR/USD|STD")
        self.assertEqual(cp.leg_hedging_set(Leg("b", "N", "CO", "OK", sub_class="OIL_GAS")), "CO|ENERGY|STD")
        self.assertEqual(cp.leg_hedging_set(Leg("c", "N", "CR", "OK", risk_factor="X")), "CR|STD")
        self.assertEqual(cp.leg_hedging_set(Leg("d", "N", "IR", "OK", hedging_set="ir|eur|basis")), "IR|EUR|BASIS")



def legs_in_one_hedging_set() -> Run:
    """#922, point 1: T2 (IR EUR, MtM -300) joins the FX trade X1, so the IR EUR hedging set of N1 holds T1 (+700,
    a trade in one category) and T2 (-300, a trade in two)."""
    run = portfolio()
    run.legs[1].economic_trade, run.legs[1].risk_factor = "X1", "EUR"
    return run


def legs_in_two_pairs() -> Run:
    """#922, point 2 for FX: the economic trade P1 has an FX EUR/USD leg (notional 100) and an FX GBP/USD leg (300),
    and the trade P2 an IR GBP leg and an IR USD leg of the same notional (200 each); a trade in three categories
    (IR, FX, CO) and one in four (IR, FX, EQ, CR) complete the multi-category rows."""
    run = portfolio()
    run.legs += [
        Leg("P1-A", "N1", "FX", "OK", risk_factor="EUR/USD", notional=100.0, mtm=20.0, economic_trade="P1"),
        Leg("P1-B", "N1", "FX", "OK", risk_factor="GBP/USD", notional=-300.0, mtm=-5.0, economic_trade="P1"),
        Leg("P2-A", "N1", "IR", "OK", risk_factor="USD", notional=200.0, mtm=15.0, economic_trade="P2"),
        Leg("P2-B", "N1", "IR", "OK", risk_factor="GBP", notional=-200.0, mtm=-40.0, economic_trade="P2"),
        Leg("M3-A", "N2", "IR", "OK", risk_factor="EUR", notional=50.0, mtm=60.0, economic_trade="M3"),
        Leg("M3-B", "N2", "FX", "OK", risk_factor="EUR/USD", notional=40.0, mtm=-10.0, economic_trade="M3"),
        Leg("M3-C", "N2", "CO", "OK", sub_class="OIL_GAS", notional=30.0, mtm=25.0, economic_trade="M3"),
        Leg("M4-A", "N2", "IR", "OK", risk_factor="EUR", notional=10.0, mtm=-70.0, economic_trade="M4"),
        Leg("M4-B", "N2", "FX", "OK", risk_factor="EUR/USD", notional=20.0, mtm=5.0, economic_trade="M4"),
        Leg("M4-C", "N2", "EQ", "OK", sub_class="SINGLE", notional=30.0, mtm=40.0, economic_trade="M4"),
        Leg("M4-D", "N2", "CR", "OK", sub_class="SINGLE", notional=40.0, mtm=-1.0, economic_trade="M4"),
    ]
    run.hedging_sets += [HedgingSet("N1", "FX", "GBP/USD", 30.0), HedgingSet("N1", "IR", "GBP", 10.0)]
    run.netting_sets[0].add_ons = {"IR": 610.0, "FX": 130.0}   # the netting set's add-ons follow its hedging sets
    return run


class Issue922(unittest.TestCase):
    """The EBA 4.2 rules of C 34.03 (#922): decisions 19 and 20 of docs/corep/C34.md."""

    def test_a_category_row_never_shows_more_cmv_than_its_total(self) -> None:
        # Decision 19: T1 and T2 net apart, so 0050 = 700 / -300 (it was 400 / 0) and 0060 = 700 / 0.
        v = cp.compute(legs_in_one_hedging_set())
        cells = {row: (v[(C3, row, "0050")], v[(C3, row, "0060")]) for row in ("0010", "0020", "0050", "0060")}
        self.assertEqual(cells, {"0010": (950.0, -550.0), "0020": (100.0, -300.0), "0050": (700.0, -300.0),
                                 "0060": (700.0, 0.0)})

    def test_a_trade_counts_in_the_currency_or_pair_of_its_largest_leg(self) -> None:
        v = cp.compute(legs_in_two_pairs())
        rows = {v[(C3, row, "0010")] + "/" + (v.get((C3, row, "0020")) or ""): row
                for row in ("0070", "0080", "0090", "0140", "0150") if v[(C3, row, "0010")]}
        # P1 counts in GBP/USD (300 > 100) only; the EUR/USD row keeps X1, M3 and M4, and P1-A's MtM in its CMV
        self.assertEqual((v[(C3, rows["GBP/USD"], "0030")], v[(C3, rows["GBP/USD"], "0040")]), (1, 300.0))
        self.assertEqual((v[(C3, rows["EUR/USD"], "0030")], v[(C3, rows["EUR/USD"], "0040")]), (3, 2060.0))
        # P2: two IR legs of 200, the tie goes to GBP, the first code
        self.assertEqual((v[(C3, rows["GBP/"], "0030")], v[(C3, rows["GBP/"], "0040")]), (1, 200.0))
        self.assertEqual((v[(C3, rows["USD/"], "0030")], v[(C3, rows["USD/"], "0040")]), (1, 3000.0))
        self.assertEqual(cp.home_buckets(legs_in_two_pairs().legs, "IR")[("E", "P2")], "GBP")

    def test_every_active_rule_holds_on_the_test_portfolios(self) -> None:
        inflation = portfolio()
        inflation.legs.append(Leg("T11", "N1", "IR", "OK", risk_factor="EUR-INFL", notional=500.0, mtm=10.0))
        several = portfolio()
        several.legs[1].economic_trade = "X1"
        runs = {"portfolio": portfolio(), "several classes": several, "inflation": inflation,
                "one hedging set": legs_in_one_hedging_set(), "two pairs": legs_in_two_pairs(),
                "#903": issue_903(), "#912": issue_912()}
        for name, run in runs.items():
            self.assertEqual(cp.c3403_rule_findings(cp.compute(run)), [], name)
        v = cp.compute(legs_in_two_pairs())
        self.assertEqual((v[(C3, "0030", "0030")], v[(C3, "0040", "0030")]), (1, 1))

    def test_a_broken_rule_is_named(self) -> None:
        v = cp.compute(issue_903())
        v[(C3, "0080", "0030")] = 2
        v[(C3, "0130", "0050")] = -1.0
        findings = cp.c3403_rule_findings(v)
        self.assertEqual(len(findings), 2, findings)
        self.assertTrue(findings[0].startswith("v09817_m c0030"))
        self.assertTrue(findings[1].startswith("v90215_s r0130 c0050"))


class VbaWriter(unittest.TestCase):
    """The cell list of CORE_Corep.bas, which the VBA writer fills (#666 part C)."""

    def test_the_module_holds_the_cell_list_the_mapping_generates(self) -> None:
        self.assertEqual(cp.vba_findings(), [])

    def test_a_stale_or_unmarked_cell_list_is_found(self) -> None:
        current = cp.VBA_MODULE.read_bytes().decode("cp1252")
        with tempfile.TemporaryDirectory() as folder:
            stale = Path(folder) / "CORE_Corep.bas"
            stale.write_bytes(current.replace('|0170|ead|+;"', '|0170|ead|;"', 1).encode("cp1252"))
            self.assertEqual(len(cp.vba_findings(stale)), 1)
            stale.write_bytes(current.replace(cp.VBA_END, "'END", 1).encode("cp1252"))
            self.assertIn("markers", cp.vba_findings(stale)[0])

    def test_every_filled_cell_is_one_entry_with_its_sign(self) -> None:
        mapping, layout = cp.load(cp.MAPPING), cp.load(cp.LAYOUT)
        lines = cp.vba_cell_lines(mapping, layout)
        self.assertEqual(len(lines), sum(1 for e in mapping["cells"] if e["status"] == "FILLED"))
        self.assertTrue(all(line.endswith(';"') for line in lines[:-1]))
        self.assertFalse(lines[-1].endswith(';"'))
        self.assertIn(f'"{C3}|0010|0060|cmv_negative|-;"', "\n".join(lines))

    def test_a_rank_beyond_the_currencies_leaves_its_whole_row_empty(self) -> None:
        v = cp.compute(portfolio())
        for column in ("0010", "0030", "0040", "0050", "0060", "0070"):
            self.assertIsNone(v[(C3, "0090", column)], column)
        for column in ("0010", "0020", "0030", "0040", "0050", "0060", "0070"):
            self.assertIsNone(v[(C3, "0150", column)], column)


if __name__ == "__main__":
    unittest.main()
