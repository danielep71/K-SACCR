"""The COREP C 34 layout, its mapping and the reference of the filled cells (#666)."""
from __future__ import annotations

import copy
import unittest

import corep as cp
from corep import Counterparty, HedgingSet, Leg, NettingSet, Run

A1 = "C_34.02.a(0001)"
A2 = "C_34.02.a(0002)"
C3 = "C_34.03(0001)"


def portfolio() -> Run:
    """CRR: N1 (bank, margined, V 500), N2 (corporate, V -200), N3 (QCCP); BCBS and INVALID sets are left out."""
    sets = [
        NettingSet("N1", "CRR", "VALID", v=500.0, rc=300.0, pfe=700.0, ead=1400.0,
                   add_ons={"IR": 600.0, "FX": 100.0}, variation_margin=200.0, nica=-50.0,
                   sector="CI", counterparty_id="CP-A"),
        NettingSet("N2", "CRR", "VALID", v=-200.0, rc=0.0, pfe=400.0, ead=560.0,
                   add_ons={"EQ": 300.0, "CO": 100.0}, variation_margin=-80.0, nica=30.0,
                   sector="NFC", counterparty_id="CP-B"),
        NettingSet("N3", "CRR", "VALID", v=100.0, rc=100.0, pfe=50.0, ead=210.0, add_ons={"CR": 50.0},
                   clearing_role="CCP", qccp="Y", counterparty_id="CP-C"),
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
                      Counterparty("CP-C", "CCP C", lei="5299000J2N45DDNE4Y28", country="FR")]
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

    def test_simplified_and_original_exposure_cells_wait_for_their_issues(self) -> None:
        for entry in self.mapping["cells"]:
            if entry["status"] == "NOT_FILLED":
                continue  # risk-weighted amounts, the SA/IRB split and the output floor are never filled
            if entry["sheet"] == "C_34.03(0002)" or (entry["sheet"].startswith("C_34.02.a") and entry["row"] == "0020"):
                self.assertEqual((entry["status"], entry["issue"]), ("NOT_YET", 850), entry)
            if entry["sheet"].startswith("C_34.02.a") and entry["row"] == "0010":
                self.assertEqual((entry["status"], entry["issue"]), ("NOT_YET", 851), entry)

    def test_the_enumerated_cells_of_c_34_06_name_their_dpm_members(self) -> None:
        enumerations = self.mapping["enumerations"]
        self.assertEqual(enumerations["C_34.06/0050"]["hierarchy"], "qTE_5")
        self.assertEqual(enumerations["C_34.06/0040"]["members"], cp.SECTOR_CODES)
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
        self.assertEqual(v[(A1, "0030", "0030")], 10300.0)    # absolute notionals of the used legs
        self.assertEqual(v[(A1, "0030", "0040")], 600.0)      # N1 500 + N3 100
        self.assertEqual(v[(A1, "0030", "0050")], 200.0)      # N2, reported positive
        self.assertEqual((v[(A1, "0030", "0060")], v[(A1, "0030", "0070")]), (200.0, 80.0))
        self.assertEqual((v[(A1, "0030", "0080")], v[(A1, "0030", "0090")]), (30.0, 50.0))
        self.assertEqual((v[(A1, "0030", "0100")], v[(A1, "0030", "0110")]), (400.0, 1150.0))
        for column in ("0150", "0160", "0170"):
            self.assertEqual(v[(A1, "0030", column)], 2170.0)

    def test_z_axis_0002_leaves_out_the_ccp(self) -> None:
        self.assertEqual(self.values[(A2, "0030", "0170")], 1960.0)
        self.assertEqual(self.values[(A2, "0030", "0040")], 500.0)

    def test_c_34_03_rows(self) -> None:
        v = self.values
        self.assertEqual(v[(C3, "0010", "0070")], 1150.0)
        self.assertEqual(v[(C3, "0020", "0030")], 0)
        self.assertEqual((v[(C3, "0060", "0030")], v[(C3, "0130", "0030")]), (2, 1))  # single-class trades
        self.assertEqual((v[(C3, "0070", "0010")], v[(C3, "0070", "0070")]), ("USD", 400.0))
        self.assertEqual((v[(C3, "0080", "0010")], v[(C3, "0080", "0070")]), ("EUR", 200.0))
        self.assertIsNone(v[(C3, "0090", "0010")])
        self.assertEqual((v[(C3, "0140", "0010")], v[(C3, "0140", "0020")]), ("EUR", "USD"))
        self.assertEqual(v[(C3, "0140", "0030")], 1)
        self.assertEqual(v[(C3, "0050", "0060")], -300.0)
        self.assertEqual((v[(C3, "0250", "0030")], v[(C3, "0260", "0030")]), (1, 1))
        self.assertEqual((v[(C3, "0220", "0040")], v[(C3, "0210", "0040")]), (800.0, 0.0))
        self.assertEqual((v[(C3, "0290", "0040")], v[(C3, "0290", "0070")]), (300.0, 100.0))

    def test_a_transaction_with_legs_in_several_asset_classes(self) -> None:
        run = portfolio()
        run.legs[1].economic_trade = "X1"  # T2 (IR) joins the FX trade X1 (T3, T4)
        v = cp.compute(run)
        self.assertEqual(v[(C3, "0020", "0030")], 1)          # X1: IR and FX
        self.assertEqual(v[(C3, "0020", "0040")], 7000.0)     # its three legs
        self.assertEqual((v[(C3, "0030", "0030")], v[(C3, "0040", "0030")]), (0, 0))
        self.assertEqual((v[(C3, "0050", "0030")], v[(C3, "0060", "0030")]), (2, 1))  # IR: T1 and X1; only T1
        self.assertEqual((v[(C3, "0120", "0030")], v[(C3, "0130", "0030")]), (1, 0))  # FX: X1; none only FX
        self.assertEqual(v[(C3, "0010", "0030")], 6)

    def test_inflation_is_ranked_with_its_currency(self) -> None:
        run = portfolio()
        run.legs.append(Leg("T11", "N1", "IR", "OK", risk_factor="eur-INFL", notional=500.0, mtm=10.0))
        run.hedging_sets.append(HedgingSet("N1", "IR", "EUR-INFL", 250.0))
        v = cp.compute(run)
        self.assertEqual((v[(C3, "0070", "0010")], v[(C3, "0070", "0070")]), ("EUR", 450.0))  # 200 + 250 > USD 400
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
        self.assertEqual((expected[(C3, "0070", "0010")], expected[(C3, "0070", "0070")]), ("USD", 400.0))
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

    def test_a_netting_set_without_an_identifier_is_not_ranked(self) -> None:
        run = portfolio()
        run.netting_sets[0].counterparty_id = ""
        self.assertEqual([r["id"] for r in cp.counterparty_rows(run)], ["CP-B", "CP-C"])


if __name__ == "__main__":
    unittest.main()
