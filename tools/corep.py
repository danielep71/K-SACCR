#!/usr/bin/env python3
"""Reference of the COREP C 34 cells that K-SACCR fills (#666).

``docs/corep/c34-layout.json`` records the facts of the EBA annotated table
layouts of the eight C 34 sheets (row and column codes, labels, datapoint
IDs, types and sign constraints). ``docs/corep/c34-mapping.json`` classifies
each reportable cell as FILLED, NOT_YET or NOT_FILLED. This module checks the
two files against each other and computes every FILLED cell from a run's own
records (Results, TradeCalc, HedgingSets, NettingSets and Counterparties), so
that the definitions in ``docs/corep/C34.md`` are executable.

COREP is EU CRR reporting: only netting sets under the CRR regime with status
VALID are read.

Usage::

    python tools/corep.py --check

checks the layout and the mapping.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

ROOT = Path(__file__).resolve().parent.parent
LAYOUT = ROOT / "docs" / "corep" / "c34-layout.json"
MAPPING = ROOT / "docs" / "corep" / "c34-mapping.json"
SHEETS = ("C_34.02.a(0001)", "C_34.02.a(0002)", "C_34.02.b(0001)", "C_34.02.b(0002)",
          "C_34.03(0001)", "C_34.03(0002)", "C_34.06", "C_34.10")
STATUSES = {"FILLED", "NOT_YET", "NOT_FILLED"}
NOT_YET_ISSUES = {850, 851}
SCOPES = {"sa_ccr", "sa_ccr_excluding_ccp", "sa_ccr_by_counterparty"}
REGIME = "CRR"
VALID = "VALID"
TOP_COUNTERPARTIES = 20
RANKED = 5

# Measures over netting sets (C 34.02.a and C 34.06) and over trade legs (C 34.03).
NETTING_SET_MEASURES = {"transactions", "notional", "cmv_positive", "cmv_negative", "vm_received", "vm_posted",
                        "nica_received", "nica_posted", "rc", "pfe", "ead"}
LEG_MEASURES = {"currency", "second_currency", "transactions", "notional", "cmv_positive", "cmv_negative", "add_on"}
COUNTERPARTY_MEASURES = {"name", "code", "code_type", "national_code", "sector", "ccp_type", "residency",
                         "transactions", "notional", "cmv_positive", "cmv_negative", "ead"}
MEASURES = {"C_34.02.a": NETTING_SET_MEASURES, "C_34.03": LEG_MEASURES, "C_34.06": COUNTERPARTY_MEASURES}

# C 34.06 enumerations, written as K-SACCR words until the EBA member codes are mapped (docs/corep/C34.md).
CODE_TYPE_LEI = "LEI"
CODE_TYPE_NATIONAL = "National code"
SECTOR_LABELS = {"CB": "Central banks", "GG": "General governments", "CI": "Credit institutions",
                 "OFC": "Other financial corporations", "NFC": "Non-financial corporations", "HH": "Households"}
CCP_QUALIFYING = "Qualifying CCP"
CCP_NON_QUALIFYING = "Non-qualifying CCP"
CCP_NONE = "Not a CCP"

# C 34.03: each row of the template and the legs it covers.
COMMODITY_ROWS = {"0290": "ENERGY", "0300": "METALS", "0310": "AGRICULTURAL", "0320": "CLIMATIC", "0330": "OTHER"}
COMMODITY_GROUP = {"ELECTRICITY": "ENERGY", "OIL_GAS": "ENERGY", "METALS": "METALS", "AGRICULTURAL": "AGRICULTURAL",
                   "CLIMATIC": "CLIMATIC", "OTHER": "OTHER"}
CLASS_ROWS = {"0050": "IR", "0060": "IR", "0120": "FX", "0130": "FX", "0190": "CR", "0200": "CR",
              "0230": "EQ", "0240": "EQ", "0270": "CO", "0280": "CO", "0340": "OT"}
MULTI_CATEGORY_ROWS = {"0020", "0030", "0040"}
CURRENCY_ROWS = {"0070": 1, "0080": 2, "0090": 3, "0100": 4, "0110": 5}
PAIR_ROWS = {"0140": 1, "0150": 2, "0160": 3, "0170": 4, "0180": 5}
NAME_ROWS = {"0210": ("CR", False), "0220": ("CR", True), "0250": ("EQ", False), "0260": ("EQ", True)}
INDEX_SUB_CLASSES = {"IG_INDEX", "SG_INDEX", "INDEX"}


# ---------------------------------------------------------------------------
# A run's records
# ---------------------------------------------------------------------------

@dataclass
class NettingSet:
    """One netting-set row of Results, with the NettingSets inputs C 34 reads."""

    id: str
    regime: str
    status: str
    v: float = 0.0
    rc: float = 0.0
    pfe: float = 0.0
    ead: float = 0.0
    add_ons: dict[str, float] = field(default_factory=dict)
    variation_margin: float = 0.0
    nica: float = 0.0
    clearing_role: str = "N"
    qccp: str = ""
    sector: str = ""
    counterparty_id: str = ""


@dataclass
class Leg:
    """One row of TradeCalc, with the Trades fields C 34.03 reads."""

    id: str
    netting_set: str
    asset_class: str
    status: str
    sub_class: str = ""
    risk_factor: str = ""
    notional: float = 0.0
    mtm: float = 0.0
    economic_trade: str = ""


@dataclass
class HedgingSet:
    """One row of HedgingSets: an IR currency, an FX pair or a commodity hedging set, and its add-on."""

    netting_set: str
    asset_class: str
    key: str
    add_on: float


@dataclass
class Counterparty:
    """One row of Counterparties (#831)."""

    id: str
    name: str
    lei: str = ""
    national_code: str = ""
    country: str = ""


@dataclass
class Run:
    netting_sets: list[NettingSet]
    legs: list[Leg]
    hedging_sets: list[HedgingSet] = field(default_factory=list)
    counterparties: list[Counterparty] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Layout and mapping
# ---------------------------------------------------------------------------

def load(path: Path) -> dict[str, Any]:
    data: dict[str, Any] = json.loads(path.read_text(encoding="utf-8"))
    return data


def layout_cells(layout: dict[str, Any]) -> dict[tuple[str, str, str], dict[str, str]]:
    """Every reportable cell of the layout, keyed by (sheet, row, column)."""
    cells: dict[tuple[str, str, str], dict[str, str]] = {}
    for sheet in layout["sheets"]:
        for row in sheet["rows"]:
            for column, cell in row["cells"].items():
                cells[(sheet["sheet"], row["code"], column)] = cell
    return cells


def check(layout: dict[str, Any], mapping: dict[str, Any]) -> list[str]:
    """Findings about the layout and the mapping; none when they agree."""
    findings: list[str] = []
    source = layout.get("source", {})
    for key in ("package_sha256", "file_sha256"):
        if not re.fullmatch(r"[0-9a-f]{64}", str(source.get(key, ""))):
            findings.append(f"layout source: {key} is not a SHA-256")
    names = [sheet["sheet"] for sheet in layout["sheets"]]
    if tuple(names) != SHEETS:
        findings.append(f"layout sheets {names} are not {list(SHEETS)}")
    for sheet in layout["sheets"]:
        codes = [column["code"] for column in sheet["columns"]]
        if len(set(codes)) != len(codes) or any(not re.fullmatch(r"\d{4}", c) for c in codes):
            findings.append(f"{sheet['sheet']}: column codes are not unique four-digit codes")
        rows = [row["code"] for row in sheet["rows"]]
        if len(set(rows)) != len(rows):
            findings.append(f"{sheet['sheet']}: row codes repeat")
        for row in sheet["rows"]:
            for column, cell in row["cells"].items():
                if column not in codes:
                    findings.append(f"{sheet['sheet']} {row['code']}/{column}: not a column of the sheet")
                if not re.fullmatch(r"\d+", cell.get("datapoint", "")):
                    findings.append(f"{sheet['sheet']} {row['code']}/{column}: no datapoint ID")
    cells = layout_cells(layout)
    seen: set[tuple[str, str, str]] = set()
    if mapping.get("regime") != REGIME:
        findings.append("mapping: the regime is not CRR")
    for entry in mapping["cells"]:
        key = (entry["sheet"], entry["row"], entry["column"])
        where = f"{key[0]} {key[1]}/{key[2]}"
        if key in seen:
            findings.append(f"{where}: mapped twice")
        seen.add(key)
        if key not in cells:
            findings.append(f"{where}: not a reportable cell of the layout")
            continue
        if entry.get("datapoint") != cells[key]["datapoint"]:
            findings.append(f"{where}: datapoint {entry.get('datapoint')} is not the layout's {cells[key]['datapoint']}")
        status = entry.get("status")
        if status not in STATUSES:
            findings.append(f"{where}: unknown status {status!r}")
        elif status == "FILLED":
            family = key[0].split("(")[0]
            if entry.get("measure") not in MEASURES.get(family, set()):
                findings.append(f"{where}: measure {entry.get('measure')!r} is not computed for {family}")
            if entry.get("scope") not in SCOPES:
                findings.append(f"{where}: unknown scope {entry.get('scope')!r}")
        elif status == "NOT_YET":
            if entry.get("issue") not in NOT_YET_ISSUES or not entry.get("reason"):
                findings.append(f"{where}: NOT_YET needs the issue (#850 or #851) and a reason")
        elif not entry.get("reason"):
            findings.append(f"{where}: NOT_FILLED needs a reason")
    findings += [f"{k[0]} {k[1]}/{k[2]}: reportable cell not mapped" for k in sorted(set(cells) - seen)]
    return findings


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------

def selected(run: Run, scope: str) -> list[NettingSet]:
    chosen = [n for n in run.netting_sets if n.regime == REGIME and n.status == VALID]
    if scope == "sa_ccr_excluding_ccp":
        chosen = [n for n in chosen if n.clearing_role != "CCP"]
    return chosen


def used_legs(run: Run, netting_sets: list[NettingSet]) -> list[Leg]:
    ids = {n.id for n in netting_sets}
    return [t for t in run.legs if t.status == "OK" and t.netting_set in ids]


def transactions(legs: list[Leg]) -> int:
    """Economic trades: the legs that share an Economic trade ID count once."""
    return len({("E", t.economic_trade.upper()) if t.economic_trade else ("L", t.id.upper()) for t in legs})


def signed(value: float, constraint: str) -> float:
    """A total in the sign the datapoint requires: an absolute value where it must be positive."""
    return abs(value) if constraint == "positive" else value


def netting_set_figure(measure: str, sets: list[NettingSet], legs: list[Leg], constraint: str) -> float | int:
    if measure == "transactions":
        return transactions(legs)
    if measure == "notional":
        return float(sum(abs(t.notional) for t in legs))
    sums: dict[str, Callable[[NettingSet], float]] = {
        "cmv_positive": lambda n: max(n.v, 0.0), "cmv_negative": lambda n: min(n.v, 0.0),
        "vm_received": lambda n: max(n.variation_margin, 0.0), "vm_posted": lambda n: min(n.variation_margin, 0.0),
        "nica_received": lambda n: max(n.nica, 0.0), "nica_posted": lambda n: min(n.nica, 0.0),
        "rc": lambda n: n.rc, "pfe": lambda n: n.pfe, "ead": lambda n: n.ead}
    return signed(float(sum(sums[measure](n) for n in sets)), constraint)


def ranked_keys(hedging_sets: list[HedgingSet], asset_class: str, legs: list[Leg]) -> list[str]:
    """Currencies (IR) or pairs (FX), largest add-on first; ties by notional, then by key."""
    add_on: dict[str, float] = {}
    for h in hedging_sets:
        if h.asset_class == asset_class:
            add_on[h.key.upper()] = add_on.get(h.key.upper(), 0.0) + h.add_on
    notional: dict[str, float] = {}
    for t in legs:
        if t.asset_class == asset_class:
            notional[t.risk_factor.upper()] = notional.get(t.risk_factor.upper(), 0.0) + abs(t.notional)
    keys = set(add_on) | set(notional)
    return sorted(keys, key=lambda k: (-add_on.get(k, 0.0), -notional.get(k, 0.0), k))


def pair_currencies(pair: str) -> tuple[str, str]:
    parts = re.split(r"[/\-_ ]", pair.upper())
    return (parts[0], parts[1]) if len(parts) == 2 else (pair.upper(), "")


def c3403(run: Run, mapping: dict[str, Any], layout: dict[str, Any]) -> dict[tuple[str, str, str], Any]:
    sets = selected(run, "sa_ccr")
    ids = {n.id for n in sets}
    legs = used_legs(run, sets)
    hedging = [h for h in run.hedging_sets if h.netting_set in ids]
    currencies = ranked_keys(hedging, "IR", legs)
    pairs = ranked_keys(hedging, "FX", legs)
    constraints = layout_cells(layout)

    def rows_legs(row: str) -> tuple[list[Leg], float | None, str, str]:
        """The legs of a row, its add-on, and its currency and second currency."""
        if row == "0010":
            return legs, float(sum(sum(n.add_ons.values()) for n in sets)), "", ""
        if row in MULTI_CATEGORY_ROWS:
            return [], 0.0, "", ""
        if row in CLASS_ROWS:
            ac = CLASS_ROWS[row]
            return [t for t in legs if t.asset_class == ac], float(sum(n.add_ons.get(ac, 0.0) for n in sets)), "", ""
        if row in CURRENCY_ROWS or row in PAIR_ROWS:
            ac, keys, rank = ("IR", currencies, CURRENCY_ROWS[row]) if row in CURRENCY_ROWS else ("FX", pairs, PAIR_ROWS[row])
            if rank > len(keys):
                return [], None, "", ""
            key = keys[rank - 1]
            chosen = [t for t in legs if t.asset_class == ac and t.risk_factor.upper() == key]
            add_on = float(sum(h.add_on for h in hedging if h.asset_class == ac and h.key.upper() == key))
            first, second = (key, "") if ac == "IR" else pair_currencies(key)
            return chosen, add_on, first, second
        if row in NAME_ROWS:
            ac, index = NAME_ROWS[row]
            return [t for t in legs if t.asset_class == ac and (t.sub_class.upper() in INDEX_SUB_CLASSES) == index], None, "", ""
        if row in COMMODITY_ROWS:
            group = COMMODITY_ROWS[row]
            chosen = [t for t in legs if t.asset_class == "CO" and COMMODITY_GROUP.get(t.sub_class.upper()) == group]
            return chosen, float(sum(h.add_on for h in hedging if h.asset_class == "CO" and h.key.upper() == group)), "", ""
        raise ValueError(f"C_34.03 row {row} has no definition")

    values: dict[tuple[str, str, str], Any] = {}
    for entry in mapping["cells"]:
        if entry["sheet"] != "C_34.03(0001)" or entry["status"] != "FILLED":
            continue
        key = (entry["sheet"], entry["row"], entry["column"])
        chosen, add_on, first, second = rows_legs(entry["row"])
        measure, constraint = entry["measure"], constraints[key]["sign"]
        if measure == "currency":
            values[key] = first or None
        elif measure == "second_currency":
            values[key] = second or None
        elif measure == "transactions":
            values[key] = transactions(chosen)
        elif measure == "notional":
            values[key] = float(sum(abs(t.notional) for t in chosen))
        elif measure == "cmv_positive":
            values[key] = float(sum(t.mtm for t in chosen if t.mtm > 0))
        elif measure == "cmv_negative":
            values[key] = signed(float(sum(t.mtm for t in chosen if t.mtm < 0)), constraint)
        elif measure == "add_on":
            values[key] = add_on
    return values


def counterparty_rows(run: Run) -> list[dict[str, Any]]:
    """The twenty largest counterparties by exposure value, one dict of figures each (C 34.06)."""
    sets = [n for n in selected(run, "sa_ccr") if n.counterparty_id]
    known = {c.id.upper(): c for c in run.counterparties}
    groups: dict[str, list[NettingSet]] = {}
    for n in sets:
        if n.counterparty_id.upper() in known:
            groups.setdefault(n.counterparty_id.upper(), []).append(n)
    rows = []
    for key, members in groups.items():
        cp = known[key]
        legs = used_legs(run, members)
        sectors = {n.sector for n in members}
        roles = {(n.clearing_role, n.qccp.upper()) for n in members}
        if roles == {("CCP", "Y")}:
            ccp_type = CCP_QUALIFYING
        elif roles == {("CCP", "N")}:
            ccp_type = CCP_NON_QUALIFYING
        elif all(role != "CCP" for role, _ in roles):
            ccp_type = CCP_NONE
        else:
            ccp_type = None
        ead = float(sum(n.ead for n in members))
        rows.append({
            "id": cp.id, "name": cp.name,
            "code": cp.lei or cp.national_code or None,
            "code_type": CODE_TYPE_LEI if cp.lei else (CODE_TYPE_NATIONAL if cp.national_code else None),
            "national_code": cp.national_code or None,
            "sector": SECTOR_LABELS.get(next(iter(sectors))) if len(sectors) == 1 and "" not in sectors else None,
            "ccp_type": ccp_type, "residency": cp.country or None,
            "transactions": transactions(legs), "notional": float(sum(abs(t.notional) for t in legs)),
            "cmv_positive": float(sum(max(n.v, 0.0) for n in members)),
            "cmv_negative": abs(float(sum(min(n.v, 0.0) for n in members))),
            "ead": ead})
    rows.sort(key=lambda r: (-r["ead"], r["id"].upper()))
    return rows[:TOP_COUNTERPARTIES]


def compute(run: Run, mapping: dict[str, Any] | None = None,
            layout: dict[str, Any] | None = None) -> dict[tuple[str, str, str], Any]:
    """Every FILLED cell of C 34.02.a and C 34.03, keyed by (sheet, row, column); C 34.06 is counterparty_rows."""
    mapping = mapping or load(MAPPING)
    layout = layout or load(LAYOUT)
    constraints = layout_cells(layout)
    values: dict[tuple[str, str, str], Any] = {}
    for entry in mapping["cells"]:
        if entry["status"] != "FILLED" or not entry["sheet"].startswith("C_34.02.a"):
            continue
        key = (entry["sheet"], entry["row"], entry["column"])
        sets = selected(run, entry["scope"])
        values[key] = netting_set_figure(entry["measure"], sets, used_legs(run, sets), constraints[key]["sign"])
    values.update(c3403(run, mapping, layout))
    return values


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n", 1)[0])
    parser.add_argument("--check", action="store_true", help="check docs/corep/c34-layout.json and c34-mapping.json")
    options = parser.parse_args(argv)
    if not options.check:
        parser.print_help()
        return 2
    findings = check(load(LAYOUT), load(MAPPING))
    for finding in findings:
        print(f"- {finding}")
    print(f"COREP C 34 mapping: {'FAIL' if findings else 'PASS'}")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
