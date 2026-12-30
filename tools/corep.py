#!/usr/bin/env python3
"""Reference of the COREP C 34 cells that K-SACCR fills (#666).

``docs/corep/c34-layout.json`` records the facts of the EBA annotated table
layouts of the eight C 34 sheets (row and column codes, labels, datapoint
IDs, types and sign constraints). ``docs/corep/c34-mapping.json`` classifies
each reportable cell as FILLED or NOT_FILLED. This module checks the
two files against each other and computes every FILLED cell from a run's own
records (Results, TradeCalc, HedgingSets, NettingSets and Counterparties), so
that the definitions in ``docs/corep/C34.md`` are executable.

COREP is EU CRR reporting: only netting sets under the CRR regime with status
VALID are read.

Usage::

    python tools/corep.py --check

checks the layout, the mapping and the cell list of the VBA writer (src/core/CORE_Corep.bas, #666);
``--vba`` writes that cell list from the mapping.
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Optional

ROOT = Path(__file__).resolve().parent.parent
LAYOUT = ROOT / "docs" / "corep" / "c34-layout.json"
MAPPING = ROOT / "docs" / "corep" / "c34-mapping.json"
VBA_MODULE = ROOT / "src" / "core" / "CORE_Corep.bas"
VBA_BEGIN = "'BEGIN GENERATED CELL LIST"
VBA_END = "'END GENERATED CELL LIST"
SHEETS = ("C_34.02.a(0001)", "C_34.02.a(0002)", "C_34.02.b(0001)", "C_34.02.b(0002)",
          "C_34.03(0001)", "C_34.03(0002)", "C_34.06", "C_34.10")
STATUSES = {"FILLED", "NOT_FILLED"}
# A text that promises a later fill, or names the issue that would bring it: a reason says why a cell is not
# filled, never when it will be (#1096).
PROMISE = re.compile(r"\bnot yet\b|\bwait(?:s|ing)? for\b|\bwould allow\b|\bfilled (?:after|by|with) #|#\d+"
                     r"|\blater (?:version|release)|\bplanned\b|\bwill be\b", re.IGNORECASE)
SCOPES = {"sa_ccr", "sa_ccr_excluding_ccp", "sa_ccr_by_counterparty"}
REGIME = "CRR"
VALID = "VALID"
TOP_COUNTERPARTIES = 20
RANKED = 5
MULTIPLIER_FLOOR = 0.05
WITHHELD = ("INCOMPLETE", "INVALID")

# Measures over netting sets (C 34.02.a and C 34.06) and over trade legs (C 34.03).
NETTING_SET_MEASURES = {"transactions", "notional", "cmv_positive", "cmv_negative", "vm_received", "vm_posted",
                        "nica_received", "nica_posted", "rc", "pfe", "ead_pre_crm", "ead"}
LEG_MEASURES = {"currency", "second_currency", "transactions", "notional", "cmv_positive", "cmv_negative", "add_on"}
COUNTERPARTY_MEASURES = {"name", "code", "code_type", "national_code", "sector", "ccp_type", "residency",
                         "transactions", "notional", "cmv_positive", "cmv_negative", "ead"}
MEASURES = {"C_34.02.a": NETTING_SET_MEASURES, "C_34.03": LEG_MEASURES, "C_34.06": COUNTERPARTY_MEASURES}

# C 34.06 enumerations: the EBA DPM 4.2 member of each value, as the "enumerations" of the mapping record
# them with their hierarchy and source (decision of 2026-11-28; docs/corep/C34.md).
CODE_TYPE_LEI = "eba_qCO:qx2000"
CODE_TYPE_NATIONAL = "eba_qCO:qx2001"
# OFC is reported by its detailed member, from the counterparty's investment-firm flag (#873): qTE:qx2024 Investment
# firms (Y) or qES:qx2009 Financial corporations other than credit institutions and investment firms (N); a blank
# flag leaves the sector empty. The aggregate qSR:qx2042 is not written.
SECTOR_CODES = {"CB": "eba_qSR:qx2012", "GG": "eba_qSR:qx2001", "CI": "eba_qSR:qx2023",
                "NFC": "eba_qSR:qx2040", "HH": "eba_qSR:qx2043"}
OFC = "OFC"
OFC_MEMBERS = {"Y": "eba_qTE:qx2024", "N": "eba_qES:qx2009"}
SECTOR_MEMBERS = {**SECTOR_CODES, "OFC_INVESTMENT_FIRM": OFC_MEMBERS["Y"], "OFC_OTHER": OFC_MEMBERS["N"]}
# The text that CORE_Util.TryBool reads as Y or N; anything else is no flag.
FLAG_TEXT = {"Y": "Y", "YES": "Y", "TRUE": "Y", "1": "Y", "VERO": "Y", "SI": "Y",
             "N": "N", "NO": "N", "FALSE": "N", "0": "N", "FALSO": "N"}
CCP_QUALIFYING = "eba_qTE:qx2057"
CCP_NON_QUALIFYING = "eba_qTE:qx2058"
CCP_NONE = "eba_qTE:qx2059"
RESIDENCY_PREFIX = "eba_GA:"
ENUMERATION_MEMBERS = {
    "C_34.06/0030": {"LEI": CODE_TYPE_LEI, "NATIONAL": CODE_TYPE_NATIONAL},
    "C_34.06/0040": SECTOR_MEMBERS,
    "C_34.06/0050": {"QCCP": CCP_QUALIFYING, "NON_QCCP": CCP_NON_QUALIFYING, "NO_CCP": CCP_NONE},
}

# C 34.03: each row of the template and the legs it covers.
COMMODITY_ROWS = {"0290": "ENERGY", "0300": "METALS", "0310": "AGRICULTURAL", "0320": "CLIMATIC", "0330": "OTHER"}
COMMODITY_GROUP = {"ELECTRICITY": "ENERGY", "OIL_GAS": "ENERGY", "METALS": "METALS", "AGRICULTURAL": "AGRICULTURAL",
                   "CLIMATIC": "CLIMATIC", "OTHER": "OTHER"}
CLASS_ROWS = {"0050": "IR", "0120": "FX", "0190": "CR", "0230": "EQ", "0270": "CO", "0340": "OT"}
EXCLUSIVE_ROWS = {"0060": "IR", "0130": "FX", "0200": "CR", "0240": "EQ", "0280": "CO"}
MULTI_CATEGORY_ROWS: dict[str, tuple[int, Optional[int]]] = {"0020": (2, 2), "0030": (3, 3), "0040": (4, None)}
CURRENCY_ROWS = {"0070": 1, "0080": 2, "0090": 3, "0100": 4, "0110": 5}
PAIR_ROWS = {"0140": 1, "0150": 2, "0160": 3, "0170": 4, "0180": 5}
NAME_ROWS = {"0210": ("CR", False), "0220": ("CR", True), "0250": ("EQ", False), "0260": ("EQ", True)}
INDEX_SUB_CLASSES = {"IG_INDEX", "SG_INDEX", "INDEX"}
CDO = "CDO"

# Run checks of the C 34 inputs (#903): codes of docs/diagnostics.json, all WARNING.
FINDING_CODE_MISSING = "C34-CODE-MISSING"
FINDING_SECTOR = "C34-SECTOR"
FINDING_INVESTMENT_FIRM = "C34-INVESTMENT-FIRM"
FINDING_UNRANKED = "C34-UNRANKED"
FINDING_BANK_LEI = "CP-LEI-REQUIRED"
BANK = "BANK"


# ---------------------------------------------------------------------------
# A run's records
# ---------------------------------------------------------------------------

@dataclass
class NettingSet:
    """One netting-set row of Results, with the NettingSets inputs C 34 reads.

    ``ead_pre_crm`` is the exposure value pre-CRM of Results (#903): the netting set as unmargined and without
    collateral, alpha x (max(V, 0) + multiplier(V, add-on) x add-on) on the unmargined add-on; ``pre_crm_ead``
    computes it."""

    id: str
    regime: str
    status: str
    v: float = 0.0
    rc: float = 0.0
    pfe: float = 0.0
    ead: float = 0.0
    ead_pre_crm: float = 0.0
    add_ons: dict[str, float] = field(default_factory=dict)
    variation_margin: float = 0.0
    nica: float = 0.0
    clearing_role: str = "N"
    qccp: str = ""
    sector: str = ""
    counterparty_id: str = ""


@dataclass
class Leg:
    """One row of TradeCalc, with the Trades fields C 34.03 reads.

    ``hedging_set`` is the TradeCalc hedging-set key (``IR|EUR|STD``); when it is blank the reference keys the
    hedging set from the asset class and the risk factor or commodity group (``leg_hedging_set``).
    ``instrument`` is the Trades instrument type (LINEAR, OPTION or CDO)."""

    id: str
    netting_set: str
    asset_class: str
    status: str
    sub_class: str = ""
    risk_factor: str = ""
    notional: float = 0.0
    mtm: float = 0.0
    economic_trade: str = ""
    hedging_set: str = ""
    instrument: str = ""


@dataclass
class HedgingSet:
    """One row of HedgingSets: an IR currency, an FX pair or a commodity hedging set, and its add-on.

    The key is the engine's hedging-set key, such as ``IR|EUR|STD``, ``FX|EUR/USD|BASIS`` or
    ``CO|ENERGY|STD`` (CORE_Engine.TradeHedgingSet); a bare currency, pair or group is read as is."""

    netting_set: str
    asset_class: str
    key: str
    add_on: float


@dataclass
class Counterparty:
    """One row of Counterparties (#831); ``category`` is its report category (BANK, NBFI, ...) and
    ``investment_firm`` its flag (#873), Y, N or blank."""

    id: str
    name: str
    lei: str = ""
    category: str = ""
    national_code: str = ""
    country: str = ""
    investment_firm: str = ""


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


def check_layout(layout: dict[str, Any]) -> list[str]:
    """Findings about the layout alone: its source, sheets, codes and datapoints."""
    findings: list[str] = []
    source = layout.get("source", {})
    for field_name in ("package_sha256", "file_sha256"):
        if not re.fullmatch(r"[0-9a-f]{64}", str(source.get(field_name, ""))):
            findings.append(f"layout source: {field_name} is not a SHA-256")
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
    return findings


def check_entry(entry: dict[str, Any], where: str, family: str) -> list[str]:
    """Findings about the status of one mapping entry and what that status needs."""
    status = entry.get("status")
    if status not in STATUSES:
        return [f"{where}: unknown status {status!r}"]
    findings: list[str] = []
    if status == "FILLED":
        if entry.get("measure") not in MEASURES.get(family, set()):
            findings.append(f"{where}: measure {entry.get('measure')!r} is not computed for {family}")
        if entry.get("scope") not in SCOPES:
            findings.append(f"{where}: unknown scope {entry.get('scope')!r}")
    elif not entry.get("reason"):
        findings.append(f"{where}: NOT_FILLED needs a reason")
    elif PROMISE.search(entry["reason"]):
        findings.append(f"{where}: the reason promises a later fill: {entry['reason']!r}")
    return findings


def check_enumerations(cells: dict[tuple[str, str, str], dict[str, str]], mapping: dict[str, Any]) -> list[str]:
    """The enumerated cells of C 34.06: the layout's type, the DPM hierarchy and the members the reference writes."""
    findings: list[str] = []
    enumerations = mapping.get("enumerations", {})
    source = enumerations.get("source", {})
    if not re.fullmatch(r"[0-9a-f]{64}", str(source.get("sha256", ""))):
        findings.append("enumerations source: sha256 is not a SHA-256")
    expected = {f"C_34.06/{column}" for (sheet, _, column), cell in cells.items()
                if sheet == "C_34.06" and cell["type"].startswith("[")}
    listed = {key for key in enumerations if key != "source"}
    if listed != expected:
        findings.append(f"enumerations: {sorted(listed)} are not the enumerated cells {sorted(expected)}")
    for key in sorted(listed & expected):
        entry, column = enumerations[key], key.split("/")[1]
        if entry.get("type") != cells[("C_34.06", "open", column)]["type"]:
            findings.append(f"enumerations {key}: type {entry.get('type')!r} is not the layout's")
        if not entry.get("domain") or not entry.get("hierarchy"):
            findings.append(f"enumerations {key}: no domain or hierarchy")
        members = entry.get("members")
        if key in ENUMERATION_MEMBERS and members != ENUMERATION_MEMBERS[key]:
            findings.append(f"enumerations {key}: members {members} are not the reference's {ENUMERATION_MEMBERS[key]}")
        if key == "C_34.06/0060" and members != RESIDENCY_PREFIX + "<country>":
            findings.append(f"enumerations {key}: members must be {RESIDENCY_PREFIX}<country>")
    return findings


def check(layout: dict[str, Any], mapping: dict[str, Any]) -> list[str]:
    """Findings about the layout and the mapping; none when they agree."""
    findings = check_layout(layout)
    cells = layout_cells(layout)
    seen: set[tuple[str, str, str]] = set()
    if mapping.get("regime") != REGIME:
        findings.append("mapping: the regime is not CRR")
    for entry in mapping["cells"]:
        key: tuple[str, str, str] = (entry["sheet"], entry["row"], entry["column"])
        where = f"{key[0]} {key[1]}/{key[2]}"
        if key in seen:
            findings.append(f"{where}: mapped twice")
        seen.add(key)
        if key not in cells:
            findings.append(f"{where}: not a reportable cell of the layout")
            continue
        if entry.get("datapoint") != cells[key]["datapoint"]:
            findings.append(f"{where}: datapoint {entry.get('datapoint')} is not the layout's {cells[key]['datapoint']}")
        findings += check_entry(entry, where, key[0].split("(")[0])
    findings += [f"{k[0]} {k[1]}/{k[2]}: reportable cell not mapped" for k in sorted(set(cells) - seen)]
    findings += check_enumerations(cells, mapping)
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


def trade_key(leg: Leg) -> tuple[str, str]:
    """The transaction of a leg: its economic trade, or the leg itself when it has no Economic trade ID."""
    return ("E", leg.economic_trade.upper()) if leg.economic_trade else ("L", leg.id.upper())


def transactions(legs: list[Leg]) -> int:
    """Economic trades: the legs that share an Economic trade ID count once."""
    return len({trade_key(t) for t in legs})


def notional(legs: list[Leg]) -> float:
    """The notional of the transactions of these legs, each counted once (#903, decision 2): an economic trade's
    notional is the largest absolute notional of its legs among these legs, in the reporting currency. A
    cross-currency swap modelled as two IR legs and an FX leg counts its largest leg; an FX swap's two
    exchanges count once."""
    largest: dict[tuple[str, str], float] = {}
    for t in legs:
        key = trade_key(t)
        largest[key] = max(largest.get(key, 0.0), abs(t.notional))
    return float(sum(largest.values()))


def pre_crm_ead(v: float, alpha: float, add_on: float, floor: float = MULTIPLIER_FLOOR) -> float:
    """Exposure value pre-CRM of a netting set (#903, decision 6): netting recognised, collateral and margining
    disregarded. RC = max(V, 0), the multiplier at C = 0 on the unmargined aggregate add-on, and alpha x (RC + PFE);
    the engine writes it on Results (CORE_Engine.ComputeNettingSets)."""
    if add_on <= 0.0 or v >= 0.0:
        multiplier = 1.0
    else:
        multiplier = min(1.0, floor + (1.0 - floor) * math.exp(v / (2.0 * (1.0 - floor) * add_on)))
    return alpha * (max(v, 0.0) + multiplier * add_on)


def ir_currency(risk_factor: str) -> str:
    """The currency of an IR risk factor or hedging set: EUR for EUR and for the inflation factor EUR-INFL."""
    text = risk_factor.strip().upper()
    return text[: -len("-INFL")] if text.endswith("-INFL") else text


def hedging_factor(key: str) -> str:
    """The currency, pair or commodity group of a hedging-set key: EUR of ``IR|EUR|STD``, a bare key as is."""
    parts = key.split("|")
    return parts[1] if len(parts) >= 3 else key


def fx_pair(risk_factor: str) -> str:
    """An FX pair as the engine keys it, its two currencies in alphabetical order (CORE_Engine.NormalizePair):
    USD/EUR, EURUSD and EUR-USD are all EUR/USD; a text that is no pair is kept in upper case."""
    letters = re.sub(r"[/\-. ]", "", risk_factor.upper())
    if len(letters) != 6 or letters[:3] == letters[3:]:
        return risk_factor.strip().upper()
    first, second = sorted((letters[:3], letters[3:]))
    return f"{first}/{second}"


def bucket(asset_class: str, risk_factor: str) -> str:
    """The key of a currency row (IR, inflation in its currency) or of a currency-pair row (FX) of C 34.03,
    from a leg's risk factor or a hedging-set key."""
    factor = hedging_factor(risk_factor)
    return ir_currency(factor) if asset_class == "IR" else fx_pair(factor)


def leg_hedging_set(leg: Leg) -> str:
    """The hedging set of a leg: its TradeCalc key, or, when blank, the engine's key on the standard tag
    (CORE_Engine.TradeHedgingSet): IR by currency (inflation its own), FX by pair, one for CR and for EQ,
    CO by commodity group, OT by risk factor."""
    if leg.hedging_set.strip():
        return leg.hedging_set.strip().upper()
    factor = leg.risk_factor.strip().upper()
    if leg.asset_class == "FX":
        factor = fx_pair(factor)
    elif leg.asset_class in ("CR", "EQ"):
        factor = ""
    elif leg.asset_class == "CO":
        factor = COMMODITY_GROUP.get(leg.sub_class.upper(), leg.sub_class.upper())
    return "|".join(part for part in (leg.asset_class, factor, "STD") if part)


def name_subset(leg: Leg) -> str:
    """The single-name or multi-name sub-set of a credit or equity leg (#912, decision 18); empty for other classes."""
    if leg.asset_class not in ("CR", "EQ"):
        return ""
    return "MULTI" if multi_name(leg) else "SINGLE"


def category_subset(categories: dict[tuple[str, str], set[str]], leg: Leg) -> int:
    """The category sub-set of a leg (#922, decision 19): the number of risk categories of its transaction, 1, 2, 3,
    or 4 for more than three, as rows 0060 (exclusive) and 0020 to 0040 split the transactions."""
    return min(len(categories[trade_key(leg)]), 4)


def hedging_set_cmv(legs: list[Leg], categories: dict[tuple[str, str], set[str]]) -> tuple[float, float]:
    """The CMV of the hedging sets of these legs (#903, decision 3): MtM netted per (netting set, hedging set), per
    single-name or multi-name sub-set for credit and equity (#912, decision 18), and per category sub-set (#922,
    decision 19), so that no row of trades in one category, or in two, three or more, nets legs its total row nets
    apart, and rows 0190 and 0230 equal the sums of their sub-rows; gross of collateral; the sum of the positive nets
    and the sum of the negative ones. ``categories`` holds the asset classes of every transaction of the run."""
    net: dict[tuple[str, str, str, int], float] = {}
    for t in legs:
        key = (t.netting_set.upper(), leg_hedging_set(t), name_subset(t), category_subset(categories, t))
        net[key] = net.get(key, 0.0) + t.mtm
    return (float(sum(v for v in net.values() if v > 0.0)), float(sum(v for v in net.values() if v < 0.0)))


def signed(value: float, constraint: str) -> float:
    """A total in the sign the datapoint requires: an absolute value where it must be positive."""
    return abs(value) if constraint == "positive" else value


def netting_set_figure(measure: str, sets: list[NettingSet], legs: list[Leg], constraint: str) -> float | int:
    if measure == "transactions":
        return transactions(legs)
    if measure == "notional":
        return notional(legs)
    sums: dict[str, Callable[[NettingSet], float]] = {
        "cmv_positive": lambda n: max(n.v, 0.0), "cmv_negative": lambda n: min(n.v, 0.0),
        "vm_received": lambda n: max(n.variation_margin, 0.0), "vm_posted": lambda n: min(n.variation_margin, 0.0),
        "nica_received": lambda n: max(n.nica, 0.0), "nica_posted": lambda n: min(n.nica, 0.0),
        "rc": lambda n: n.rc, "pfe": lambda n: n.pfe, "ead_pre_crm": lambda n: n.ead_pre_crm, "ead": lambda n: n.ead}
    return signed(float(sum(sums[measure](n) for n in sets)), constraint)


def ranked_keys(hedging_sets: list[HedgingSet], asset_class: str, legs: list[Leg]) -> list[str]:
    """Currencies (IR) or pairs (FX), largest first by the sum of the absolute MtM of their legs (#903,
    decision 4); ties by key. A currency or pair with a hedging set but no leg ranks with zero."""
    cmv: dict[str, float] = {}
    for h in hedging_sets:
        if h.asset_class == asset_class:
            cmv.setdefault(bucket(asset_class, h.key), 0.0)
    for t in legs:
        if t.asset_class == asset_class:
            key = bucket(asset_class, t.risk_factor)
            cmv[key] = cmv.get(key, 0.0) + abs(t.mtm)
    return sorted(cmv, key=lambda k: (-cmv[k], k))


def home_buckets(legs: list[Leg], asset_class: str) -> dict[tuple[str, str], str]:
    """The currency (IR) or pair (FX) row of each transaction (#922, decision 20): the bucket of its leg of that
    asset class with the largest absolute notional, ties by the bucket's code. A cross-currency swap with IR legs
    in EUR and USD is counted, with its notional, in the currency row of its larger leg only."""
    best: dict[tuple[str, str], tuple[float, str]] = {}
    for t in legs:
        if t.asset_class != asset_class:
            continue
        key, size, code = trade_key(t), abs(t.notional), bucket(asset_class, t.risk_factor)
        held = best.get(key)
        if held is None or size > held[0] or (size == held[0] and code < held[1]):
            best[key] = (size, code)
    return {k: v[1] for k, v in best.items()}


def pair_currencies(pair: str) -> tuple[str, str]:
    parts = re.split(r"[/\-_ ]", pair.upper())
    return (parts[0], parts[1]) if len(parts) == 2 else (pair.upper(), "")


@dataclass
class RiskCategories:
    """The legs, hedging sets and rankings that the rows of C 34.03(0001) are read from."""

    sets: list[NettingSet]
    legs: list[Leg]
    hedging: list[HedgingSet]
    categories: dict[tuple[str, str], set[str]]
    ranked: dict[str, list[str]]
    home: dict[str, dict[tuple[str, str], str]]


def risk_categories(run: Run) -> RiskCategories:
    """The SA-CCR legs of the run, with the asset classes of each transaction (economic trade)."""
    sets = selected(run, "sa_ccr")
    ids = {n.id for n in sets}
    legs = used_legs(run, sets)
    hedging = [h for h in run.hedging_sets if h.netting_set in ids]
    categories: dict[tuple[str, str], set[str]] = {}
    for t in legs:
        categories.setdefault(trade_key(t), set()).add(t.asset_class)
    ranked = {ac: ranked_keys(hedging, ac, legs) for ac in ("IR", "FX")}
    home = {ac: home_buckets(legs, ac) for ac in ("IR", "FX")}
    return RiskCategories(sets, legs, hedging, categories, ranked, home)


@dataclass
class RowLegs:
    """The legs of a row of C 34.03(0001), its add-on and currencies. ``counted`` holds the legs whose transactions
    and notional the row counts, when they are fewer than ``legs`` (a currency or pair row, decision 20)."""

    legs: list[Leg]
    add_on: Optional[float]
    first: str = ""
    second: str = ""
    counted: Optional[list[Leg]] = None


def ranked_row(rc: RiskCategories, asset_class: str, rank: int) -> Optional[RowLegs]:
    """A largest-currency (IR) or largest-pair (FX) row: its legs, add-on and currencies; None for a rank beyond
    the number of currencies or pairs, a row left empty (decision 4)."""
    keys = rc.ranked[asset_class]
    if rank > len(keys):
        return None
    key = keys[rank - 1]
    chosen = [t for t in rc.legs if t.asset_class == asset_class and bucket(asset_class, t.risk_factor) == key]
    counted = [t for t in chosen if rc.home[asset_class][trade_key(t)] == key]
    add_on = float(sum(h.add_on for h in rc.hedging if h.asset_class == asset_class and bucket(asset_class, h.key) == key))
    first, second = (key, "") if asset_class == "IR" else pair_currencies(key)
    return RowLegs(chosen, add_on, first, second, counted)


def category_row(rc: RiskCategories, row: str) -> Optional[RowLegs]:
    """The legs of a row, its add-on, and its currency and second currency; None for an empty ranked row."""
    if row == "0010":
        return RowLegs(rc.legs, float(sum(sum(n.add_ons.values()) for n in rc.sets)))
    if row in MULTI_CATEGORY_ROWS:
        low, high = MULTI_CATEGORY_ROWS[row]
        counts = {k: len(v) for k, v in rc.categories.items()}
        return RowLegs([t for t in rc.legs if counts[trade_key(t)] >= low and (high is None or counts[trade_key(t)] <= high)], None)
    if row in EXCLUSIVE_ROWS:
        return RowLegs([t for t in rc.legs if rc.categories[trade_key(t)] == {EXCLUSIVE_ROWS[row]}], None)
    if row in CLASS_ROWS:
        ac = CLASS_ROWS[row]
        return RowLegs([t for t in rc.legs if t.asset_class == ac], float(sum(n.add_ons.get(ac, 0.0) for n in rc.sets)))
    if row in CURRENCY_ROWS:
        return ranked_row(rc, "IR", CURRENCY_ROWS[row])
    if row in PAIR_ROWS:
        return ranked_row(rc, "FX", PAIR_ROWS[row])
    if row in NAME_ROWS:
        ac, index = NAME_ROWS[row]
        return RowLegs([t for t in rc.legs if t.asset_class == ac and multi_name(t) == index], None)
    if row in COMMODITY_ROWS:
        group = COMMODITY_ROWS[row]
        chosen = [t for t in rc.legs if t.asset_class == "CO" and COMMODITY_GROUP.get(t.sub_class.upper()) == group]
        add_on = sum(h.add_on for h in rc.hedging if h.asset_class == "CO" and hedging_factor(h.key).upper() == group)
        return RowLegs(chosen, float(add_on))
    raise ValueError(f"C_34.03 row {row} has no definition")


def multi_name(leg: Leg) -> bool:
    """A multi-name leg: an index sub-class, or a CDO tranche whatever its sub-class (#903)."""
    return leg.sub_class.upper() in INDEX_SUB_CLASSES or leg.instrument.strip().upper() == CDO


def leg_figure(measure: str, row: Optional[RowLegs], constraint: str,
               categories: dict[tuple[str, str], set[str]]) -> Any:
    """One cell of C 34.03(0001) from the legs, add-on and currencies of its row; None in a row left empty."""
    if row is None:
        return None
    counted = row.legs if row.counted is None else row.counted
    figures: dict[str, Callable[[], Any]] = {
        "currency": lambda: row.first or None,
        "second_currency": lambda: row.second or None,
        "transactions": lambda: transactions(counted),
        "notional": lambda: notional(counted),
        "cmv_positive": lambda: hedging_set_cmv(row.legs, categories)[0],
        "cmv_negative": lambda: signed(hedging_set_cmv(row.legs, categories)[1], constraint),
        "add_on": lambda: row.add_on,
    }
    return figures[measure]()


def c3403(run: Run, mapping: dict[str, Any], layout: dict[str, Any]) -> dict[tuple[str, str, str], Any]:
    rc = risk_categories(run)
    constraints = layout_cells(layout)
    values: dict[tuple[str, str, str], Any] = {}
    for entry in mapping["cells"]:
        if entry["sheet"] != "C_34.03(0001)" or entry["status"] != "FILLED":
            continue
        key = (entry["sheet"], entry["row"], entry["column"])
        values[key] = leg_figure(entry["measure"], category_row(rc, entry["row"]), constraints[key]["sign"], rc.categories)
    return values


def counterparty_rows(run: Run) -> list[dict[str, Any]]:
    """The twenty largest counterparties by exposure value, one dict of figures each (C 34.06)."""
    known = {c.id.upper(): c for c in run.counterparties}
    groups: dict[str, list[NettingSet]] = {}
    for n in ranked_netting_sets(run)[0]:
        groups.setdefault(n.counterparty_id.upper(), []).append(n)
    rows: list[dict[str, Any]] = []
    for key, members in groups.items():
        cp = known[key]
        legs = used_legs(run, members)
        sectors = {n.sector.upper() for n in members}
        roles = {(n.clearing_role, FLAG_TEXT.get(n.qccp.strip().upper())) for n in members}   # QCCP as TryBool reads it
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
            "national_code": (cp.national_code or None) if cp.lei else None,
            "sector": sector_member(sectors, cp),
            "ofc_without_flag": sectors == {OFC} and firm_flag(cp) is None,
            "ccp_type": ccp_type, "residency": RESIDENCY_PREFIX + cp.country.strip().upper() if cp.country.strip() else None,
            "transactions": transactions(legs), "notional": notional(legs),
            "cmv_positive": float(sum(max(n.v, 0.0) for n in members)),
            "cmv_negative": abs(float(sum(min(n.v, 0.0) for n in members))),
            "ead": ead})
    rows.sort(key=lambda r: (-r["ead"], r["id"].upper()))
    return rows[:TOP_COUNTERPARTIES]


def firm_flag(cp: Counterparty) -> str | None:
    """The investment-firm flag of a counterparty, Y or N, as the run reads it; None when blank or not a flag."""
    return FLAG_TEXT.get(cp.investment_firm.strip().upper())


def sector_member(sectors: set[str], cp: Counterparty) -> str | None:
    """The C 34.06 sector (0040) of a counterparty whose netting sets give these sectors: one sector, OFC by the
    investment-firm flag (#873); None when they disagree or give none, or OFC has no flag."""
    if len(sectors) != 1 or "" in sectors:
        return None
    sector = next(iter(sectors))
    if sector == OFC:
        flag = firm_flag(cp)
        return OFC_MEMBERS[flag] if flag else None
    return SECTOR_CODES.get(sector)


def ranked_netting_sets(run: Run) -> tuple[list[NettingSet], list[NettingSet]]:
    """The CRR VALID netting sets that C 34.06 ranks, linked to a counterparty on Counterparties, and those it
    cannot rank: without a Counterparty ID, or with one that is not on Counterparties."""
    known = {c.id.upper() for c in run.counterparties}
    ranked: list[NettingSet] = []
    unranked: list[NettingSet] = []
    for n in selected(run, "sa_ccr"):
        (ranked if n.counterparty_id and n.counterparty_id.upper() in known else unranked).append(n)
    return ranked, unranked


def completeness(run: Run) -> dict[str, Any]:
    """The CRR netting sets whose EAD is withheld (INCOMPLETE or INVALID) and so are in no C 34 template: the
    indicator each sheet shows (#903)."""
    withheld = [n.id for n in run.netting_sets if n.regime == REGIME and n.status.upper().startswith(WITHHELD)]
    return {"valid": len(selected(run, "sa_ccr")), "withheld": len(withheld), "withheld_ids": withheld}


# The active rules of module COREP_OF_4.2 on C 34.03(0001), all of severity warning (#922; docs/corep/C34.md,
# "Validation rules of C 34.03"): (rule, total row, operator, rows summed, columns). An empty row counts as zero.
C3403_RULES: tuple[tuple[str, str, str, tuple[str, ...], tuple[str, ...]], ...] = (
    ("v09821_m", "0190", "=", ("0210", "0220"), ("0030", "0040", "0050", "0060")),
    ("v09823_m", "0230", ">=", ("0250", "0260"), ("0030", "0040", "0050")),
    ("v09825_m", "0270", "=", ("0290", "0300", "0310", "0320", "0330"), ("0030", "0040", "0050", "0060", "0070")),
    ("v09817_m", "0050", ">=", ("0070", "0080", "0090", "0100", "0110"), ("0030", "0040", "0050", "0070")),
    ("v09819_m", "0120", ">=", ("0140", "0150", "0160", "0170", "0180"), ("0030", "0040", "0070")),
    ("v09815_m", "0010", ">=", ("0020", "0030", "0040"), ("0030", "0040", "0050")),
    ("v09816_m", "0050", ">=", ("0060",), ("0030", "0040", "0050")),
    ("v09818_m", "0120", ">=", ("0130",), ("0030", "0040", "0050")),
    ("v09820_m", "0190", ">=", ("0200",), ("0030", "0040", "0050")),
    ("v09822_m", "0230", ">=", ("0240",), ("0030", "0040", "0050")),
    ("v09824_m", "0270", ">=", ("0280",), ("0030", "0040", "0050")),
)
# v90215_s: every row from 0020 to 0340 is not negative in columns 0030 to 0050; v90216_s: the add-ons, column 0070.
C3403_NOT_NEGATIVE = (("v90215_s", ("0030", "0040", "0050")), ("v90216_s", ("0070",)))
RULE_TOLERANCE = 1e-6


def c3403_rule_findings(values: dict[tuple[str, str, str], Any]) -> list[str]:
    """The active EBA rules of C 34.03(0001) that the computed cells break, one text each (#922); empty when all
    hold. Only the filled cells are read: a rule on a cell K-SACCR does not fill is not evaluated."""
    sheet = "C_34.03(0001)"
    findings: list[str] = []

    def cell(row: str, col: str) -> float:
        return float(values.get((sheet, row, col)) or 0.0)

    for rule, total, operator, parts, columns in C3403_RULES:
        for col in columns:
            if (sheet, total, col) not in values:
                continue
            left, right = cell(total, col), sum(cell(r, col) for r in parts)
            broken = abs(left - right) > RULE_TOLERANCE if operator == "=" else left < right - RULE_TOLERANCE
            if broken:
                findings.append(f"{rule} c{col}: r{total} = {left:g}, not {operator} {right:g} (r{'+r'.join(parts)})")
    for rule, columns in C3403_NOT_NEGATIVE:
        for (s, row, col), value in values.items():
            if s == sheet and col in columns and "0020" <= row <= "0340" and isinstance(value, (int, float)) \
                    and value < -RULE_TOLERANCE:
                findings.append(f"{rule} r{row} c{col}: {value:g} is negative")
    return findings


def run_findings(run: Run) -> list[dict[str, str]]:
    """The run checks of the C 34 inputs (#903), all WARNING: a top-20 counterparty without a code (C 34.06 0020)
    or without a single sector (0040), or of sector OFC without an investment-firm flag (#873); exposure that the ranking leaves out, when at least one netting set is linked;
    a BANK counterparty without an LEI.
    The references and messages are those CORE_Engine.CheckCorepInputs and CheckCounterparties write."""
    findings: list[dict[str, str]] = []
    for c in run.counterparties:
        if c.category.strip().upper() == BANK and not c.lei.strip():
            findings.append({"code": FINDING_BANK_LEI, "reference": c.id.upper(),
                             "message": "Report category BANK without an LEI: COREP C 34.06 reports an institution "
                                        "by its LEI. The EAD is unaffected."})
    for rank, row in enumerate(counterparty_rows(run), start=1):
        if row["code"] is None:
            findings.append({"code": FINDING_CODE_MISSING, "reference": row["id"].upper(),
                             "message": f"Counterparty ranked {rank} in COREP C 34.06 has neither an LEI nor a "
                                        "national code. The EAD is unaffected."})
        if row["ofc_without_flag"]:
            findings.append({"code": FINDING_INVESTMENT_FIRM, "reference": row["id"].upper(),
                             "message": f"Counterparty ranked {rank} in COREP C 34.06 has the sector OFC but "
                                        "Investment firm is not Y or N, so its detailed sector is left empty. "
                                        "The EAD is unaffected."})
        elif row["sector"] is None:
            findings.append({"code": FINDING_SECTOR, "reference": row["id"].upper(),
                             "message": f"Counterparty ranked {rank} in COREP C 34.06 has no single sector on its "
                                        "netting sets. The EAD is unaffected."})
    linked, unranked = ranked_netting_sets(run)
    if unranked and linked:
        findings.append({"code": FINDING_UNRANKED, "reference": "TOTAL " + REGIME,
                         "message": f"{len(unranked)} VALID CRR netting set(s) without a counterparty on "
                                    f"Counterparties, EAD {sum(n.ead for n in unranked):,.0f}, are not ranked in "
                                    "COREP C 34.06. The EAD is unaffected."})
    return findings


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


# ---------------------------------------------------------------------------
# The cell list of the VBA writer
# ---------------------------------------------------------------------------

def vba_cell_lines(mapping: dict[str, Any], layout: dict[str, Any]) -> list[str]:
    """The FILLED cells as CORE_Corep.CellList holds them: sheet|row|column|measure|sign, the sign "+" for a
    positive datapoint, "-" for a negative one, "" for none; one VBA statement per cell, in mapping order."""
    constraints = layout_cells(layout)
    entries = []
    for entry in mapping["cells"]:
        if entry["status"] != "FILLED":
            continue
        sign = {"positive": "+", "negative": "-"}.get(constraints[(entry["sheet"], entry["row"], entry["column"])]["sign"], "")
        entries.append("|".join((entry["sheet"], entry["row"], entry["column"], entry["measure"], sign)))
    return [f'        Text = Text & "{e}{";" if i < len(entries) - 1 else ""}"' for i, e in enumerate(entries)]


def vba_module_text(current: str, mapping: dict[str, Any], layout: dict[str, Any]) -> str:
    """The text of CORE_Corep.bas with its generated block written from the mapping (CRLF line ends)."""
    lines = current.split("\r\n")
    begin, end = lines.index(VBA_BEGIN), lines.index(VBA_END)
    return "\r\n".join(lines[: begin + 1] + vba_cell_lines(mapping, layout) + lines[end:])


def vba_findings(module: Path = VBA_MODULE) -> list[str]:
    """Findings when the cell list of CORE_Corep.bas is not the one the mapping generates."""
    current = module.read_bytes().decode("cp1252")
    try:
        expected = vba_module_text(current, load(MAPPING), load(LAYOUT))
    except ValueError:
        return [f"{module.name}: the markers {VBA_BEGIN} and {VBA_END} are missing"]
    return [] if expected == current else [f"{module.name}: the cell list is out of date: run python tools/corep.py --vba"]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n", 1)[0])
    parser.add_argument("--check", action="store_true",
                        help="check docs/corep/c34-layout.json, c34-mapping.json and the cell list of CORE_Corep.bas")
    parser.add_argument("--vba", action="store_true", help="write the cell list of src/core/CORE_Corep.bas")
    options = parser.parse_args(argv)
    if options.vba:
        current = VBA_MODULE.read_bytes().decode("cp1252")
        VBA_MODULE.write_bytes(vba_module_text(current, load(MAPPING), load(LAYOUT)).encode("cp1252"))
        print(f"wrote the cell list of {VBA_MODULE.relative_to(ROOT)}")
        return 0
    if not options.check:
        parser.print_help()
        return 2
    findings = check(load(LAYOUT), load(MAPPING)) + vba_findings()
    for finding in findings:
        print(f"- {finding}")
    print(f"COREP C 34 mapping: {'FAIL' if findings else 'PASS'}")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
