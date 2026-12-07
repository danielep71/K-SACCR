#!/usr/bin/env python3
"""Build the pseudo-real example portfolio from a bank's own files (#847).

    python tools/example_portfolio.py build --trades TRADES.csv --netting-sets NETTINGSETS.csv
        --seed SEED --out DIR [--source-as-of 2026-06-30]

The inputs are a bank's Trades and NettingSets files in the format of the CSV
contract (docs/csv/CSV_CONTRACT.md). The command writes into DIR the six files
of the example portfolio in examples/pseudo-real:

- ``K-SACCR_NettingSets_example.csv`` and ``K-SACCR_Trades_example.csv``, the
  inputs, sanitized, modified and supplemented as below;
- ``K-SACCR_Counterparties_example.csv``, one invented counterparty for one or
  more netting sets;
- ``K-SACCR_FX_rates_example.csv``, the FX table of the template the figures
  assume, to copy onto Params;
- ``K-SACCR_BankNettingSets_example.csv`` and ``K-SACCR_BankTrades_example.csv``,
  figures of an invented bank system for the reconciliation.

How the real files are changed, so that no trade, counterparty or position of
the bank can be recognised:

- **sanitized:** every netting-set, trade and counterparty identifier is
  replaced by a sequence number given in a random order, every name is
  invented, every comment is dropped and equity underlyings are renamed;
  amounts are rescaled by a random factor per netting set and per economic
  trade; dates are moved to the template's reporting date and then by a random
  number of days per economic trade; option prices move by a random factor
  that keeps each option's moneyness;
- **modified:** netting sets and economic trades are left out at random, and
  netting sets are grouped into counterparties at random;
- **supplemented:** synthetic trades and netting sets for what the bank's
  portfolio lacks: credit and commodity trades, more equity trades, basis and
  volatility interest-rate trades, settled-to-market and other-risk trades,
  CCP and clearing-member netting sets, richer margin terms and netting sets
  under the BCBS regime. Their comments say they are synthetic.

The bank figures are those of a simplified, independent SA-CCR calculation
written for this purpose (``bank_figures``), with differences put in on
purpose for some netting sets and trades: an MtM, a missing trade, the
collateral of another day. They stand for a bank's system in an example of the
reconciliation; they are not reference values and validate nothing.

The seed, the real files and any mapping from real to invented identifiers
never enter the repository: the seed is an argument the owner keeps, and the
command writes no mapping. The same seed and inputs give the same files.
"""

from __future__ import annotations

import argparse
import csv
import io
import math
import random
import re
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import check_csv_contract as gate
import csv_contract

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE = ROOT / "src" / "workbook" / "SACCR_Template.xlsx"
DATE_COLUMNS = ("start_date", "end_date", "maturity_date", "option_expiry_date", "next_reset_date")
SYNTHETIC = "Synthetic supplement"
LEI_PREFIX = "K5ACCR"
ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"

# Share of the bank's netting sets, and of the economic trades of a large netting set, left out.
DROP_NETTING_SETS = 0.08
DROP_TRADES = 0.08
# Share of netting sets that join a counterparty already drawn instead of a new one.
SHARED_COUNTERPARTY = 0.18

# Invented English-sounding names: two parts from these lists, never a name taken from the bank's files.
NAME_STARTS = ("Ash", "Bram", "Brook", "Cald", "Carr", "Dun", "Elm", "Fair", "Fern", "Glen", "Hart", "Hollin",
               "Kes", "Lang", "Lark", "Marl", "Nor", "Oak", "Pen", "Quill", "Rad", "Red", "Rook", "Sel", "Shel",
               "Stan", "Thorn", "Tal", "Wel", "Wren", "Yar", "Whit")
NAME_ENDS = ("bourne", "brook", "by", "combe", "croft", "dale", "den", "field", "ford", "gate", "hurst", "ley",
             "mere", "more", "stead", "stow", "thorpe", "ton", "vale", "wick", "worth", "wyn")
INDUSTRIES = ("Industries", "Logistics", "Energy", "Construction", "Foods", "Engineering", "Textiles",
              "Properties", "Transport", "Pharmaceuticals", "Holdings", "Services", "Ceramics", "Steel")
# English legal forms in every country, as the owner chose (2026-11-28).
ENGLISH_FORMS = ("Ltd", "Ltd", "plc")
COUNTRIES = {
    "BANK": (("IT", 55), ("DE", 10), ("FR", 10), ("ES", 5), ("GB", 8), ("NL", 4), ("US", 4), ("AT", 2),
             ("BE", 2)),
    "CORPORATE": (("IT", 86), ("DE", 4), ("FR", 3), ("ES", 3), ("AT", 2), ("CH", 2)),
    "NBFI": (("IT", 50), ("LU", 20), ("IE", 15), ("GB", 10), ("FR", 5)),
    "CCP": (("GB", 1), ("DE", 1), ("FR", 1)),
    "CLEARING_BROKER": (("GB", 1), ("DE", 1), ("FR", 1), ("NL", 1)),
}
SECTOR = {"BANK": "CI", "CLEARING_BROKER": "CI", "NBFI": "OFC", "CCP": "OFC", "CORPORATE": "NFC"}
EQUITY_NAMES: dict[str, str] = {}
# Invented names of the other references of the bank's trades, by kind and original name; never written out.
REFERENCE_NAMES: dict[tuple[str, str], str] = {}
CURRENCY_KEY = re.compile(r"[A-Z]{3}(-INFL)?")


@dataclass
class Context:
    """The template's Params as the figures need them."""

    as_of: date
    regime: str
    rates: dict[str, float]
    names: dict[str, str]
    factors: dict[str, dict[str, Any]]


@dataclass
class Counterparty:
    counterparty_id: str = ""
    name: str = ""
    category: str = ""
    country: str = ""
    intragroup: str = "N"
    investment_firm: str = ""
    limit: str = ""
    lei: str = ""
    national_code: str = ""
    comment: str = ""


@dataclass
class Portfolio:
    netting_sets: list[dict[str, str]] = field(default_factory=list)
    trades: list[dict[str, str]] = field(default_factory=list)
    counterparties: list[Counterparty] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Reading
# ---------------------------------------------------------------------------

def read_rows(path: Path) -> list[dict[str, str]]:
    """The records of a contract CSV file as dicts by column name."""
    with path.open(encoding="utf-8-sig", newline="") as handle:
        return [dict(row) for row in csv.DictReader(handle, delimiter=";")]


def template_context(path: Path = TEMPLATE) -> Context:
    """The reporting date, regime, FX table and factor table of the template."""
    workbook = gate.Workbook(path)
    params = workbook.sheet("Params")
    cells = {int(str(row.get("r"))): workbook.row_cells(row) for row in params.iter(f"{{{gate.NS['m']}}}row")}

    def corner(name: str) -> tuple[int, int]:
        reference = workbook.defined_name(name)
        if reference is None:
            raise ValueError(f"name {name} not found in the template")
        cell = reference.split("!")[1].split(":")[0].replace("$", "")
        return int("".join(ch for ch in cell if ch.isdigit())), gate.column_index(cell)

    def table(name: str) -> list[dict[int, str]]:
        row, column = corner(name)
        lines: list[dict[int, str]] = []
        while cells.get(row + 1 + len(lines), {}).get(column, ""):
            line = cells[row + 1 + len(lines)]
            lines.append({offset: line.get(column + offset, "") for offset in range(9)})
        return lines

    row, column = corner("AsOfDate")
    as_of = date(1899, 12, 30) + timedelta(days=int(float(cells[row][column])))
    row, column = corner("Regime")
    regime = cells[row][column]
    rates = {line[0]: float(line[2]) for line in table("FX_Table")}
    names = {line[0]: line[1] for line in table("FX_Table")}
    factors = {line[0]: {"class": line[1], "category": line[2], "sf": float(line[3]),
                         "rho": float(line[4] or 0), "vol": float(line[5] or 0), "set": line[6],
                         "regime": line[7]} for line in table("SF_Table")}
    return Context(as_of, regime, rates, names, factors)


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------

def number(text: str) -> float:
    return float(text) if text.strip() else 0.0


def fmt(value: float, places: int = 2) -> str:
    """A number as the contract writes it: a point, no exponent, no trailing zeros."""
    text = f"{value:.{places}f}"
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return "0" if text in ("-0", "") else text


def round_like(original: str, value: float) -> str:
    """value rounded as the original was: a round amount stays round."""
    base = number(original)
    if base and base == round(base, -3):
        step = 10000 if abs(value) >= 1_000_000 else 1000
        return fmt(round(value / step) * step, 0)
    return fmt(value)


def ratio(value: float) -> str:
    """A ratio, never scaled, with 12 significant digits, so that a tiny delta keeps its size."""
    return "0" if abs(value) < 1e-300 else f"{value:.12g}"


def parse_date(text: str) -> date | None:
    return date.fromisoformat(text) if text else None


def invented_word(rng: random.Random) -> str:
    return rng.choice(NAME_STARTS) + rng.choice(NAME_ENDS)


def weighted(rng: random.Random, pairs: tuple[tuple[str, int], ...]) -> str:
    return rng.choices([key for key, _ in pairs], weights=[weight for _, weight in pairs])[0]


def lei(rng: random.Random) -> str:
    """A synthetic LEI with the K-SACCR prefix and valid ISO 17442 check digits."""
    body = LEI_PREFIX + "".join(rng.choice(ALPHABET) for _ in range(12))
    digits = "".join(str(int(ch, 36)) for ch in body + "00")
    check = 98 - int(digits) % 97
    value = f"{body}{check:02d}"
    if not csv_contract.lei_checksum_ok(value):
        raise AssertionError(value)
    return value


def counterparty_name(rng: random.Random, category: str, used: set[str]) -> str:
    while True:
        root = invented_word(rng)
        form = rng.choice(ENGLISH_FORMS)
        if category == "BANK":
            name = rng.choice((f"{root} Bank {form}", f"Bank of {root}", f"{root} Savings Bank",
                               f"{root} Cooperative Bank", f"{root} Banking Group {form}"))
        elif category == "NBFI":
            name = rng.choice((f"{root} Asset Management {form}", f"{root} Capital {form}",
                               f"{root} Insurance {form}", f"{root} Pension Fund", f"{root} Leasing {form}"))
        elif category == "CCP":
            name = f"{root} Clearing House {form}"
        elif category == "CLEARING_BROKER":
            name = f"{root} Clearing Services {form}"
        else:
            name = f"{root} {rng.choice(INDUSTRIES)} {form}"
        if name not in used:
            used.add(name)
            return name


def national_code(rng: random.Random, country: str) -> str:
    return country + "".join(rng.choice("0123456789") for _ in range(11))


# ---------------------------------------------------------------------------
# Sanitizing and modifying the bank's files
# ---------------------------------------------------------------------------

def group_trades(trades: list[dict[str, str]]) -> dict[str, list[dict[str, str]]]:
    """The legs of each economic trade, a whole trade being its own group, in file order."""
    groups: dict[str, list[dict[str, str]]] = defaultdict(list)
    for row in trades:
        key = row["economic_trade_id"] or "#" + row["trade_id"]
        groups[row["netting_set_id"] + "|" + key].append(row)
    return groups


def shift_dates(legs: list[dict[str, str]], base: int, rng: random.Random, as_of: date) -> None:
    """Move every date of an economic trade by base days and one random jitter, keeping it alive."""
    jitter = rng.randint(-12, 12)
    ends = [parse_date(leg[name]) for leg in legs for name in ("maturity_date", "end_date", "option_expiry_date",
                                                                "next_reset_date")]
    first_end = min((d for d in ends if d is not None), default=None)
    if first_end is not None:
        jitter = max(jitter, (as_of + timedelta(days=3) - (first_end + timedelta(days=base))).days)
    for leg in legs:
        for name in DATE_COLUMNS:
            value = parse_date(leg[name])
            if value is not None:
                leg[name] = (value + timedelta(days=base + jitter)).isoformat()


def rename_equity(risk_factor: str, sub_class: str) -> str:
    if risk_factor not in EQUITY_NAMES:
        kind = "INDEX" if sub_class.upper() == "INDEX" else "SINGLE"
        count = sum(1 for value in EQUITY_NAMES.values() if value.startswith(f"EQ-{kind}"))
        EQUITY_NAMES[risk_factor] = f"EQ-{kind}-{count + 1:02d}"
    return EQUITY_NAMES[risk_factor]


def rename_reference(kind: str, original: str) -> str:
    """An invented name for a reference of kind, the same for every trade with that original name."""
    if not original:
        return original
    key = (kind, original)
    if key not in REFERENCE_NAMES:
        count = sum(1 for (other, _) in REFERENCE_NAMES if other == kind)
        REFERENCE_NAMES[key] = f"{kind}-{count + 1:03d}"
    return REFERENCE_NAMES[key]


def rename_references(leg: dict[str, str]) -> None:
    """Rename every reference of a leg that may name a real entity or an internal key of the bank.

    Currencies and currency pairs are standard and stay; an IR risk factor stays when it is a currency
    or a currency's inflation key such as EUR-INFL. Equity keeps its own names (rename_equity).
    """
    asset = leg["asset_class"]
    if asset == "EQ":
        leg["risk_factor"] = rename_equity(leg["risk_factor"], leg["sub_class"])
    elif asset == "IR" and not CURRENCY_KEY.fullmatch(leg["risk_factor"]):
        leg["risk_factor"] = rename_reference("IR-RF", leg["risk_factor"])
    elif asset in ("CR", "CO", "OT"):
        leg["risk_factor"] = rename_reference(f"{asset}-REF", leg["risk_factor"])
    leg["hedging_set_label"] = rename_reference("HS", leg["hedging_set_label"])


def sanitize(netting_sets: list[dict[str, str]], trades: list[dict[str, str]], rng: random.Random,
             source_as_of: date, context: Context) -> Portfolio:
    """The bank's netting sets and trades with new identifiers, amounts, dates and prices."""
    base = (context.as_of - source_as_of).days
    kept = [row for row in netting_sets if rng.random() >= DROP_NETTING_SETS]
    rng.shuffle(kept)
    new_id = {row["netting_set_id"]: f"NS-{index + 1:05d}" for index, row in enumerate(kept)}
    scale = {row["netting_set_id"]: min(2.0, max(0.5, math.exp(rng.gauss(0.0, 0.35)))) for row in kept}
    portfolio = Portfolio()
    for row in kept:
        out = {name: row.get(name, "") for name in netting_set_columns()}
        out["netting_set_id"] = new_id[row["netting_set_id"]]
        factor = scale[row["netting_set_id"]]
        for name in ("variation_margin_net_amount", "independent_collateral_net_amount", "threshold_amount",
                     "minimum_transfer_amount"):
            if row.get(name, "").strip():
                out[name] = round_like(row[name], number(row[name]) * factor)
        out["counterparty"] = out["counterparty_sector"] = out["counterparty_id"] = ""
        portfolio.netting_sets.append(out)

    groups = group_trades([t for t in trades if t["netting_set_id"] in new_id])
    sizes: dict[str, int] = defaultdict(int)
    for key in groups:
        sizes[key.split("|")[0]] += 1
    keys = list(groups)
    rng.shuffle(keys)
    trade_number = 0
    for key in keys:
        legs = [dict(leg) for leg in groups[key]]
        source_ns = legs[0]["netting_set_id"]
        if sizes[source_ns] > 20 and rng.random() < DROP_TRADES:
            continue
        trade_number += 1
        factor = scale[source_ns] * rng.uniform(0.85, 1.15)
        price_factor = rng.uniform(0.97, 1.03)
        shift_dates(legs, base, rng, context.as_of)
        economic = len(legs) > 1 or bool(legs[0]["economic_trade_id"])
        for index, leg in enumerate(legs):
            leg["netting_set_id"] = new_id[source_ns]
            if economic:
                leg["economic_trade_id"] = f"E-{trade_number:06d}"
                leg["trade_id"] = f"E-{trade_number:06d}-{index + 1}"
            else:
                leg["trade_id"] = f"T-{trade_number:06d}"
            leg["notional_amount"] = round_like(leg["notional_amount"], number(leg["notional_amount"]) * factor)
            if leg["market_value_amount"].strip():
                leg["market_value_amount"] = fmt(number(leg["market_value_amount"]) * factor)
            for name in ("underlying_price", "strike_price"):
                if leg[name].strip():
                    leg[name] = fmt(number(leg[name]) * price_factor, 8)
            rename_references(leg)
            leg["comment"] = ""
            portfolio.trades.append(leg)
    portfolio.trades.sort(key=lambda leg: (leg["netting_set_id"], leg["trade_id"]))
    return portfolio


def netting_set_columns() -> list[str]:
    contract = csv_contract.load_contract(ROOT)
    return [column["name"] for column in contract["files"]["NettingSets"]["columns"]]


def trade_columns() -> list[str]:
    contract = csv_contract.load_contract(ROOT)
    return [column["name"] for column in contract["files"]["Trades"]["columns"]]


# ---------------------------------------------------------------------------
# Counterparties and richer netting-set terms
# ---------------------------------------------------------------------------

def category_of(row: dict[str, str], rng: random.Random) -> str:
    if row["clearing_role"] == "CLIENT":
        return "CLEARING_BROKER"
    if row["margined"] == "Y":
        return "BANK" if rng.random() < 0.8 else "NBFI"
    roll = rng.random()
    return "CORPORATE" if roll < 0.92 else "NBFI" if roll < 0.97 else "BANK"


def new_counterparty(rng: random.Random, category: str, number_: int, used: set[str]) -> Counterparty:
    country = weighted(rng, COUNTRIES[category])
    party = Counterparty(f"CP-{number_:04d}", counterparty_name(rng, category, used), category, country)
    party.investment_firm = investment_firm(category, number_)
    if category != "CORPORATE" or rng.random() < 0.55:
        party.lei = lei(rng)
    else:
        party.national_code = national_code(rng, country)
    if rng.random() < 0.7:
        step = {"BANK": 25_000_000, "NBFI": 10_000_000, "CCP": 100_000_000,
                "CLEARING_BROKER": 50_000_000}.get(category, 2_500_000)
        party.limit = fmt(step * rng.randint(1, 8), 0)
    return party


def investment_firm(category: str, number_: int) -> str:
    """The investment-firm flag of an invented counterparty of sector OFC (#873), drawn without the generator so
    that a seed gives the same files as before: one NBFI in four is an investment firm, a CCP never; blank for
    the other sectors, which do not read it."""
    if SECTOR[category] != "OFC":
        return ""
    return "Y" if category == "NBFI" and number_ % 4 == 0 else "N"


def link_counterparties(portfolio: Portfolio, rng: random.Random) -> None:
    """Give every netting set a counterparty: a new one, or one of its category already drawn."""
    used: set[str] = set()
    by_category: dict[str, list[Counterparty]] = defaultdict(list)
    for row in portfolio.netting_sets:
        category = category_of(row, rng)
        pool = by_category[category]
        if pool and rng.random() < SHARED_COUNTERPARTY:
            party = rng.choice(pool)
        else:
            party = new_counterparty(rng, category, len(portfolio.counterparties) + 1, used)
            portfolio.counterparties.append(party)
            pool.append(party)
        row["counterparty_id"] = party.counterparty_id
        row["counterparty"] = party.name
        row["counterparty_sector"] = SECTOR[category]
    # A few entities of the reporting bank's own group, a withdrawn limit and a name that needs quoting.
    others = [p for p in portfolio.counterparties if p.category in ("NBFI", "CORPORATE")]
    for party in rng.sample(others, min(4, len(others))):
        party.intragroup = "Y"
        party.comment = "Entity of the reporting group"
    # Both need two corporates outside the group; a portfolio with fewer goes without them.
    corporate = [p for p in portfolio.counterparties if p.category == "CORPORATE" and p.intragroup == "N"]
    if len(corporate) < 2:
        return
    withdrawn, quoted = rng.sample(corporate, 2)
    withdrawn.limit, withdrawn.comment = "0", "Limit withdrawn: no new exposure"
    quoted.name = f'{invented_word(rng)} & Sons; "Holdings" Ltd'
    for row in portfolio.netting_sets:
        if row["counterparty_id"] == quoted.counterparty_id:
            row["counterparty"] = quoted.name


def enrich_margins(portfolio: Portfolio, rng: random.Random) -> None:
    """Margin terms the bank's file lacks: NICA, thresholds, weekly calls, illiquid and disputed sets."""
    margined = [row for row in portfolio.netting_sets if row["margined"] == "Y" and row["clearing_role"] == "N"]
    rng.shuffle(margined)
    for row in margined[:15]:
        row["independent_collateral_net_amount"] = fmt(rng.choice((1, 2, 5, 10)) * 1_000_000, 0)
    for row in margined[15:25]:
        row["threshold_amount"] = fmt(rng.choice((1, 2, 5)) * 1_000_000, 0)
    for row in margined[25:27]:
        row["remargin_period_business_days"] = "5"
    for row, (name, value) in zip(margined[27:30], (("large_or_illiquid", "Y"), ("margin_disputes", "Y"),
                                                     ("mpor_override_business_days", "20"))):
        row[name] = value


# ---------------------------------------------------------------------------
# Synthetic supplements
# ---------------------------------------------------------------------------

class Supplement:
    """Writes synthetic netting sets and trades into the portfolio."""

    def __init__(self, portfolio: Portfolio, rng: random.Random, context: Context) -> None:
        self.portfolio, self.rng, self.context = portfolio, rng, context
        self.count = 0
        self.used = {party.name for party in portfolio.counterparties}
        self.columns = trade_columns()

    def day(self, years: float) -> str:
        return (self.context.as_of + timedelta(days=max(5, round(years * 365)))).isoformat()

    def trade(self, ns_id: str, **values: str) -> dict[str, str]:
        self.count += 1
        leg = {name: "" for name in self.columns}
        leg.update(trade_id=f"S-{self.count:05d}", netting_set_id=ns_id, instrument="Linear",
                   nature="Standard", comment=SYNTHETIC)
        leg.update(values)
        self.portfolio.trades.append(leg)
        return leg

    def netting_set(self, ns_id: str, category: str, **values: str) -> dict[str, str]:
        party = new_counterparty(self.rng, category, len(self.portfolio.counterparties) + 1, self.used)
        party.comment = SYNTHETIC
        self.portfolio.counterparties.append(party)
        row = {name: "" for name in netting_set_columns()}
        row.update(netting_set_id=ns_id, counterparty=party.name, margined="N", clearing_role="N",
                   counterparty_sector=SECTOR[category], counterparty_id=party.counterparty_id)
        row.update(values)
        self.portfolio.netting_sets.append(row)
        return row

    def swap(self, ns_id: str, currency: str = "EUR", label: str = "", nature: str = "Standard") -> None:
        rng = self.rng
        tenor = rng.choice((2, 3, 5, 7, 10, 15, 20, 30))
        notional = rng.choice((5, 10, 20, 25, 50, 100)) * 1_000_000
        self.trade(ns_id, asset_class="IR", risk_factor=currency, direction=rng.choice(("Long", "Short")),
                   nature=nature, hedging_set_label=label, notional_amount=fmt(notional, 0),
                   notional_currency=currency, market_value_amount=fmt(notional * rng.gauss(0, 0.02)),
                   market_value_currency=currency,
                   start_date=self.context.as_of.isoformat(), end_date=self.day(tenor), maturity_date=self.day(tenor))

    def build(self) -> None:
        self.cleared()
        self.credit()
        self.commodity()
        self.equity()
        self.rates_and_other()

    def cleared(self) -> None:
        rng = self.rng
        ccp_terms = dict(margined="Y", clearing_role="CCP", remargin_period_business_days="1")
        # Central counterparties: qualifying, qualifying retaining the VM, and not qualifying.
        for index, (qccp, retains, swaps) in enumerate((("Y", "N", 30), ("Y", "Y", 12), ("N", "N", 6)), start=1):
            ns_id = f"NS-CCP-{index}"
            self.netting_set(ns_id, "CCP", qccp=qccp, ccp_retains_variation_margin=retains,
                             variation_margin_net_amount=fmt(rng.choice((-1, 1)) * rng.randint(1, 30) * 100_000, 0),
                             **ccp_terms)
            for _ in range(swaps):
                self.swap(ns_id, rng.choice(("EUR", "EUR", "EUR", "USD", "GBP")))
        # The bank as clearing member facing two clients.
        for index in (1, 2):
            ns_id = f"NS-CM-{index}"
            self.netting_set(ns_id, "NBFI", margined="Y", clearing_role="CM", remargin_period_business_days="1",
                             variation_margin_net_amount=fmt(rng.randint(-20, 20) * 50_000, 0),
                             minimum_transfer_amount="100000")
            for _ in range(8):
                self.swap(ns_id)

    def credit(self) -> None:
        rng, as_of = self.rng, self.context.as_of.isoformat()
        # Credit: single names under CRR, indices, two tranches, and a BCBS netting set rated by agency grade.
        credit = self.netting_set("NS-CR-1", "BANK", margined="Y", remargin_period_business_days="1",
                                  variation_margin_net_amount="-2500000", minimum_transfer_amount="250000")
        for index in range(18):
            tenor = rng.choice((1, 3, 5, 5, 7, 10))
            self.trade(credit["netting_set_id"], asset_class="CR", sub_class=f"CQS{rng.randint(1, 6)}",
                       risk_factor=f"REF-{invented_word(rng).upper()}", direction=rng.choice(("Long", "Short")),
                       notional_amount=fmt(rng.choice((5, 10, 15, 25)) * 1_000_000, 0), notional_currency="EUR",
                       market_value_amount=fmt(rng.gauss(0, 150_000)), start_date=as_of,
                       end_date=self.day(tenor), maturity_date=self.day(tenor))
        for grade in ("IG_INDEX", "IG_INDEX", "SG_INDEX", "SG_INDEX"):
            self.trade(credit["netting_set_id"], asset_class="CR", sub_class=grade,
                       risk_factor=f"CR-{grade.split('_')[0]}-INDEX-{rng.randint(1, 2)}",
                       direction=rng.choice(("Long", "Short")), notional_amount=fmt(50_000_000, 0),
                       notional_currency="EUR", market_value_amount=fmt(rng.gauss(0, 400_000)), start_date=as_of,
                       end_date=self.day(5), maturity_date=self.day(5))
        for attach, detach in ((0.03, 0.07), (0.07, 0.15)):
            self.trade(credit["netting_set_id"], asset_class="CR", sub_class="IG_INDEX", risk_factor="CR-IG-INDEX-1",
                       instrument="CDO", direction="Long", notional_amount="10000000", notional_currency="EUR",
                       market_value_amount=fmt(rng.gauss(0, 100_000)), start_date=as_of, end_date=self.day(5),
                       maturity_date=self.day(5), attachment_rate=fmt(attach, 4), detachment_rate=fmt(detach, 4))
        bcbs = self.netting_set("NS-CR-2", "BANK", regime_override="BCBS")
        for grade in ("AAA", "AA", "A", "BBB", "BB"):
            self.trade(bcbs["netting_set_id"], asset_class="CR", sub_class=grade,
                       risk_factor=f"REF-{invented_word(rng).upper()}", direction=rng.choice(("Long", "Short")),
                       notional_amount=fmt(10_000_000, 0), notional_currency="USD",
                       market_value_amount=fmt(rng.gauss(0, 80_000)), start_date=as_of,
                       end_date=self.day(5), maturity_date=self.day(5))
        self.swap(bcbs["netting_set_id"], "USD")

    def commodity(self) -> None:
        rng = self.rng
        # Commodities: forwards and options of an energy firm and a food producer.
        energy = self.netting_set("NS-CO-1", "CORPORATE")
        food = self.netting_set("NS-CO-2", "CORPORATE")
        for ns_id, kinds in ((energy["netting_set_id"], (("ELECTRICITY", "POWER-IT-BASELOAD"), ("OIL_GAS", "CRUDE-OIL"),
                                                          ("OIL_GAS", "NATURAL-GAS"))),
                             (food["netting_set_id"], (("AGRICULTURAL", "WHEAT"), ("AGRICULTURAL", "CORN"),
                                                       ("METALS", "COPPER"), ("METALS", "GOLD")))):
            for sub_class, underlying in kinds:
                for _ in range(rng.randint(2, 4)):
                    tenor = rng.choice((0.5, 1, 1.5, 2))
                    self.trade(ns_id, asset_class="CO", sub_class=sub_class, risk_factor=underlying,
                               direction=rng.choice(("Long", "Short")),
                               notional_amount=fmt(rng.choice((1, 2, 3, 5)) * 1_000_000, 0), notional_currency="EUR",
                               market_value_amount=fmt(rng.gauss(0, 60_000)), end_date=self.day(tenor),
                               maturity_date=self.day(tenor))
            price = rng.uniform(60, 90)
            self.trade(ns_id, asset_class="CO", sub_class=kinds[0][0], risk_factor=kinds[0][1], instrument="Option",
                       direction="Long", option_type="Call", notional_amount="2000000", notional_currency="EUR",
                       market_value_amount=fmt(rng.uniform(20_000, 90_000)), end_date=self.day(1),
                       maturity_date=self.day(1), option_expiry_date=self.day(1), underlying_price=fmt(price, 4),
                       strike_price=fmt(price * 1.05, 4))

    def equity(self) -> None:
        rng = self.rng
        # Equity: total return swaps and options on single names and indices.
        equity = self.netting_set("NS-EQ-1", "NBFI", margined="Y", remargin_period_business_days="1",
                                  variation_margin_net_amount="1200000", minimum_transfer_amount="100000")
        for index in range(10):
            single = index % 2 == 0
            name = f"EQ-SYN-{'SINGLE' if single else 'INDEX'}-{index // 2 + 1:02d}"
            option = index >= 7
            price = rng.uniform(20, 400)
            self.trade(equity["netting_set_id"], asset_class="EQ", sub_class="SINGLE" if single else "INDEX",
                       risk_factor=name, instrument="Option" if option else "Linear",
                       direction=rng.choice(("Long", "Short")), option_type="Put" if option else "",
                       notional_amount=fmt(rng.choice((2, 5, 10)) * 1_000_000, 0), notional_currency="EUR",
                       market_value_amount=fmt(rng.gauss(0, 120_000)), end_date=self.day(rng.choice((1, 2, 3))),
                       maturity_date=self.day(3), option_expiry_date=self.day(1) if option else "",
                       underlying_price=fmt(price, 4) if option else "",
                       strike_price=fmt(price * 0.9, 4) if option else "")

    def rates_and_other(self) -> None:
        rng, as_of = self.rng, self.context.as_of.isoformat()
        # Interest rates: basis and volatility trades, settled-to-market trades and other risks (CRR).
        rates = self.netting_set("NS-IR-1", "BANK", margined="Y", remargin_period_business_days="1",
                                 variation_margin_net_amount="-800000", minimum_transfer_amount="250000")
        for _ in range(3):
            self.swap(rates["netting_set_id"], "EUR", "EUR-6M-3M", "Basis")
        for _ in range(2):
            self.swap(rates["netting_set_id"], "EUR", "EUR-VOL", "Volatility")
        settled = self.netting_set("NS-IR-2", "CORPORATE")
        for _ in range(3):
            tenor = rng.choice((2, 5, 10))
            self.trade(settled["netting_set_id"], asset_class="IR", risk_factor="EUR", direction="Long",
                       notional_amount="10000000", notional_currency="EUR",
                       market_value_amount=fmt(rng.gauss(0, 5_000)), start_date=as_of, end_date=self.day(tenor),
                       maturity_date=self.day(tenor), settlement_type="STM", next_reset_date=self.day(1 / 365 * 3))
        other = self.netting_set("NS-OT-1", "NBFI")
        for underlying in ("LONGEVITY-INDEX-1", "INFLATION-VOL-1"):
            self.trade(other["netting_set_id"], asset_class="OT", risk_factor=underlying, direction="Long",
                       notional_amount="5000000", notional_currency="EUR",
                       market_value_amount=fmt(rng.gauss(0, 50_000)), end_date=self.day(4), maturity_date=self.day(4))


# ---------------------------------------------------------------------------
# The bank's figures: a simplified independent SA-CCR calculation
# ---------------------------------------------------------------------------

def phi(x: float) -> float:
    return 0.5 * math.erfc(-x / math.sqrt(2.0))


@dataclass
class LegFigures:
    trade_id: str
    netting_set_id: str
    asset_class: str
    hedging_set: str
    entity: str
    bucket: int
    notional: float
    mtm: float
    maturity: float
    duration: float | None
    adjusted: float
    delta: float
    mf_unmargined: float
    mf_margined: float
    factor: float
    rho: float
    currency: str = "EUR"


def years(day: str, as_of: date) -> float:
    return (date.fromisoformat(day) - as_of).days / 365.0


def leg_figures(leg: dict[str, str], ns: dict[str, str], context: Context, mpor: float) -> LegFigures:
    """One leg's trade-level figures, as a bank system would compute them."""
    as_of = context.as_of
    regime = ns["regime_override"] or context.regime
    asset = leg["asset_class"]
    rate = context.rates[leg["notional_currency"] or "EUR"]
    notional = number(leg["notional_amount"]) / rate
    mtm_rate = context.rates[leg["market_value_currency"] or leg["notional_currency"] or "EUR"]
    mtm = number(leg["market_value_amount"]) / mtm_rate
    floor = 10 / 250
    end = leg["maturity_date"] or leg["end_date"] or leg["option_expiry_date"]
    maturity = max(years(end, as_of), 0.0)
    if leg["settlement_type"] == "STM":
        maturity = max(years(leg["next_reset_date"], as_of), 0.0)
    mf_unmargined = math.sqrt(min(max(maturity, floor), 1.0))
    mf_margined = 1.5 * math.sqrt(mpor / 250)
    if ns["clearing_role"] == "CCP" and ns["ccp_retains_variation_margin"] == "Y":
        # A CCP that retains the VM: each trade's horizon is the lower of one year and its maturity,
        # at least 10 business days, where it exceeds the MPOR (CRE54.8(3); CRR Art. 304(3)(d)).
        mf_margined = 1.5 * math.sqrt(max(mpor / 250, min(max(maturity, floor), 1.0)))
    duration: float | None = None
    adjusted = notional
    if asset in ("IR", "CR"):
        start = max(years(leg["start_date"], as_of), 0.0) if leg["start_date"] else 0.0
        stop = max(years(leg["end_date"] or end, as_of), 0.0)
        duration = max((math.exp(-0.05 * start) - math.exp(-0.05 * stop)) / 0.05, floor)
        adjusted = notional * duration
    key = asset if asset in ("IR", "FX", "OT") else f"{asset}_{leg['sub_class']}"
    row = context.factors[key]
    factor = row["sf"] * {"Basis": 0.5, "Volatility": 5.0}.get(leg["nature"], 1.0)
    sign = 1.0 if leg["direction"] == "Long" else -1.0
    delta = sign
    if leg["instrument"] == "Option":
        price, strike = number(leg["underlying_price"]), number(leg["strike_price"])
        shift = 0.0
        if regime == "CRR" and asset == "IR":
            shift = max(0.001 - min(price, strike), 0.0)
        expiry = years(leg["option_expiry_date"], as_of)
        vol = row["vol"]
        d1 = (math.log((price + shift) / (strike + shift)) + 0.5 * vol * vol * expiry) / (vol * math.sqrt(expiry))
        delta = sign * (phi(d1) if leg["option_type"] == "Call" else -phi(-d1))
    elif leg["instrument"] == "CDO":
        attach, detach = number(leg["attachment_rate"]), number(leg["detachment_rate"])
        delta = sign * 15 / ((1 + 14 * attach) * (1 + 14 * detach))
    hedging_set = leg["risk_factor"] if asset in ("IR", "FX") else row["set"] or asset
    if asset == "FX":
        # One hedging set per pair in alphabetical order; an inverted pair flips the delta (CRE52.58).
        first, second = leg["risk_factor"][:3], leg["risk_factor"][-3:]
        if first > second:
            delta = -delta
        hedging_set = "/".join(sorted((first, second)))
    if leg["nature"] in ("Basis", "Volatility"):
        hedging_set = f"{leg['nature']}:{leg['hedging_set_label']}"
    bucket = 0
    if asset == "IR":
        stop = years(leg["end_date"] or end, as_of)
        bucket = 1 if stop < 1 else 2 if stop <= 5 else 3
    return LegFigures(leg["trade_id"], leg["netting_set_id"], asset, hedging_set, leg["risk_factor"], bucket,
                      notional, mtm, maturity, duration, adjusted, delta, mf_unmargined, mf_margined, factor,
                      row["rho"], leg["notional_currency"] or "EUR")


def mpor_days(ns: dict[str, str]) -> float:
    role = ns["clearing_role"]
    floor = 5 if role in ("CM", "CLIENT") else 20 if ns["large_or_illiquid"] == "Y" else 10
    period = int(ns["remargin_period_business_days"] or "1") or 1
    days = floor + period - 1
    if ns["margin_disputes"] == "Y":
        days *= 2
    override = ns["mpor_override_business_days"]
    return max(days, int(override)) if override else days


def class_add_ons(legs: list[LegFigures], margined: bool) -> dict[str, float]:
    """The add-on of each asset class from the legs' effective notionals."""
    sums: dict[tuple[str, str, str, int], float] = defaultdict(float)
    factors: dict[tuple[str, str, str], tuple[float, float]] = {}
    for leg in legs:
        mf = leg.mf_margined if margined else leg.mf_unmargined
        sums[(leg.asset_class, leg.hedging_set, leg.entity, leg.bucket)] += leg.delta * leg.adjusted * mf
        factors[(leg.asset_class, leg.hedging_set, leg.entity)] = (leg.factor, leg.rho)
    add_ons: dict[str, float] = defaultdict(float)
    by_set: dict[tuple[str, str], list[tuple[float, float]]] = defaultdict(list)
    ir: dict[tuple[str, str], dict[int, float]] = defaultdict(lambda: defaultdict(float))
    for (asset, hset, entity, bucket), value in sums.items():
        sf, rho = factors[(asset, hset, entity)]
        if asset == "IR":
            ir[(hset, f"{sf}")][bucket] += value
        elif asset == "FX":
            add_ons["FX"] += sf * abs(value)
        elif asset == "OT":
            add_ons["OT"] += sf * abs(value)
        else:
            by_set[(asset, hset)].append((sf * value, rho))
    for (_, sf_text), buckets in ir.items():
        d1, d2, d3 = (buckets.get(k, 0.0) for k in (1, 2, 3))
        effective = math.sqrt(max(d1 * d1 + d2 * d2 + d3 * d3 + 1.4 * d1 * d2 + 1.4 * d2 * d3 + 0.6 * d1 * d3, 0.0))
        add_ons["IR"] += float(sf_text) * effective
    for (asset, _), entities in by_set.items():
        systematic = sum(rho * value for value, rho in entities)
        idiosyncratic = sum((1 - rho * rho) * value * value for value, rho in entities)
        add_ons[asset] += math.sqrt(systematic * systematic + idiosyncratic)
    return dict(add_ons)


def netting_set_figures(ns: dict[str, str], legs: list[LegFigures], vm_shift: float = 0.0) -> dict[str, float]:
    margined = ns["margined"] == "Y"
    add_ons = class_add_ons(legs, margined)
    aggregate = sum(add_ons.values())
    value = sum(leg.mtm for leg in legs)
    collateral = number(ns["variation_margin_net_amount"]) + vm_shift + number(ns["independent_collateral_net_amount"])
    nica = number(ns["independent_collateral_net_amount"])
    if margined:
        rc = max(value - collateral, number(ns["threshold_amount"]) + number(ns["minimum_transfer_amount"]) - nica, 0.0)
    else:
        rc = max(value - collateral, 0.0)
    multiplier = 1.0 if aggregate == 0 else min(1.0, 0.05 + 0.95 * math.exp(min((value - collateral) / (2 * 0.95 * aggregate), 0.0)))
    pfe = multiplier * aggregate
    ead = 1.4 * (rc + pfe)
    if margined:
        # The cap is the EAD of the same set without a margin agreement, with its NICA only as collateral.
        cap_ns = {**ns, "margined": "N", "variation_margin_net_amount": "0"}
        ead = min(ead, netting_set_figures(cap_ns, legs)["ead"])
    figures = {"ead": ead, "rc": rc, "pfe": pfe, "addon_aggregate": aggregate, "multiplier": multiplier}
    for asset in ("IR", "FX", "CR", "EQ", "CO", "OT"):
        figures[f"addon_{asset.lower()}"] = add_ons.get(asset, 0.0)
    return figures


def trade_record(item: LegFigures) -> dict[str, str]:
    """A BankTrades record of one leg's figures; the stand-alone add-on is on the unmargined basis."""
    return {"trade_id": item.trade_id, "notional": fmt(item.notional), "mtm": fmt(item.mtm),
            "maturity": ratio(item.maturity),
            "supervisory_duration": ratio(item.duration) if item.duration is not None else "",
            "adjusted_notional": fmt(item.adjusted), "supervisory_delta": ratio(item.delta),
            "mf_unmargined": ratio(item.mf_unmargined), "mf_margined": ratio(item.mf_margined),
            "effective_notional_unmargined": fmt(item.delta * item.adjusted * item.mf_unmargined),
            "effective_notional_margined": fmt(item.delta * item.adjusted * item.mf_margined),
            "standalone_addon": fmt(item.factor * abs(item.delta * item.adjusted * item.mf_unmargined)), "comment": ""}


# The typical errors of a bank's file, planted on purpose so that a user of the examples sees what the
# reconciliation shows for each: the error code, what the bank did, and how many netting sets get it.
BANK_ERRORS = (
    ("MTM-VALUATION", "the MtM of one trade comes from another valuation", 25),
    ("MTM-SIGN", "the MtM of one trade has the wrong sign", 5),
    ("LATE-TRADE", "one trade, booked after the bank's cut-off, is missing", 5),
    ("STALE-COLLATERAL", "the variation margin is that of the previous day", 4),
    ("FX-NOT-CONVERTED", "a trade in another currency is not converted into EUR", 3),
    ("MATURITY-TYPO", "the maturity of one short trade is a year later than booked", 3),
    ("MISSING-ADDON-CLASS", "the add-on of one asset class is missing", 3),
    ("ROUNDED", "the figures are rounded to thousands", 8),
    ("THOUSANDS", "the amounts are in thousands while the sheet's scale is 1", 2),
    ("REGIME", "the figures are reported under BCBS for a CRR netting set", 3),
    ("MISSING-IN-BANK", "the netting set is missing from the bank's file", 8),
)


def eligible(code: str, ns: dict[str, str], legs: list[dict[str, str]], as_of: date) -> bool:
    """Whether a netting set can carry the error code."""
    if code == "LATE-TRADE":
        return len(legs) > 3
    if code == "STALE-COLLATERAL":
        return ns["margined"] == "Y" and ns["clearing_role"] == "N"
    if code == "FX-NOT-CONVERTED":
        return any((leg["notional_currency"] or "EUR") != "EUR" for leg in legs)
    if code == "MATURITY-TYPO":
        return any(0 < years(leg["maturity_date"] or leg["end_date"], as_of) < 0.9 for leg in legs)
    if code == "MISSING-ADDON-CLASS":
        return len({leg["asset_class"] for leg in legs}) > 1
    if code == "REGIME":
        return not ns["regime_override"]
    return True


def plan_errors(portfolio: Portfolio, legs_by_ns: dict[str, list[dict[str, str]]], context: Context,
                rng: random.Random) -> dict[str, str]:
    """The netting sets that get each error of BANK_ERRORS, the rarest conditions first."""
    free = [ns for ns in portfolio.netting_sets if legs_by_ns[ns["netting_set_id"]]]
    rng.shuffle(free)
    plan: dict[str, str] = {}
    for code, _, count in sorted(BANK_ERRORS, key=lambda item: item[0] not in (
            "FX-NOT-CONVERTED", "MISSING-ADDON-CLASS", "MATURITY-TYPO", "STALE-COLLATERAL")):
        chosen = [ns["netting_set_id"] for ns in free if ns["netting_set_id"] not in plan
                  and eligible(code, ns, legs_by_ns[ns["netting_set_id"]], context.as_of)][:count]
        plan.update({ns_id: code for ns_id in chosen})
    return plan


def plant_error(code: str, ns: dict[str, str], figures: list[LegFigures], context: Context,
                rng: random.Random) -> tuple[list[LegFigures], float, str] | None:
    """The legs and VM shift of a netting set with the error code put in, or None when it does not apply."""
    if code in ("MTM-VALUATION", "MTM-SIGN"):
        valued = [item for item in figures if abs(item.mtm) > 1000] or figures
        target = rng.choice(valued)
        if code == "MTM-SIGN" and abs(target.mtm) > 1000:
            target.mtm = -target.mtm
        else:
            target.mtm = target.mtm * rng.uniform(0.6, 1.4) + rng.choice((-1, 1)) * rng.uniform(20_000, 300_000)
        return figures, 0.0, target.trade_id
    if code == "LATE-TRADE" and len(figures) > 3:
        target = figures.pop(rng.randrange(len(figures)))
        return figures, 0.0, target.trade_id
    if code == "STALE-COLLATERAL" and ns["margined"] == "Y":
        return figures, rng.choice((-1, 1)) * rng.uniform(100_000, 1_000_000), ""
    if code == "FX-NOT-CONVERTED":
        foreign = [item for item in figures if item.currency != "EUR"]
        if foreign:
            target = rng.choice(foreign)
            rate = context.rates[target.currency]
            target.notional, target.adjusted = target.notional * rate, target.adjusted * rate
            target.mtm *= rate
            return figures, 0.0, target.trade_id
    if code == "MATURITY-TYPO":
        short = [item for item in figures if 0 < item.maturity < 0.9 and item.adjusted]
        if short:
            target = rng.choice(short)
            target.maturity += 1.0
            target.mf_unmargined = math.sqrt(min(max(target.maturity, 10 / 250), 1.0))
            return figures, 0.0, target.trade_id
    if code in ("MISSING-ADDON-CLASS", "ROUNDED", "THOUSANDS", "REGIME"):
        return figures, 0.0, ""
    return None


def result_error(code: str, result: dict[str, float], regime: str) -> tuple[str, dict[str, float], str]:
    """The errors a bank makes on the netting set's figures rather than on its trades."""
    if code == "MISSING-ADDON-CLASS":
        present = [name for name in ("addon_fx", "addon_cr", "addon_eq", "addon_co", "addon_ot", "addon_ir")
                   if result[name] > 0]
        if len(present) < 2:
            return "", result, regime
        result = dict(result)
        result["addon_aggregate"] -= result[present[0]]
        result[present[0]] = 0.0
    elif code == "ROUNDED":
        result = {name: value if name == "multiplier" else round(value, -3) for name, value in result.items()}
    elif code == "THOUSANDS":
        result = {name: value if name == "multiplier" else value / 1000 for name, value in result.items()}
    elif code == "REGIME":
        regime = "BCBS" if regime == "CRR" else "CRR"
    return code, result, regime


def bank_figures(portfolio: Portfolio, context: Context,
                 rng: random.Random) -> tuple[list[dict[str, str]], list[dict[str, str]], list[dict[str, str]]]:
    """BankNettingSets and BankTrades records with typical errors put in on purpose, and their key."""
    legs_by_ns: dict[str, list[dict[str, str]]] = defaultdict(list)
    for leg in portfolio.trades:
        legs_by_ns[leg["netting_set_id"]].append(leg)
    ns_rows: list[dict[str, str]] = []
    trade_rows: list[dict[str, str]] = []
    key: list[dict[str, str]] = []
    traded = [ns for ns in portfolio.netting_sets if legs_by_ns[ns["netting_set_id"]]]
    plan = plan_errors(portfolio, legs_by_ns, context, rng)
    # A quarter of the netting sets have trade-level figures, half of the planted errors among them.
    errored = [ns_id for ns_id, code in plan.items() if code != "MISSING-IN-BANK"]
    with_trades = set(rng.sample(errored, k=len(errored) // 2))
    others = [ns["netting_set_id"] for ns in traded if ns["netting_set_id"] not in plan]
    with_trades |= set(rng.sample(others, k=max(0, len(traded) // 4 - len(with_trades))))
    trade_budget = 5000
    for ns in portfolio.netting_sets:
        ns_id = ns["netting_set_id"]
        legs = legs_by_ns[ns_id]
        if not legs:
            continue
        code = plan.get(ns_id, "")
        if code == "MISSING-IN-BANK":
            key.append({"level": "netting set", "id": ns_id, "error": code,
                        "what_the_bank_did": "the netting set is missing from the bank's file"})
            continue
        figures = [leg_figures(leg, ns, context, mpor_days(ns)) for leg in legs]
        vm_shift, trade_id = 0.0, ""
        if code:
            planted = plant_error(code, ns, figures, context, rng)
            if planted is None:
                code = ""
            else:
                figures, vm_shift, trade_id = planted
        result = netting_set_figures(ns, figures, vm_shift)
        code, result, regime = result_error(code, result, ns["regime_override"] or context.regime)
        if code:
            text = next(what for candidate, what, _ in BANK_ERRORS if candidate == code)
            key.append({"level": "netting set", "id": ns_id, "error": code, "trade_id": trade_id,
                        "what_the_bank_did": text})
        record = {"netting_set_id": ns_id, "regime": regime, "comment": ""}
        record.update({name: ratio(value) if name == "multiplier" else fmt(value) for name, value in result.items()})
        ns_rows.append(record)
        if ns_id in with_trades and len(figures) <= trade_budget:
            trade_budget -= len(figures)
            trade_rows += [trade_record(item) for item in figures]
    # Netting sets and trade legs the bank reports and the portfolio does not hold.
    for index in (1, 2):
        ns_id = f"NS-BANK-ONLY-{index}"
        ns_rows.append({"netting_set_id": ns_id, "regime": context.regime, "ead": fmt(rng.uniform(1e5, 5e6))})
        key.append({"level": "netting set", "id": ns_id, "error": "ONLY-IN-BANK",
                    "what_the_bank_did": "a netting set closed in the portfolio is still in the bank's file"})
    for index in (1, 2, 3):
        trade_id = f"T-BANK-ONLY-{index}"
        trade_rows.append({"trade_id": trade_id, "notional": fmt(rng.choice((1, 5, 10)) * 1_000_000, 0),
                           "mtm": fmt(rng.gauss(0, 50_000))})
        key.append({"level": "trade", "id": trade_id, "error": "ONLY-IN-BANK",
                    "what_the_bank_did": "a matured trade leg is still in the bank's file"})
    return ns_rows, trade_rows, key


# ---------------------------------------------------------------------------
# Writing and checking
# ---------------------------------------------------------------------------

def csv_text(columns: list[str], rows: list[dict[str, str]]) -> str:
    buffer = io.StringIO()
    writer = csv.writer(buffer, delimiter=";", lineterminator="\r\n", quoting=csv.QUOTE_MINIMAL)
    writer.writerow(columns)
    for row in rows:
        writer.writerow([row.get(name, "") for name in columns])
    return buffer.getvalue()


def counterparty_rows(portfolio: Portfolio) -> list[dict[str, str]]:
    return [{"counterparty_id": p.counterparty_id, "counterparty_name": p.name, "report_category": p.category,
             "intragroup": p.intragroup, "investment_firm": p.investment_firm, "internal_ead_limit": p.limit,
             "lei": p.lei,
             "national_code": p.national_code, "country": p.country, "comment": p.comment}
            for p in portfolio.counterparties]


def check_files(files: dict[str, tuple[str, str]], context: Context) -> list[str]:
    """Each file as the contract validates it, and the trades against the netting sets and Params."""
    contract = csv_contract.load_contract(ROOT)
    problems: list[str] = []
    rows_by_kind: dict[str, list[tuple[int, dict[str, str]]]] = {}
    for kind, (_, text) in files.items():
        if kind in ("FX", "Key"):
            continue
        _, findings = csv_contract.validate(text.encode("utf-8"), kind, contract)
        problems += [f"{kind}: {finding.code} line {finding.line} {finding.column}: {finding.message}"
                     for finding in findings]
        rows = read_rows_text(text)
        rows_by_kind[kind] = [(index + 2, row) for index, row in enumerate(rows)]
    trades = rows_by_kind["Trades"]
    netting_sets = [row["netting_set_id"] for _, row in rows_by_kind["NettingSets"]]
    problems += [f"Trades: {f.code} line {f.line}: {f.message}"
                 for f in csv_contract.check_portfolio(trades, netting_sets, contract)]
    overrides = {row["netting_set_id"]: row["regime_override"] for _, row in rows_by_kind["NettingSets"]}
    params = {"as_of": context.as_of.isoformat(), "reporting_currency": "EUR", "regime": context.regime,
              "currencies": list(context.rates),
              "factors": {key: "" if row["regime"] == "BOTH" else row["regime"] for key, row in context.factors.items()}}
    problems += [f"Trades: {f.code} line {f.line}: {f.message}"
                 for f in csv_contract.check_context(trades, overrides, params, contract)]
    return problems


def read_rows_text(text: str) -> list[dict[str, str]]:
    return [dict(row) for row in csv.DictReader(io.StringIO(text), delimiter=";")]


def build(args: argparse.Namespace) -> int:
    rng = random.Random(args.seed)
    context = template_context()
    portfolio = sanitize(read_rows(args.netting_sets), read_rows(args.trades), rng,
                         date.fromisoformat(args.source_as_of), context)
    link_counterparties(portfolio, rng)
    enrich_margins(portfolio, rng)
    Supplement(portfolio, rng, context).build()
    bank_ns, bank_trades, bank_key = bank_figures(portfolio, context, rng)
    contract = csv_contract.load_contract(ROOT)

    def columns(kind: str) -> list[str]:
        return [column["name"] for column in contract["files"][kind]["columns"]]

    fx_rows = [{"currency_code": code, "currency_description": context.names[code],
                "units_per_reporting_currency": fmt(rate, 6)} for code, rate in context.rates.items()]
    files = {
        "NettingSets": ("K-SACCR_NettingSets_example.csv", csv_text(columns("NettingSets"), portfolio.netting_sets)),
        "Trades": ("K-SACCR_Trades_example.csv", csv_text(columns("Trades"), portfolio.trades)),
        "Counterparties": ("K-SACCR_Counterparties_example.csv",
                           csv_text(columns("Counterparties"), counterparty_rows(portfolio))),
        "BankNettingSets": ("K-SACCR_BankNettingSets_example.csv", csv_text(columns("BankNettingSets"), bank_ns)),
        "BankTrades": ("K-SACCR_BankTrades_example.csv", csv_text(columns("BankTrades"), bank_trades)),
        "Key": ("K-SACCR_Bank_errors_key.csv",
                csv_text(["level", "id", "error", "trade_id", "what_the_bank_did"], bank_key)),
        "FX": ("K-SACCR_FX_rates_example.csv",
               csv_text(["currency_code", "currency_description", "units_per_reporting_currency"], fx_rows)),
    }
    problems = check_files(files, context)
    args.out.mkdir(parents=True, exist_ok=True)
    for name, text in files.values():
        (args.out / name).write_bytes(text.encode("utf-8"))
    print(summary(portfolio, bank_ns, bank_trades))
    for problem in problems[:50]:
        print("FINDING", problem)
    print(f"findings: {len(problems)}")
    return 1 if problems else 0


def summary(portfolio: Portfolio, bank_ns: list[dict[str, str]], bank_trades: list[dict[str, str]]) -> str:
    by_class: dict[str, int] = defaultdict(int)
    for leg in portfolio.trades:
        by_class[leg["asset_class"]] += 1
    synthetic = sum(1 for leg in portfolio.trades if leg["comment"] == SYNTHETIC)
    margined = sum(1 for ns in portfolio.netting_sets if ns["margined"] == "Y")
    categories: dict[str, int] = defaultdict(int)
    for party in portfolio.counterparties:
        categories[party.category] += 1
    return "\n".join((
        f"netting sets: {len(portfolio.netting_sets)} ({margined} margined)",
        f"trade legs: {len(portfolio.trades)} ({synthetic} synthetic); by class: "
        + ", ".join(f"{k} {v}" for k, v in sorted(by_class.items())),
        f"counterparties: {len(portfolio.counterparties)}; " + ", ".join(f"{k} {v}" for k, v in sorted(categories.items())),
        f"bank netting sets: {len(bank_ns)}; bank trade legs: {len(bank_trades)}",
    ))


# Bands of utilisation (EAD / limit) for the limits of the example counterparties (#837): how many
# counterparties get a limit in each band, and its range; the rest of the eligible ones are OK. The
# thresholds of #837 are 80%, 100% and 120%.
LIMIT_BANDS = (("EARLY WARNING", 20, 0.82, 0.97), ("BREACH", 10, 1.03, 1.17), ("ESCALATION", 5, 1.25, 1.60))
LIMIT_OK = (0.10, 0.75)
LIMIT_MIN_EAD = 50_000


def band_of(utilisation: float) -> str:
    if utilisation > 1.20:
        return "ESCALATION"
    if utilisation > 1.00:
        return "BREACH"
    if utilisation >= 0.80:
        return "EARLY WARNING"
    return "OK"


def round_limit(ead: float, low: float, high: float) -> float:
    """A round limit whose utilisation stays within low to high: two significant digits, then more."""
    target = ead / ((low + high) / 2)
    for digits in (2, 3, 4, 6):
        step = 10 ** max(0, math.floor(math.log10(target)) + 1 - digits)
        limit = float(round(target / step) * step)
        if limit > 0 and low <= ead / limit <= high:
            return limit
    return round(target, 2)


def evidence_ead(path: Path) -> dict[str, float]:
    """The reported EAD of each VALID netting set on the RESULTS table of an evidence file."""
    with path.open(encoding="utf-8-sig", newline="") as handle:
        rows = [row[1:] for row in csv.reader(handle, delimiter=";") if row and row[0] == "RESULTS"]
    header, body = rows[0], rows[1:]
    return {record["NettingSetID"]: number(record["EAD"]) for record in (dict(zip(header, row)) for row in body)
            if record.get("Status") == "VALID" and record["NettingSetID"] not in ("TOTAL", "TOTAL CRR", "TOTAL BCBS")}


def set_limits(args: argparse.Namespace) -> int:
    """Rewrite the limits of an example Counterparties file so that a run shows every status of #837.

    Only counterparties with a limit and an EAD of at least LIMIT_MIN_EAD get a new limit, in the bands of
    LIMIT_BANDS and then in LIMIT_OK; a smaller one keeps its round limit, which it uses far less than 80%.
    """
    rng = random.Random(args.seed)
    ead_by_ns = evidence_ead(args.evidence)
    ead: dict[str, float] = defaultdict(float)
    for row in read_rows(args.netting_sets):
        ead[row["counterparty_id"]] += ead_by_ns.get(row["netting_set_id"], 0.0)
    parties = read_rows(args.counterparties)
    limited = [p for p in parties if p["internal_ead_limit"].strip() and p["internal_ead_limit"] != "0"
               and ead[p["counterparty_id"]] >= LIMIT_MIN_EAD]
    rng.shuffle(limited)
    bands = [(low, high) for _, count, low, high in LIMIT_BANDS for _ in range(count)]
    counts: dict[str, int] = defaultdict(int)
    for index, party in enumerate(limited):
        low, high = bands[index] if index < len(bands) else LIMIT_OK
        limit = round_limit(ead[party["counterparty_id"]], low, high)
        party["internal_ead_limit"] = fmt(limit)
        counts[band_of(ead[party["counterparty_id"]] / limit)] += 1
    zero = sum(1 for p in parties if p["internal_ead_limit"] == "0")
    blank = sum(1 for p in parties if not p["internal_ead_limit"].strip())
    contract = csv_contract.load_contract(ROOT)
    columns = [column["name"] for column in contract["files"]["Counterparties"]["columns"]]
    text = csv_text(columns, parties)
    _, findings = csv_contract.validate(text.encode("utf-8"), "Counterparties", contract)
    args.out.write_bytes(text.encode("utf-8"))
    print("limits by status: " + ", ".join(f"{k} {v}" for k, v in sorted(counts.items()))
          + f"; limit of zero {zero}; no limit {blank}; findings {len(findings)}")
    return 1 if findings else 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    commands = parser.add_subparsers(dest="command", required=True)
    command = commands.add_parser("build", help="write the example files from a bank's files")
    command.add_argument("--trades", type=Path, required=True, help="the bank's Trades file")
    command.add_argument("--netting-sets", type=Path, required=True, help="the bank's NettingSets file")
    command.add_argument("--seed", type=int, required=True, help="the owner's private seed; never commit it")
    command.add_argument("--out", type=Path, required=True, help="the folder for the example files")
    command.add_argument("--source-as-of", default="2026-06-30", help="the reporting date of the bank's files")
    command = commands.add_parser("limits", help="set the example limits from the EAD of a run")
    command.add_argument("--counterparties", type=Path, required=True, help="the example Counterparties file")
    command.add_argument("--netting-sets", type=Path, required=True, help="the example NettingSets file")
    command.add_argument("--evidence", type=Path, required=True, help="the evidence CSV of a run of the examples")
    command.add_argument("--seed", type=int, required=True, help="the seed of the draw of the bands")
    command.add_argument("--out", type=Path, required=True, help="the Counterparties file to write")
    args = parser.parse_args(argv)
    return build(args) if args.command == "build" else set_limits(args)


if __name__ == "__main__":
    sys.exit(main())
