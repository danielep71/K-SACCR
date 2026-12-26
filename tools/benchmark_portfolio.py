#!/usr/bin/env python3
"""Build a portfolio of the benchmark's size ladder from the pseudo-real files (#917).

The benchmark of #917 times each phase of the workbook (CSV import, validation,
calculation, reconciliation, report views, export) on portfolios of 1,000 to
100,000 trade legs. Each portfolio is cut from, or repeated out of, the
pseudo-real example of ``examples/pseudo-real``, so that it keeps its mix of
asset classes, margining terms, economic trades and bank figures:

- netting sets are taken whole while their legs fit, in an order spread over
  the whole NettingSets file (the golden-ratio sequence of their positions),
  so that a small portfolio has netting sets of every part of the file and not
  only of its first rows; the netting set that does not fit whole gives the
  economic trades and single legs that do, so the portfolio has exactly the
  legs asked for and never a part of an economic trade;
- past the legs of the file (18,181 since #916), the netting sets are taken again, as
  copies whose netting-set, trade and economic-trade IDs end in ``-R2``,
  ``-R3`` and so on; a copy keeps its counterparty;
- the counterparties are those of the netting sets taken; the bank's netting
  set figures are those of the netting sets taken whole, and the bank's trade
  figures those of the legs taken;
- RunHistory and ResultsHistory are not written: a copy would not add up to
  the totals of the history.

The files are written under the names of the pseudo-real ones, so that the
benchmark reads either folder the same way. Nothing is random: the same size
gives the same files.

Usage::

    python tools/benchmark_portfolio.py --legs 10000 --out C:/temp/bench-10000
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import sys
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SOURCE = ROOT / "examples" / "pseudo-real"
CONTRACT = ROOT / "docs" / "csv" / "contract.json"
FILE_NAME = "K-SACCR_{}_example.csv"
COPY_SUFFIX = "-R{}"
GOLDEN = 0.6180339887498949


@dataclass
class Table:
    """A CSV file: its header and its records, in file order."""

    columns: list[str]
    rows: list[dict[str, str]]


@dataclass
class Portfolio:
    """The files of one portfolio of the ladder."""

    counterparties: Table
    netting_sets: Table
    trades: Table
    bank_netting_sets: Table
    bank_trades: Table
    copies: int = 0
    partial_sets: list[str] = field(default_factory=list)


def read_table(path: Path) -> Table:
    """Read a contract CSV file: UTF-8, ``;`` as delimiter."""
    text = path.read_text(encoding="utf-8-sig")
    reader = csv.DictReader(io.StringIO(text), delimiter=";")
    return Table(list(reader.fieldnames or []), [dict(row) for row in reader])


def write_table(path: Path, table: Table) -> None:
    """Write a contract CSV file, quoting only what needs it, as the source."""
    buffer = io.StringIO()
    writer = csv.DictWriter(buffer, fieldnames=table.columns, delimiter=";", lineterminator="\n")
    writer.writeheader()
    writer.writerows(table.rows)
    path.write_text(buffer.getvalue(), encoding="utf-8", newline="")


def record_limits(contract: Path = CONTRACT) -> dict[str, int]:
    """The most records the contract accepts in each file, by its name."""
    data = json.loads(contract.read_text(encoding="utf-8"))
    return {name: int(spec["max_records"]) for name, spec in data["files"].items() if "max_records" in spec}


def suffixed(identifier: str, copy: int) -> str:
    """The ID of a copy: unchanged in the first, ``-R<copy>`` after it."""
    if copy == 1 or not identifier:
        return identifier
    return identifier + COPY_SUFFIX.format(copy)


def trade_groups(legs: list[dict[str, str]]) -> list[list[dict[str, str]]]:
    """The legs of a netting set as economic trades and single legs, in file order."""
    groups: list[list[dict[str, str]]] = []
    by_trade: dict[str, list[dict[str, str]]] = {}
    for leg in legs:
        key = leg.get("economic_trade_id", "")
        if not key:
            groups.append([leg])
        elif key in by_trade:
            by_trade[key].append(leg)
        else:
            by_trade[key] = [leg]
            groups.append(by_trade[key])
    return groups


def spread_order(count: int) -> list[int]:
    """Positions 0 to count - 1 in the order of their golden-ratio fractions: spread over the whole range."""
    return sorted(range(count), key=lambda position: (position * GOLDEN) % 1.0)


def take_legs(set_legs: list[dict[str, str]], remaining: int) -> list[dict[str, str]]:
    """The legs of a netting set that fit in ``remaining``: all of them, or its economic trades and legs that fit."""
    if len(set_legs) <= remaining:
        return set_legs
    taken: list[dict[str, str]] = []
    for group in trade_groups(set_legs):
        if len(group) <= remaining - len(taken):
            taken.extend(group)
    return taken


def tables(portfolio: Portfolio) -> tuple[tuple[str, Table], ...]:
    """The five files of a portfolio, by their contract names."""
    return (("Counterparties", portfolio.counterparties), ("NettingSets", portfolio.netting_sets),
            ("Trades", portfolio.trades), ("BankNettingSets", portfolio.bank_netting_sets),
            ("BankTrades", portfolio.bank_trades))


def check_limits(portfolio: Portfolio, limits: dict[str, int]) -> None:
    """Refuse a portfolio with a file of more records than the contract accepts."""
    for name, table in tables(portfolio):
        limit = limits.get(name)
        if limit is not None and len(table.rows) > limit:
            raise ValueError(f"{name} would hold {len(table.rows):,} records, more than the {limit:,} it may hold")


def build(legs: int, source: Path = SOURCE, limits: dict[str, int] | None = None) -> Portfolio:
    """Cut or repeat the pseudo-real portfolio to exactly ``legs`` trade legs."""
    limits = record_limits() if limits is None else limits
    if legs < 1:
        raise ValueError("the portfolio needs at least one leg")
    if legs > limits.get("Trades", legs):
        raise ValueError(f"{legs:,} legs is more than the {limits['Trades']:,} records a Trades file may hold")
    counterparties = read_table(source / FILE_NAME.format("Counterparties"))
    netting_sets = read_table(source / FILE_NAME.format("NettingSets"))
    trades = read_table(source / FILE_NAME.format("Trades"))
    bank_sets = read_table(source / FILE_NAME.format("BankNettingSets"))
    bank_trades = read_table(source / FILE_NAME.format("BankTrades"))

    legs_of: dict[str, list[dict[str, str]]] = {}
    for leg in trades.rows:
        legs_of.setdefault(leg["netting_set_id"], []).append(leg)
    bank_sets_of: dict[str, list[dict[str, str]]] = {}
    for row in bank_sets.rows:
        bank_sets_of.setdefault(row["netting_set_id"], []).append(row)
    bank_trade_of = {row["trade_id"]: row for row in bank_trades.rows}

    out = Portfolio(Table(counterparties.columns, []), Table(netting_sets.columns, []), Table(trades.columns, []),
                    Table(bank_sets.columns, []), Table(bank_trades.columns, []))
    used_counterparties: set[str] = set()
    order = [netting_sets.rows[position] for position in spread_order(len(netting_sets.rows))]
    remaining = legs
    copy = 0
    while remaining > 0:
        copy += 1
        before = remaining
        for netting_set in order:
            if remaining == 0:
                break
            set_legs = legs_of.get(netting_set["netting_set_id"], [])
            if not set_legs:
                continue
            taken = take_legs(set_legs, remaining)
            if not taken:
                continue
            whole = len(taken) == len(set_legs)
            set_id = suffixed(netting_set["netting_set_id"], copy)
            out.netting_sets.rows.append({**netting_set, "netting_set_id": set_id})
            used_counterparties.add(netting_set.get("counterparty_id", ""))
            for leg in taken:
                out.trades.rows.append({**leg, "netting_set_id": set_id, "trade_id": suffixed(leg["trade_id"], copy),
                                        "economic_trade_id": suffixed(leg.get("economic_trade_id", ""), copy)})
                bank_row = bank_trade_of.get(leg["trade_id"])
                if bank_row is not None:
                    out.bank_trades.rows.append({**bank_row, "trade_id": suffixed(leg["trade_id"], copy)})
            if whole:
                for row in bank_sets_of.get(netting_set["netting_set_id"], []):
                    out.bank_netting_sets.rows.append({**row, "netting_set_id": set_id})
            else:
                out.partial_sets.append(set_id)
            remaining -= len(taken)
        if remaining == before:
            raise ValueError("the source portfolio has no leg to take")
    out.copies = copy
    out.counterparties.rows = [row for row in counterparties.rows if row["counterparty_id"] in used_counterparties]

    check_limits(out, limits)
    return out


def write(portfolio: Portfolio, folder: Path) -> list[Path]:
    """Write the five files of a portfolio into ``folder``, which is created."""
    folder.mkdir(parents=True, exist_ok=True)
    written = []
    for name, table in tables(portfolio):
        path = folder / FILE_NAME.format(name)
        write_table(path, table)
        written.append(path)
    return written


def summary(portfolio: Portfolio) -> str:
    """One line of counts, for the log of the benchmark."""
    classes = Counter(leg["asset_class"] for leg in portfolio.trades.rows)
    mix = ",".join(f"{name}:{count}" for name, count in sorted(classes.items()))
    return (f"legs={len(portfolio.trades.rows)}; netting_sets={len(portfolio.netting_sets.rows)}; "
            f"counterparties={len(portfolio.counterparties.rows)}; "
            f"bank_netting_sets={len(portfolio.bank_netting_sets.rows)}; "
            f"bank_trades={len(portfolio.bank_trades.rows)}; copies={portfolio.copies}; "
            f"partial_netting_sets={len(portfolio.partial_sets)}; classes={mix}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--legs", type=int, required=True, help="trade legs of the portfolio")
    parser.add_argument("--out", type=Path, required=True, help="folder to write the five files into")
    parser.add_argument("--source", type=Path, default=SOURCE, help="folder of the pseudo-real files")
    args = parser.parse_args(argv)
    try:
        portfolio = build(args.legs, args.source)
    except (OSError, ValueError, KeyError) as error:
        print(f"benchmark_portfolio: {error}", file=sys.stderr)
        return 1
    write(portfolio, args.out)
    print(summary(portfolio))
    return 0


if __name__ == "__main__":
    sys.exit(main())
