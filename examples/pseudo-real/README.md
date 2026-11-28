# 🧪 Pseudo-real example portfolio

A portfolio of a realistic size and mix for trying K-SACCR and for scale
tests (#847): about 700 netting sets, 18,000 trade legs and 600
counterparties, with the bank figures of a reconciliation. It was built from a
real bank portfolio, which no file here reproduces: every identifier and name
is invented, every amount, date and price is changed, and synthetic trades
fill what the portfolio lacked.

> [!IMPORTANT]
> These files are examples, not validation evidence. Their bank figures come
> from a simplified calculation written to stand for a bank's system, with
> differences put in on purpose; they are not reference values and no
> K-SACCR result is checked against them.

## 📄 Files

| File | Imports into | Records | What it holds |
| --- | --- | --- | --- |
| [`K-SACCR_NettingSets_example.csv`](K-SACCR_NettingSets_example.csv) | `Import_NettingSets` (NettingSets v3) | 719 | Netting sets: margin terms, clearing role, FINREP sector, counterparty ID |
| [`K-SACCR_Trades_example.csv`](K-SACCR_Trades_example.csv) | `Import_Trades` (Trades v1) | 18,084 | Trade legs: IR swaps, caps and floors leg by leg, swaptions, FX forwards and options, equity, credit, commodity, other risks |
| [`K-SACCR_Counterparties_example.csv`](K-SACCR_Counterparties_example.csv) | `Counterparties` (v1) | 593 | Invented counterparties: category, group flag, internal limit, synthetic LEI or national code, country |
| [`K-SACCR_BankNettingSets_example.csv`](K-SACCR_BankNettingSets_example.csv) | `BankNettingSets` (v1) | 713 | The bank's EAD, RC, PFE, add-ons and multiplier per netting set |
| [`K-SACCR_BankTrades_example.csv`](K-SACCR_BankTrades_example.csv) | `BankTrades` (v1) | 4,382 | The bank's trade-level figures for a quarter of the netting sets |
| [`K-SACCR_FX_rates_example.csv`](K-SACCR_FX_rates_example.csv) | Params, FX table (copied by hand) | 21 | The FX table the figures assume: units of each currency per EUR, as the template holds them |

All files follow the [CSV contract](../../docs/csv/CSV_CONTRACT.md): UTF-8,
`;` as delimiter, a point as decimal separator, dates as `yyyy-mm-dd`. The FX
file has no import: its rates are those of the template's FX table, so a
workbook made from the template needs no change.

## ▶️ How to use them

On a workbook made from the template, with its reporting date
(**2026-09-30**), regime (**CRR**) and FX table unchanged:

1. **Counterparties:** Import CSV on the `Counterparties` sheet.
2. **Netting sets and trades:** Import CSV on `Import_NettingSets` and on
   `Import_Trades`, **Validate staging**, then **Commit import**.
3. **Bank figures:** Import CSV on `BankNettingSets` and on `BankTrades`.
4. **Run SA-CCR**, then read `Results`, `Reconciliation`,
   `TradeReconciliation` and `ReconSummary`.

## 🧬 How they were built

[`tools/example_portfolio.py`](../../tools/example_portfolio.py) reads the
bank's Trades and NettingSets files and writes the six files:

```sh
python tools/example_portfolio.py build --trades TRADES.csv --netting-sets NETTINGSETS.csv \
    --seed SEED --out DIR
```

- **Sanitized.** Netting sets, trades and counterparties are numbered in a
  random order (`NS-00001`, `T-000001`, `E-000001-1`, `CP-0001`); names are
  made of invented syllables; comments are dropped; equity underlyings are
  renamed. Amounts are rescaled by a random factor per netting set (0.5 to 2)
  and per economic trade (0.85 to 1.15); dates move to the template's
  reporting date and then by up to 12 days per economic trade; option prices
  and strikes move together by up to 3%. LEIs are synthetic, with the
  `K5ACCR` prefix and valid check digits.
- **Modified.** 8% of the netting sets, and 8% of the economic trades of
  each netting set with more than 20, are left out; netting sets are grouped
  into counterparties at random; margin terms are added (independent
  collateral, thresholds, weekly calls, an illiquid, a disputed and an
  overridden MPOR).
- **Supplemented.** Netting sets and trades the bank's portfolio lacked,
  each with the comment `Synthetic supplement`: three CCPs (qualifying,
  qualifying that retains the VM, not qualifying), two client clearing sets
  as clearing member, single-name and index credit, two CDO tranches, a
  netting set under BCBS, commodity forwards and options, equity swaps and
  options, basis and volatility rate trades, settled-to-market trades and
  other risks.
- **Bank figures.** A simplified, independent SA-CCR calculation on the same
  inputs, with differences put in on purpose: in about 5% of the netting sets
  the MtM of one trade, in 3% a trade missing, in 2% the collateral of
  another day; 2% of the netting sets are missing from the bank's file and two
  netting sets are in it only. Its own simplifications give further
  differences, as a bank's system would.

The real files, any mapping from real to invented identifiers and the seed
are not in the repository, and the script writes no mapping.

## 🎯 Fit for

- **Yes:** trying the workbook on a realistic portfolio, the import and the
  reconciliation at scale, performance measurements, the reports.
- **No:** validating a calculation, comparing with a real bank's figures,
  any statement about the real portfolio.
