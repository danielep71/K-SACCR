# 🧪 Pseudo-real example portfolio

A portfolio of a realistic size and mix for trying K-SACCR and for scale
tests (#847): 728 netting sets, 18,091 trade legs and 613 counterparties,
with a bank's figures for the reconciliation that carry typical errors on
purpose. It was built from a real bank portfolio, which no file here
reproduces: every identifier and name is invented, every amount, date and
price is changed, and synthetic trades fill what the portfolio lacked.

> [!IMPORTANT]
> These files are examples, not validation evidence. The bank figures come
> from a simplified calculation written to stand for a bank's system, with
> errors put in on purpose; they are not reference values and no K-SACCR
> result is checked against them.

## 📄 Files

| File | Imports into | Records | What it holds |
| --- | --- | --- | --- |
| [`K-SACCR_Counterparties_example.csv`](K-SACCR_Counterparties_example.csv) | `Counterparties` (v2) | 613 | Invented counterparties: category, group flag, investment-firm flag of the OFC ones (#873), internal EAD limit, synthetic LEI or national code, country |
| [`K-SACCR_NettingSets_example.csv`](K-SACCR_NettingSets_example.csv) | `Import_NettingSets` (NettingSets v3) | 728 | Netting sets: margin terms, clearing role, FINREP sector, counterparty ID |
| [`K-SACCR_Trades_example.csv`](K-SACCR_Trades_example.csv) | `Import_Trades` (Trades v1) | 18,091 | Trade legs: IR swaps, caps and floors leg by leg, swaptions, FX forwards and options, equity, credit, commodity, other risks |
| [`K-SACCR_BankNettingSets_example.csv`](K-SACCR_BankNettingSets_example.csv) | `BankNettingSets` (v1) | 722 | The bank's EAD, RC, PFE, add-ons and multiplier per netting set |
| [`K-SACCR_BankTrades_example.csv`](K-SACCR_BankTrades_example.csv) | `BankTrades` (v1) | 4,799 | The bank's trade-level figures for about a quarter of the netting sets |
| [`K-SACCR_Bank_errors_key.csv`](K-SACCR_Bank_errors_key.csv) | — | 74 | The key of the errors put in the bank's files: where each is and what the bank did |
| [`K-SACCR_FX_rates_example.csv`](K-SACCR_FX_rates_example.csv) | Params, FX table (by hand) | 21 | The FX table the figures assume: units of each currency per EUR, the template's until #887 changed it to the ECB currencies; copy it onto Params before a run of the example |

All files follow the [CSV contract](../../docs/csv/CSV_CONTRACT.md): UTF-8,
`;` as delimiter, a point as decimal separator, dates as `yyyy-mm-dd`. The FX
file has no import: its rates were those of the template's FX table until
#887 replaced that table with the ECB currencies, so copy them onto Params by
hand before a run of the example. The key is for the reader, not for the
workbook.

## ▶️ How to use them

On a workbook made from the template, with its reporting date
(**2026-09-30**) and regime (**CRR**) unchanged:

1. **FX rates:** copy the rates of `K-SACCR_FX_rates_example.csv` into the
   FX table of `Params`.
1. **Counterparties:** Import CSV on the `Counterparties` sheet.
2. **Netting sets and trades:** Import CSV on `Import_NettingSets` and on
   `Import_Trades`, **Validate staging**, then **Commit import**.
3. **Bank figures:** Import CSV on `BankNettingSets` and on `BankTrades`.
4. **Run SA-CCR**, then read `Results`, `Reconciliation`,
   `TradeReconciliation` and `ReconSummary`, and compare what they show
   with the key.

## 📊 A run of the files

A run of the files on a workbook built from commit `f3de3c8`, in Excel 365 64-bit on Windows
(owner, 2026-11-30), imported every file without a finding and gave:

| Figure | Value |
| --- | --- |
| Legs and economic trades used | 18,091 of 18,091; 9,537 of 9,537 |
| Netting sets | 727 CRR and 1 BCBS, all `VALID` |
| Total EAD | CRR 634,604,803.19; BCBS 1,557,878.10 (EUR) |
| Checks | 0 errors, 0 warnings, 9 INFO lines (clearing roles and CCPs) |
| Reconciliation of netting sets | 7,887 figures compared: 7,704 MATCH, 183 DIFFERENCE; 3 regime mismatches, 8 not in the bank file, 2 missing in the calculator |
| Reconciliation of trade legs | 49,725 figures compared: 49,696 MATCH, 29 DIFFERENCE; 3 missing in the calculator |

Every difference is one of the errors below, and every error but one shows
(an `MTM-SIGN` that moves no figure of its netting set beyond the tolerance).
The limits were set after this run and are not read by any SA-CCR rule, so
they leave every figure as it is.

## 🚦 The counterparty limits

The internal EAD limits of `K-SACCR_Counterparties_example.csv` were set
from the EAD of that run (`example_portfolio.py limits`), so that the
limits sheet of #837 shows every status with its thresholds of 80%, 100% and
120% of utilisation:

| Status | Counterparties |
| --- | --- |
| `OK` | 379 with a limit used below 80% |
| `EARLY WARNING` | 20, used from 82% to 97% |
| `BREACH` | 10, used from 103% to 117% |
| `ESCALATION` | 5, used from 125% to 160% |
| Limit of `0` | 1, with an EAD above 0: no new exposure was allowed |
| `NO LIMIT` | 198 with a blank limit |

## 🐞 The errors in the bank's files

Apart from these errors, the bank's figures agree with K-SACCR's within the
tolerance of the template (1 or 1%). Each error is one a reconciliation
commonly finds:

| Error | Netting sets | What the bank did | What the reconciliation shows |
| --- | --- | --- | --- |
| `MTM-VALUATION` | 25 | The MtM of one trade comes from another valuation | RC, multiplier and EAD differ; the trade's MtM differs where the bank gives trades |
| `MTM-SIGN` | 5 | The MtM of one trade has the wrong sign | As above, often by twice the MtM |
| `LATE-TRADE` | 5 | One trade, booked after the bank's cut-off, is missing | Add-ons and EAD differ; the leg is not in the bank's trade file |
| `STALE-COLLATERAL` | 4 | The variation margin is that of the previous day | RC and EAD differ, add-ons agree |
| `FX-NOT-CONVERTED` | 3 | A trade in another currency is not converted into EUR | The trade's notional and MtM differ by the FX rate |
| `MATURITY-TYPO` | 3 | The maturity of one short trade is a year later than booked | The maturity factor, the add-on and the EAD differ |
| `MISSING-ADDON-CLASS` | 3 | The add-on of one asset class is missing | That add-on is 0 at the bank; the aggregate add-on differs |
| `ROUNDED` | 8 | The figures are rounded to thousands | Small netting sets differ beyond 1 or 1%; large ones agree |
| `THOUSANDS` | 2 | The amounts are in thousands while the sheet's scale is 1 | Every amount differs by a factor of 1,000; the multiplier agrees |
| `REGIME` | 3 | The figures are reported under BCBS for a CRR netting set | Regime mismatch: nothing is compared |
| `MISSING-IN-BANK` | 8 | The netting set is missing from the bank's file | Not in the bank file |
| `ONLY-IN-BANK` | 2 netting sets, 3 legs | Closed netting sets and matured legs still in the bank's file | Missing in calculator |

Where an error does not move a figure beyond the tolerance, for instance an
MtM change in a netting set whose replacement cost stays 0, the
reconciliation shows no difference, as it would with a real bank.

## 🧬 How they were built

[`tools/example_portfolio.py`](../../tools/example_portfolio.py) reads the
bank's Trades and NettingSets files and writes the files above:

```sh
python tools/example_portfolio.py build --trades TRADES.csv --netting-sets NETTINGSETS.csv \
    --seed SEED --out DIR
python tools/example_portfolio.py limits --counterparties DIR/K-SACCR_Counterparties_example.csv \
    --netting-sets DIR/K-SACCR_NettingSets_example.csv --evidence EVIDENCE.csv --seed SEED \
    --out DIR/K-SACCR_Counterparties_example.csv
```

- **Sanitized.** Netting sets, trades and counterparties are numbered in a
  random order (`NS-00001`, `T-000001`, `E-000001-1`, `CP-0001`); names are
  invented English names with an English legal form; comments are dropped;
  equity underlyings are renamed. Amounts are rescaled by a random factor
  per netting set (0.5 to 2) and per economic trade (0.85 to 1.15); dates
  move to the template's reporting date and then by up to 12 days per
  economic trade; option prices and strikes move together by up to 3%. LEIs
  are synthetic, with the `K5ACCR` prefix and valid check digits.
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
  inputs, then the errors of the table above. Before the errors were added,
  a run of the workbook on an earlier build of these files agreed with it
  on every netting-set figure and on all but a handful of trade figures.

The real files, any mapping from real to invented identifiers and the seed
are not in the repository, and the script writes no mapping. The seed of
these files was drawn at random and not kept, so they cannot be rebuilt
exactly; the script with another seed gives files of the same kind.

## 🎯 Fit for

- **Yes:** trying the workbook on a realistic portfolio, the import and the
  reconciliation at scale, training on the errors a reconciliation finds,
  performance measurements, the reports.
- **No:** validating a calculation, comparing with a real bank's figures,
  any statement about the real portfolio.
