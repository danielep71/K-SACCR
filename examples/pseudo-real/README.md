# 🧪 Pseudo-real example portfolio

A portfolio of a realistic size and mix for trying K-SACCR and for scale
tests (#847), completed for the bank demonstration (#916): 738 netting
sets, 18,181 trade legs and 623 counterparties, with a bank's figures for the
reconciliation that carry typical errors on purpose, and a history of four
recorded quarters. It was built from a real bank portfolio, which no file here
reproduces: every identifier and name is invented, every amount, date and
price is changed, and synthetic trades fill what the portfolio lacked. It runs
on a workbook made from the template with no manual step, and gives content to
every report view and to every row of COREP C 34 that the workbook fills.
Its CRR EAD is spread as the owner asked on reviewing it (2026-12-26), the
profile of a universal bank: about 32% banks (8% of the group), 3% clearing
brokers, 20% NBFIs, 30% corporates and 15% CCPs.

> [!IMPORTANT]
> These files are examples, not validation evidence. The bank figures come
> from a simplified calculation written to stand for a bank's system, with
> errors put in on purpose; they are not reference values and no K-SACCR
> result is checked against them.

## 📄 Files

| File | Imports into | Records | What it holds |
| --- | --- | --- | --- |
| [`K-SACCR_Counterparties_example.csv`](K-SACCR_Counterparties_example.csv) | `Counterparties` (v2) | 623 | Invented counterparties: category, group flag, investment-firm flag of the OFC ones (#873), internal EAD limit, synthetic LEI or national code, country |
| [`K-SACCR_NettingSets_example.csv`](K-SACCR_NettingSets_example.csv) | `Import_NettingSets` (NettingSets v3) | 738 | Netting sets: margin terms, clearing role, FINREP sector, counterparty ID |
| [`K-SACCR_Trades_example.csv`](K-SACCR_Trades_example.csv) | `Import_Trades` (Trades v1) | 18,181 | Trade legs: IR swaps, caps and floors leg by leg, swaptions, FX forwards and options, equity, credit, commodity, other risks, and economic trades in up to five risk categories |
| [`K-SACCR_BankNettingSets_example.csv`](K-SACCR_BankNettingSets_example.csv) | `BankNettingSets` (v1) | 732 | The bank's EAD, RC, PFE, add-ons and multiplier per netting set |
| [`K-SACCR_BankTrades_example.csv`](K-SACCR_BankTrades_example.csv) | `BankTrades` (v1) | 4,799 | The bank's trade-level figures for about a quarter of the netting sets |
| [`K-SACCR_Bank_errors_key.csv`](K-SACCR_Bank_errors_key.csv) | — | 74 | The key of the errors put in the bank's files: where each is and what the bank did |
| [`K-SACCR_RunHistory_example.csv`](K-SACCR_RunHistory_example.csv) | `RunHistory` (v1) | 8 | The totals of four recorded runs, the quarters from 2025-09-30 to 2026-06-30, CRR and BCBS (#832) |
| [`K-SACCR_ResultsHistory_example.csv`](K-SACCR_ResultsHistory_example.csv) | `ResultsHistory` (v1) | 2,720 | The netting sets of those runs, which add up to their totals (#1011) |

All files follow the [CSV contract](../../docs/csv/CSV_CONTRACT.md): UTF-8,
`;` as delimiter, a point as decimal separator, dates as `yyyy-mm-dd`. The
figures assume the FX table of the template, the ECB currencies of #887, so
nothing is copied onto Params by hand. The key is for the reader, not for the
workbook.

## ▶️ How to use them

On a workbook made from the template, with its reporting date
(**2026-09-30**) and regime (**CRR**) unchanged:

1. **Counterparties:** Import CSV on the `Counterparties` sheet.
2. **Netting sets and trades:** Import CSV on `Import_NettingSets` and on
   `Import_Trades`, **Validate staging**, then **Commit import**.
3. **Bank figures:** Import CSV on `BankNettingSets` and on `BankTrades`.
4. **History:** **Import RunHistory file...**, then **Import ResultsHistory
   file...**, in the History group of the K-SACCR tab, in this order: the
   detail is refused without its totals.
5. **Run SA-CCR**, then read `Results`, `Reconciliation`,
   `TradeReconciliation` and `ReconSummary`, and compare what they show
   with the key; then the views of `Reports`, the `Limits` sheet and the
   COREP C 34 sheets.

## 📊 A run of the files

The full Excel quick check runs the files on a workbook built from the template at every full run
(`TEST_Suite.ReportsAtScale`, into `reports-scale.log`; `docs/EXCEL_EVIDENCE.md`). Its run of
2026-12-26 (run 52015675155, commit `b912d64`, Excel 365 64-bit on Windows) imported every file
without a finding and with no manual step, and gave:

| Figure | Value |
| --- | --- |
| Rows imported | 623 counterparties, 738 netting sets, 18,181 legs; 732 bank netting sets, 4,799 bank legs; 8 `RunHistory` and 2,720 `ResultsHistory` rows |
| Legs and economic trades used | 18,181 of 18,181; 9,611 of 9,611 |
| Netting sets | 737 CRR and 1 BCBS, none incomplete |
| Total EAD | CRR 752,990,806.78; BCBS 1,557,878.10 (EUR) |
| EAD by report category | banks 32.2% (of the group 7.7%), NBFIs 20.0%, corporates 30.0%, CCPs 14.6%, clearing brokers 3.1%; each moves by -2% to +5% against 2026-06-30 |
| Checks, after Validate inputs and after the run | 0 errors; 15 warnings, the counterparties in breach (10) and escalation (5) of their limit; 33 INFO lines, the 20 early warnings, the limit of zero and 12 lines on clearing roles and CCPs; no reference line (#864) |
| Reconciliation of netting sets | 8,010 rows: 7,814 MATCH, 183 DIFFERENCE; 3 regime mismatches, 8 not in the bank file, 2 missing in the calculator |
| Reconciliation of trade legs | 66,107 rows: 49,696 MATCH, 29 DIFFERENCE; 3 missing in the calculator; 13,385 legs not in the bank file and 2,994 figures not applicable |
| Reports | every view filled, and reconciled with the others, `Results` and `Limits`; the Overview gives the change against 2026-06-30 and the trend of five quarters |

Every difference is one of the errors below, and every error but one shows
(an `MTM-SIGN` that moves no figure of its netting set beyond the tolerance):
the differences and missing rows are those of the run of the files of #847
(owner, 2026-11-30, on commit `f3de3c8`), which #916 left as they were. The
ten netting sets #916 adds are in the bank file with the figures of the
simplified calculation, and the workbook matches them: the 110 MATCH
figures more than in that run are theirs. The cleared swaps of the three
new CCPs are not in the bank's trade file. The limits and the report
categories are not read by any SA-CCR rule, so they leave every figure as
it is.

## 🚦 The counterparty limits

The internal EAD limits of `K-SACCR_Counterparties_example.csv` were set
from the EAD of the run of the files of #847 (`example_portfolio.py limits`), so that the
limits sheet of #837 shows every status with its thresholds of 80%, 100% and
120% of utilisation:

| Status | Counterparties |
| --- | --- |
| `OK` | 389 with a limit used below 80%, the ten counterparties that #916 added among them, used from 35% to 65% |
| `EARLY WARNING` | 20, used from 82% to 97%; the workbook's view counts 21, the limit of zero among them |
| `BREACH` | 10, used from 103% to 117% |
| `ESCALATION` | 5, used from 125% to 160% |
| Limit of `0` | 1, with an EAD above 0: no new exposure was allowed |
| `NO LIMIT` | 198 with a blank limit |

## 🗂️ COREP C 34, the report views and the history

The completion of #916 adds what the portfolio of #847 left empty:

- **COREP C 34.** Seven synthetic netting sets, each with its own invented
  counterparty: economic trades in two, three, four and five risk categories
  (cross-currency swaps, quanto equity swaps, hedges of structured notes),
  interest-rate swaps in five more currencies, in gain with one counterparty
  and in loss with another, FX forwards in loss in the pairs ranked first,
  credit and commodity hedging sets of both signs, the climatic and other
  commodity groups, and independent collateral that the reporting bank posts.
  On the simplified calculation every cell of `C 34.02.a` and of
  `C 34.03(0001)` that the workbook fills has a value other than zero. Their
  bank figures carry no error.
- **Report views.** Three banks become entities of the reporting group, so
  the row of intragroup banks of the Counterparty type view has content, with
  corporates and an NBFI of the group as before; the five report categories
  are all there; the ten largest counterparties hold about three fifths of
  the EAD, the largest about a sixth.
- **Mix of the EAD.** On reviewing the completed files, the owner asked for
  the profile of a universal bank with a large business in derivatives
  (2026-12-26): banks 32% with 8% of the group, NBFIs 20%, CCPs 14%, the
  corporates the rest, about 31%, which stands also for the 6% of the public
  sector and other counterparties the report categories do not have yet.
  Three qualifying CCPs, each with a netting set of cleared interest-rate
  swaps of 100 to 500 million, bring the CCPs to their share; the NBFIs and
  then the banks with the largest EAD become corporates until both are down
  to theirs; three more banks become entities of the group. A counterparty
  that changes category keeps its netting sets, EAD and limit, takes an
  invented name of its new category, and its netting sets take its sector;
  no entity of the group, investment firm, counterparty with a cleared
  netting set or synthetic supplement changes. The history is drawn again
  for the new categories; a netting set with 2% of the EAD or more is in
  every quarter, so that no category jumps against the previous period.
- **History.** One recorded run a quarter, from 2025-09-30 to 2026-06-30, so
  that the Overview shows a change and a trend and the views that compare a
  previous period have one. Going back a quarter, the total EAD shrinks by
  about 3% and each netting set by its own draw around it; some netting sets
  are new in a quarter, and twelve netting sets of earlier quarters are
  closed by the reporting date, among them the two the bank still reports
  (`ONLY-IN-BANK`). The netting sets of each run add up to its totals, as the
  import of a `ResultsHistory` file checks.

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
python tools/example_portfolio.py complete --source DIR --seed 916 --out OUT
python tools/example_portfolio.py rebalance --source OUT --seed 2612 --out FINAL
python tools/example_portfolio.py recode --source FINAL --out FINAL
```

- **Sanitized.** Netting sets, trades and counterparties are numbered in a
  random order (`NS-00001`, `T-000001`, `E-000001-1`, `CP-0001`); names are
  invented English names with an English legal form; comments are dropped;
  equity underlyings are renamed. Amounts are rescaled by a random factor
  per netting set (0.5 to 2) and per economic trade (0.85 to 1.15); dates
  move to the template's reporting date and then by up to 12 days per
  economic trade; option prices and strikes move together by up to 3%. LEIs
  are synthetic, with the `K5ACCR` prefix and valid check digits. National
  codes are synthetic too, and no register holds them (#916): their eighth to
  tenth digits are `000`, an office code no Italian VAT number has, and their
  check digit fails the Italian VAT number, the French SIREN and the French
  VAT key.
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

- **Completed (#916).** `complete` reads the files of #847, as they are at
  commit `22794f2` with their FX table `K-SACCR_FX_rates_example.csv`, and
  writes the files of this folder: the amounts in other currencies moved
  onto the template's FX table at the same value in EUR (the bank's amounts
  of the `FX-NOT-CONVERTED` trades moved with them), the banks of the group,
  the netting sets of the section above with their bank figures and limits,
  and the history. Its seed is **916**; with the files of that commit it
  gives these files, which Git stores with LF line ends where the script
  writes CRLF. It refuses a folder that holds a history
  already, and checks every file against the contract and the template, the
  history's sums and the COREP cells.
- **Rebalanced (#916).** `rebalance` reads the completed files, as they are
  at commit `03bfbaa`, and writes the files of this folder: the CCPs, the
  counterparties that change category or join the group and their netting sets, the bank
  figures and limits of the new netting sets, and the history drawn again
  for them. Its seed is **2612**. It refuses files that are not completed or
  are rebalanced already, and checks them as `complete` does.
- **Recoded (#916).** `recode` gives the national codes of the rebalanced
  files the digits above, keeping the country and the first seven digits.
  Before it, a code drawn at random had a one-in-ten chance of a valid
  Italian check digit, so it could be a real company's. No other value of
  any file changes, and a second run changes nothing.

The real files, any mapping from real to invented identifiers and the seed
of `build` are not in the repository, and the script writes no mapping. The
seed of `build` was drawn at random and not kept, so the files of #847 cannot
be rebuilt exactly; the script with another seed gives files of the same
kind. `complete` works on those files only, so its seed is no secret.

## 🎯 Fit for

- **Yes:** trying the workbook on a realistic portfolio, the import and the
  reconciliation at scale, training on the errors a reconciliation finds,
  performance measurements, the reports and their history, COREP C 34, a
  demonstration to a bank.
- **No:** validating a calculation, comparing with a real bank's figures,
  any statement about the real portfolio.
