# What the window shows of the workbook

**Inventory of #1014.** One row per sheet of the workbook template
(`src/workbook/SACCR_Template.xlsx`, release 1.3.6): what the sheet gives a
user, the page of the desktop application that gives the same today, and the
decision for what the window lacks.

The window calculates nothing (ADR-001, [ARCHITECTURE.md](ARCHITECTURE.md)).
A page added here shows what the engine workbook wrote during the run, read
back by the Excel adapter ([ENGINE.md](ENGINE.md)) by its column headers or
by its workbook names; it never recomputes a figure.

Decisions:

- *add*: the window gains the page in #1014;
- *later*: worth having, left to a later issue;
- *workbook only*: the sheet serves the workbook itself and has no place in
  the window.

The owner decided every *missing* row on 2026-12-17.

## 🗂️ The sheets

| Sheet | What it gives the user | Desktop page today | Decision |
| --- | --- | --- | --- |
| Home | Start page: the steps of a run and links to the sheets | The navigation list of the window | *workbook only*: the window has its own navigation |
| README | How the workbook works | none | *workbook only*: the window has its user manual |
| Params | Reporting date, currency, regime, conventions, calendar, weekend, FX table, closing days, supervisory parameters | Settings: Run settings, Supervisory parameters, FX rates, Application | Covered, except the three limit thresholds (`LimitEarlyWarning`, `LimitBreach`, `LimitEscalation`, #837) and the FX source of *Download prices*. Thresholds: *add*, in Run settings, with the Limits page. FX download: *later*, part of #1003 |
| Counterparties | Counterparty input | Counterparties | Covered |
| NettingSets | Netting set input | Netting Sets | Covered |
| Trades | Trade input | Trades | Covered |
| Import_NettingSets | Staging and validation of an imported NettingSets file | Import of a portfolio folder, with the portfolio checks | *workbook only*: the engine stages the files itself during a run |
| Import_Trades | As Import_NettingSets, for trades | As above | *workbook only* |
| Dashboard | Totals, status of the results, netting-set table, charts | Dashboard: totals per regime, netting-set table, add-on by asset class, netting sets by status, checks | Covered without the charts. Charts: *later*: the tables carry the same figures |
| Reports | Five report views of the last run: Overview, Counterparty type, Top 10, Limits, Netting set (#833–#838) | none | *missing*, *add*: a Reports tab per view, filled from the cells the run wrote (see below) |
| Results | One row per netting set: RC, PFE, EAD, add-ons, status | Results: netting sets | Covered |
| Limits | EAD of each counterparty against its internal limit, utilisation, headroom, status (#837) | none | *missing*, *add*: a table read by its headers, like Results |
| HedgingSets | Add-on per hedging set | Results: breakdown of the selected netting set | Covered |
| Buckets | Add-on per bucket | Results: breakdown | Covered |
| TradeCalc | The calculation of each trade | Results: breakdown | Covered |
| Checks | Findings of the run | Results: checks; Dashboard: counts | Covered |
| RunHistory | Totals of the recorded runs; export and import (#832) | none; the portfolio database keeps every run of the window (`runs`), but no page lists them | *missing*, *add*: see [History](#-history) |
| ResultsHistory | Netting-set detail of the recorded runs; export and import (#1011) | none | *missing*, *add*, with RunHistory |
| BankNettingSets | The bank's own figures per netting set, with scale and tolerances | Imported and exported whole with the portfolio; not shown | *missing*, *add*: shown read-only on the Reconciliation page. Scale and tolerances: *later* |
| BankTrades | The bank's own figures per trade, with scale and tolerances | As BankNettingSets | *missing*, *add*, as BankNettingSets |
| Reconciliation | K-SACCR against the bank, per netting set | none | *missing*, *add*: Reconciliation page |
| TradeReconciliation | K-SACCR against the bank, per trade | none | *missing*, *add*: Reconciliation page |
| ReconSummary | Sums and counts per measure of the two reconciliations | none | *missing*, *add*: Reconciliation page, as the run left it (unfiltered) |
| C_34.02.a(0001), C_34.02.a(0002) | COREP C 34.02 template, part a (#666) | none | *missing*, *add*: a COREP page, one tab per template, read through `docs/corep/c34-layout.json`, with a CSV export of each |
| C_34.02.b(0001), C_34.02.b(0002) | COREP C 34.02, part b | none | As above |
| C_34.03(0001), C_34.03(0002) | COREP C 34.03 | none | As above |
| C_34.06 | COREP C 34.06 | none | As above |
| C_34.10 | COREP C 34.10 | none | As above |
| TestCatalogue | The test cases of the workbook | none | *workbook only*: evidence of the workbook |
| FormulaTest | A worked check of the formulas | none | *workbook only*: evidence of the workbook |
| Basel_vs_CRR | The Basel and EU CRR rules side by side, with their effect and tests | none | *add*: a read-only page of the comparison, read from the certified workbook; it is the same at every run |
| Lists | Hidden lists of the drop-downs | none | *workbook only* |

## 📊 Reports

The five views of the Reports sheet are figures the workbook's VBA computes
from the run (`CORE_Reports`) and writes to named cells
([REPORTS.md](../workbook/REPORTS.md)). The window reads those named blocks
after the run (the adapter's `read_block`) and lays them out as cards and
tables; its figures are the workbook's by construction.

Two parts depend on the history the engine workbook holds when it runs:

- the Overview's comparison with the previous period and its trend;
- the Netting set view's previous periods.

The adapter runs a copy of the certified workbook, so these parts show only
the runs that workbook already holds (none in the template) unless the window
first gives the engine the recorded runs, through the
workbook's own import of the RunHistory and ResultsHistory files
(CSV contract v7). The window does so when its database holds recorded runs.

The Netting set view is chosen by two cells in the workbook. In the window the
choice is a list of the netting sets of the run; its figures are the columns of
the Results row the run wrote (RC, PFE, add-ons, multiplier, alpha, EAD, cap),
shown, not recomputed.

## 🕘 History

The workbook keeps the runs a user records (Record run) in RunHistory and
ResultsHistory; the window keeps every run it makes in its portfolio database.
The window adds:

- a History page listing the runs of the database: reference date, regime,
  engine, state, totals;
- for a selected run, its netting-set detail, from the run's stored document;
- *Record run* marks a run as recorded; only recorded runs feed the
  comparisons of the Reports views;
- export and import of the recorded runs as RunHistory and ResultsHistory
  files of the CSV contract v7, the same files the workbook reads and writes.

## 🔌 Engine adapter

Every *add* above reads what the workbook already writes. The adapter reads
more of it: the Limits, Reconciliation, TradeReconciliation and ReconSummary
tables by their headers, the Reports blocks and the C 34 templates by their
names and layout. These are new tables of the run's result, which version 1
of the engine contract allows (`RunResult.tables`); the workbook, its VBA and
the CSV contract do not change.
