# What the window shows of the workbook

Status: an unfinished preview, not completed and not continued after 1.3.7
([decision record](ARCHITECTURE.md)). This page describes what the code does today.

**Inventory of #1014.** One row per sheet of the workbook template
(`src/workbook/SACCR_Template.xlsx`, release 1.3.6): what the sheet gives a
user, the page of the desktop application that gives the same, and the
decision taken for what the window lacked before #1014.

The window calculates nothing (ADR-001, [ARCHITECTURE.md](ARCHITECTURE.md)).
A page added here shows what the engine workbook wrote during the run, read
back by the Excel adapter ([ENGINE.md](ENGINE.md)) by its column headers or
by its workbook names; it never recomputes a figure.

Decisions:

- *add*: the window gains the page in #1014;
- *later*: worth having, and left out of #1014; it is not built;
- *workbook only*: the sheet serves the workbook itself and has no place in
  the window.

Every row the window lacked was decided on 2026-12-17; the *add* rows
are built in #1014.

## 🗂️ The sheets

| Sheet | What it gives the user | Desktop page | Decision |
| --- | --- | --- | --- |
| Cover | Front page: version, reporting date, last run, links (#1038) | none | *workbook only*: a front page for the reader of the workbook file |
| Home | Start page: the steps of a run and links to the sheets | The navigation list of the window | *workbook only*: the window has its own navigation |
| README | How the workbook works | none | *workbook only*: the window has its user manual |
| Params | Reporting date, currency, regime, conventions, calendar, weekend, FX table, closing days, supervisory parameters | Settings: Run settings, Supervisory parameters, FX rates, Application | Covered. The three limit levels (`LimitEarlyWarning`, `LimitBreach`, `LimitEscalation`, #837): *add*, in Run settings, in percent, refused unless above zero and increasing. The FX source of *Download prices*: *later*, part of #1003 |
| Counterparties | Counterparty input | Counterparties | Covered |
| NettingSets | Netting set input | Netting Sets | Covered |
| Trades | Trade input | Trades | Covered |
| Import_NettingSets | Staging and validation of an imported NettingSets file | Import of a portfolio folder, with the portfolio checks | *workbook only*: the engine stages the files itself during a run |
| Import_Trades | As Import_NettingSets, for trades | As above | *workbook only* |
| Dashboard | Totals, status of the results, netting-set table, charts | Dashboard: totals per regime, netting-set table, add-on by asset class, netting sets by status, checks | Covered without the charts. Charts: *later*: the tables carry the same figures |
| Reports | Five report views of the last run: Overview, Counterparty type, Top 10, Limits, Netting set (#833–#838) | Report views: a tab per view | *add*: filled from the cells the run wrote (see below) |
| Results | One row per netting set: RC, PFE, EAD, add-ons, status | Results: netting sets | Covered |
| Limits | EAD of each counterparty against its internal limit, utilisation, headroom, status (#837) | Limits: thresholds, statuses, the counterparty table | *add*: read by its headers, like Results |
| HedgingSets | Add-on per hedging set | Results: breakdown of the selected netting set | Covered |
| Buckets | Add-on per bucket | Results: breakdown | Covered |
| TradeCalc | The calculation of each trade | Results: breakdown | Covered |
| Checks | Findings of the run | Results: checks; Dashboard: counts | Covered |
| RunHistory | Totals of the recorded runs; export and import (#832) | History | *add*: see [History](#-history) |
| ResultsHistory | Netting-set detail of the recorded runs; export and import (#1011) | History: detail of the selected run | *add*, with RunHistory |
| BankNettingSets | The bank's own figures per netting set, with scale and tolerances | Reconciliation: Bank figures | *add*: read-only. Scale and tolerances: *later* |
| BankTrades | The bank's own figures per trade, with scale and tolerances | As BankNettingSets | *add*, as BankNettingSets |
| Reconciliation | K-SACCR against the bank, per netting set | Reconciliation: Netting sets | *add* |
| TradeReconciliation | K-SACCR against the bank, per trade | Reconciliation: Trade legs | *add* |
| ReconSummary | Sums and counts per measure of the two reconciliations | Reconciliation: Summary | *add*, as the run left it (unfiltered) |
| C_34.02.a(0001), C_34.02.a(0002) | COREP C 34.02 template, part a (#666) | COREP: one tab per template | *add*: read from the area of the template's `Corep_*` name, with a CSV export of each |
| C_34.02.b(0001), C_34.02.b(0002) | COREP C 34.02, part b | COREP | As above |
| C_34.03(0001), C_34.03(0002) | COREP C 34.03 | COREP | As above |
| C_34.06 | COREP C 34.06 | COREP | As above |
| C_34.10 | COREP C 34.10 | COREP | As above |
| Calculator | One trade worked out step by step under both regimes (#848) | none | *workbook only*: an explainer of the formulas, the engine is the desktop run |
| TestCatalogue | The test cases of the workbook | none | *workbook only*: evidence of the workbook |
| FormulaTest | A worked check of the formulas | none | *workbook only*: evidence of the workbook |
| Basel_vs_CRR | The Basel and EU CRR rules side by side, with their effect and tests | Basel vs CRR | *add*: read-only, read from the engine workbook at each run; it is the same at every run |
| Lists | Hidden lists of the drop-downs | none | *workbook only* |

## 📊 Reports

The views of the Reports sheet are figures the workbook's VBA computes from
the run (`CORE_Reports`) and writes to named cells
([REPORTS.md](../workbook/REPORTS.md)). After the run the adapter reads the
areas of those blocks (`read_range`) and the Report views page lays them out
as tables, one tab per view; its figures are the workbook's by construction.
The areas are listed once, in `desktop/ksaccr_engine/workbook_views.py`, and a
test keeps them on the template's cells.

Two parts depend on the recorded runs the engine workbook holds when it runs:

- the Overview's comparison with the previous period and its trend;
- the previous periods of the Top 10 and the netting-set figures.

The adapter runs a copy of the certified workbook, which holds no recorded
run. Before each run the window therefore gives the engine the runs it has
recorded, as RunHistory and ResultsHistory files of the CSV contract v7, and
the adapter loads them with the workbook's own imports.

The Netting set view is chosen by two cells in the workbook. In the window the
choice is a list of the netting sets of the run; its figures are the columns of
the Results row the run wrote (RC, PFE, add-ons, multiplier, alpha, EAD, cap),
shown, not recomputed.

## 🕘 History

The workbook keeps the runs a user records (Record run) in RunHistory and
ResultsHistory. The window keeps the same two tables, as CSV contract v7
documents in the `history` table of the portfolio file (schema version 2,
[PORTFOLIO_DATABASE.md](PORTFOLIO_DATABASE.md)). The History page:

- lists the recorded runs, latest first, with the netting-set detail of the
  selected one;
- *Record the run shown*: after each run the adapter calls the workbook's
  `RecordRun_Silent` and returns the rows it wrote; recording keeps them and
  replaces, after asking, a run of the same reference date and regime, as the
  workbook does. A run the workbook refuses to record (results not current,
  netting sets that do not add up to the totals) says why;
- *Export to a folder* and *Import from a folder* write and read the
  RunHistory and ResultsHistory files, the same the workbook imports and
  exports; an import replaces the recorded runs only when both files keep the
  contract and the netting sets add up to the totals, as the workbook's import
  checks them.

Every other run stays in the database's `runs` table, as before.

## 🔌 Engine adapter

Every *add* above reads what the workbook already writes. The adapter reads
more of it: the Limits, Reconciliation, TradeReconciliation and Basel_vs_CRR
tables by their headers, the Reports, ReconSummary and C 34 areas by their
cells, and the run's own records of the history. These are new tables of the
run's result, which version 1 of the engine contract allows
(`RunResult.tables`); the request gains the optional recorded runs
(`RunRequest.history`). The workbook, its VBA and the CSV contract do not
change. A part a workbook does not supply is said on its page, not shown
empty.
