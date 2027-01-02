# Excel/VBA engine of the desktop application

Status: an unfinished preview, not completed and not continued after 1.3.7
([decision record](ARCHITECTURE.md)). This page describes what the code does today.

How the desktop application runs the certified workbook (#696), what it needs, what it
changes and what it does when something fails. The design is in
[`ARCHITECTURE.md`](ARCHITECTURE.md) (section 4); the code is in
[`desktop/ksaccr_engine`](../../desktop/ksaccr_engine/).

## 🧭 What it does

For each run the adapter:

1. copies the engine workbook and the input files into a private run folder;
2. starts **its own** Excel process, invisible, with alerts off, and opens the copy there, then
   runs the workbook's `Auto_Open` macro as Excel does for a user (called as a VBA macro, not through
   `RunAutoMacros`, which also looks for Excel 4.0 macros that a default Trust Center setting blocks): it protects every sheet for the user
   interface only, which is what lets the macros write to them (opening through automation does
   not run it);
3. writes the run settings, and the FX rates, holidays and supervisory factors when the run has
   them, to the Params sheet by the workbook names (`AsOfDate`, `Regime`, `SF_Table` ...), never by
   cell address; a factor goes beside its key in `SF_Table`, and a key the table does not hold
   stops the run with `INPUT-REJECTED` rather than being added (#1003). A rate goes beside its
   currency in `FX_Table`; a currency the table does not hold is added below its last row (code,
   description, rate) within the 200 rows the engine reads, and refused beyond them (#1003). The
   source and price date the user names for the rates stay in the run's record: the workbook's
   own record of a download (`FX_PriceSource`, `FX_PriceDate`, `FX_PriceFingerprint`) is not
   written, so the workbook still calls those rates Manual. It writes them with
   the workbook's events off, so that a new reporting currency does not ask, in a message box
   nobody sees, whether to rebase the FX table (#956). When the run sets the reporting currency
   and brings no FX rates, the workbook's table is then rebased on it with
   `RebaseFxTable_Silent`, as the question would have offered; a refused rebase stops the run
   with `INPUT-REJECTED` and the workbook's reason (#959);
4. loads the CSV files with the workbook's silent entry points (`ImportBankCsv_Silent` for
   Counterparties and the bank files, `ImportCsv_Silent` for NettingSets and Trades), then
   `ValidateStaging_Silent` and `CommitStaging_Silent`;
   then, when the request carries recorded runs (`RunRequest.history`), loads its RunHistory and
   ResultsHistory files with `ImportRunHistory_Silent` and `ImportResultsHistory_Silent`, so
   that the report views compare with them (#1014);
5. calls `RunSACCR_Silent` and reads its result line;
6. reads the output sheets (Results, HedgingSets, Buckets, TradeCalc, Checks) **by column
   header**, and the parameter list of the Params sheet as the run left it, from its header
   `Params_Code` down to the first row without a code: it becomes the table `parameters` of the
   result, the parameter set the run used, with `AsOfDate` as an ISO date (#698); then it writes the evidence with `ExportEvidence_Silent` when an evidence folder
   is set;
   it also reads the sheets of the report pages (#1014): Limits, Reconciliation,
   TradeReconciliation, the bank sheets and Basel_vs_CRR by header, the Reports views,
   ReconSummary and the C 34 templates by their cells (`read_range`, areas listed in
   `workbook_views.py`); a sheet the workbook lacks leaves its part out. Last it calls
   `RecordRun_Silent` between two exports of the histories and returns the rows the record
   wrote as the tables `run_history` and `results_history`, with its result line as
   `summary["record"]`: the window records them only when the user asks;
7. closes the copy without saving, quits Excel, and checks that the process has ended; if it
   has not, or if the close itself blocks longer than the exit wait, ends **that** process
   only.

It never opens or changes the user's own workbook or any other workbook, and the copy is
deleted after the run unless the run folder is kept for diagnosis.

## 🖥️ Requirements

| Item | Needed |
| --- | --- |
| Windows | 10 or 11, 64-bit |
| Excel | the workbook's supported host: Microsoft 365 or Excel 2016 and later, 64-bit ([INSTALLATION.md](../../INSTALLATION.md)) |
| Python | 3.10 or later, in the application's own environment |
| Python package | `pywin32` (`python -m pip install pywin32`), used only by the Excel adapter |
| Engine workbook | the production `.xlsm` built from a release (`tools\Sync-SACCR-VBA.ps1 -Mode Production -FromTemplate`) |
| Privileges | an ordinary user. No administrator rights, no change to the registry, to the Trust Center or to VBA-project access |

## 🔐 Macros and security

The adapter changes no security setting. The workbook's macros run only if Excel allows
them.

| Mode | What it does | When |
| --- | --- | --- |
| `TRUST_CENTER` (default) | Excel follows the Trust Center. The macros run if the engine workbook is in a **trusted location**, or is signed by a trusted publisher, or macros are enabled by the administrator | normal use |
| `SESSION_LOW` | the dedicated Excel instance is set to enable macros without a prompt, for **that one session** only; the Trust Center is not changed and no other Excel is affected | only when the user chooses it in the application's settings |

The trusted location is the folder of the **run copy**. Add the application's data folder
(the `runs` folder under it) to Excel's trusted locations in File > Options > Trust Center >
Trust Center Settings > Trusted Locations, or ask your administrator to. The application
never adds one.

Excel reports disabled macros in different words; one of them is a warning about "Excel 4.0 (XLM)
macros". The adapter treats it as the same case and says so in the message.

Where a policy blocks Office automation or macros, the run stops with
`ENGINE-UNAVAILABLE` and says so. The adapter does not try another route: a managed
endpoint's block is a decision of the organisation.

## 🧯 Failures and what the user sees

| Error | When | What to do |
| --- | --- | --- |
| `ENGINE-UNAVAILABLE` | not Windows; `pywin32` missing; the workbook missing or not `.xlsm`; Excel not installed; the workbook is not a K-SACCR engine workbook; macros disabled | the message names the cause; for macros see above |
| `INPUT-REJECTED` | a file fails the CSV contract; a setting is not a parameter code; the FX table would exceed its 200 rows, or its rebase is refused; more than 100 holidays | correct the input; the detail holds the workbook's own finding |
| `RUN-STOPPED` | the inputs loaded but the run stopped | the detail lists the first findings of the Checks sheet |
| `ENGINE-TIMEOUT` | the run exceeded its time limit | the Excel process is ended; raise the limit or reduce the portfolio |
| `RUN-CANCELLED` | the user cancelled the run (`CancelToken`) | the Excel process is ended and the run folder removed; nothing else to do |
| `ENGINE-FAILED` | any other error, including a workbook whose output sheets lack a column the adapter reads | the detail holds Excel's own message |

After **every** outcome the copy is closed without saving and the Excel process has ended.
The adapter records the process id and the creation time of each Excel it starts in
`<data folder>\excel-processes.json`; at start-up the application ends a recorded process
that is still running, **is still an Excel and started at the recorded time**, so an
application that was killed does not leave Excel behind, and a process id that Windows reused
after a crash or a restart, even by the user's own Excel, is never touched (#956). An entry
without a creation time, written by an earlier version, is forgotten, never ended. Each entry
also names the application process that started the Excel, with its creation time: while that
application still runs, its Excel is in use and is kept, so that a second instance of the
application on the same data folder never ends a run in progress (#959).

## 🧪 Tests

| Kind | What | Where |
| --- | --- | --- |
| **Mocked** (every pull request) | the whole flow against a fake Excel: order of calls, settings before inputs, tables by header, totals split, recorded runs in and the run's records out, every error, timeout, process cleanup, the registry | `tools/test_desktop_engine.py` |
| **Areas** (every pull request) | the cells of the report views, Limits, Reconciliation, COREP and Basel_vs_CRR parts are on the template's names and headers | `tools/test_desktop_views.py` |
| **Drift** (every pull request) | the parameter codes, entry points, kinds, names and headers the adapter uses still exist in the workbook source and template | `tools/test_desktop_engine.py` |
| **Real Excel** (by hand, on Windows) | a run, the same run again, a rejected file, a timeout, a run after the timeout, each followed by a check that no Excel is left | `python -m ksaccr_engine.live_check` |

Mocked tests say nothing about Excel itself. Only a real run does, and its record
(`live-check.json`: the workbook's hash, the Excel version, each step and its time) is kept with
the candidate commit.

To run the real check, from the repository root, with the application's environment:

```text
cd desktop
python -m ksaccr_engine.live_check --workbook C:\path\to\SACCR.xlsm --work-dir C:\path\to\out
```

Or run the unit tests with the workbook named, which includes it:

```text
set KSACCR_ENGINE_WORKBOOK=C:\path\to\SACCR.xlsm
python -m unittest tools.test_desktop_engine
```

Exit code 0: every step passed. 1: a step failed. 2: the engine is unavailable here.
The check uses the synthetic files of `desktop/ksaccr_engine/live_fixtures` (six trades, two netting sets, two counterparties), chosen so that every trade has a row in the template's supervisory-factor table; a test keeps them valid.

## 🚧 Limits

- The workbook has no version entry point. The engine version is the workbook's file name
  and the first 16 characters of its SHA-256; Excel's own version is in every result.
- The FX table keeps its currencies: a rate is written beside its code, and a currency the
  table does not hold is added below its last row (#1003), up to 200 currencies; beyond
  them it is refused.
- Holidays: at most 100, as the workbook's table holds.
- One run at a time. The workbook is a single-user, single-run engine.
- Excel is slow to start and open the workbook; a run costs that time plus the calculation.
- This adapter is the only engine built. The standalone Python engine of the design
  (#450–#459) is not built, and the adapter is no evidence for it.
