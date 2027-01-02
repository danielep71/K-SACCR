# Desktop application architecture

**Decision record ADR-001 for the K-SACCR desktop application (#694).**
Status: accepted on 2026-12-07 (#694, #943); kept as a design record.
The application is an unfinished preview: it is not completed and is not
continued after 1.3.7, so what this record calls v2.0.0 and v2.1.0 is not
released in this repository.

Revised on 2026-12-08: in the run sequence the settings are written before the input files are loaded, as the adapter does, because the staging checks read them (Codex review of #943).

This record fixes the platform, the layers and the engine contract of the
desktop application before any of it is built. It is design only: nothing
here claims an implemented screen, engine adapter or regulatory parity. The
desktop preview in [`desktop/preview`](../../desktop/preview/README.md) is
design input for this record, not its implementation.

## 🧭 Context

K-SACCR calculates SA-CCR in an Excel/VBA workbook. Users today work on the
workbook's sheets. v2.0.0 gives them a Windows desktop application in which
they keep portfolios, start a run and read the results without seeing a
worksheet, while the calculation stays in the certified workbook. v2.1.0 adds
a standalone Python engine (#450–#459) that must be able to replace the
workbook behind the same screens (#700).

Two forces shape the design:

- the application must be useful now, on the engine that is certified now;
- the screens must not change when the engine changes, and the Python
  engine's evidence must stay independent of the desktop application.

## ✅ Decision

### 1. Platform

| Item | Choice |
| --- | --- |
| Language | Python 3.10 or later (the repository's minimum, checked in CI) |
| User interface | PySide6, Qt Widgets (not QML), as in the preview |
| Host | Windows 10 and 11, 64-bit; for the Excel/VBA engine, the workbook's supported host: Microsoft 365 or Excel 2016 and later, Windows, 64-bit ([INSTALLATION.md](../../INSTALLATION.md)) |
| Excel automation | `pywin32` (`win32com.client`), in the Excel/VBA adapter only |
| Storage | SQLite with enforced foreign keys (#865) |
| Packaging | a Windows executable built as a folder, not a single file (#699) |

**Licensing.** PySide6 and Qt are used under the LGPL v3. The application
links them dynamically and ships them unmodified. The package therefore keeps
Qt as separate libraries a user can replace, and includes the LGPL text and
the Qt notices. A single-file executable would make that replacement harder,
so #699 builds a folder. `pywin32` is under the PSF licence. #699 records the
complete dependency inventory with versions and licences.

### 2. Layers

```text
 Qt views (screens)            show and edit; no SA-CCR arithmetic
        │
 Application services          portfolio, settings, run, results, export
        │                 │
 Engine contract (v1)     Storage (SQLite, #865)
        │
 ┌──────┴───────────────┐
 ExcelVBAEngine          PythonEngine
 (v2.0.0, #696)          (v2.1.0, #700)
```

- **Views** only show data and collect input. They call application services
  and never an engine or the database directly.
- **Application services** turn a stored portfolio and its settings into a
  run request, call the selected engine, store the result and hand it to the
  views. Input checks that need no regulatory logic (required fields, types,
  referential links between counterparties, netting sets and trades) live
  here, so that the screens can flag them while the user types.
- **The engine contract** is the only way to calculate. Both adapters
  implement it, and nothing outside an adapter knows which engine runs.
- **No calculation in the application.** Every SA-CCR quantity shown comes
  from an engine result. A view may sum, sort or filter engine results (a
  total of a column, a top ten), but it never derives a regulatory quantity
  itself.

### 3. Engine contract, version 1

The contract follows the CSV contract of the workbook
([`docs/csv/CSV_CONTRACT.md`](../csv/CSV_CONTRACT.md), version 7), so that
both engines read the same input files and the Excel adapter needs no new
format.

**Run request**

| Part | Content |
| --- | --- |
| `contract_version` | `1` |
| `inputs` | the input files of the CSV contract: NettingSets (v3), Trades (v1), Counterparties (v2), and optionally BankNettingSets and BankTrades (v1), written by the application from its database |
| `settings` | the run settings by parameter code, as the workbook's Params sheet names them: reference date, reporting currency, regime, year convention, calendar, weekend mask, and the holiday table |
| `fx_rates` | the FX table used for the run, by currency; a currency the engine's table lacks is added with its description (#1003) |
| `fx_source`, `fx_price_date` | where the user's rates come from, kept with the run; they change no rate (#1003) |
| `parameter_overrides` | supervisory parameters that differ from the regulatory defaults, by parameter code; empty in a standard run |
| `factors` | rows of the supervisory-factor table by key (factor, correlation, option volatility), added within version 1 (#1003); absent, the engine keeps its own table, and a key it does not hold is refused |
| `run_id` | an identifier chosen by the application, echoed in the result |

**Run result**

| Part | Content |
| --- | --- |
| `contract_version`, `run_id` | as in the request |
| `engine` | engine name (`excel-vba` or `python`), engine version (workbook release and commit, or package version) |
| `status` | `OK`, `STOPPED` (inputs could not be loaded) or `FAILED` (the engine broke) |
| `summary` | the fields of the workbook's result line: errors, warnings, trades read and used, incomplete netting sets, total EAD per regime, inputs fingerprint, run class, conventions and FX source |
| `tables` | netting sets (RC, PFE, multiplier, EAD per regime and status), hedging sets, buckets, trades (adjusted notional, supervisory delta, maturity factor, add-on), checks (code, severity, location, message) and the parameter set the run used (code, description, value, reference; #698), each with named columns |
| `evidence` | the path of the evidence file of the run, when the engine writes one |
| `timing` | start, end and duration |

Tables are keyed by the identifiers of the input files (`netting_set_id`,
`trade_id`, `counterparty_id`), so a result line always traces back to an
input line. The exact column lists are fixed with the first adapter (#696)
and versioned with the contract.

**Errors.** An engine raises one of six errors, each with a stable code and a
message for the user:

| Error | Meaning |
| --- | --- |
| `ENGINE-UNAVAILABLE` | the engine cannot start (no Excel, macros blocked by policy, workbook missing) |
| `ENGINE-TIMEOUT` | the run exceeded its time limit and was stopped |
| `INPUT-REJECTED` | an input file fails the CSV contract |
| `RUN-STOPPED` | the engine read the inputs but stopped; the checks say why |
| `ENGINE-FAILED` | any other failure, with the engine's own message |
| `RUN-CANCELLED` | the user cancelled the run; added within version 1 by #698 |

The same request on the same engine version gives the same result, apart
from `timing` and `run_id`.

**Contract example.** The service the application programs against, as a
sketch:

```python
class Engine(Protocol):
    name: str

    def version(self) -> EngineVersion: ...
    def check_available(self) -> Availability: ...
    def run(self, request: RunRequest, *, timeout_s: float, cancel: CancelToken | None = None,
            progress: ProgressCallback | None = None) -> RunResult: ...
```

**Versioning.** A new optional field is a minor change and keeps
`contract_version` 1. A removed or renamed field, or a changed meaning, makes
version 2. An engine states the versions it accepts. The application refuses
a result of a version it does not know.

### 4. The Excel/VBA engine (#696)

The adapter drives the certified workbook through its silent entry points,
which already exist and are tested:

1. copy the engine workbook to a private run folder, so that the user's own
   workbook is never opened or changed;
2. start a dedicated Excel instance (`DispatchEx`), invisible, with alerts
   off, separate from any Excel the user has open;
3. write the settings and overrides into Params by parameter code, through
   the workbook names that locate the Params table, never by cell address;
   they come first because the staging checks read them (the reporting
   date, the reporting currency and the FX table);
4. load the input files with `ImportCsv_Silent` and `ImportBankCsv_Silent`,
   then `ValidateStaging_Silent` and `CommitStaging_Silent`;
5. run `RunSACCR_Silent` and parse its result line;
6. write the evidence with `ExportEvidence_Silent` and read the output sheets
   (Results, HedgingSets, Buckets, TradeCalc, Checks) by their header names;
7. close the copy without saving, quit Excel, release every COM reference and
   check that the instance's process has ended; if it has not ended within
   the time limit, stop that process only, identified by the process
   identifier recorded at start.

A failure at any step ends the run with the matching error and still runs
step 7. At start-up the application removes run folders and Excel processes
left by a previous session that ended abnormally. It removes only those it
recorded itself.

**Macros and governance.** The workbook's macros stay within the repository's
macro rules: they start no program. Starting Excel is done by the desktop
application, not by a macro. This use of a hidden Excel instance is a
decision of 2026-12-07, recorded in [`SECURITY.md`](../../SECURITY.md) (#696) and described in
[`ENGINE.md`](ENGINE.md). Where a policy blocks automation or macros, the adapter reports
`ENGINE-UNAVAILABLE` with the reason and does not try to work around it.

### 5. What stays Excel-dependent in v2.0.0

| Function | v2.0.0 | Later |
| --- | --- | --- |
| SA-CCR calculation | Excel-dependent | Python engine in v2.1.0 |
| COREP C 34 sheets and the formatted report | Excel-dependent (the workbook writes them) | unchanged |
| Portfolio input and storage | independent | — |
| Settings and FX table | independent; applied to the workbook at each run | — |
| Results, dashboard and checks shown | independent, read from the engine result | — |
| ECB FX download | Excel-dependent (`DownloadClosingPrices_Silent`) | an independent download may follow |

Each screen says whether it depends on Excel, runs independently or is
planned. A planned screen is shown as planned, never as working.

### 6. Local data

- Application settings in the user's folder (`%APPDATA%\K-SACCR`), as the
  preview does (#871); each portfolio, with the runs made on it, in one
  SQLite file the user chooses, `portfolio.sqlite` in the data folder by
  default (#865, [`PORTFOLIO_DATABASE.md`](PORTFOLIO_DATABASE.md)).
- Run folders, holding the input files, the workbook copy and the evidence,
  live under the data folder and are deleted after a run unless the user
  keeps the evidence.
- No credentials are stored anywhere. Logs hold run identifiers, codes and
  timings, never portfolio values.
- The application ships synthetic demonstration data only. No real bank,
  mapping or seed data is ever included.

### 7. Minimum feature set of v2.0.0

- Dashboard of the last run (#698).
- Portfolio: counterparties, netting sets and trades, entered and imported
  from the CSV files of the contract (#697), stored in SQLite (#865).
- Settings: run settings, supervisory parameters, FX rates and application
  settings, as split in the preview (#871).
- Run: start a run, follow its progress, cancel it, and read its checks.
- Results: netting sets, hedging sets and trades, traced to the inputs, with
  export of the evidence (#698).
- A Windows package with install, upgrade and uninstall (#699).

**Accessibility.** Every action can be reached from the keyboard, the tab
order follows the screen, text and its background keep a contrast of at
least 4.5:1 in both themes, Light and Dark (#944), a status is never shown by
colour alone, and the layout follows the Windows text size.

**Not in v2.0.0:** an SA-CCR calculation in Python, batch runs of many
portfolios, several users on one database, a web or hosted version, and
connections to live market data.

### 8. Engine rollout and rollback

- The Settings screen has an engine selector. In v2.0.0 it offers the Excel/VBA
  engine only. The Python engine appears in v2.1.0, after its reconciliation
  with the workbook is accepted (#457).
- Every run result, screen of results and export names the engine and its
  version.
- Rollback is a switch of the selector back to the Excel/VBA engine. Stored
  portfolios do not depend on the engine.
- An engine never falls back to the other one by itself: a failed run fails
  and says why.

### 9. Coexistence with the Python engine track

- The Python engine of v2.1.0 implements this contract as one more adapter
  (#700). Its own package, API and command-line interface (#451, #455) remain
  its own; the adapter is a thin layer on top.
- #450 may extend the contract with optional fields within version 1. A change
  that breaks version 1 is decided there and versioned here.
- The desktop application adds no evidence to the Python engine's validation.
  Agreement of the two engines on the desktop screens (#700) is a parity
  check, not independent regulatory validation, which stays with #456 and
  #457.

## ⚖️ Consequences

- The application is usable on the certified engine from the first release,
  and the Python engine slots in without changing the screens.
- A run on the Excel/VBA engine takes the time of opening the workbook plus
  the run, and needs Excel on the user's machine. Some organisations block
  automation of Office. The adapter states that clearly instead of failing
  silently.
- The workbook's silent entry points and Params names become a public
  interface of the desktop application. A change to them is a breaking change
  for the adapter and is tested by it.

## 🔗 Related

#220 (engine separation), #450 (Python engine contracts), #695 (shell and
style), #696 (Excel/VBA adapter), #697 (input screens), #698 (run and results),
#699 (package), #700 (Python adapter and parity), #865 (SQLite).
