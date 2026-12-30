# ksaccr_app

> [!NOTE]
> **Status: an unfinished preview.** The desktop application is not completed
> and is not continued after 1.3.7. It stays in the repository as it is, with
> no further development or support; the product is the workbook.

Application services of the K-SACCR desktop application (#698, [ADR-001](../../docs/desktop/ARCHITECTURE.md)).
No Qt and no SA-CCR arithmetic: the screens call these services, never an engine directly.

| File | Purpose |
| --- | --- |
| `run_service.py` | Starts a run on a worker thread, reports its steps, cancels it, and keeps the record of the run (engine and version, settings, the FX rates and holidays of the request, SHA-256 of every input file, checks, error). The input files are copied once before the run, and the engine reads those copies, so the SHA-256 in the record is that of the bytes calculated (#956) |
| `run_export.py` | Writes a run as a machine-readable JSON file and as a self-contained HTML report (record, parameters the run used, netting sets, totals, checks, netting sets by status, add-on by asset class per regime); reads the JSON back, and `load_run` gives its record and result again, so a saved run shows the same dashboard |
| `dashboard.py` | Reads the dashboard out of an engine result: totals, netting sets, add-ons by asset class per regime, status and check counts, the parameter set the run used, and the drill-down from a netting set or a trade. It calculates nothing: every figure is the engine's, a missing one stays missing |
| `app_settings.py` | The user's settings (Run Settings with the three limit levels since #1014, Application, and since #950 the closing days, the supervisory parameters off the regulatory set and the FX rates, each optional; a run sends every parameter, the regulatory value where the user changed none): defaults from the workbook template, a file in the user's own folder, every entry checked on load with a note in words for each one that falls back; the checks of the engine workbook and of the input folder |
| `settings_clipboard.py` | Copy and paste of the Settings tables with Excel (#1003): each table as tab-separated text with its header, as Excel copies a range, and a pasted block, with or without the header, taken only when every value passes the same check as a typed one; otherwise nothing changes and the message names the row and the value |
| `views_display.py` | How the workbook pages show a part of the engine workbook (#1014): dates, percents and amounts in the chosen units, the rows of a part and the netting-set view; it formats, it never calculates |
| `history.py` | The recorded runs (#1014): RunHistory and ResultsHistory as CSV contract v7 rows, checked by the contract's reference implementation; recording a run replaces those of its reference date and regime, as the workbook's Record run does; export and import of the two files |
| `engines.py` | Builds the Excel/VBA engine and the run request from the settings; the Windows parts load by name, so a machine without them gets a reason in words |
| `portfolio.py` | The portfolio the input screens edit (#697): counterparties, netting sets and trades as the CSV contract defines them, kept in the portfolio file (#865), imported from and exported to the contract's CSV files. Every check is the contract's reference implementation (`tools/csv_contract.py` on `docs/csv/contract.json`); a file is imported whole or not at all, a refused record is not stored, and a netting set or counterparty that another record refers to is neither deleted nor renamed |
| `portfolio_store.py` | The portfolio file (#865): one SQLite file per portfolio, its tables generated from the CSV contract with the foreign keys the contract marks `enforced` and `CHECK` constraints, saved incrementally in one transaction per change, the runs kept with their inputs and parameters, the recorded runs of the History page (schema version 2, #1014), the schema version and the migration of an earlier file after a copy of it, and the back-up. See [`PORTFOLIO_DATABASE.md`](../../docs/desktop/PORTFOLIO_DATABASE.md) |
| `qt_import.py` | Why PySide6 cannot be imported (#1012): missing, a folder without `__init__.py` (a damaged install) or another error, with the Python in use, the exception and the next step; the application's start and the preview's `--check` print it |
| `run_cli.py` | Runs the Excel/VBA engine from a terminal and prints the steps as they happen, before the screens exist |

One run at a time: the engine drives one Excel, so a second start raises `RunBusy`.
A cancelled run ends in the state `CANCELLED`, a failed one in `FAILED` with the engine's error code.
Every figure in an export is the engine's own; nothing is recalculated.

Watch a run on a real Excel (from the `desktop` folder, in the application's Python environment):

```powershell
python -m ksaccr_app.run_cli --workbook C:\path\SACCR.xlsm --work-dir C:\path\out --macro-security SESSION_LOW
```

Tests: `tools/test_desktop_app.py` (fake engine and fake Excel, no Qt) `tools/test_desktop_settings.py` (settings and builders, no Qt) and `tools/test_qt_import.py` (the PySide6 import report, no Qt).

## The portfolio (#697)

The portfolio file (Calculation, *Portfolio file*; by default `portfolio.sqlite` in the data folder, #865) holds
the counterparties, netting sets and trades, and the bank's own figures when imported, as the current version of the
CSV contract defines them. The input screens save it after each change, in one transaction: a change the database
refuses is undone and told on the page. A run writes the portfolio as the contract's CSV files to `run-inputs` in
the data folder, the files the engine reads, and the run is then kept in the same file. A portfolio folder of an
earlier version is read into a new file once. Demo mode shows a synthetic portfolio and never saves it.

| Check | Where it comes from | When |
| --- | --- | --- |
| Fields, rules between the fields of a record, keys (case-insensitive) | `csv_contract.check_staged` | each record before it is stored; a record with an error is not stored |
| A trade's netting set is on Netting sets | the contract's portfolio rule `netting-set-known` | each trade before it is stored, and each import |
| The legs of an economic trade | the contract's portfolio rules | *Check the portfolio*, and each import: they hold only once every leg is in |
| A netting set's counterparty is on Counterparties | the contract's reference, marked `"database": "enforced"` | each netting set before it is stored, and each import: an error, add the counterparty first or leave the ID blank; the database refuses it too (#865) |
| A whole file | `csv_contract.validate_records` | import: every file is accepted, an earlier version's header included, or nothing changes |

Two codes are the application's own: `INPUT-KEY-REFERENCED` (a netting set or counterparty that others refer to
cannot be renamed) and `INPUT-FILE-UNREADABLE` (a file of the folder cannot be read).

**Not entered here.** The screens enter what the contract carries and nothing else: securities financing
transactions, long settlement transactions and the other methods outside K-SACCR cannot be entered (see the
support matrix in `docs/methodology/README.md`). Values the contract accepts but the engine rejects, such as the
margin agreements `MIXED` and `SHARED` or the clearing role `MULTI`, are entered and then reported by the run.
The bank figures (BankNettingSets, BankTrades) are compared with results in the workbook and are not entered here:
an import keeps them in the portfolio file and a run sends them, without linking them to the portfolio.

Tests: `tools/test_desktop_portfolio.py` and `tools/test_portfolio_store.py` (no Qt), and the input-page tests of
`tools/test_desktop_shell.py`.
