# ksaccr_app

Application services of the K-SACCR desktop application (#698, [ADR-001](../../docs/desktop/ARCHITECTURE.md)).
No Qt and no SA-CCR arithmetic: the screens call these services, never an engine directly.

| File | Purpose |
| --- | --- |
| `run_service.py` | Starts a run on a worker thread, reports its steps, cancels it, and keeps the record of the run (engine and version, settings, the FX rates and holidays of the request, SHA-256 of every input file, checks, error). The input files are copied once before the run, and the engine reads those copies, so the SHA-256 in the record is that of the bytes calculated (#956) |
| `run_export.py` | Writes a run as a machine-readable JSON file and as a self-contained HTML report (record, parameters the run used, netting sets, totals, checks, netting sets by status, add-on by asset class per regime); reads the JSON back, and `load_run` gives its record and result again, so a saved run shows the same dashboard |
| `dashboard.py` | Reads the dashboard out of an engine result: totals, netting sets, add-ons by asset class per regime, status and check counts, the parameter set the run used, and the drill-down from a netting set or a trade. It calculates nothing: every figure is the engine's, a missing one stays missing |
| `app_settings.py` | The user's settings (Run Settings, Application, and since #950 the closing days, the supervisory parameters off the regulatory set and the FX rates, each optional; a run sends every parameter, the regulatory value where the user changed none): defaults from the workbook template, a file in the user's own folder, every entry checked on load with a note in words for each one that falls back; the checks of the engine workbook and of the input folder |
| `engines.py` | Builds the Excel/VBA engine and the run request from the settings; the Windows parts load by name, so a machine without them gets a reason in words |
| `portfolio.py` | The portfolio the input screens edit (#697): counterparties, netting sets and trades as the CSV contract defines them, kept as the contract's CSV files in the portfolio folder. Every check is the contract's reference implementation (`tools/csv_contract.py` on `docs/csv/contract.json`); a file is imported whole or not at all, a refused record is not stored, and a netting set or counterparty that another record refers to is neither deleted nor renamed |
| `run_cli.py` | Runs the Excel/VBA engine from a terminal and prints the steps as they happen, before the screens exist |

One run at a time: the engine drives one Excel, so a second start raises `RunBusy`.
A cancelled run ends in the state `CANCELLED`, a failed one in `FAILED` with the engine's error code.
Every figure in an export is the engine's own; nothing is recalculated.

Watch a run on a real Excel (from the `desktop` folder, in the application's Python environment):

```powershell
python -m ksaccr_app.run_cli --workbook C:\path\SACCR.xlsm --work-dir C:\path\out --macro-security SESSION_LOW
```

Tests: `tools/test_desktop_app.py` (fake engine and fake Excel, no Qt) and `tools/test_desktop_settings.py` (settings and builders, no Qt).

## The portfolio (#697)

The portfolio folder (Calculation, *Portfolio folder*; by default `portfolio` in the data folder) holds
`counterparties.csv`, `netting-sets.csv` and `trades.csv` in the current version of the CSV contract, the files a
run reads. The input screens save it after each change, all or none: a save whose write fails puts back the files it had already written (#959). Demo mode shows a synthetic portfolio and never saves it.

| Check | Where it comes from | When |
| --- | --- | --- |
| Fields, rules between the fields of a record, keys (case-insensitive) | `csv_contract.check_staged` | each record before it is stored; a record with an error is not stored |
| A trade's netting set is on Netting sets | the contract's portfolio rule `netting-set-known` | each trade before it is stored, and each import |
| The legs of an economic trade | the contract's portfolio rules | *Check the portfolio*, and each import: they hold only once every leg is in |
| A netting set's counterparty is on Counterparties | the engine's warning `NS-COUNTERPARTY-UNKNOWN` | a warning; the record is stored |
| A whole file | `csv_contract.validate_records` | import: every file is accepted, an earlier version's header included, or nothing changes |

Two codes are the application's own: `INPUT-KEY-REFERENCED` (a netting set or counterparty that others refer to
cannot be renamed) and `INPUT-FILE-UNREADABLE` (a file of the folder cannot be read).

**Not entered here.** The screens enter what the contract carries and nothing else: securities financing
transactions, long settlement transactions and the other methods outside K-SACCR cannot be entered (see the
support matrix in `docs/methodology/README.md`). Values the contract accepts but the engine rejects, such as the
margin agreements `MIXED` and `SHARED` or the clearing role `MULTI`, are entered and then reported by the run.
The bank figures (BankNettingSets, BankTrades) are compared with results in the workbook and are not entered here.

Tests: `tools/test_desktop_portfolio.py` (no Qt) and the input-page tests of `tools/test_desktop_shell.py`.
