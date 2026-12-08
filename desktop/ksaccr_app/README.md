# ksaccr_app

Application services of the K-SACCR desktop application (#698, [ADR-001](../../docs/desktop/ARCHITECTURE.md)).
No Qt and no SA-CCR arithmetic: the screens call these services, never an engine directly.

| File | Purpose |
| --- | --- |
| `run_service.py` | Starts a run on a worker thread, reports its steps, cancels it, and keeps the record of the run (engine and version, settings, SHA-256 of every input file, checks, error) |
| `run_export.py` | Writes a run as a machine-readable JSON file and as a self-contained HTML report; reads the JSON back, and `load_run` gives its record and result again, so a saved run shows the same dashboard |
| `dashboard.py` | Reads the dashboard out of an engine result: totals, netting sets, add-ons by asset class, status and check counts, and the drill-down from a netting set or a trade. It calculates nothing: every figure is the engine's, a missing one stays missing |
| `app_settings.py` | The user's settings (Run Settings, Application): defaults from the workbook template, a file in the user's own folder, every entry checked on load with a note in words for each one that falls back; the checks of the engine workbook and of the input folder |
| `engines.py` | Builds the Excel/VBA engine and the run request from the settings; the Windows parts load by name, so a machine without them gets a reason in words |
| `run_cli.py` | Runs the Excel/VBA engine from a terminal and prints the steps as they happen, before the screens exist |

One run at a time: the engine drives one Excel, so a second start raises `RunBusy`.
A cancelled run ends in the state `CANCELLED`, a failed one in `FAILED` with the engine's error code.
Every figure in an export is the engine's own; nothing is recalculated.

Watch a run on a real Excel (from the `desktop` folder, in the application's Python environment):

```powershell
python -m ksaccr_app.run_cli --workbook C:\path\SACCR.xlsm --work-dir C:\path\out --macro-security SESSION_LOW
```

Tests: `tools/test_desktop_app.py` (fake engine and fake Excel, no Qt) and `tools/test_desktop_settings.py` (settings and builders, no Qt).
