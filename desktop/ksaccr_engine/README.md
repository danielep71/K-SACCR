# Engine package of the desktop application

> [!NOTE]
> **Status: an unfinished preview.** The desktop application is not completed
> and is not continued after 1.3.7. It stays in the repository as it is, with
> no further development or support; the product is the workbook.

The version 1 engine contract of the desktop application and its Excel/VBA adapter (#694, #696).
The design is in [`docs/desktop/ARCHITECTURE.md`](../../docs/desktop/ARCHITECTURE.md); how the
adapter works, what it needs and what it does on failure is in
[`docs/desktop/ENGINE.md`](../../docs/desktop/ENGINE.md).

| File | Role |
| --- | --- |
| `contract.py` | `RunRequest`, `RunResult`, the five error codes, the `Engine` protocol. Nothing else |
| `excel_engine.py` | `ExcelVBAEngine`: the flow of a run, the error mapping, the process registry. Independent of COM |
| `workbook_views.py` | The areas of the engine workbook the report pages show (#1014): the Reports views, Limits, Reconciliation, COREP and Basel_vs_CRR parts, by cell address or header, and how a grid read there becomes rows |
| `excel_com.py` | The real Excel host, through `pywin32` (Windows only, imported when a run starts) |
| `win_process.py` | The Windows process calls (is it Excel, wait, end it), through `ctypes` |
| `live_fixtures/` | The synthetic CSV files of the real-Excel check |
| `live_check.py` | The check run by a person on Windows with Excel; writes the record of the run |

No module imports PySide6, and none calculates SA-CCR. `tools/test_desktop_engine.py` tests the
flow against a fake Excel and ties the adapter to the workbook source; a real Excel run is
`python -m ksaccr_engine.live_check`, from this folder's parent.
