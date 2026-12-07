# ksaccr_desktop

The window of the K-SACCR desktop application (#695, [ADR-001](../../docs/desktop/ARCHITECTURE.md)): the
sidebar, the pages, the run and the dashboard, on the services of [`ksaccr_app`](../ksaccr_app/README.md).
Importing the package needs neither Qt nor Excel; only `shell.py` and `states.py` import PySide6.

| File | Purpose |
| --- | --- |
| `tokens.py` | The style tokens: one named set of colours and the font. The header colour and the first font are the workbook's (`docs/workbook/sheet-style.json`); a test keeps them equal and checks that every text and background pair of every theme reaches a contrast of 4.5:1 |
| `stylesheet.py` | The Qt style sheet, built from a token set. No colour is written anywhere else |
| `demo.py` | `DemoEngine`: the same invented result on every run, steps reported, cancel honoured. It needs no workbook; it is not an SA-CCR calculation |
| `states.py` | `StateView`: a page body that is empty, loading, in error or showing its content; a state is always told in words |
| `shell.py` | `MainWindow`: sidebar (Dashboard, Counterparties, Trades, Netting Sets, Calculation, Results, Reports, Settings), a page per section, the status bar, Run and Cancel, and the Dashboard read through `ksaccr_app.dashboard` |
| `__main__.py` | `python -m ksaccr_desktop`: the entry point |

A page that is not built yet says so and names the issue it comes with; it is never shown as working
(ADR-001, section 5). The Settings pages (Run Settings, Supervisory Parameters, FX Rates, Application) are not
lost: they exist in the desktop preview (`desktop/preview`), which this package does not replace, and the Settings
page of this window says so. Moving them here is #871. Without `--demo` no engine is configured yet: choosing the engine workbook is a Settings
page (#871), so Run is disabled and the Dashboard says why.

## Start

Once, with Python 3.10 or later: `python -m pip install PySide6`. Then, from the `desktop` folder:

```powershell
cd C:\Dev\RISK\COUNTERPARTY\SACCR\K-SACCR\desktop
..\.venv\Scripts\python.exe -m ksaccr_desktop --demo
```

`--size 1100x700` sets the window size; `--screenshots FOLDER` runs the demonstration and saves one PNG per page.

## Keyboard

| Key | Action |
| --- | --- |
| Up, Down | Move between sections in the sidebar |
| Ctrl+1 to Ctrl+8 | Go to a section |
| F5 | Start a run |
| Ctrl+B | Hide or show the sidebar (the Menu button does the same) |
| Tab | Move through the controls of the page |

The sidebar is 220 px wide, 160 px below a window width of 900 px.

## Tests

`tools/test_desktop_shell.py`: the tokens, the style sheet and the demonstration engine always run; the window
tests (start and shutdown, a demonstration run, error, cancel, keyboard, sidebar widths) run where PySide6 and the
system libraries Qt loads are present, and are skipped elsewhere, as the preview's are. The windows tests use Qt's
`offscreen` platform, so they open no window.
