# ksaccr_desktop

> [!NOTE]
> **Status: an unfinished preview.** The desktop application is not completed
> and is not continued after 1.3.7. It stays in the repository as it is, with
> no further development or support; the product is the workbook.

The window of the K-SACCR desktop application (#695, [ADR-001](../../docs/desktop/ARCHITECTURE.md)): the
sidebar, the pages, the run and the dashboard, on the services of [`ksaccr_app`](../ksaccr_app/README.md).
Importing the package needs neither Qt nor Excel: `tokens.py`, `stylesheet.py` and `demo.py` are plain Python; only the window and its pages (`shell.py`, `states.py`, `theme.py`, `widgets.py` and the `*_pages.py`) import PySide6.

| File | Purpose |
| --- | --- |
| `tokens.py` | The style tokens: two named sets of colours, `LIGHT` and `DARK` (#944), and the font. The Light header colour and the first font are the workbook's (`docs/workbook/sheet-style.json`); a test keeps them equal and checks that every text and background pair of every theme reaches a contrast of 4.5:1 |
| `stylesheet.py` | The Qt style sheet, built from a token set. No colour is written anywhere else; a test looks for one in every other file of the package |
| `theme.py` | `apply_theme`: the style sheet and the palette of a token set, applied to the whole application at once |
| `demo.py` | `DemoEngine`: the same invented result on every run, steps reported, cancel honoured. It needs no workbook; it is not an SA-CCR calculation |
| `states.py` | `StateView`: a page body that is empty, loading, in error or showing its content; a state is always told in words |
| `shell.py` | `MainWindow`: sidebar (Dashboard, Counterparties, Trades, Netting Sets, Calculation, Results, Report views, History, Limits, Reconciliation, COREP, Basel vs CRR, Reports, Settings; #1014), a page per section, the status bar, Run and Cancel, and the Dashboard read through `ksaccr_app.dashboard` (totals, netting sets, add-on by asset class per regime, netting sets by status, checks and provenance) |
| `widgets.py` | Labels, cards, amounts in the chosen units, and read-only tables of the engine's rows, shared by the pages |
| `input_pages.py` | The Counterparties, Netting Sets and Trades pages: a filtered, sortable list and New, Edit, Delete through a form the contract describes (fields, order, allowed values, required ones marked); a refused record stays in its form with each finding's code and message; Import, Export and *Check the portfolio* |
| `results_pages.py` | The Results page (netting sets, the hedging sets, buckets and trades of the one selected, the checks, the record of the run with the parameters it used) and the Reports page (save the run as JSON or HTML, open a saved run) |
| `workbook_pages.py` | The pages of what the engine workbook wrote (#1014): Report views (a tab per view, and the Netting set view chosen from a list), Limits, Reconciliation, COREP (a CSV export per template) and Basel vs CRR. A part the workbook did not supply is said, not shown empty |
| `history_page.py` | The History page (#1014): the recorded runs, latest first, the netting-set detail of the selected one, and Record the run shown, Export to a folder, Import from a folder |
| `settings_pages.py` | The Settings page: Run Settings with its table of closing days, Supervisory Parameters, FX Rates and Application. It edits a `ksaccr_app.app_settings.Settings` in place and calls the window's save after every change |
| `__main__.py` | `python -m ksaccr_desktop`: the entry point |

Every section of the sidebar has its page. Results and Reports (#698) show the last run, or a run opened from its JSON file, as the
engine supplied it: a figure is never recalculated, and an opened run says it was opened from a file. The Settings page (#950) holds **Run Settings** with its table of closing days, **Supervisory Parameters**
(read-only until Edit; a parameter or a supervisory-factor value off the regulatory set makes the run WHAT-IF,
except the convention IRBucketOffset; every run sends the parameters and the factor table shown, #1003), **FX Rates**
(Add currency for a code beyond the template's, up to the 200 the engine reads; the source and price date of the rates
go with the run's record, #1003) and **Application**. Each of their tables has Copy and Paste, and Ctrl+C and Ctrl+V,
to and from Excel: tab-separated rows, a header optional, every pasted value checked as a typed one, and a paste with a
refused value changes nothing (#1003). A table never edited, the closing days or the FX rates, leaves the engine workbook's own in place
at a run. `desktop/preview` is the design mock-up, a separate program.
The settings are saved at every change in the user's own file, outside the repository (`%APPDATA%\K-SACCR\settings.json`
on Windows; `--settings FILE` chooses another). Without `--demo`, Run uses the engine workbook of Settings,
Application, and the portfolio the input pages edit (#697), kept in the portfolio file of the Calculation page
(a SQLite file, `portfolio.sqlite` in the data folder by default, with its **Back up** button; #865,
[`PORTFOLIO_DATABASE.md`](../../docs/desktop/PORTFOLIO_DATABASE.md));
when either is missing the page says why in words.

## Setup

Once, from the repository root, with Python 3.10 or later: a Python environment `.venv` in the checkout,
with PySide6 in it. It is the same environment as the [desktop preview](../preview/README.md#setup); a
checkout that already has it skips this step. `C:\path\to\K-SACCR` stands for
the folder of your checkout.

```powershell
cd C:\path\to\K-SACCR
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install PySide6
```

`Test-Path .\.venv\Scripts\python.exe` says `True` once the environment exists. Git ignores `.venv`.

## Start

**The simple way** (#1012): double-click `desktop\Start-Desktop.cmd` in File Explorer. It finds the checkout
from its own folder, checks the checkout's `.venv` and PySide6 with `--check`, says what to install when something
is missing, and otherwise opens the application without a console. `Start-Desktop.cmd --demo` starts the
demonstration engine; a shortcut to the file, on the desktop or the taskbar, does the same. An error after the
start is not shown without a console: start from a terminal, as below, to see it.

From a terminal:

From the `desktop` folder (`cd` first: a path typed alone is not a command in PowerShell):

```powershell
cd C:\path\to\K-SACCR\desktop
..\.venv\Scripts\python.exe -m ksaccr_desktop --demo
```

`..\.venv` is the environment of the setup above, one folder up from `desktop`. "The term
'..\.venv\Scripts\python.exe' is not recognized" means the current folder is not `desktop`, or the
environment does not exist yet.

`--check` only checks that PySide6 can be imported (0, or 2 with the report below); `--size 1100x700` sets the window size; `--screenshots FOLDER` runs the demonstration and saves one PNG per page.

### When PySide6 cannot be imported (#1012)

The start says why, in four lines: the Python in use and its version, the exception as Python raised it,
what was found of PySide6, and the next step. It then exits with code 2. The three cases:

| What it says of PySide6 | Cause | Next step it gives |
| --- | --- | --- |
| "was not found by this Python" | PySide6 is not installed for the Python that ran, often another one than the `.venv`'s | `<python> -m pip install PySide6`, with the Python named in the message |
| "is a folder without `__init__.py`" | A damaged install: an upgrade that did not finish left the `PySide6` folder without its `__init__.py`, Python takes it for a namespace package and `QtCore` cannot load | Remove every Qt package of that Python, then install again (below) |
| "was found: `<file>`" | PySide6 is there and an import still raises, for example `DLL load failed while importing QtCore` | The same removal and reinstall |

```powershell
..\.venv\Scripts\python.exe -m pip uninstall -y PySide6 PySide6_Addons PySide6_Essentials shiboken6
..\.venv\Scripts\python.exe -m pip install PySide6
```

The message prints the full path of the Python it used in the commands, so they can be pasted as they are; a path with a space is written for PowerShell with a leading `&`, which cmd.exe does not take, and the message says so. The same
text is shown by the preview's `--check` ([preview](../preview/README.md)). The code is `ksaccr_app/qt_import.py`,
which needs no Qt, and `tools/test_qt_import.py` tests it without PySide6.

### Screenshots on a high-DPI screen

`--scale 1.5` (or `150%`; 1 to 4) runs the window as on a screen scaled that much, in place of the scale the
display is set to in Windows (Settings, Display): the same command gives the same pictures on a screen at 100 %
or at 150 %. Without `--scale` the window keeps the display's own scale. Each file is named after the scale the
window actually had, so a run without `--scale` on a screen at 150 % also writes `@1.5x` files. To record how
the application looks on a Windows candidate (#695), from the `desktop` folder:

```powershell
..\.venv\Scripts\python.exe -m ksaccr_desktop --demo --size 1100x700 --scale 1 --screenshots shots
..\.venv\Scripts\python.exe -m ksaccr_desktop --demo --size 1100x700 --scale 1.5 --screenshots shots
..\.venv\Scripts\python.exe -m ksaccr_desktop --demo --size 1100x700 --scale 2 --screenshots shots
```

Each run writes the fourteen pages: `01-dashboard.png` … `14-settings.png` at scale 1,
`01-dashboard@1.5x.png` … at 1.5. The pictures are of the demonstration engine, with invented figures, and need
no workbook or Excel.

## Keyboard

| Key | Action |
| --- | --- |
| Up, Down | Move between sections in the sidebar |
| Ctrl+1 to Ctrl+9 | Go to one of the first nine sections |
| F5 | Start a run |
| Ctrl+B | Hide or show the sidebar (the Menu button does the same) |
| Tab | Move through the controls of the page |

The sidebar is 220 px wide, 160 px below a window width of 900 px.

## Themes

Settings, Application, **Theme** offers **Light**, the default, and **Dark** (#944). The choice applies at once,
to every page and dialog, without a restart, and is saved for the next start; a saved value that is neither (an
old `Follow Windows`, say) opens in Light, with a note on the Application page.

- **Light** is the style of the workbook: the navy header bars and buttons, on a light grey window.
- **Dark** is a black window with light text. Cards, tables and input fields are a very dark grey, with edges that
  reach a contrast of 3:1 on black; the navy becomes a light blue, with dark text on the header bars, table headers
  and main buttons. Warnings, errors and the OK labels keep their own dark colours, and the sidebar and the date
  calendar follow the theme. Dark uses Qt's Fusion style, which follows the theme's palette on every platform;
  Light keeps the platform's own style.

`--theme Dark` starts in Dark, as if chosen on the Application page.

## Tests

`tools/test_desktop_shell.py`: the tokens, the style sheet and the demonstration engine always run; the window
tests (start and shutdown, a demonstration run, error, cancel, keyboard, sidebar widths) run where PySide6 and the
system libraries Qt loads are present, and are skipped elsewhere, as the preview's are. The windows tests use Qt's
`offscreen` platform, so they open no window.
