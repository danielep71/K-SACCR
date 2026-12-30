# Desktop preview

> [!NOTE]
> **Status: an unfinished preview.** The desktop application is not completed
> and is not continued after 1.3.7. It stays in the repository as it is, with
> no further development or support; the product is the workbook.

A mock-up of a desktop application (#694 to #699), made as design input for
the architecture decision of #694
([`docs/desktop/ARCHITECTURE.md`](../../docs/desktop/ARCHITECTURE.md)). It has no tests of its
screens and is not maintained with the workbook; its start-up check and its
launcher are tested (`tools/test_desktop_preview.py`).

It shows the sections of the design (Dashboard, Counterparties, Trades, Netting
Sets, Calculation, Results, Reports, and the Settings group) on demo data: the
five CRE99 worked examples of `tests/fixtures`, with the figures CRE99 prints
from `tests/expected`. The counterparties are invented. Nothing is calculated, no
workbook is opened and no file is written but the log of start-up errors; the
engine choice, the exports and the editing buttons are placeholders.

## Settings

The Settings group splits the workbook's Params sheet in three, as designed
on 2026-11-30 (#871), and keeps the application's own settings apart:

| Page | What it shows |
| --- | --- |
| Run Settings | The user's choices for a run, the yellow cells of Params: reporting date, reporting currency, default regime, day-count numerator, days of the year (366 to 250, or `ACTUAL`, whose note then reads ACT/ACT ISDA convention, #885) **Bank holidays** and the **Weekend** (#892: a checkbox per day, Saturday and Sunday by default, saved as the workbook's `WeekendMask`, Monday 1 to Sunday 64; it counts for TARGET and WEEKENDS, grey for NO HOLIDAYS and TABLE, and one day stays open), each with the values the workbook allows (the reporting currency from the currency list of the workbook, shown as `EUR - Euro`, #875). Bank holidays (the workbook's Calendar) shows `NO HOLIDAYS`, `TABLE`, `CALENDAR` and `CALENDAR+TABLE`; with the named calendar of the Calendar panel it saves the workbook's code: `NONE`, `TABLE`, `TARGET` or `WEEKENDS`, `TARGET+TABLE` or `WEEKENDS+TABLE` (#877, #884). Below, two panels side by side (one under the other in a narrow window): the **Table of closing days**, which the user edits, and the **Calendar**, read-only: a named calendar, **TARGET** (its closing days from the reporting date for 50 years, by the rule of `tools/business_calendar.py`, a holiday on a weekend in grey) or **WEEKENDS** (the days of the Weekend and no holiday, listed in the same form as TARGET's, and no Copy to table). With Bank holidays `NO HOLIDAYS` or `TABLE` the Calendar panel is grey and says it is not used; with `NO HOLIDAYS` or `CALENDAR` the table says it is ignored (it is kept); with `CALENDAR+TABLE` a day of the table that the calendar closes too is marked, not refused. **Copy to table** adds the calendar's days to the table, after asking, each date once and a day already there keeping its description. In the table, a closing day's date is picked with a calendar (double-click, F2 or typing in the cell; a day picked in the popup, or Enter, confirms it); the days stay sorted, a date already in the table is refused with a message, and a new day takes the first free weekday after the last one (from the reporting date when the table is empty). **Remove all** and **Reset to template** ask first. **Export CSV** writes the table to a file (`date;description`, `;` between fields, UTF-8 with a byte-order mark, so Excel opens it); **Import CSV** reads such a file and asks whether to replace the table or add to it (a day already there keeps its description). A file with a bad line is refused whole, with the line of each problem (#882). |
| Supervisory Parameters | The regulatory parameters of CRE52 and CRR (alpha, floors, MPOR, basis and volatility multipliers, IR correlations, lambda thresholds) and the supervisory-factor table, with their references. Read-only; **Edit** makes the values editable, and a value other than the regulatory one shows a WHAT-IF banner and marks the parameter set WHAT-IF on the Dashboard and Calculation pages, as a run of the workbook would. **Restore regulatory values** undoes it. |
| FX Rates | The FX table, quoted as the market does (units per 1 unit of the reporting currency), its source and price date. The template's table is the euro and the 29 currencies of the ECB reference rates, at the ECB fixings of the reporting date; each row is shown as its **Currency Pair** (`EUR/USD`, the reporting currency over the code, as column F of Params; typing `XYZ` or `EUR/XYZ` gives the code `XYZ`), with its description and its rate in a column named after the source: **Closing** for closing prices, **Fixing** for the ECB reference rates (#887). A rate keeps the 15 significant digits a cell holds. **Download ECB rates** is disabled: the preview makes no network call. |
| Application | Theme, amount units, data folder and engine workbook; where the settings are saved, and **Reset all settings to template**, which asks first. |

The values start as those of the workbook template, from `demo_params.json`,
which `tools/preview_params.py` extracts from `src/workbook/SACCR_Template.xlsx`
(`--check`, part of `tools/check.py`, fails when the file is out of date).

The settings are saved per user, outside the repository: every change on the four
pages is written at once to `preview_settings.json` in the user's application-data
folder (`%APPDATA%\K-SACCR` on Windows; `--settings FILE` names another file) and
comes back at the next start. The file is JSON with `"version": 1` and one entry
per page: `run_settings`, `parameters` and `supervisory_factors` (only the values
that differ from the regulatory set, so a restart with one is WHAT-IF on the
Dashboard and Calculation pages from the start; **Restore regulatory values**
clears them), `fx` (source, price date and the table), `closing_days` (dates as
yyyy-mm-dd, sorted, each once) and `application`. The template's value applies to
anything not saved. An entry that is unknown or invalid, or a file that cannot be
read, is ignored with a note on the settings pages, never a crash; the next change
writes a clean file. The reading, checking and writing are in `preview_support.py`,
without PySide6, and `tools/test_desktop_preview.py` tests them.

A group heading in the navigation (such as SETTINGS) folds and unfolds its
pages with a click; the arrow shows the state. When the page on screen belongs
to a folded group, the page stays and the heading carries a dot. The state lasts
for the session. Each settings page scrolls when the window is small, and the
tables scroll sideways instead of squeezing their columns.

## Setup

Once, from the repository root, with Python 3.10 or later (`C:\path\to\K-SACCR` stands for the folder of
your checkout):

```powershell
cd C:\path\to\K-SACCR
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install PySide6
```

## Start

Double-click `Start-Desktop-Preview.cmd` in this folder in File Explorer, or
run it in a terminal:

```powershell
cd C:\path\to\K-SACCR
.\desktop\preview\Start-Desktop-Preview.cmd
```

The launcher finds the checkout from its own folder, so it works from any
current folder and in a path with spaces. It runs the preview's `--check` with
the checkout's `.venv`, says what to install when something is missing and
waits for a key, and otherwise starts the preview with `pythonw.exe`, without a
console, and closes.

The script also runs directly: `--screenshots FOLDER` saves one PNG per
page, one of the Supervisory Parameters in WHAT-IF, one with the Settings
group folded, one of the date picker, two of the closing days (four added, a
date being changed in the cell, then sorted) and one with Bank holidays
`CALENDAR+TABLE` and a marked day, and exits (`--size WxH` sets the
window size for them; the settings they change go to a fresh
`preview_settings.json` in FOLDER, never the user's); `--check`
imports PySide6 and looks for the demo data, the parameters and the calendar
rule (`tools/business_calendar.py`),
prints what it found and exits with 0 when both are there, 2 when PySide6 cannot be
imported and 3 when the demo data is missing. For 2 it prints the Python in use, the
exception, what was found of PySide6 (not installed, a folder without `__init__.py`, or
installed and failing) and the next step, as the application does (#1012).

## From the workbook

**K-SACCR Desktop**, in **Python app**, the last group of the K-SACCR tab of the
Ribbon (#861, named Desktop preview until #905),
copies the launcher's full path to the clipboard and says to paste it in the
File Explorer address bar or in Run (Windows+R) and press Enter. Excel copies
it as it copies a cell, from a cell of its hidden `Lists` sheet, so pressing
Esc or editing a cell in Excel before pasting empties the clipboard.
The workbook starts no program: managed endpoints block Office macros that
start one. It finds the checkout, the folder that holds
`desktop\preview\ksaccr_desktop_preview.py`, in this order:

1. the folder in the environment variable `KSACCR_HOME`;
2. the folder chosen earlier, stored in the workbook (the hidden name
   `ksDesktopCheckout`, kept when the workbook is saved);
3. the workbook's folder or a folder above it, as for a workbook built inside
   the checkout;
4. a folder you pick when none of these is a checkout, after a message that
   says which one to choose and why; it is then stored.

For a workbook saved elsewhere, set the variable once, for example:

```powershell
cd C:\path\to\K-SACCR
[Environment]::SetEnvironmentVariable("KSACCR_HOME", (Get-Location).Path, "User")
```

and restart Excel so that it reads it.

## Troubleshooting

| The launcher says | What to do |
| --- | --- |
| The checkout has no Python environment | Run the two setup commands above in the checkout it names. |
| PySide6 cannot be used | Follow the next step the lines above it give: install PySide6 when it is missing, remove every Qt package and install it again when it is damaged (`.venv\Scripts\python.exe -m pip uninstall -y PySide6 PySide6_Addons PySide6_Essentials shiboken6`, then `-m pip install PySide6`). |
| The demo data is missing | Restore the checkout's `tests` folder, `desktop\preview\demo_params.json` and `tools\business_calendar.py`, for example `git checkout -- tests desktop tools`. |
| The check ended with another code | Read the lines above it, or run `.venv\Scripts\python.exe desktop\preview\ksaccr_desktop_preview.py --check` in the checkout. |

An error while the preview starts is written to
`%TEMP%\K-SACCR_desktop_preview.log` and shown in a message box when Qt can
show one.
