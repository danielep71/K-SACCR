# Desktop preview

A mock-up of the desktop application planned for v1.7.0 (#694 to #700), kept
as design input for the architecture decision of #694. It has no tests of its
screens and is not maintained with the workbook; its start-up check and its
launcher are tested (`tools/test_desktop_preview.py`).

It shows the planned sections (Dashboard, Counterparties, Trades, Netting
Sets, Calculation, Results, Reports and Settings) on demo data: the five CRE99
worked examples of `tests/fixtures`, with the figures CRE99 prints from
`tests/expected`. The counterparties are invented. Nothing is calculated, no
workbook is opened and no file is written but the log of start-up errors; the
engine choice, the exports and the editing buttons are placeholders.

## Setup

Once, from the repository root, with Python 3.10 or later:

```powershell
cd C:\Dev\RISK\COUNTERPARTY\SACCR\K-SACCR
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install PySide6
```

## Start

Double-click `Start-Desktop-Preview.cmd` in this folder in File Explorer, or
run it in a terminal:

```powershell
cd C:\Dev\RISK\COUNTERPARTY\SACCR\K-SACCR
.\desktop\preview\Start-Desktop-Preview.cmd
```

The launcher finds the checkout from its own folder, so it works from any
current folder and in a path with spaces. It runs the preview's `--check` with
the checkout's `.venv`, says what to install when something is missing and
waits for a key, and otherwise starts the preview with `pythonw.exe`, without a
console, and closes.

The script also runs directly: `--screenshots FOLDER` saves one PNG per
section and exits; `--check` imports PySide6 and looks for the demo data,
prints what it found and exits with 0 when both are there, 2 when PySide6 is
missing and 3 when the demo data is.

## From the workbook

**Desktop preview**, the last group of the K-SACCR tab of the Ribbon (#861),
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
cd C:\Dev\RISK\COUNTERPARTY\SACCR\K-SACCR
[Environment]::SetEnvironmentVariable("KSACCR_HOME", (Get-Location).Path, "User")
```

and restart Excel so that it reads it.

## Troubleshooting

| The launcher says | What to do |
| --- | --- |
| The checkout has no Python environment | Run the two setup commands above in the checkout it names. |
| PySide6 is missing | `.venv\Scripts\python.exe -m pip install PySide6` in the checkout. |
| The demo data is missing | Restore the checkout's `tests` folder, for example `git checkout -- tests`. |
| The check ended with another code | Read the lines above it, or run `.venv\Scripts\python.exe desktop\preview\ksaccr_desktop_preview.py --check` in the checkout. |

An error while the preview starts is written to
`%TEMP%\K-SACCR_desktop_preview.log` and shown in a message box when Qt can
show one.
