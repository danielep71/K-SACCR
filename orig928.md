## Goal

Give the sheet buttons (shapes with a macro) a short "pressed" look when they are clicked, and add an Excel suite that simulates the clicks.

## Scope

- `M_Main.PressFeedback`, the first statement of every button macro (M_Main and M_FormulaTest): the clicked shape, found through `Application.Caller` (also inside a group), moves 1.5 pt (2 px) right and down and changes its fill (lighter if dark, darker if light) for 0.12 s, goes back and is redrawn; only then does the operation start. Nothing in silent mode, nothing for a ribbon, Alt+F8 or `Application.Run` call; an error puts the shape back and never stops the operation. `PressShape` and `ReleaseShape` are public for the tests only.
- The Help button defers its message box with `Application.OnTime` (`ShowSheetHelpNow`), so the button is drawn back in place while the box is open; in silent mode the help goes to the Immediate window.
- New Excel suite `TEST_Buttons`: places and macros of every button (Help at 1256 px, fixed), the command shapes of each sheet, press and release of every button, simulated clicks (macro run by name in this workbook, sheet active, silent mode) of the commands that need no file dialog, Help on every sheet.
- Static gates (Python): every button macro calls `PressFeedback` first, the silent skip and error release, the deferred Help, `ClickButton` never runs `OnAction` directly, the offset constant, the suite's counts.
- Not simulated: Import CSV and Export buttons, which open a file dialog (place, macro and press are still checked).

## Acceptance criteria

- [ ] Every button macro starts with `PressFeedback`; the ribbon and automation calls do not press anything.
- [ ] With the Help box open, the Help button is back in its place.
- [ ] `TEST_Buttons` PASS in the Excel quick check, and `python tools/check.py` passes.
- [ ] The owner clicks each button once by hand and sees the short dip and colour change.

## 🔗 Dependencies and blocking status

- Follows #926 (Help button at a fixed 1256 px, PR #927). No open prerequisite; blocks nothing.

## 📅 Planning dates

- Planned start date: 2026-12-06
- Target completion date: 2026-12-10
- Milestone deadline: 2026-12-13 (v1.3.5 - COREP Templates)

Added on 2026-12-06. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.