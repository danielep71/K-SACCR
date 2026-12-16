# Reports

The **Reports** sheet (#833) holds the reports of the last run on one sheet,
one view at a time: **Overview**, **Counterparty type**, **Top 10**,
**Limits** and **Netting set**. It follows the Dashboard (#675), which stays
as it is, and is an output sheet: nothing on it is typed, except the
selectors a view gives itself (the netting set of #838).

This page is the contract of the sheet's layout and navigation, and of the
views filled so far. Each view's figures come with its own issue: Overview
#834 ([below](#-overview)), Counterparty type #835, Top 10 #836, Limits #837,
Netting set #838; until then the view shows a placeholder. [`REPORT.md`](REPORT.md) is a different thing: the formatted run
report of Export report (#259).

## 🧭 Layout

- **Columns A and B** hold the navigation bar of every sheet (#615, #777).
- **Column C**, two wide, holds the **bar** of row 4 and is never hidden.
- **Rows 1 to 4** are frozen, 120.75 points as on the other sheets without a
  table header: the title band (K-SACCR, Reports), a description, and the
  bar.
- **Five blocks** of columns follow from D, side by side, one per view, in
  the order of the bar. Each block is the workbook name `Reports_<View>`
  over its 16:9 landscape area, rows 5 to 34: `Reports_Overview`,
  `Reports_CounterpartyType`, `Reports_Top10`, `Reports_Limits`,
  `Reports_NettingSet`. Every block starts with twelve columns 11 wide;
  a view's issue may change its widths, in `REPORT_WIDTHS_<VIEW>` of
  `CORE_Config` and in the template together.
- **Row 6** of a block is the view's title, bold 20 navy; **row 7** a line
  under it, which a filled view makes the reference date, the unit and the
  source (`31 October 2026 · EUR millions`).

## 🗂️ The bar

The bar is a group of five flat tabs, `rptBar`, side by side, one per view:
`rptBar_Overview`, `rptBar_CounterpartyType`, `rptBar_Top10`,
`rptBar_Limits`, `rptBar_NettingSet`. The active view's tab is teal
(`2A9D8F`) with white text; the others light grey (`DDE2E8`) with navy text
(`1F3864`), after the owner's references of 2026-12-14. Each tab runs its
macro, `ShowReport<View>`, which shows the press (#928) and then the view.
Every command that changes the view is a tab of this bar.

## 🔀 Navigation

`M_Main.ApplyReportView` is the one routine that changes the view. For the
view asked:

1. When the sheet already shows it (`M_Main.ReportViewShown`: its block
   visible, the others hidden, its tab alone highlighted), nothing changes:
   a repeated click leaves the sheet, the scroll and the selection as they
   are.
2. Its block's columns are shown with the widths of
   `M_Main.ReportViewWidths`, then the other blocks' columns hidden.
   Columns A to C are never hidden.
3. Every chart and shape named `rpt<View>_` is shown and those of the other
   views hidden; the bar, the navigation bar and any other shape are left
   alone. Each chart and shape of a block carries its block's prefix, so
   that its visibility is explicit and testable.
4. Its tab is highlighted and the others dimmed.
5. On the active sheet, the window scrolls to column C and the block's
   first row, and the block's top-left cell is selected, so that the report
   always sits in the same place under the bar.

The routine keeps screen updating and the workbook's Saved flag, works on
the protected sheet (protection for the user interface only, #420) and
raises for an unknown view or a block whose widths do not match.
`M_Main.ShowReportView_Silent` gives automation and the tests its outcome in
one line. The template opens on Overview.

## 🎨 The views

The owner's references of 2026-12-14 set the pattern each view's issue
follows, on the 16:9 area of its block:

| View | Issue | Reference |
| --- | --- | --- |
| Overview | #834 | Title *Counterparty credit risk overview*. Three cards (Total EAD, Replacement cost, Potential future exposure); a bar chart *EAD by counterparty type* and a table *Exposure concentration* (largest counterparty, top 3, 5 and 10, with EAD and share); a closing line in a grey band |
| Counterparty type | #835 | Title *Exposure by counterparty type*. A table of RC, PFE, EAD and share per counterparty type, with an *of which: intragroup* row and a total row; a bar chart *Share of EAD*; a closing line in italics |
| Top 10 | #836 | Title *Top 10 counterparties by EAD*. Three cards (Top 10 EAD, Portfolio share, Other counterparties); a table of rank, counterparty, type, EAD with a data bar, share and cumulative share |
| Limits | #837 | Title *Internal limit utilisation*. Three cards (Counterparties with limits, Limit breaches, Highest utilisation); a table of EAD, limit, utilisation as a bar coloured by threshold (red over the limit, amber at early warning, teal below) and headroom; an alert band for each breach |
| Netting set | #838 | Title *Netting set details*. Selectors for the counterparty and the netting set, and its margin status; three cards (RC, PFE, EAD); a table *Add-on by asset class* with amount and share; a table *Exposure calculation* (multiplier, PFE, alpha, EAD with their products); a band with the difference from the engine's output |

Common to all: card and table headers navy with white bold text, alternate
rows shaded light grey, totals bold, bars and charts teal, amounts in the
unit the subtitle names.

## 📊 Overview

The Overview (#834) shows the totals of the last run and how they moved since
the last recorded period. Its block is D:O.

| Cells | Workbook name | Content |
| --- | --- | --- |
| D7 | `Reports_OverviewInfo` | `Reference date 2026-09-30   \|   CRR netting sets   \|   Amounts in EUR`; *No results yet: press Run SA-CCR.* without results |
| D8 | — | The status of the results, the formula of the Dashboard's C5: **OUT OF DATE** in red once an input changes |
| D10:O14 | — | Three cards, `rptOverview_Card1` to `3`: Total EAD, Replacement cost, Potential future exposure. Each links to its current figure, its change and its change % |
| L17:M17 | `Reports_OverviewDates` | The reference date of the run and of the previous period; *Current* and *Previous* when there are none |
| L18:O20 | `Reports_OverviewFigures` | EAD, RC and PFE by current, previous, change and change % |
| K21 | `Reports_OverviewNote` | What the change compares, or that no earlier period is recorded |
| K25:O34 | `Reports_OverviewHistory` | Up to ten rows: reference date, EAD, RC, PFE and source (`RECORDED`, `IMPORTED` or `THIS RUN`) |
| D16:J34 | — | The line chart `rptOverview_Trend`, *EAD, RC and PFE by reference date*, of the rows of the history filled |

**Figures.** The regime shown is the default regime of Params when `Results`
has its `TOTAL` row, else the first `TOTAL` row. Its EAD, RC and PFE are
those of that row, so they equal `Results` and the Dashboard's key figures.

**Previous period.** It is the latest row of `RunHistory` (#832) of the same
regime whose reference date is before the run's: rows of the run's own date
or of a later date are left out, and of two rows of one date the first on
the sheet counts. The change is current minus previous; the change % is the
change over the previous figure, empty when that figure is zero.

**History and trend.** The table lists the latest nine earlier periods in
date order, then the run as `THIS RUN`, and the chart's three series read
those rows only. To point them there the macro unprotects Reports for the
change and protects it again, as Excel refuses a change to a chart's series on
a protected sheet even to a macro; a sheet protected with a password keeps its
chart as it is. Without an earlier period the note says *No earlier CRR run
is recorded on RunHistory: no change and no trend are shown.*, the change and
the history are empty and the chart draws nothing, without axis labels.

**Life cycle.** As the Dashboard: every operation (Run, Validate, Clear
outputs) empties the view first, and a run that completes writes it. A hidden
workbook name, `Reports_OverviewRun`, keeps the regime and reference date of
the figures shown; after Record run and after an import of a RunHistory file
the change, the note, the history and the chart are computed again from the
figures on the sheet, without a new run. Without that name, after Clear
outputs or a failed run, nothing is written. The figures are computed by
`CORE_Reports.OverviewFigures`, reached through `CORE_Engine.ReportOverview`,
which reads no sheet.

**Left to later issues.** The owner's reference also has a bar chart *EAD by
counterparty type* and a table *Exposure concentration*. They need the
counterparty figures of #835 and #836, which will add them to this view.

## ✅ Checks

- `tools/test_reports_sheet.py` holds the template to `CORE_Config`: the
  sheet after the Dashboard, the five names side by side from D on a 16:9
  area, each block's widths, the template opening on Overview, every shape
  belonging to the bar, a block or the navigation bar, and the tabs with
  their macros, labels and colours.
- `TEST_MainState` case `reports.views` shows every view and checks the
  visible columns, the widths, columns A to C, the visibility of every
  named chart and shape, the tabs, the bar and the selection; then a
  repeated click, an unknown view, the Saved flag and the protection.
- `TEST_Buttons` case `buttons.click-reports` clicks two tabs.
- `tools/test_report_overview.py` holds the Overview of the template to
  `CORE_Config`: its names inside the block, no figure in the template, the
  cards linked to the figures, the chart reading the history, the status
  formula of the Dashboard, and the calls of `M_Main` that empty, write and
  refresh the view.
- `TEST_ReportViews` (#834) checks the Overview after a run against
  `Results`, the Dashboard and `RunHistory` with no row, one row and several,
  after Record run and an import, Clear outputs, a failed run and an edited
  input, and leaves no row on `RunHistory` or `ResultsHistory` (#1017).
- The quick check takes a picture of each view
  (`tools/Take-SACCR-Screenshots.ps1`).
