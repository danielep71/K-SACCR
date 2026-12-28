# Reports

The **Reports** sheet (#833) holds the reports of the last run on one sheet,
one view at a time: **Overview**, **Counterparty type**, **Top 10**,
**Limits** and **Netting set**. It follows the Dashboard (#675), which stays
as it is, and is an output sheet: nothing on it is typed, except the two
selections of the Netting set view (#838), the only unlocked cells of the
protected sheet.

This page is the contract of the sheet's layout and navigation, and of the
views filled so far. Each view's figures come with its own issue: Overview
#834 ([below](#-overview)), Counterparty type #835
([below](#-counterparty-type)), Top 10 #836 ([below](#-top-10)), Limits #837
([below](#-limits)), Netting set #838 ([below](#-netting-set)). [`REPORT.md`](REPORT.md) is a different thing: the formatted run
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
  `Reports_NettingSet`. The Overview and the Top 10 (#836) go on to row 41,
  under that area: rows 35 to 41 are 18 points high on the whole sheet. Every block starts with twelve columns 11 wide;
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
| Limits | #837 | Title *Internal limit utilisation*. Three cards (Escalation, Breach, Early warning: counterparties per status); a six-line summary by status; a table of the ten most critical counterparties with EAD, limit, utilisation, headroom and status. See *Limits* below |
| Netting set | #838 | Title *Netting set details*. Selectors for the counterparty and the netting set, and its margin status; three cards (RC, PFE, EAD); a table *Add-on by asset class* with amount and share; a table *Margin and cap*; the last five periods; a table *Exposure calculation* (RC, aggregate add-on, multiplier, PFE, alpha, EAD, each with the engine's value and the difference); a band with the difference from the engine's output. See *Netting set* below |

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
| D16:J23 | — | The line chart `rptOverview_Trend`, *EAD, RC and PFE by reference date*, of the rows of the history filled |
| D24:J34 | — | The bar chart `rptOverview_CounterpartyType`, *EAD by counterparty type* (#835): the EAD of each row of the [Counterparty type](#-counterparty-type) table but *of which: intragroup* and the total; its axis shows the amounts in millions (100M), which stay readable at bank scale (#839) |
| K36:O37 | — | The table *Exposure concentration* (#836): its title and header (Concentration, Count, EAD, Share) |
| M38:O41 | `Reports_OverviewConcentration` | The largest counterparty, the top 3, 5 and 10 of the [Top 10](#-top-10): how many counterparties, their EAD and their share of the total EAD |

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

**Views of later issues.** The bar chart *EAD by counterparty type* came with
#835: it reads the columns of the Counterparty type block, hidden while the
Overview is shown, so it plots hidden cells too. The table *Exposure
concentration* came with #836 and is written with the Top 10; with fewer
counterparties than a level, the level counts those there are.

## 🧾 Counterparty type

The Counterparty type view (#835) splits the run of the Overview by the report
category of each netting set's counterparty. Its block is P:AA, its columns
20, 13, 13, 13, 9, 13, 13, 9, 7, 7, 7 and 8 wide (`REPORT_WIDTHS_COUNTERPARTYTYPE`).

| Cells | Workbook name | Content |
| --- | --- | --- |
| P7 | `Reports_CounterpartyTypeInfo` | The line under the Overview's title, as there |
| P8 | — | The status of the results, the formula of the Dashboard's C5 |
| P9:AA22 | — | The bar chart `rptCounterpartyType_Share`, *Share of EAD*, of the rows of the table but *of which: intragroup* and the total; its axis runs from 0% to 100% (#836) |
| P24:W24 | — | The header; U24, `Reports_CounterpartyTypePrevious`, holds the reference date of the previous period, *Previous EAD* when there is none |
| P25:P32 | — | The rows: Banks, *of which: intragroup*, NBFI, Corporates, CCPs, Clearing brokers, Not classified, Total |
| Q25:W32 | `Reports_CounterpartyTypeFigures` | RC, PFE, EAD, share of the total EAD, previous EAD, change and change % |
| P33 | `Reports_CounterpartyTypeNote` | What the change compares, or why there is none |
| P34 | `Reports_CounterpartyTypeCoverage` | The closing line, in italics: the netting sets not classified and the banks without the intragroup flag |

**Figures.** The regime and the reference date are those of the Overview, so
the total row equals its EAD, RC and PFE. The netting sets are the VALID ones of
that regime on `Results`, which its `TOTAL` row adds up, each with the category
and intragroup flag Record run would write on `ResultsHistory` (#1011): those of
the counterparty that `NettingSets` names (`Counterparty ID`, #831) on
`Counterparties`. A netting set without a counterparty ID, naming an ID that is
not on `Counterparties` (WARNING `NS-COUNTERPARTY-UNKNOWN`, #864), or whose
counterparty has no category, is *Not classified*: shown, and never spread over
the other rows. No category is inferred from a name or from the FINREP sector.
*Of which: intragroup* is the banks whose flag is `Y`; it is part of the banks
row, counted once in the total and left out of both charts. A category with no
netting set shows zero. The share is each row's EAD over the total EAD, empty
when that is zero.

**Previous period.** It is the Overview's: the latest reference date of the
regime on `RunHistory` before the run's. Its netting sets are the rows of
`ResultsHistory` of that date and regime, each in the category and with the
flag recorded with it, not today's. The change is the current EAD minus the
previous one; the change % is the change over the previous EAD, empty when that
is zero. Without an earlier period the note says *No earlier CRR run is recorded
on RunHistory: no change is shown.*; when `ResultsHistory` holds none of its
netting sets, as for a period recorded before #1011 or a RunHistory file
imported alone, it says *The CRR run of 2026-06-30 on RunHistory has no netting
sets on ResultsHistory: no change is shown.*; when its netting sets there differ
from its `RunHistory` row in number or in EAD, as after a RunHistory file that
replaced the totals and left the detail of other figures (#1035), it says *The
netting sets of the CRR run of 2026-06-30 on ResultsHistory do not add up to its
totals on RunHistory: no change is shown.* In each case the header says
*Previous EAD* and the change is empty.

**Closing line.** *Every netting set is classified by the category of its
counterparty on Counterparties.*, or how many are not and why they can be; then,
when some netting sets of banks have no intragroup flag, how many.

**Life cycle.** The Overview's: every operation empties the view, a completed
run writes it (`M_Main.WriteReportCounterpartyType`, from
`WriteReportOverview`), and every write of `RunHistory` or `ResultsHistory`
(Record run, an import of either file) computes the previous EAD, the change
and the note again from the EAD on the sheet (`RefreshReportCounterpartyType`,
from `RefreshReportOverview`). The charts read fixed cells, so the macro never
changes their series. The figures are computed by
`CORE_Reports.CounterpartyTypeFigures` and `CounterpartyTypeChange`, reached
through `CORE_Engine.ReportCounterpartyType` and
`ReportCounterpartyTypeChange`, which read no sheet.

## 🔟 Top 10

The Top 10 view (#836) ranks the counterparties of the run of the Overview by
EAD. Its block is AB:AM, its columns 6, 24, 12, 13, 16, 9, 11, 13, 9, 12, 4 and
3 wide (`REPORT_WIDTHS_TOP10`), and it goes on to row 41.

| Cells | Workbook name | Content |
| --- | --- | --- |
| AB7 | `Reports_Top10Info` | The line under the Overview's title, as there |
| AB8 | — | The status of the results, the formula of the Dashboard's C5 |
| AB10:AM14 | — | Three cards, `rptTop10_Card1` to `3`: Top 10 EAD, Portfolio share, Other counterparties, each linked to its cell of the summary |
| AB16:AM22 | — | The chart `rptTop10_Share`, *Share and cumulative share of EAD*: the share of each counterparty ranked as columns and the cumulative share as a line, on an axis from 0% to 100%; it reads hidden cells too |
| AB24:AK24 | — | The header: Rank, Counterparty, Counterparty ID, Category, EAD, Share, Cumulative share, the previous EAD, Previous rank, Change; AI24, `Reports_Top10Previous`, holds the reference date of the previous period, *Previous EAD* when there is none |
| AB25:AH34 | `Reports_Top10Ranking` | Up to ten rows: rank, name and ID on `Counterparties` and category, in cells formatted as text so that an ID such as `00123` keeps its zeros, EAD with a teal data bar, share and cumulative share of the total EAD |
| AI25:AK34 | `Reports_Top10Changes` | The previous EAD and rank of each counterparty ranked, and the change of its EAD |
| AC35:AC38, AF35:AG38 | `Reports_Top10Summary` | EAD and share of the Top 10, the Other counterparties, the Netting sets not ranked and the Total |
| AB40 | `Reports_Top10Note` | What the previous figures compare, or why there are none |
| AB41 | `Reports_Top10Coverage` | The closing line: how many counterparties the run has, how many are ranked and the netting sets not ranked |

**Figures.** The regime, the reference date and the netting sets are those of
the [Counterparty type](#-counterparty-type) view: the VALID netting sets of the
regime on `Results`. Each counts under the counterparty that `NettingSets`
names (`Counterparty ID`, #831) on `Counterparties`, so a counterparty with
several netting sets adds them up. A netting set without a counterparty ID, or
naming an ID that is not on `Counterparties`, is never ranked and never grouped
by name: it counts in *Netting sets not ranked*. The counterparties are ranked
by decreasing EAD, ties by identifier, and the ten largest are shown; the rest
are *Other counterparties*. The summary adds up to the total EAD, which equals
the Overview's. The shares are over that total, empty when it is zero. The
category is the counterparty's on `Counterparties`, *Not classified* without
one.

**Previous period.** It is the Overview's: the latest reference date of the
regime on `RunHistory` before the run's. Its netting sets are the rows of
`ResultsHistory` of that date and regime, as the Counterparty type view reads
them, but `ResultsHistory` records the counterparty as the text of
`NettingSets`, not as an ID: each netting set of the period is therefore put
under the counterparty that `NettingSets` gives it **today**, and the period is
ranked as the run is. A counterparty ranked now with no netting set then has no
previous EAD or rank. The change is the current EAD minus the previous one.
The note says *Previous EAD and rank: the CRR run of 2026-06-30 on
ResultsHistory, each netting set under the counterparty NettingSets gives it
today.*; without an earlier period *No earlier CRR run is recorded on
RunHistory: no previous EAD and rank are shown.*, and when `ResultsHistory`
holds none of its netting sets *The CRR run of 2026-06-30 on RunHistory has no
netting sets on ResultsHistory: no previous EAD and rank are shown.*; when they
differ from its `RunHistory` row in number or in EAD (#1035), *The netting sets
of the CRR run of 2026-06-30 on ResultsHistory do not add up to its totals on
RunHistory: no previous EAD and rank are shown.*

**Closing line.** *The run has 12 counterparties on Counterparties: the ten
largest are ranked, 2 are in Other counterparties.*, or *all are ranked.* with
ten or fewer; then *Every netting set names a counterparty on Counterparties.*
or how many netting sets are not ranked and why.

**Life cycle.** The Overview's: every operation empties the view and the
table *Exposure concentration*, a completed run writes them
(`M_Main.WriteReportTop10`, from `WriteReportOverview`), and every write of
`RunHistory` or `ResultsHistory` computes the previous EAD and rank, the change
and the note again from the ranking on the sheet (`RefreshReportTop10`, from
`RefreshReportOverview`). The cards and the chart read fixed cells, so the macro
never changes them. The figures are computed by `CORE_Reports.Top10Figures` and
`Top10Change`, reached through `CORE_Engine.ReportTop10` and
`ReportTop10Change`, which read no sheet.

## 🚦 Limits

The Limits view (#837) shows the counterparties that are closest to, or over,
their internal EAD limit, and the sheet **Limits** (after Results) lists all of
them. Both read one run: the engine compares the EAD of each counterparty of
`Counterparties` with its limit once, after the calculation, and keeps the
rows (`CORE_Reports.LimitsFigures`, through `CORE_Engine.LimitRows`,
`LimitSummary` and `LimitReport`).

**The levels** are three yellow inputs on Params, as a fraction of the limit:
`LimitEarlyWarning` 80%, `LimitBreach` 100% and `LimitEscalation` 120%. They
must be numbers above zero and increase; otherwise `PRM-LIMITS` says so, no
status is written and the run goes on. They are not regulatory parameters:
*Restore regulatory parameters* leaves them.

**The status** of a counterparty, from its EAD in the default regime (or the
other regime when the default has no netting set) over its limit:

| Status | When |
| --- | --- |
| `ESCALATION` | utilisation above the escalation level |
| `BREACH` | above the breach level, up to the escalation level |
| `EARLY WARNING` | from the early-warning level, up to the breach level; also a limit of zero with an EAD above zero (no utilisation) |
| `INCOMPLETE` | below the early-warning level, with netting sets that are not VALID: the EAD is a lower bound |
| `OK` | below the early-warning level, every netting set VALID (a limit of zero with an EAD of zero is OK) |
| `NO LIMIT` | the limit is blank, or not a number from 0 up (`CP-LIMIT`) |

A level is crossed when the utilisation is above it, except the early-warning
level, which is crossed at it. INCOMPLETE replaces OK only: a counterparty at
a higher status keeps it, and its note says the EAD is a lower bound.

**The sheet** has a summary (the number of counterparties and their EAD per
status, and the netting sets with no counterparty ID or an ID that is not on
`Counterparties`) and a table from the most critical status, then the
highest utilisation, EAD and ID, with the netting sets, the VALID ones, the
EAD, the limit, the utilisation, the headroom, the status and a note.

**The view** has three cards (Escalation, Breach, Early warning: the
counterparties in each), the summary of the six statuses, and the ten most critical
counterparties with a limit and a status: rank, name, ID, category, EAD,
limit, utilisation, headroom and status, the utilisation and the status
coloured by the status. The line under the title names the regime and the
levels, says how many counterparties are shown and how many netting sets
the counterparties do not cover. Reports_LimitsInfo,
Reports_LimitsSummary and Reports_LimitsRanking are its names.

**On Checks**, a WARNING for each ESCALATION (`LIMIT-ESCALATION`) and each
BREACH (`LIMIT-BREACH`), an INFO for each EARLY WARNING
(`LIMIT-EARLY-WARNING`) and for a limit of zero with an EAD above zero
(`LIMIT-ZERO`), on the counterparty's row of `Counterparties`.

Every operation empties the sheet and the view, and an edited input shows
them **OUT OF DATE**, as the other views.

## 🔍 Netting set

The Netting set view (#838) shows the SA-CCR breakdown of one netting set of
the last run, chosen by the user. It is the only view with an input: two
selection cells, the only unlocked cells of the protected sheet
(`docs/workbook/protection.json`). Every figure is a formula on the netting
set's row of Results; the macro writes only the line under the title and the
regime and reference date of the Overview's run.

**The selection** is a counterparty (`BA9:BC9`, `Reports_NettingSetCounterparty`)
and a netting set (`BE9:BG9`, `Reports_NettingSetId`), each with a drop-down.
The counterparty is the name of the `Counterparty` column of Results (as typed
in `NettingSets`), not the ID of `Counterparties`; a netting set with none is
listed as *(no counterparty)*. The counterparty list holds the distinct
names of the run, sorted; the netting set list holds the netting sets of the
Overview's regime, those of the counterparty when one is chosen. Both
selections start empty and are **kept** across runs and *Clear outputs*: a
selection that is no longer in the run shows *not a netting set of the run*
and no figure. A selection changes no input, so it does not change the input
fingerprint and does not make the results out of date.

**The helper** is hidden, on `Lists` (columns `K:T`, rows 5 to 10014, one row
per row of Results): the state of the selection in `L5:L15` and the earlier
periods in `L17:L26`, the netting set and counterparty keys, running counts
and the two lists, read by the dynamic names `Lists_NSCounterparties` and
`Lists_NSNettingSets`. It reads Results through the names
`Lists_NSResultsId`, `Lists_NSResultsCounterparty` and `Lists_NSResultsRegime`
(a shared formula cannot name another sheet), and calculates with Excel 2016
functions only. Up to 10,000 netting sets are listed.

**The cells**, in the block `Reports_NettingSet` (`AZ5:BK34`):

| Cells | Name | Content |
| --- | --- | --- |
| AZ7 | `Reports_NettingSetInfo` | The line under the title, written by the run |
| AZ8, BJ8:BK8 | `Reports_NettingSetRun` | The status formula, as on the other views; the regime and the reference date of the run |
| BH9 | `Reports_NettingSetMargin` | *Margined, MPOR n business days* or *Unmargined* |
| AZ15 | `Reports_NettingSetMessage` | What the view shows, or why it shows nothing (no results, nothing chosen, not in the run, not VALID) |
| BB18:BC23 | `Reports_NettingSetAddOn` | The add-on of IR, FX, CR, EQ, CO and OT, and its share of the aggregate |
| BG18:BG23 | `Reports_NettingSetCap` | V, C, the MPOR, the EAD on the margined basis, the unmargined cap and whether it applies (*n/a* when unmargined) |
| BH18:BK22 | `Reports_NettingSetPrevious` | The last five earlier periods of the netting set in the regime on ResultsHistory (#1011), the latest first: date, EAD, RC, PFE |
| BH23 | `Reports_NettingSetPreviousNote` | The source, or *No earlier CRR period of it is recorded* |
| BI25:BK30 | `Reports_NettingSetCalculation` | RC, aggregate add-on, multiplier, PFE, alpha and EAD: the amount recomputed in the view, the engine's value on Results and the difference |
| AZ31 | `Reports_NettingSetBand` | *The figures above reproduce the engine's output* or the difference |

The three cards (RC, PFE, EAD) are hidden shapes linked to the cells of the
calculation. A netting set that is not VALID shows no figure and says so; a
margined set whose cap applies shows the EAD of the cap.

Every operation that empties the other views empties this one, except the
selection; an edited input shows it **OUT OF DATE**.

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
- `tools/test_report_counterparty_type.py` holds the Counterparty type view of
  the template to `CORE_Config` (#835): its names inside the block, the labels
  of its rows, no figure in the template, both charts reading the rows but the
  intragroup row and the total, also from hidden columns, the status formula,
  and the calls of `M_Main` that empty, write and refresh it with the Overview.
- `tools/test_report_top10.py` holds the Top 10 view of the template to
  `CORE_Config` (#836): its names inside the block, the table *Exposure
  concentration* of the Overview under row 34, the labels, no figure in the
  template, the cards linked to the summary, the chart and the data bar on the
  ranking, the axis of *Share of EAD* at 100%, the status formula, and the calls
  of `M_Main` that empty, write and refresh it with the Overview.
- `tools/test_report_limits.py` holds the Limits view of the template to
  `CORE_Config` (#837): its names inside the block, the labels, no figure in the
  template, the cards linked to the summary, the colours of the status, the
  status formula, and the calls of `M_Main` that empty, write and refresh it.
- `tools/test_report_netting_set.py` holds the Netting set view of the template
  to `CORE_Config` (#838): its names inside the block, the labels, no figure in
  the template, the two unlocked selection cells with their drop-downs, the
  cards linked to the calculation, the status formula, the helper on `Lists`
  with its names, and the calls of `M_Main` that empty, write and refresh it.
- `TEST_ReportViews` case `CaseNettingSetView` runs an unmargined set, a
  margined set with and without the cap, the counterparty filter, an unknown
  selection, a set with and without rows on ResultsHistory, a selection on the
  protected sheet that leaves the results current, and Clear outputs.
- `TEST_ReportViews` case `views-every-set`, once with CRR and once with
  Basel as the default regime, selects every VALID netting set of the
  demonstration portfolio in turn and compares the view with its Results row:
  the add-on and share of each asset class, the margin and cap table and the
  six steps of the calculation.
- `TEST_ReportViews` checks the views as one piece (#839). Case
  `views-sequence`, with every view filled after a run and an earlier period,
  clicks Overview, Top 10, Netting set, Counterparty type, Limits and Overview,
  each followed by a repeated click; after each the view has its columns,
  widths, shapes and tab, the bar is in place, both blocks of the navigation
  bar are in column A with links to sheets that exist, no chart leaves its
  block or overlaps another, and no figure of any view changes. Case
  `views-reconcile` holds, in the regime of the Overview, the Overview to the
  TOTAL row of `Results`, the counterparty types and the Top 10 with the other
  counterparties and the netting sets not ranked to the Overview, the Limits
  view to the `Limits` sheet, whose amounts add up to the Overview's EAD, and
  the Netting set view of the largest netting set to its `Results` row. Case
  `views-empty` runs with `Counterparties`, `RunHistory` and `ResultsHistory`
  empty, then without limits: each view says what is missing and shows no
  figure it does not have.
- The full quick check (`tools/Verify-SACCR-Branch.ps1 -Quick`) then loads the
  pseudo-real portfolio of `examples/pseudo-real` into the workbook of the
  check, runs Validate inputs and the run, each followed by a count of the
  reference lines of `Checks` that must be zero (#864), checks the same
  reconciliations and times each click of the
  sequence (`TEST_Suite.ReportsAtScale`, into `reports-scale.log`), and
  pictures each view, `NN-Reports-View-scale.png`. The times depend on the
  machine; they are recorded, not held to a limit.
- `TEST_ReportViews` (#834) checks the Overview after a run against
  `Results`, the Dashboard and `RunHistory` with no row, one row and several,
  after Record run and an import, Clear outputs, a failed run and an edited
  input, and leaves no row on `RunHistory` or `ResultsHistory` (#1017). For the
  Counterparty type view (#835) it checks each row against the netting sets of
  `Results` and the total against the Overview, with an intragroup bank, a bank
  without the flag, a netting set without a counterparty ID, one with an
  unknown ID and one whose counterparty has no category, an empty category and
  a second regime; the shares, the closing line, both charts; the change with
  and without the previous period's netting sets on `ResultsHistory`, refreshed
  by Record run, each netting set in its recorded category; Clear outputs and
  a failed run; the status out of date; and `CORE_Engine` without a sheet.
  For the Top 10 (#836) it checks the ranking against the netting sets of
  `Results`, with a counterparty of two netting sets, a tie ordered by
  identifier, a netting set without a counterparty ID, one with an unknown ID
  and a second regime; the shares, the summary against the Overview, the table
  *Exposure concentration*, the closing line and the chart; fewer than ten
  counterparties; the previous EAD and rank with and without the previous
  period's netting sets on `ResultsHistory`, refreshed by Record run; the status
  out of date; and `CORE_Engine` without a sheet.
- The quick check takes a picture of each view
  (`tools/Take-SACCR-Screenshots.ps1`).
