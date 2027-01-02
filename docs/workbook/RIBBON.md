# Ribbon

The workbook carries its own **K-SACCR** Ribbon tab (#213). The tab holds
every command, the status of the results and of both staging sheets, and a
way to reach every sheet. This document is the contract. The RibbonX source
that implements it is [`src/workbook/customUI14.xml`](../../src/workbook/customUI14.xml),
and `tools/test_ribbon_contract.py` checks that the two agree: the same
controls, callbacks and targets.

The Ribbon reaches the existing macros; it is not a new implementation.
Since #217 it is the only place for the calculation and export commands: the
sheet buttons left are the rounded shapes of the staging sheets (Import CSV, Validate staging, Commit import, Export import specifications and Clear staging, #1091), of FormulaTest, of Counterparties and the two bank sheets (Import CSV, Export CSV template and Clear; #718, #831), **Download prices** on Params (#745), the Clear outputs shapes of the output sheets (#727), the five view tabs of Reports (#833), and the navigation triangle of every sheet (#777). The help of a sheet is on the Ribbon since #988: its Help button, on every sheet since #863 and #926, is gone. Every command runs an `M_Main` macro, and that macro keeps
its protection, busy guard, error handling and every gate: staging
validation, commit and export eligibility. The Ribbon's enabled states help
the user. They never replace those gates.

## 🖥️ Host and packaging

- **Host:** Microsoft 365 or Excel 2016 and later, Windows 64-bit; 32-bit is
  best effort. The source uses the `customUI14` namespace
  (`http://schemas.microsoft.com/office/2009/07/customui`), which those hosts
  read. The icons are the workbook's own (#803): a navy rounded tile, the
  header fill `1F3864` of the tables, with a white glyph, the style
  chosen on 2026-11-26. The source names each with `image="ksiGlyphSize"`,
  `Large` for a large button and `Small` for a menu entry or a normal button;
  `tools/ribbon_icons.py` draws them into `src/workbook/ribbon-icons/` at twice
  their size on the Ribbon (64 and 32 px), so that they stay sharp on a display
  scaled up, and Office scales them to the control. The entries of the
  menus have small icons too (verified on 2026-11-26): the
  files of Import CSV and Templates, and the sheets of Go to, one glyph for each
  kind of sheet. Netting sets are a stack of cards and trades a single card, on
  NettingSets and Trades, their staging sheets, files and templates; a bank's
  figures have the same cards under a roof. The others: Home, the parameters,
  the Dashboard, a table of outputs, Checks, a comparison, a test, a reference
  and the README.
- **Packaging:** the macro-free template carries the source as its
  `customUI/customUI14.xml` part (#214). The build's `SaveAs .xlsm` keeps
  it, and so do ordinary saves; a spike of 2026-11-05 checked
  both in Excel. `tools/ribbon_template.py --write` embeds the source, and
  the `ribbon-template` gate of `tools/check.py` fails when the template's
  part differs from it.
- **Which workbook:** a tab embedded in a workbook shows only while that
  workbook is active, and its callbacks run in that workbook's VBA project.
  Every callback acts on `ThisWorkbook`, so another open workbook is never
  touched.
- **Macros disabled:** the tab still shows, but no callback runs: commands,
  states and navigation are unavailable. The workbook stays readable, and
  the links on Home (#330), the navigation bar of every sheet (#615) and
  the sheet tabs reach every sheet.

## 🧭 The tab

| Group | Controls |
| --- | --- |
| Calculation | Split button **Run SA-CCR** (#905): the primary click runs SA-CCR; the menu holds Run SA-CCR and Validate inputs · **Clear outputs**, a button of its own beside it (#719) |
| CSV import | Menu **Import CSV** (NettingSets file, Trades file, Clear Import_NettingSets, Clear Import_Trades, Counterparties file, Clear Counterparties) · **Validate staging** · **Commit import** · menu **Templates** (NettingSets template, Trades template, Counterparties template, BankNettingSets template, BankTrades template, RunHistory template, ResultsHistory template, Import specification) |
| Reconciliation | The bank's figures and their comparison with the results (#905): menu **Import bank figures** (BankNettingSets file, BankTrades file) · menu **Clear bank figures** (BankNettingSets, BankTrades) · menu **Open** (BankNettingSets, Reconciliation, BankTrades, TradeReconciliation, ReconSummary). The bank templates stay in Templates. |
| Evidence | **Export evidence** · **Export report**, the formatted report of the run as a PDF or an XLSX (#259) |
| History | Menu **Run history** (#832): **Record run**, which adds the TOTAL rows of the current run to RunHistory and their VALID netting sets to ResultsHistory (#1011) · **Export RunHistory file** · **Import RunHistory file** · **Export ResultsHistory file** · **Import ResultsHistory file** · RunHistory and ResultsHistory, which open the sheets |
| Parameters | **Restore parameters**, which puts the reference parameters and the factor table back to the regulatory set (#357) |
| Status | Three read-only labels: Results, NettingSets staging, Trades staging |
| Navigate | **Dashboard**, which opens the Dashboard (#905) · split button **Go to**: the primary click opens Home; the menu lists every sheet in seven titled sections, in the order of the sheet tabs (#329) · toggle **Navigation bar**, which shows or hides the bar of sheet links on every sheet (#620) |
| COREP | Menu **COREP**: the eight COREP C 34 sheets, as in the COREP section of Go to (#905) |
| Help | **Sheet help**, which shows the help of the active sheet in a message box (#988) · **README** · **Checks**, which open those sheets |
| Python app | **K-SACCR Desktop** (named Desktop preview until #905), the last group (decided on 2026-11-30), which copies to the clipboard the path of the launcher of the Python desktop preview, not completed and not continued after 1.3.7, in the repository checkout, to paste in File Explorer (#861) |

The workbook opens with this tab selected: `RibbonOnLoad` calls
`ActivateTab` for it (#726), and a failure never stops the load. An add-in that
loads its own tab after this one (think-cell) takes the selection away, so
`RibbonOnLoad` also schedules `ActivateRibbonTab` (`Application.OnTime`), which
selects the tab once more 3 seconds later, only while this workbook is the
active one. Nothing else selects it: a tab the user chooses after that moment,
or a sheet change, is left alone. Excel cannot say which tab is selected, so a
tab chosen within those 3 seconds is replaced. `Workbook_BeforeClose` cancels a selection still
scheduled (`CancelTabActivation`), so that it never reopens a closed workbook.
Labels on the large
buttons are short, so that they wrap cleanly; the full
name is in the screentip. The tab's keytip is `KS`, so **Alt, K, S** opens it.

## 🔘 Commands

Each command calls `RibbonAction`, which runs the macro named here.

| Control ID | Label | Keytip | Macro |
| --- | --- | --- | --- |
| `ksRun` | Run SA-CCR | R (split button) | `RunSACCR` |
| `ksRunMenuRun` | Run SA-CCR | R | `RunSACCR` |
| `ksValidateInputs` | Validate inputs | V | `ValidateInputs` |
| `ksClearOutputs` | Clear outputs | C | `ClearOutputs` |
| `ksImportNettingSets` | NettingSets file... | I, N | `ImportNettingSetsCsv` |
| `ksImportTrades` | Trades file... | I, T | `ImportTradesCsv` |
| `ksClearImportNettingSets` | Clear Import_NettingSets... | I, S | `ClearNettingSetsStaging` |
| `ksClearImportTrades` | Clear Import_Trades... | I, R | `ClearTradesStaging` |
| `ksImportCounterparties` | Counterparties file... | I, P | `ImportCounterpartiesCsv` |
| `ksClearCounterparties` | Clear Counterparties... | I, E | `ClearCounterparties` |
| `ksImportBankNettingSets` | BankNettingSets file... | F, N | `ImportBankNettingSetsCsv` |
| `ksImportBankTrades` | BankTrades file... | F, T | `ImportBankTradesCsv` |
| `ksClearBankNettingSets` | BankNettingSets... | X, N | `ClearBankNettingSets` |
| `ksClearBankTrades` | BankTrades... | X, T | `ClearBankTrades` |
| `ksValidateStaging` | Validate staging | V | `ValidateStaging` |
| `ksCommitImport` | Commit import | M | `CommitImport` |
| `ksTemplateNettingSets` | NettingSets template... | P, N | `ExportNettingSetsCsvTemplate` |
| `ksTemplateTrades` | Trades template... | P, T | `ExportTradesCsvTemplate` |
| `ksTemplateCounterparties` | Counterparties template... | P, C | `ExportCounterpartiesCsvTemplate` |
| `ksTemplateBankNettingSets` | BankNettingSets template... | P, B | `ExportBankNettingSetsCsvTemplate` |
| `ksTemplateBankTrades` | BankTrades template... | P, L | `ExportBankTradesCsvTemplate` |
| `ksTemplateRunHistory` | RunHistory template... | P, H | `ExportRunHistoryCsvTemplate` |
| `ksTemplateResultsHistory` | ResultsHistory template... | P, Y | `ExportResultsHistoryCsvTemplate` |
| `ksImportSpecification` | Import specification... | P, S | `ExportImportSpecification` |
| `ksExportEvidence` | Export evidence | E | `ExportEvidence` |
| `ksExportReport` | Export report | O | `ExportReport` |
| `ksRecordRun` | Record run | U, R | `RecordRun` |
| `ksExportRunHistory` | Export RunHistory file... | U, E | `ExportRunHistoryCsv` |
| `ksImportRunHistory` | Import RunHistory file... | U, I | `ImportRunHistoryCsv` |
| `ksExportResultsHistory` | Export ResultsHistory file... | U, X | `ExportResultsHistoryCsv` |
| `ksImportResultsHistory` | Import ResultsHistory file... | U, N | `ImportResultsHistoryCsv` |
| `ksRestoreParameters` | Restore parameters | A | `RestoreRegulatoryParameters` |
| `ksHelp` | Sheet help | S | `ShowSheetHelp` |
| `ksOpenDesktopPreview` | K-SACCR Desktop | D | `OpenDesktopPreview` |

A completed run leaves the user on Results; a run that stops, and Validate
inputs, leave the user on Checks (#589). Clear outputs keeps the active sheet.

**Clear Import_NettingSets** and **Clear Import_Trades** (#1091), like the
**Clear staging** button of each staging sheet, put that sheet back as the
template ships it, after a confirmation with **No** as the default: the
staged rows go, with their formats and validation marks; Source file, Loaded
at and Records are blank and the status reads `EMPTY`; the data columns stay
text and unlocked, and the sheet protected. NettingSets, Trades, Params, the
outputs and the run are not changed. A staging validation judged both blocks,
so the other staging sheet reads `OUT OF DATE` if it read `VALID`. Automation
calls `M_Main.ClearStaging_Silent("NettingSets")` or `("Trades")`.

**Restore parameters** (#357) writes the regulatory parameter set
`CRE52-CRR-2026-10-09` back to Params, from the engine's own definition of the
set, the one every run is compared with:

- **Restored:** the reference parameters `Alpha`, `MultiplierFloor`,
  `BusinessDaysPerYear`, `MinMaturityBD`, `SDFloorBD`, the three MPOR floors,
  `BasisFactor`, `VolatilityFactor`, the three IR correlations and the two
  CRR lambda thresholds; the conventions `DaycountConvention` (ACTUAL) and
  `IRBucketOffset` (TRUE); and the 26 rows of the supervisory-factor table,
  from the key to the regimes.
- **Not changed:** `AsOfDate`, `ReportingCcy`, `Regime`, `YearConvention`, `Calendar`, the FX table, the
  Reference column of the factor table, and the alpha overrides on
  NettingSets, which are inputs. A run with an alpha override stays `WHAT-IF`.
- **Confirmation:** it lists what will be overwritten, the value now and in
  the set, with **Cancel** as the default. When Params already holds the set
  it says so and changes nothing.
- **Write:** through the macros' protection, with no maintenance unlock. A
  failed write puts Params back as it was and checks it, as **Commit import**
  does. A factor row below the 26 rows of the factor table, right below
  them or further down above the FX table, refuses the restore, which would
  leave it there.
- **Effect:** Results reads `OUT OF DATE` until the next run, and the
  evidence export refuses until then. Automation calls
  `RestoreRegulatoryParameters_Silent`, which returns a result line.

**Sheet help** (#988) runs `ShowSheetHelp` on the active sheet: a message box
gives what the sheet is for, how to fill or read it and where its figures
come from, the text `SheetHelpText` holds for the sheet's CodeName, with the
sheet's name in its title. It changes nothing and leaves the user on the
sheet. The sheets carried a Help button for this from #863 to #988; the
Ribbon is now the only way to the help, so with macros disabled there is
none, as before.

**K-SACCR Desktop** (#861; called Desktop preview before #905) helps start
`desktop/preview/ksaccr_desktop_preview.py`, a mock-up of a desktop
application, not completed and not continued after 1.3.7, on the five CRE99 examples; the preview reads no workbook data. The
workbook starts no program: managed endpoints block Office macros that do
(decided on 2026-11-30). The launcher of the checkout, run by the user, starts it
([`desktop/preview/README.md`](../../desktop/preview/README.md)):

- **Checkout.** The first of: the folder in the environment variable
  `KSACCR_HOME`; the folder stored in the workbook by an earlier choice (the
  hidden workbook name `ksDesktopCheckout`); the folder of the workbook or a
  folder above it; a folder the user picks, which is then stored. Before the
  folder picker opens, a message says which folder to choose and why: the
  repository cloned or unpacked, with the desktop, docs, src and tests folders,
  asked only once (decided on 2026-11-30); Cancel stops there. A folder is a
  checkout when it holds `desktop\preview\ksaccr_desktop_preview.py`. Every
  path is absolute, so Excel's current folder plays no part.
- **Clipboard and message.** The full path of the launcher
  `desktop\preview\Start-Desktop-Preview.cmd`, without quotes, is put on the
  clipboard the way Excel copies a cell: cell `G1` of the hidden `Lists` sheet
  holds it as text and is copied. A message box gives the path and says to paste
  it in the File Explorer address bar or in Run (Windows+R) and press Enter,
  before working in Excel again, since Esc or an edit there empties the
  clipboard (decided on 2026-11-30). No form, COM object or Windows API is used. A checkout without the launcher, an older
  one, is told to update.
- **Launcher.** It finds the checkout from its own folder, runs
  `.venv\Scripts\python.exe` on the script with `--check` (exit code 0 ready,
  2 PySide6 missing, 3 demo data missing), says what to install when something
  is missing and waits for a key, and otherwise starts the preview with
  `pythonw.exe`, without a console, and closes. Excel stays usable while the
  preview is open. An error while the preview starts is written to
  `%TEMP%\K-SACCR_desktop_preview.log` and shown in a message of the preview.

[SECURITY.md](../../SECURITY.md) describes the launcher and its trust boundary.

`ksRunSplit`, `ksImportMenu`, `ksTemplatesMenu`, `ksReconImportMenu` and `ksReconClearMenu` hold the controls above
and call no macro themselves. The Templates menu writes blank CSV templates
or the import specification; **Export evidence** writes the evidence CSV of a
run, and **Export report** a formatted report of the same run, as a PDF or an
XLSX workbook, for a reviewer who reads results ([`REPORT.md`](REPORT.md)).
They are different operations.

## 🗺️ Navigation

Each entry calls `RibbonGoTo`, which activates the sheet with that CodeName.
A renamed sheet tab therefore cannot break an entry. The primary click of
**Go to** (`ksGo`) opens Home.

| Section | Control ID | Label | Sheet CodeName |
| --- | --- | --- | --- |
| — | `ksGo` | Go to | `shHome` |
| Start | `ksGoCover` | Cover | `shCover` |
| Start | `ksGoHome` | Home | `shHome` |
| Inputs | `ksGoParams` | Params | `shParams` |
| Inputs | `ksGoCounterparties` | Counterparties | `shCounterparties` |
| Inputs | `ksGoNettingSets` | NettingSets | `shNettingSets` |
| Inputs | `ksGoTrades` | Trades | `shTrades` |
| Staging | `ksGoImportNettingSets` | Import_NettingSets | `shImportNettingSets` |
| Staging | `ksGoImportTrades` | Import_Trades | `shImportTrades` |
| Outputs | `ksGoDashboard` | Dashboard | `shDashboard` |
| Outputs | `ksGoReports` | Reports | `shReports` |
| Outputs | `ksGoResults` | Results | `shResults` |
| Outputs | `ksGoLimits` | Limits | `shLimits` |
| Outputs | `ksGoHedgingSets` | HedgingSets | `shHedgingSets` |
| Outputs | `ksGoBuckets` | Buckets | `shBuckets` |
| Outputs | `ksGoTradeCalc` | TradeCalc | `shTradeCalc` |
| Outputs | `ksGoChecks` | Checks | `shChecks` |
| Outputs | `ksGoRunHistory` | RunHistory | `shRunHistory` |
| Outputs | `ksGoResultsHistory` | ResultsHistory | `shResultsHistory` |
| Reconciliation | `ksGoBankNettingSets` | BankNettingSets | `shBankNettingSets` |
| Reconciliation | `ksGoReconciliation` | Reconciliation | `shReconciliation` |
| Reconciliation | `ksGoBankTrades` | BankTrades | `shBankTrades` |
| Reconciliation | `ksGoTradeReconciliation` | TradeReconciliation | `shTradeReconciliation` |
| Reconciliation | `ksGoReconSummary` | ReconSummary | `shReconSummary` |
| COREP | `ksGoCorepExposuresAll` | C_34.02.a(0001) | `shC3402aAll` |
| COREP | `ksGoCorepExposuresNoCCP` | C_34.02.a(0002) | `shC3402aNoCCP` |
| COREP | `ksGoCorepMethodsAll` | C_34.02.b(0001) | `shC3402bAll` |
| COREP | `ksGoCorepMethodsNoCCP` | C_34.02.b(0002) | `shC3402bNoCCP` |
| COREP | `ksGoCorepRiskSACCR` | C_34.03(0001) | `shC3403SACCR` |
| COREP | `ksGoCorepRiskSimplified` | C_34.03(0002) | `shC3403Simple` |
| COREP | `ksGoCorepTopTwenty` | C_34.06 | `shC3406` |
| COREP | `ksGoCorepCCPs` | C_34.10 | `shC3410` |
| Reference and tests | `ksGoCalculator` | Calculator | `shCalculator` |
| Reference and tests | `ksGoTestCatalogue` | TestCatalogue | `shTestCatalogue` |
| Reference and tests | `ksGoFormulaTest` | FormulaTest | `shTests` |
| Reference and tests | `ksGoBaselVsCRR` | Basel_vs_CRR | `shBaselVsCRR` |
| Reference and tests | `ksGoReadme` | README | `shReadme` |
| Navigate group | `ksDashboard` | Dashboard | `shDashboard` |
| Reconciliation group, Open | `ksReconBankNettingSets` | BankNettingSets | `shBankNettingSets` |
| Reconciliation group, Open | `ksReconReconciliation` | Reconciliation | `shReconciliation` |
| Reconciliation group, Open | `ksReconBankTrades` | BankTrades | `shBankTrades` |
| Reconciliation group, Open | `ksReconTradeReconciliation` | TradeReconciliation | `shTradeReconciliation` |
| Reconciliation group, Open | `ksReconReconSummary` | ReconSummary | `shReconSummary` |
| History group | `ksHistoryRunHistory` | RunHistory | `shRunHistory` |
| History group | `ksHistoryResultsHistory` | ResultsHistory | `shResultsHistory` |
| COREP group | `ksCorepExposuresAll` | C_34.02.a(0001) | `shC3402aAll` |
| COREP group | `ksCorepExposuresNoCCP` | C_34.02.a(0002) | `shC3402aNoCCP` |
| COREP group | `ksCorepMethodsAll` | C_34.02.b(0001) | `shC3402bAll` |
| COREP group | `ksCorepMethodsNoCCP` | C_34.02.b(0002) | `shC3402bNoCCP` |
| COREP group | `ksCorepRiskSACCR` | C_34.03(0001) | `shC3403SACCR` |
| COREP group | `ksCorepRiskSimplified` | C_34.03(0002) | `shC3403Simple` |
| COREP group | `ksCorepTopTwenty` | C_34.06 | `shC3406` |
| COREP group | `ksCorepCCPs` | C_34.10 | `shC3410` |
| Help group | `ksHelpReadme` | README | `shReadme` |
| Help group | `ksHelpChecks` | Checks | `shChecks` |

`shHome` is the Home sheet (#330), the second sheet of the workbook, after the Cover. `RibbonGoTo` reports a target sheet the
workbook does not have and changes nothing, so an entry can never act on
another sheet or workbook.

<a id="navigation-bar"></a>

**Navigation bar (#615).** Every sheet of the template but the Cover (#1038)
also carries this menu as a bar of linked shapes in column A, which is frozen, so the bar works
with macros disabled. Its sections, their order, the sheet labels and the
tooltips come from this menu, in its order, with two placements:

- **Start** (Home) and **Inputs** are the bar's top block, from row 1, within
  the frozen rows: Home is at the top of the bar, and the block stays in view
  when the sheet scrolls in either direction. Every sheet freezes at least its
  first four rows, which hold the block as they are: no row is made taller for
  it (#798, requested on 2026-11-26).
- The other sections follow from the first row below the frozen rows; that
  block scrolls with the rows.

The current sheet is highlighted and not linked, and the bar is not printed.

A small triangle at the far left of B1, in the title band, hides and shows
the bar on the sheet itself (#777), as the toggle below does, one at a time
in the same place, both running `M_Main.ToggleNavigationBar`: ◀
(`NavBarHide`) while the bar is shown, ▶ (`NavBarShow`, saved hidden) while
it is hidden. Only column A is hidden: column B, a 2-wide margin, stays in
view with the triangle, and columns A and B are frozen on every sheet. The
titles sit in C1 and C2, without indent, right of the freeze line. With
macros disabled the triangles do nothing.

`tools/navigation_bar.py` draws the bar and the triangles into the template (`--write`), and
the `navigation-bar` gate of `tools/check.py` fails when the template's bar
no longer matches this menu.

## 🔀 Toggles

Each toggle calls `RibbonToggle` when clicked and `RibbonGetPressed` for its
state.

| Control ID | Label | Keytip | Pressed when |
| --- | --- | --- | --- |
| `ksNavigationBar` | Navigation bar | B | The navigation bar is shown |

**Navigation bar** (#620) shows or hides the
[navigation bar](#navigation-bar) on every sheet at once: column A and the
bar's two shape groups, `NavBarTop` and `NavBar`, and the triangle of row 1 that
matches the new state (#777). Every sheet changes, so the
layout stays the same from sheet to sheet, and the sheets stay protected: the
macros change them through their user-interface protection. Its state is read
from the workbook (`M_Main.NavigationBarShown`: column A of Home
is not hidden), so the toggle is right also after a VBA state reset.

Hiding the bar lasts for the session only. The workbook is always saved with
the bar shown: `ThisWorkbook` shows it before every save and hides it again
after (`NavigationBarBeforeSave`, `NavigationBarAfterSave`), keeping the
`Saved` flag, so hiding or showing the bar never asks the user to save.
Excel raises no after-save event when a save does not happen, as when the
Save As dialog is cancelled, so the hide is also scheduled for when Excel is
idle again (`Application.OnTime`); the after-save handler cancels it when it
runs first, with the name it was scheduled with, which a Save As does not
change. A
workbook opened with macros disabled therefore always has its bar, whose
links work without macros. `ToggleNavigationBar` flips the state from the
Macros dialog; automation calls `SetNavigationBar_Silent(Shown)`, which
returns a result line. Both refresh the tab like the toggle, so the toggle
follows a change made outside the Ribbon. The save handlers do not: a
refresh scheduled while the workbook closes would make Excel reopen it.

## 🚦 Status

Each label calls `RibbonGetLabel`, which only reads a status cell.

| Control ID | Reads | Shows |
| --- | --- | --- |
| `ksStatusResults` | Results C5 | `Results: CURRENT` when the inputs are unchanged since the last run, `Results: OUT OF DATE` when they changed, `Results: NONE` before any run, `Results: UNKNOWN` for any other text in the cell |
| `ksStatusNettingSets` | Import_NettingSets D7 | `NettingSets staging: ` and the status: `EMPTY`, `LOADED`, `EDITED`, `VALID`, `INVALID`, `OUT OF DATE` or `COMMITTED` |
| `ksStatusTrades` | Import_Trades D7 | `Trades staging: ` and the same statuses |

A staging sheet whose status name is missing shows `unavailable` after its
prefix, and a label whose cell cannot be read, or that is asked for while
another state callback runs, shows `Status unavailable`.

`EDITED` results are not shown: detecting them means recomputing the output
fingerprint, which a Ribbon callback must not do. The evidence export still
refuses edited results on its own.

## ⏳ Progress

<a id="progress"></a>

**Progress in the status bar (#807).** The long commands say what they are
doing in Excel's status bar, at the bottom of the window, while they run:
the command, a bar of 20 blocks, one per 5% done, the percentage and the
step, for example `K-SACCR - Import Trades  ███████░░░░░░░░░░░░░  36%  Trades.csv: checking record 14000 of 40000`.

| Command | Steps |
| --- | --- |
| **Run** (and Validate inputs) | Withdrawing the previous outputs; the engine, 80% of the bar: loading the inputs, each trade, the hedging sets, the netting sets, Buckets and HedgingSets, Checks; then the reconciliations and the Dashboard |
| **Import CSV** (NettingSets, Trades, Counterparties and the two bank files) | Reading and checking the file, 90% of the bar, record by record; then writing its records to the sheet |
| **Commit import** | Reading the staged rows; writing each input sheet; formatting its rows, column by column (#811); reading them back (#814) |
| **Export evidence** | Checking the run, then writing the evidence, with screen updating off so that the sheets do not flicker (#814) |
| **Validate staging** | The rows of Import_NettingSets, then of Import_Trades, row by row; the legs against their netting sets; Params; writing Checks and marking the cells |
| **Export report** | One step per section of the report (Run, Dashboard, Charts for a PDF, Totals, Results, Checks, each reconciliation made) and the save; the Charts step names the chart being pictured |
| The Check macros (`CheckTradesCsv`, ...) | Reading and checking the file, record by record |

- The bar reaches 100% when the command is done. It stays while the final
  message is shown, and the status bar is given back to Excel when the
  message is closed; a failure gives it back too.
- Excel paints the status bar while the command runs (`DoEvents`). It then
  takes no keyboard or mouse input, so that no cell can be edited while a
  sheet is being written; the input is given back before every message and
  question. A command started meanwhile is refused, as the operation holds
  the guard of M_Main.
- The CSV reader and the engine stay in the core layer, which calls
  nothing outside it: they report how far they are to an object they are
  given, late bound, and M_Main gives them `ThisWorkbook`, whose
  `ReportProgress` writes the status bar. The silent entry points
  (`RunSACCR_Silent`, `ImportCsv_Silent`, `ExportReport_Silent`, ...) and
  the tests give them nothing and show nothing.
- The text is `CORE_Util.ProgressText`, which `TEST_MainState` checks
  (`progress.text`). The status bar is written when the percentage changes,
  and for a new step alone at most every quarter of a second, so that a
  long loop is not slowed down; that rule is `CORE_Util.ProgressWriteDue`,
  checked by `progress.write`.

## ✅ Enabled states

Every command and the Navigation bar toggle call `RibbonGetEnabled` (#216);
the Go to menu, its entries and the Status labels have no enabled state and
stay available, also while an operation runs. Like the labels, it reads
only the busy flag of `M_Main` (`OperationRunning`), Results C5 and the two
staging status cells; it never calculates or writes. The pure function
`EnabledFor` holds the table, and `TEST_MainState` checks it. The macros
enforce the same rules again, whatever the Ribbon shows.

| Control | Enabled when |
| --- | --- |
| Every command and toggle | No operation is running |
| `ksValidateStaging` | A staging sheet holds rows: its status is not `EMPTY` |
| `ksCommitImport` | A staging sheet reads `VALID` |
| `ksExportEvidence`, `ksExportReport`, `ksRecordRun` | Results C5 says the inputs are unchanged since the last run: not `OUT OF DATE` and not `NONE`. The two exports refuse in the same cases, so they share the rule; Record run shares it, and refuses results that are edited when it is clicked (#832) |
| Every other control, `ksNavigationBar` included | Always, apart from a running operation |

A status that cannot be read enables its control, and so does an error or a
call made while another state callback runs: a control is never disabled on a
guess, and the macro decides. The states carry no colour; the Status labels
give the state in words.

**Refresh.** The tab reads its labels and states again:

- after every operation, once Excel is idle (`Application.OnTime`), so that
  the labels read Results C5 after its recalculation: a command run from the
  Ribbon, a staging button or the Macros dialog, and the change and activation
  handlers of the staging sheets (`M_Main.RibbonStateChanged`, not in silent
  mode or while Excel is hidden, as under automation);
- after the navigation bar is shown or hidden from the Ribbon, the Macros
  dialog or automation (`M_Main.ShowNavigationBar`,
  `M_Main.SetNavigationBar_Silent`), under the same conditions;
- after any cell edit in the workbook, once Excel is idle, since an input
  edit recalculates Results C5 (`ThisWorkbook.Workbook_SheetChange`);
- when the workbook or one of its sheets is activated, so switching
  workbooks refreshes it (`ThisWorkbook`);
- when the workbook is reopened in a running Excel, as Excel loads the tab
  again.

**After a VBA state reset.** An unhandled error or a code edit clears the
Ribbon object `RibbonOnLoad` kept. `RibbonOnLoad` therefore also stores the
object's pointer, with the window handle of this Excel session, in the hidden
workbook name `ksRibbonPointer`. After a reset, `RefreshRibbon` rebuilds the
object from that pointer with `RtlMoveMemory` of `kernel32`, a function that
is part of Windows; nothing is installed. The pointer is used only when the
handle is this session's; a negative pointer, as 32-bit Excel can have, is
read back as written. The name never marks the workbook as changed: it is
written with the `Saved` flag kept. It never reaches the file either:
`ThisWorkbook` removes it before every save and puts it back after
(`HidePointer`, `ShowPointer`), so a workbook never opens with the pointer of
an earlier session. Without a usable pointer the tab is simply not refreshed
until the workbook is reopened; the commands still work.
`?M_Ribbon.RibbonLoaded()` in the Immediate window tells whether the session
holds or can recover the object.

## 🔌 Callbacks

All callbacks live in one standard module, `src/workbook/M_Ribbon.bas`
(#215, #216, #329, #620), with the signatures Office requires:

```vb
Public Sub RibbonOnLoad(ByVal Ribbon As IRibbonUI)
Public Sub RibbonAction(ByVal Control As IRibbonControl)
Public Sub RibbonGoTo(ByVal Control As IRibbonControl)
Public Sub RibbonGetEnabled(ByVal Control As IRibbonControl, ByRef ReturnedVal)
Public Sub RibbonGetLabel(ByVal Control As IRibbonControl, ByRef ReturnedVal)
Public Sub RibbonToggle(ByVal Control As IRibbonControl, ByVal Pressed As Boolean)
Public Sub RibbonGetPressed(ByVal Control As IRibbonControl, ByRef ReturnedVal)
```

`IRibbonUI` and `IRibbonControl` come from the Microsoft Office Object
Library, already one of the workbook's four references. The control-to-macro
and control-to-sheet maps, the state table (`EnabledFor`) and the pointer's
format (`PointerText`, `PointerFromText`) are pure functions, so that tests
can check them against this contract; `IRibbonControl` cannot be created from
VBA. No
callback raises to Excel: a control with no command, or a command whose
macro `RibbonAction` does not call, is reported in a message box and runs
nothing.
