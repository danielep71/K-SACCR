<div align="center">

# 📦 Installation and Developer Setup

### Set up, build, validate and upgrade K-SACCR in Excel

[![Release](https://img.shields.io/badge/Release-1.3.8-2ea44f?style=flat-square)](#current-status)
[![Checks](https://img.shields.io/badge/Checks-python_tools%2Fcheck.py-0969da?style=flat-square)](#run-the-checks)
[![Security](https://img.shields.io/badge/Security-Private_policy-d73a49?style=flat-square)](SECURITY.md)

<br>

**One identifiable commit · Clean import · Compile · Validate · Preserve caller state**

</div>

---

This document is authoritative for **developer setup, import, upgrade and
removal**. Contribution workflow is owned by
[`CONTRIBUTING.md`](CONTRIBUTING.md), vulnerability handling by
[`SECURITY.md`](SECURITY.md), and publication by [`RELEASING.md`](RELEASING.md).

> [!IMPORTANT]
> VBA executes with the user's Office permissions. Review the exact source,
> follow organizational macro policy, and never enable macros in an untrusted
> workbook.

<a id="current-status"></a>

## 🧭 Current status

The current release is **1.3.8**, tagged `v1.3.8`; its
[GitHub Release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.8)
carries a built production workbook ([released workbook](#released-workbook))
and an example workbook. 1.3.8 is the last public release. The workbook is built
from the macro-free template `src/workbook/SACCR_Template.xlsx` and the VBA in
`src/` (engine, worksheet functions, sheet macros) and `tests/modules/`
(regression harness and test suites).

| Topic | Status |
| --- | --- |
| VBA source layout | Defined in [`docs/REPOSITORY_STRUCTURE.md`](docs/REPOSITORY_STRUCTURE.md) |
| Import/export conventions and host support | Defined below and in [`docs/VBA_HOUSE_STYLE.md`](docs/VBA_HOUSE_STYLE.md) |
| Test suites | `tests/modules/`: the harness `TEST_Harness`, sixteen suites (`TEST_Formulas`, `TEST_MainState`, `TEST_Cases`, `TEST_InputValidation`, `TEST_Aggregation`, `TEST_Invariants`, `TEST_Calculator`, `TEST_Reconcile`, `TEST_CsvReader`, `TEST_Import`, `TEST_FormulaRandom`, `TEST_Dashboard`, `TEST_Corep`, `TEST_Report`, `TEST_ReportViews`, `TEST_Buttons`), the shared suite lifecycle `TEST_Kit`, the shared case runner `TEST_CaseRunner`, `TEST_Suite`, which runs the harness and every suite, and the benchmark `TEST_Benchmark`, which is not a suite; see [running the harness](#running-the-harness) |
| Excel evidence | Record and validator defined in [`docs/EXCEL_EVIDENCE.md`](docs/EXCEL_EVIDENCE.md) |
| Released versions | 1.3.8 (2027-01-03), tag `v1.3.8`; 1.3.7 (2026-12-31), tag `v1.3.7`; 1.3.6 (2026-12-29), tag `v1.3.6`; 1.3.5 (2026-12-08), tag `v1.3.5`; 1.3.0 (2026-11-28), tag `v1.3.0`; 1.2.0 (2026-11-07), tag `v1.2.0`; 1.1.0 (2026-11-05), tag `v1.1.0`; 1.0.2 (2026-10-23), tag `v1.0.2`; 1.0.1 (2026-10-18), tag `v1.0.1`; 1.0.0 (2026-10-17), tag `v1.0.0` |

## 🧰 Prerequisites

| Tool | Needed for |
| --- | --- |
| Git | Cloning and all repository work |
| Python 3.10 or later | `python tools/check.py`; standard library only, no packages |
| Node.js 20 or later | `python tools/check.py`: the `issue-config` gate and its tests validate the label catalogue with `.github/scripts/labels-sync.mjs` |
| Microsoft Excel for Windows | Importing, compiling and running the VBA; see [supported hosts](#supported-hosts) |
| Windows PowerShell, as shipped with Windows | `tools/Sync-SACCR-VBA.cmd`, which runs `tools/Sync-SACCR-VBA.ps1` through `powershell.exe`; not needed to import the VBA by hand |

<a id="supported-hosts"></a>

## 🖥️ Supported hosts

Decided on 2026-10-06 in issue #4.

| Host | Support level |
| --- | --- |
| Microsoft 365 or Excel 2016 and later, **Windows, 64-bit** | Supported target |
| Same versions, Windows, 32-bit | Best effort: kept compiling, not certified |
| Excel for Mac, Excel for the web, Excel 2013 and earlier | Not supported |

**References:** only the four defaults of a new workbook: *Visual Basic For
Applications*, *Microsoft Excel 16.0 Object Library*, *OLE Automation* and
*Microsoft Office 16.0 Object Library*. Adding any other reference needs an
issue and an update to this section.

**Evidence:** this table is a support **commitment**, not a test result. Host
evidence is recorded per change under [Validation record](#validation-record),
or as an evidence bundle bound to a commit as described in
[`docs/EXCEL_EVIDENCE.md`](docs/EXCEL_EVIDENCE.md).

<a id="portfolio-size"></a>

### Portfolio size

Measured with the [benchmark](#benchmark) on 2026-10-17, on the
supported 64-bit Windows host (#291): every leg was used and every netting
set was `VALID` at each size.

| Legs | Netting sets | Writing the inputs | Engine run |
| ---: | ---: | ---: | ---: |
| 1,000 | 2 | 0.04 s | 0.31 s |
| 10,000 | 20 | 0.28 s | 1.62 s |
| 50,000 | 100 | 1.85 s | 8.50 s |
| 500,000 | 1,000 | 15.58 s | 113.93 s |
| 1,000, used range inflated to row 105,005 | 2 | 0.03 s | 1.79 s |

- The engine has no fixed trade limit: 500,000 legs, calculated in under two
  minutes, is the largest size measured, not a cap. The run time grows about
  linearly with the legs (0.16 to 0.23 ms per leg here), and memory with it.
  Times depend on the machine.
- The 500,000-leg run used the benchmark at `8d14e30`, which differs from
  the merged module only in restoring the sheets' used range between
  scenarios; its used-range scenario, distorted by that leftover range, is
  not reported. The used-range row comes from the run of the merged module,
  in which 1,000 legs took 0.33 s without the stray row.
- These timings were measured on the five-class mix of #291: interest
  rates, FX, credit, equity and commodities. The benchmark now adds an
  other-risks leg to every 21 legs (#309); on that six-class mix it
  measured, on the same host on 2026-10-17 with the benchmark at `beff699`,
  1,000 legs in 0.06 s and 0.49 s (writing, engine run), 10,000 legs in
  0.34 s and 1.84 s, and 1,000 legs with the used range inflated to row
  105,005 in 0.03 s and 2.10 s, every leg used and every netting set
  `VALID`. The 50,000- and 500,000-leg sizes have not been rerun on it.
- The timings measure the engine: reading the inputs, calculating and
  writing all its outputs (TradeCalc, Buckets, HedgingSets, Results, Checks
  and the run information). They do not include what **Run SA-CCR** does
  around it, such as the reconciliation against bank figures, nor the
  evidence export. Those whole steps are timed by the phase benchmark (#917):
  on 2026-12-24, on the supported host, **Run SA-CCR** took 3.1 s at 1,000
  legs, 17.8 s on the pseudo-real portfolio (18,159 legs), 44.6 s at 50,000
  and 90.6 s at 100,000 legs, with Excel peaking at 3.5 GB; the import, the
  exports and Record run are timed too
  ([record](docs/excel-runs/2026-12-24-benchmark-46a301a.md)). On 2026-12-25
  **Export report** to an `.xlsx` took 9.8 s on the pseudo-real portfolio and
  47.5 s at 100,000 legs, down from 66.8 s and 328.8 s (#1055,
  [record](docs/excel-runs/2026-12-25-benchmark-d6f5e99.md)).
- The template's dropdowns, input validation and highlight of a repeated ID
  cover rows 5 to 100,004 on `Trades` and 5 to 10,004 on `NettingSets` (the
  limits of their CSV files), and rows 5 to 204 on `Counterparties`. The input
  formats are set on whole columns; the dates of `Trades` (End date and
  Maturity date) are formatted as dates to row 5,005, and a **Commit import**
  gives every row it writes the format of the first data row. Rows below these
  ranges are read and calculated the same way, but are entered without
  dropdowns or validation messages.
- A used range that reaches far below the data slows every run: the engine
  scans to its last row. Delete stray rows far below the last trade (deleting
  the cells, not only their contents) and save the workbook.

<a id="released-workbook"></a>

## 📦 Released workbook

The [1.3.8 release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.8)
carries `K-SACCR_1.3.8.xlsm`, a **production** workbook: the template and the
engine and sheet macros of `src/` at `v1.3.8`, without the test modules. It
holds the demonstration portfolio of the template.

The release also carries `K-SACCR_1.3.8_pseudo-real_example.xlsm`, the same
workbook with the invented portfolio of
[`examples/pseudo-real`](examples/pseudo-real/README.md) imported and run, to see
the reports, history, limits and reconciliations at a bank's scale. Check it in
the same way, under its own name; work in the first one.

1. Download `K-SACCR_1.3.8.xlsm` and `SHA256SUMS.txt` from the release.
2. Check the workbook's SHA-256 in PowerShell, in the download folder:

   ```powershell
   Get-FileHash .\K-SACCR_1.3.8.xlsm -Algorithm SHA256
   ```

   The hash must equal the line for `K-SACCR_1.3.8.xlsm` in `SHA256SUMS.txt`
   (letter case aside). If it differs, delete the file.

   The hash shows the file is the one the release lists; the signature also
   shows the release was signed by this repository. Each file of the release
   has a Sigstore signature, `<file>.sigstore.json`, made by the workflow
   **Sign release assets** with no long-lived key. To check it, install
   [cosign](https://docs.sigstore.dev/cosign/system_config/installation/),
   download `K-SACCR_1.3.8.xlsm.sigstore.json` and run, in PowerShell:

   ```powershell
   cosign verify-blob .\K-SACCR_1.3.8.xlsm --bundle .\K-SACCR_1.3.8.xlsm.sigstore.json `
     --certificate-oidc-issuer https://token.actions.githubusercontent.com `
     --certificate-identity-regexp '^https://github\.com/danielep71/K-SACCR/\.github/workflows/release-signing\.yml@refs/(heads/main|tags/v[0-9]+\.[0-9]+\.[0-9]+)$'
   ```

   It must print `Verified OK`; otherwise delete the file. The same command
   checks the user manual and `SHA256SUMS.txt` with their own bundles.
3. Windows marks a downloaded file as coming from the internet, and Office
   then blocks its macros. If your organization's macro policy allows it,
   right-click the file → **Properties** → tick **Unblock** → **OK**, or run
   `Unblock-File .\K-SACCR_1.3.8.xlsm`. Do this only after the hash check.
4. Open the workbook and enable macros as your policy allows.

To run the test suites, build a **development** workbook from source instead,
as below; the tests write to the input and output sheets.

<a id="get-the-source"></a>

## 📥 Get the source

Use a **Git clone**:

```sh
git clone https://github.com/danielep71/K-SACCR.git
cd K-SACCR
git switch --detach v1.3.8
```

`v1.3.8` is the last released source; what `main` holds after it changes no
calculation, VBA or template.

Do not use **Code → Download ZIP**. `.gitattributes` excludes repository
plumbing such as `.gitattributes`, `.gitignore` and `.editorconfig` from GitHub
archives, so a ZIP is not a complete checkout and the checks will not behave as
documented.

A clone checks VBA files out with the CRLF line endings the VBE expects. Do not
download individual modules through GitHub's **Raw** view: it serves the LF
form stored in Git.

<a id="run-the-checks"></a>

## ✅ Run the checks

From the repository root:

```sh
python tools/check.py
```

All gates must pass. Reports and logs are written to the ignored
`test-results/` directory. Before pushing a committed candidate, the stricter
form also requires a clean tree:

```sh
python tools/check.py --ci
python tools/check.py --ci --base <base-sha>   # for a pull request's full range
```

Optional label-catalogue checks are in [`docs/GOVERNANCE.md`](docs/GOVERNANCE.md#labels).
The **Repository integrity** job in CI also runs Ruff, mypy and actionlint,
which `check.py` does not; [GitHub Actions](tools/README.md#github-actions)
shows how to run Ruff and mypy locally.

The gates are described in [`tools/README.md`](tools/README.md). They are static
checks: they never compile VBA or run Excel.

<a id="importing-vba-into-excel"></a>

## 📂 Importing VBA into Excel

The layout and file conventions are defined in
[`docs/REPOSITORY_STRUCTURE.md`](docs/REPOSITORY_STRUCTURE.md) and
[`docs/VBA_HOUSE_STYLE.md`](docs/VBA_HOUSE_STYLE.md#export-compatibility).

### Building a workbook from source

1. Start from one exact commit in a Git checkout, so `.bas`, `.cls` and `.frm`
   files have CRLF line endings. Never mix components from different commits.
2. Open `src/workbook/SACCR_Template.xlsx` from the checkout and save it with
   **File → Save As** as **Excel Macro-Enabled Workbook (`.xlsm`)** outside the
   checkout, or in an ignored location such as `test-results/`. The template
   holds the 36 visible sheets and the hidden Lists sheet (#863), named ranges, formulas, the rounded shapes that act as the buttons of the sheets and
   the Ribbon part, and no VBA. Built
   workbooks are never committed.

   Instead of this step and the manual import in steps 4 and 5,
   double-click `tools/Sync-SACCR-VBA.cmd`: started without a workbook, it
   saves the template as `test-results\K-SACCR_Development.xlsm`, replacing
   an earlier one, and fills it as a development workbook, sheet code
   included, so the sheets and the code come from the same commit. Then
   continue with step 6.

   To synchronize a workbook you saved yourself, drag it onto
   `tools/Sync-SACCR-VBA.cmd`, or pass its path to the launcher; its sheets
   are kept as they are. It first asks which workbook you are building:
   **P**roduction, with the engine, the worksheet functions, the command
   macros and the Ribbon callbacks, or **D**evelopment, which adds every test module of
   `tests/modules/`. The two component sets are listed in
   `tools/vba-projects.json`. Build a production workbook to calculate and a
   development workbook only to run the tests, which write to the input and
   output sheets. It then asks whether to fill the worksheet and
   `ThisWorkbook` document modules as well: answer Y when building from the
   template (they hold only `Option Explicit`, except the two staging
   sheets', which show `EDITED` after a manual change and refresh their
   status when activated, and `ThisWorkbook`'s, which refreshes the Ribbon
   tab and keeps the navigation bar and the Ribbon's pointer right across a
   save). It needs Excel's
   **Trust access to the VBA project object model** setting; see
   [local VBA synchronization](tools/README.md#local-vba-synchronization).
3. Open the VBE (**Alt+F11**) and check **Tools → References** shows only the
   four default references listed under [supported hosts](#supported-hosts).
4. Import with **File → Import File**, in this order:
   1. every file in `src/core/`;
   2. every file in `src/classes/` (none at present);
   3. every file in `src/modules/`;
   4. every standard module (`.bas`) in `src/workbook/`, currently
      `M_FormulaTest`, `M_Main` and `M_Ribbon`;
      the `.cls` document modules there are pasted, not imported (step 5);
   5. every `.frm` in `src/forms/` (none at present; its `.frx` loads with it;
      never import a `.frx`);
   6. for a development workbook only: every module in `tests/modules/`.

   Current components, in import order. Within each folder the order is
   alphabetical by file name, as `tools/Sync-SACCR-VBA.ps1` imports them:

   | # | File | Component | Role |
   | ---: | --- | --- | --- |
   | 1 | `src/core/CORE_Config.bas` | `CORE_Config` | Internal; sheet names, the workbook names of the tables, column numbers, parameter codes and error numbers |
   | 2 | `src/core/CORE_Corep.bas` | `CORE_Corep` | Internal; computes the cells of the COREP C 34 sheets a run fills from the rows of the output and input sheets (#666); reads no sheet |
   | 3 | `src/core/CORE_CsvReader.bas` | `CORE_CsvReader` | Internal; reads a CSV file of the contract (Trades, NettingSets, Counterparties, BankNettingSets, BankTrades, RunHistory or ResultsHistory) under the [CSV input contract](docs/csv/CSV_CONTRACT.md) and reports its findings; writes nothing |
   | 4 | `src/core/CORE_CsvSchema.bas` | `CORE_CsvSchema` | Internal; the CSV input contract for `CORE_CsvReader`, generated from `docs/csv/contract.json` |
   | 5 | `src/core/CORE_Dashboard.bas` | `CORE_Dashboard` | Internal; computes the blocks of the Dashboard from the rows of the output sheets; reads no sheet |
   | 6 | `src/core/CORE_Engine.bas` | `CORE_Engine` | Internal; calculates EAD per netting set and writes the output sheets |
   | 7 | `src/core/CORE_Export.bas` | `CORE_Export` | Internal; writes the evidence report as CSV text and UTF-8 bytes, and the text of the formatted run report (#259); reads no sheet |
   | 8 | `src/core/CORE_ImportSpec.bas` | `CORE_ImportSpec` | Internal; the CSV import specification page and its example files, generated from `docs/csv/contract.json` |
   | 9 | `src/core/CORE_Reconcile.bas` | `CORE_Reconcile` | Internal; compares a bank's figures with Results and TradeCalc |
   | 10 | `src/core/CORE_Reports.bas` | `CORE_Reports` | Internal; computes the figures of the views of the Reports sheet from the run's totals and the rows of RunHistory: the change against the previous period and the history of the Overview (#834), the figures by counterparty type (#835), the ten largest counterparties (#836) and the limit figures (#837), and the check that the rows of ResultsHistory add up to RunHistory (#1011); reads no sheet |
   | 11 | `src/core/CORE_Util.bas` | `CORE_Util` | Internal; value conversions, keyed lookups and sheet helpers |
   | 12 | `src/modules/SACCR_Formulas.bas` | `SACCR_Formulas` | Public worksheet functions `SACCR_*` (`docs/PUBLIC_API.txt`) |
   | 13 | `src/workbook/M_FormulaTest.bas` | `M_FormulaTest` | The macros of the Randomize inputs and Restore defaults buttons of the FormulaTest sheet and the generator behind them: reproducible random inputs within the sheet's range table, and the shipped inputs back (#165) |
   | 14 | `src/workbook/M_Main.bas` | `M_Main` | Command macros `RunSACCR`, `ValidateInputs`, `ClearOutputs`, `ExportEvidence`, `ExportTradesCsvTemplate`, `ExportNettingSetsCsvTemplate`, `ImportTradesCsv`, `ImportNettingSetsCsv`, `ClearNettingSetsStaging`, `ClearTradesStaging` (#1091), `ValidateStaging`, `CommitImport`, `ExportImportSpecification` and `DownloadClosingPrices`, `RestoreRegulatoryParameters` and `ExportReport` (#259, the formatted run report, Export report on the Ribbon), and `ClearBankNettingSets` and `ClearBankTrades` (#815); the counterparty and bank file commands `ImportCounterpartiesCsv`, `ClearCounterparties`, `ExportCounterpartiesCsvTemplate`, `ImportBankNettingSetsCsv`, `ImportBankTradesCsv`, `ExportBankNettingSetsCsvTemplate` and `ExportBankTradesCsvTemplate`; the run history commands `RecordRun`, `ExportRunHistoryCsv`, `ImportRunHistoryCsv` and `ExportRunHistoryCsvTemplate` (#832), `ExportResultsHistoryCsv`, `ImportResultsHistoryCsv` and `ExportResultsHistoryCsvTemplate` (#1011); the five views of the Reports sheet, `ShowReportOverview`, `ShowReportCounterpartyType`, `ShowReportTop10`, `ShowReportLimits` and `ShowReportNettingSet` (#833); `OpenDesktopPreview` (K-SACCR Desktop, #861), `ShowSheetHelp` (Sheet help on the Ribbon, #988) and `ReportingCurrencyChanged`; `Auto_Open`, which protects the workbook again when a user opens it and gives every visible sheet a zoom of 100% (`ApplyOpeningView`, #726) and opens on the Cover with its macro notice hidden (`OpenOnCover`, #1038), and `ProtectWorkbook`, which does the same from the Macros dialog after maintenance; the navigation bar macros `ShowNavigationBar`, `ToggleNavigationBar` and `NavigationBarShown`, with the save handlers `NavigationBarBeforeSave` and `NavigationBarAfterSave`, and those of the Cover's macro notice, `CoverNoticeShown`, `CoverNoticeBeforeSave` and `CoverNoticeAfterSave` (#1038); the CSV check macros `CheckTradesCsv` and `CheckNettingSetsCsv`; the [automation entry points](#automation-entry-points) `RunSACCR_Silent`, `ValidateInputs_Silent`, `ClearOutputs_Silent`, `ExportEvidence_Silent`, `ExportReport_Silent`, `ExportCsvTemplate_Silent`, `ExportImportSpecification_Silent`, `ReadCsv_Silent`, `ImportCsv_Silent`, `ClearStaging_Silent`, `ImportBankCsv_Silent`, `ClearBank_Silent`, `RecordRun_Silent`, `ExportRunHistory_Silent`, `ImportRunHistory_Silent`, `ExportResultsHistory_Silent`, `ImportResultsHistory_Silent`, `ValidateStaging_Silent`, `CommitStaging_Silent`, `DownloadClosingPrices_Silent`, `RebaseFxTable_Silent`, `RestoreRegulatoryParameters_Silent`, `SetNavigationBar_Silent`, `ResultsStatus` and `StagingValidationCurrent`; the status-cell worksheet functions `ResultsStatusText`, `ReconciliationStatusText` and `TradeReconciliationStatusText`; the change handler of the staging sheets; reads and writes the reconciliation and staging sheets |
   | 15 | `src/workbook/M_Ribbon.bas` | `M_Ribbon` | The callbacks of the K-SACCR Ribbon tab ([contract](docs/workbook/RIBBON.md)): `RibbonOnLoad` keeps the Ribbon object and selects the K-SACCR tab, once more 3 seconds later for an add-in that took it (`ActivateRibbonTab`, #726), `RibbonAction` runs the `M_Main` macro of a command, `RibbonGoTo` opens a sheet, `RibbonToggle` answers the Navigation bar toggle, `RibbonGetEnabled`, `RibbonGetLabel` and `RibbonGetPressed` give the state of the controls; keeps the Ribbon's pointer in a hidden name and recovers it after a VBA state reset with `RtlMoveMemory` of `kernel32` (#216) |
   | 16 | `tests/modules/TEST_Aggregation.bas` | `TEST_Aggregation` | Test suite; row-order independence and offsets; development workbook only |
   | 17 | `tests/modules/TEST_Benchmark.bas` | `TEST_Benchmark` | Benchmark of the engine on large synthetic portfolios; not a suite; development workbook only |
   | 18 | `tests/modules/TEST_Buttons.bas` | `TEST_Buttons` | Test suite; the sheet buttons: places, macros, the pressed look and simulated clicks (#928); development workbook only |
   | 19 | `tests/modules/TEST_Calculator.bas` | `TEST_Calculator` | Test suite; the Calculator sheet against the engine, one trade per case under each regime (#848); development workbook only |
   | 20 | `tests/modules/TEST_CaseRunner.bas` | `TEST_CaseRunner` | Shared runner for the case suites and the benchmark; development workbook only |
   | 21 | `tests/modules/TEST_Cases.bas` | `TEST_Cases` | Generated numerical test cases; development workbook only |
   | 22 | `tests/modules/TEST_Corep.bas` | `TEST_Corep` | Test suite; the COREP C 34 cells against the Python reference portfolios and, after a run, against Results, Clear outputs and a failed run; development workbook only |
   | 23 | `tests/modules/TEST_CsvReader.bas` | `TEST_CsvReader` | Test suite, generated from `tests/csv`; the CSV reader against the reference implementation; development workbook only |
   | 24 | `tests/modules/TEST_Dashboard.bas` | `TEST_Dashboard` | Test suite; every block of the Dashboard against the output sheets, Clear outputs, a failed run and an edited input; development workbook only |
   | 25 | `tests/modules/TEST_FormulaRandom.bas` | `TEST_FormulaRandom` | Test suite; the FormulaTest comparison at scale on reproducible random draws and at branch points; development workbook only |
   | 26 | `tests/modules/TEST_Formulas.bas` | `TEST_Formulas` | Test suite; domain and error contract of the worksheet functions; development workbook only |
   | 27 | `tests/modules/TEST_Harness.bas` | `TEST_Harness` | Regression harness for the worksheet functions; development workbook only |
   | 28 | `tests/modules/TEST_Import.bas` | `TEST_Import` | Test suite; loading a CSV file into the staging sheets and validating them; development workbook only |
   | 29 | `tests/modules/TEST_InputValidation.bas` | `TEST_InputValidation` | Test suite; rejection of malformed inputs; development workbook only |
   | 30 | `tests/modules/TEST_Invariants.bas` | `TEST_Invariants` | Test suite; relations every result must satisfy; development workbook only |
   | 31 | `tests/modules/TEST_Kit.bas` | `TEST_Kit` | Shared suite lifecycle: counts, the SUITE, MODE, CASE, FAILURE and RESULT lines, the restoration check and the refusal of a dirty workbook; development workbook only |
   | 32 | `tests/modules/TEST_MainState.bas` | `TEST_MainState` | Test suite; Excel state and failures of the workbook macros; development workbook only |
   | 33 | `tests/modules/TEST_Reconcile.bas` | `TEST_Reconcile` | Test suite; reconciliation of bank figures with Results; development workbook only |
   | 34 | `tests/modules/TEST_Report.bas` | `TEST_Report` | Test suite; the formatted run report: its text, an XLSX read back, a PDF and the failures that keep an older report; development workbook only |
   | 35 | `tests/modules/TEST_ReportViews.bas` | `TEST_ReportViews` | Test suite; the views of the Reports sheet: the Overview against Results, the Dashboard and RunHistory, Record run and Import, Clear outputs, a failed run and an edited input; development workbook only |
   | 36 | `tests/modules/TEST_Suite.bas` | `TEST_Suite` | Runs every suite and prints a summary (`Test_RunAll`); print routine of the suites; development workbook only |

   The K-SACCR Ribbon tab of the template calls every command through
   `M_Ribbon`. The sheet buttons call `M_Main` macros: the commands of the
   staging, bank, Counterparties and Params sheets, Clear outputs on the
   output sheets, the five view tabs of Reports, and `ToggleNavigationBar` on every sheet; the help of a
   sheet, `ShowSheetHelp`, is on the Ribbon only (#988). The two buttons of the FormulaTest sheet call `RandomizeFormulaTestInputs` and
   `RestoreFormulaTestDefaults` of `M_FormulaTest`, so they work once
   `M_Main`, `M_Ribbon` and `M_FormulaTest` are imported; until then a click shows that Excel
   cannot find the macro.
5. **Document modules** in `src/workbook/` (`ThisWorkbook.cls` and sheet
   modules) cannot be imported: the VBE would create a new class such as
   `ThisWorkbook1`. Instead, open the `.cls` file in a text editor, copy the code
   below the `Attribute` lines, and paste it into the existing `ThisWorkbook` or
   sheet module. Sheet code names must match the file names (the FormulaTest
   sheet keeps the code name `shTests`). The document modules hold only
   `Option Explicit`, except `shImportNettingSets` and `shImportTrades`,
   whose change handler shows `EDITED` on a staging sheet changed by hand and
   whose activation handler refreshes its status (#210), and `ThisWorkbook`,
   whose handlers refresh the Ribbon tab when the workbook, a sheet or a cell
   changes (#216) and, around every save, keep the Ribbon's pointer out of the
   file and save the navigation bar and the Cover's macro notice shown (#620,
   #1038). Without them the workbook calculates, but the Ribbon's labels and
   states lag behind, and a hidden navigation bar and macro notice are saved
   hidden.
6. Run **Debug → Compile VBAProject**; it must complete with no error.
7. Save, close and reopen when a clean session is needed, then run the harness
   and the specific scenario under test.

Do not paste source into arbitrarily named modules: the component name
(`VB_Name`) is part of the contract, and `tools/check_source.py` requires it to
match the file name.

<a id="repeatable-build"></a>

**The build is repeatable.** Nothing is compiled from the source outside Excel:
a build takes the committed template and the VBA text of one commit, and
`tools/Sync-SACCR-VBA.ps1` imports the components that
`tools/vba-projects.json` lists for the mode, in a fixed order, so the same
commit gives the same VBA project. The
[source round trip](docs/EXCEL_EVIDENCE.md#source-round-trip) verifies it:
the VBA exported from the built workbook must match the source of that commit,
component by component, apart from line endings, trailing blank lines, the
letter case that the VBE gives to names, and the attributes Excel writes in
the document modules. Each release runs it in production and development
mode ([`RELEASING.md`](RELEASING.md)). The `.xlsm` file itself is not identical
byte for byte from one save to the next, since Excel writes it; the
`SHA256SUMS.txt` of a release identifies the published file.

### Exporting changes back

1. In the VBE, right-click each changed component → **Export File**, and save
   it over its file in the checkout, in the same folder. For a document module,
   copy its code back into the matching `src/workbook/` file below the existing
   `Attribute` lines instead.
2. Review `git diff`. The VBE silently changes the capitalization of an
   identifier everywhere it appears when one declaration changes case; revert
   case-only changes you did not intend.
3. Run `python tools/check.py`. It verifies placement, `VB_Name`,
   `Option Explicit`, `Option Private Module`, form resources, encoding and
   line endings.
4. Commit. Git stores the files with LF; you do not convert anything by hand.

<a id="running-the-harness"></a>

## ▶️ Running the harness

To run every suite at once, type `Test_RunAll` in the Immediate window
(**Ctrl+G**). It runs `TEST_Harness`, `TEST_Formulas`, `TEST_MainState`,
`TEST_Cases`, `TEST_InputValidation`, `TEST_Aggregation`, `TEST_Invariants`,
`TEST_Calculator`, `TEST_Reconcile`, `TEST_CsvReader`, `TEST_Import`, `TEST_FormulaRandom`, `TEST_Dashboard`, `TEST_Corep`, `TEST_Report`, `TEST_ReportViews` and `TEST_Buttons` in turn and prints only a
summary: one line per suite with its verdict, counts and duration, the failure lines of a suite that
failed, and a final `RESULT=` line with the number of suites passed and
failed. An error raised by a suite counts as its failure and the next suite
still runs. The summary is not Excel evidence: the evidence record needs the
full log of every suite, each run on its own, and checks the summary against
them when it is added (see [`docs/EXCEL_EVIDENCE.md`](docs/EXCEL_EVIDENCE.md)).

Each suite below can also be run alone, with its full log, by typing its entry
point in the Immediate window. A passing run ends with a `RESULT=PASS` line
with `failures=0`; the expected case and check counts of every suite are in
`.github/excel-evidence-policy.json` and in the
[suite table](README.md#test-suites) of the README. The header comment of each
module in `tests/modules/` describes its cases in detail. Every suite except
the harness runs the real engine or writes to the sheets: use a development
workbook.

### Worksheet function harness

```text
TEST_Harness.RunTests
```

Runs the worksheet-function regression cases. It prints a `MODE=NORMAL`
line, the environment, one `CASE=` line per case, the counts and a cleanup
verdict. Anything but `RESULT=PASS` is a failure, including a run that stops
early: the harness requires every case and assertion to run before it can
report `PASS`, and it raises an error after printing a failed result.

`TEST_Harness.RunTestsWithInjectedFailure` runs the same cases with one
deliberately wrong expectation, in `replacement-cost.exact`, and must print
`MODE=INJECTED_FAILURE` and a `RESULT=FAIL` line with `failures=1`, followed
by the suite failure error. `TEST_Harness.RunTestsWithSkippedCase` runs it
without its last case and must print `MODE=SKIPPED_CASE` and
`RESULT=FAIL; completeness=INCOMPLETE`, also followed by the suite failure
error. `TEST_Suite.Certify` runs both as the negative controls of the
evidence record ([negative controls](docs/EXCEL_EVIDENCE.md#negative-controls)).
If a run is interrupted, run
`TEST_Harness.ResetTests` before running again. If another suite was
interrupted, the next suite refuses the workbook (`restore=NOT_RUN`): close
it without saving or rebuild it, or, once it is checked, run
`TEST_Kit.ClearAbortedRun`.

The harness never changes Excel settings. It checks that `Calculation`,
`DisplayAlerts`, `EnableEvents` and `ScreenUpdating` are the same after the run
as before, and reports `cleanup=FAIL` if not.

### Worksheet function contract tests

```text
TEST_Formulas.RunFormulaTests
```

Calls the `SACCR_*` worksheet functions directly and checks their domain and
error contract: an input outside its domain gives an Excel error, never a
runtime error or a misleading number, and boundary values, arrays and ranges
behave as documented. Its last case writes the formulas on a temporary
worksheet and deletes it again. On 32-bit Excel the two `LongLong` checks are
skipped.

### Workbook macro state tests

```text
TEST_MainState.RunMainStateTests
```

Runs the real workbook macros. It checks that **Run SA-CCR**, **Validate
inputs** and **Clear outputs** put calculation mode, events and screen
updating back as they found them; that an operation failure and a cleanup
failure are raised separately and leave the workbook ready for the next run,
with the results of a failed run withdrawn; that the results are reported out
of date after an input edit, also after the Params tables have moved, and not
after a formatting change; that a run in manual calculation recalculates its
inputs first; that every output table is located through the workbook name of
its first header cell (`layout.output-header-names`, #253); and that
`RunSACCR_Silent` restores its silent flag (`silent.flag-preserved`).

The workbook protection is tested too (#421): every sheet and the structure
are protected as the matrix says, a run protects them again after a
maintenance unlock or a reopening without `Auto_Open`, and a sheet a test
makes unwritable stays so.

Some cases make output sheets unwritable, unprotect Params and the workbook
structure, insert a column before the Params tables or
a row above the HedgingSets table, switch the workbook to the 1904 date system
or break the `Checks_Header` name; each change is undone, also after an
unexpected error, and the caller's Excel settings are restored. The last case
leaves the outputs of a normal run.

<a id="numerical-test-cases"></a>

### Numerical test cases

```text
TEST_Cases.RunCaseTests
```

`tests/modules/TEST_Cases.bas` is generated from `tests/fixtures` and
`tests/expected`; never edit it by hand. After changing a JSON file, run
`python tools/generate_case_tests.py` and import the regenerated module with
`tests/modules/TEST_CaseRunner.bas`.

Each case writes its fixture into the NettingSets and Trades rows, the
AsOfDate and ReportingCcy parameters and any parameter the fixture sets, runs
the engine and checks the outputs; the other Params values must be the
template's. At the end the inputs and parameters are written back, the engine
runs once more and Excel settings are restored. The results are counted per
reference class; illustrative results validate nothing.

To see the failure path of any suite run through `TEST_CaseRunner`, arm the
injection on the same Immediate-window line as the suite:

```text
TEST_CaseRunner.InjectFailure: TEST_Cases.RunCaseTests
```

The suite moves the expected value of its first numeric check by ten times its
tolerance plus one, so the comparison must reject it. It prints
`MODE=INJECTED_FAILURE`, an `INJECTED=` line naming the check and one
`FAILURE=` line for it, and ends with `RESULT=FAIL`. The injection applies to
that one suite only. A suite with no numeric check, such as
`TEST_Aggregation`, fails with a message saying so.

### Invalid-input tests

```text
TEST_InputValidation.RunInputValidationTests
```

Needs `TEST_CaseRunner` and a workbook built from the template. It writes
inputs that a JSON fixture cannot express: missing and duplicate IDs,
unreadable dates and codes, Excel error values, broken layout names, values
outside the ranges of the data validation, invalid netting-set terms, economic
trades entered as legs, and the date, IR bucket, FX pair and number-format
conventions. It checks that each rejects the trade, makes the netting set
`INCOMPLETE` or `INVALID`, stops the run, or is accepted with its default or
a warning, and that the run is classified `REGULATORY` or `WHAT-IF` as it
should be. Every patched cell and name, the number format and the date system
are restored.

### Aggregation tests

```text
TEST_Aggregation.RunAggregationTests
```

Needs `TEST_CaseRunner`. It runs the workbook's own portfolio in its row
order, reversed and rotated, and checks that Results is the same each time;
and it checks offsets: two opposite swaps in one bucket offset exactly, and
nothing offsets across currencies, between interest rate and inflation,
across netting sets or credit entities, or between a standard and a basis
hedging set. The inputs are restored.

### Invariant tests

```text
TEST_Invariants.RunInvariantTests
```

Needs `TEST_CaseRunner`. On the workbook's own portfolio it recomputes, from
Results and NettingSets, the relations every result must satisfy: the
aggregate add-on, RC, multiplier, PFE, EAD, the cap of margined netting sets
and the TOTAL row of each regime. It checks that a second run writes identical
outputs, that switching `IRBucketOffset` off makes a CRR netting set with
interest-rate trades `INVALID`, and that the relations catch deliberately
corrupted copies of the outputs. The inputs are restored.

### Calculator tests

```text
TEST_Calculator.RunCalculatorTests
```

Needs `TEST_CaseRunner` and the Calculator sheet of the template. Each case
enters one trade and its netting set on the Calculator and on NettingSets and
Trades, runs the engine under one regime and compares that regime's column of
the Calculator with Results: the status, then RC, the add-on, the multiplier,
PFE and EAD within a relative 1e-9 (#848). The inputs of both sheets are
restored.

### Reconciliation tests

```text
TEST_Reconcile.RunReconcileTests
```

Calls `CORE_Reconcile` with synthetic figures and no sheet, per netting set
and per trade leg: tolerances, amount scale, figures missing on either side,
duplicates, other regimes, withheld netting sets, excluded legs and unusable
rows. It then runs the macros on the workbook's own portfolio and checks the
Reconciliation and TradeReconciliation sheets and their status. Three cases
cover the evidence export: the CSV encoding of each field; in the workbook, an
export that is the same byte for byte when written twice and is refused after
an input, bank-figure or output edit; and a write that fails, or meets a
read-only file, leaving the older file as it was. A last case writes each
blank CSV template, checks it byte for byte against its header line, and
checks that a failed write leaves the older file as it was. The
BankNettingSets and BankTrades tables are put back and the exported files
removed.

### CSV reader tests

```text
TEST_CsvReader.RunCsvReaderTests
```

Generated by `tools/generate_csv_vba.py` from `tests/csv`: reads every CSV
fixture as written, with a byte-order mark and with CRLF line ends, and every
inline case of `tests/csv/cases.json`, through `CORE_CsvReader.ReadCsvBytes`,
and expects exactly the findings the reference implementation
`tools/csv_contract.py` pinned, the same record count and, for an accepted
file, every value as written; read again as staging reads it, whether the
file is readable and how many records it keeps. The cases cover invalid UTF-8, characters
outside the basic plane, spaces and control characters, formula starts,
number forms, digits and magnitudes, dates, keys, quoting, a comma or tab
delimiter and the record and size limits. Six more cases read a fixture from a file in `%TEMP%`, refuse a
file too large from its size, expect `ERR_CSV_READ` for a missing file, a
malformed path and an unknown kind, and check what `M_Main.ReadCsv_Silent`
returns for an accepted and a rejected file. The portfolio cases of
`tests/csv/portfolio.json` go through `CheckPortfolio`, and the staged cases
of `tests/csv/staged.json`, rows as a staging sheet holds them, through
`CheckStagedRecords`, and the context cases of `tests/csv/context.json`,
records judged against a Params context, through `CheckContext`. It touches
no sheet.

### CSV import tests

```text
TEST_Import.RunImportTests
```

Loads synthetic CSV files, written to `%TEMP%` and deleted, into
Import_NettingSets and Import_Trades through `M_Main.ImportCsv_Silent`:
an accepted file; a CRLF file with findings about values, whose records are
loaded as text with their CSV lines, leading zeros, a formula-like comment
and a quoted line break kept, and a blank record left out; a comma-separated
file, a missing file and an unknown kind, which load nothing; a change made
with events off, which refuses a new load until replacement is asked for,
and one made with events on, which shows `EDITED`; a shorter file, which
clears the rows below it; a failure while writing (`gTestFault =
"staging-write"`), which puts the sheet back, a formula in it included; a
value longer than a cell holds, which loads nothing; a formula in the block,
which `StagingFormulaCell` finds; a formula whose value is the text it
replaced, which still refuses a new load; and a header-only file. It then validates
the staging sheets through `M_Main.ValidateStaging_Silent`: staged legs with
an unknown netting set and a notional that is not a number, listed on Checks
with links, marked and reported `INVALID`; the same cells corrected, `VALID`,
with the marks gone and no link font left on Checks; the evidence export refused while Checks shows the
validation; netting sets staged alone, against the legs on Trades, whose cells
are not marked; a formula in a staging block or nothing staged, which
refuse and leave Checks alone; and Excel error values in staged cells, which
are judged by the text Excel shows, without a VBA error. It then commits
through `M_Main.CommitStaging_Silent`: refused without a current `VALID`
validation; a failed write or read-back (`gTestFault = "commit-write"`,
`"commit-verify"`), which puts NettingSets and Trades back and reports it
verified; a failed put-back (`"commit-rollback"`), reported apart from the
error; both sheets committed, with leading zeros, numbers and dates checked,
after the **Commit import** button in silent mode has committed nothing;
and Trades alone, which leaves NettingSets as it was. It then clears the
staging sheets through `M_Main.ClearStaging_Silent` (#1091): after a load,
after a commit and when already empty, each back as the template ships it,
with the other sheet's rows, the live inputs, the run and the outputs
unchanged; the **Clear staging** command in silent mode and a clear while an
operation runs (`gTestFault = "running"`) clear nothing. The suite puts the
input sheets back after each commit. The live inputs and the run fingerprints must
be unchanged at the end. Both staging sheets and Checks are put back as they
were, as values. It needs a workbook built from the current template.

### Dashboard tests

```text
TEST_Dashboard.RunDashboardTests
```

Runs the workbook as the Ribbon does (`RunSACCR_Silent`) and checks every block
of the **Dashboard** sheet (#675) against the figures computed from Results,
TradeCalc, Checks, NettingSets and the reconciliation sheets, as
[`docs/workbook/DASHBOARD.md`](docs/workbook/DASHBOARD.md) defines them: on the
demonstration portfolio, on a portfolio of both regimes with netting sets in
and out of the money, one holding collateral and an invalid one, and on a
netting set with no trade. It checks the reading of the path from notional to
EAD in words, that Clear outputs and a run that fails leave every block empty,
and that an edited input shows the sheet out of date. The inputs are put back
at the end. It needs a workbook built from the current template.

### COREP tests

```text
TEST_Corep.RunCorepTests
```

Checks the COREP C 34 sheets (#666, [`docs/corep/C34.md`](docs/corep/C34.md)).
`CORE_Corep`, given the rows of the reference portfolios of
`tools/test_corep.py`, must return the figures the Python reference expects:
C 34.02.a on both z-axes, the rows of C 34.03, the ranking and codes of
C 34.06, a transaction with legs in two asset classes and the independent
portfolio of #903. It then runs the demonstration portfolio as the Ribbon does
(`RunSACCR_Silent`) and checks every filled cell at the cell its row and column
codes name, C 34.02.a and C 34.03 against the CRR netting sets of Results, the
ranking of C 34.06, the cells that are not filled, the completeness
indicator in C8 and the status formula in C5; Clear outputs and a run that
fails must leave every filled cell and the indicator empty. The inputs are put
back at the end; Counterparties is only read. It needs a workbook built from
the current template.

### Report tests

```text
TEST_Report.RunReportTests
```

Checks the formatted run report (#259, [`docs/workbook/REPORT.md`](docs/workbook/REPORT.md)).
It checks the text a PDF writes for amounts, ratios, counts and dates on the examples
of `docs/workbook/report.json`, Checks by code, the refusals of Export evidence and a
Dashboard figure changed after the run.
It writes an XLSX of the demonstration run through `ExportReport_Silent` and reads it
back from the file: the sheets in order, values only, no link and no macro, the input
fingerprint, the reporting date as a date, the EAD of the CRR total, the rows of
Checks counted by code, and no Limitations sheet. It writes a PDF with the
Dashboard's charts; the pages themselves are checked by eye. A failure before the
save, during the replacement of an older report and on a read-only file each leave
the older report as it was. The results stay current throughout. The files are
written to the temporary folder and deleted. It needs a workbook built from the
current template.

### Report view tests

```text
TEST_ReportViews.RunReportViewTests
```

Checks the Overview of the Reports sheet (#834, [`docs/workbook/REPORTS.md`](docs/workbook/REPORTS.md)).
After a run of the demonstration portfolio, its EAD, RC and PFE must equal the
TOTAL row of Results of the default regime of Params, CRR then BCBS, and the key
figures of the Dashboard; when that regime has no netting set the first TOTAL
row is shown. With no earlier period of the regime on RunHistory the view shows
no change and no trend. With one row, and with twelve rows among a duplicate
date, a row of the other regime and rows of the same and of a later date, it
compares the latest earlier period, as an amount and a share, and lists the
nine latest periods and the run in date order; the chart reads those rows only.
Record run and an import of a RunHistory file refresh the view; Clear outputs
and a run that fails leave no figure, an import without results writes none, and
an edited input shows the view out of date. `CORE_Engine.ReportOverview` is
also checked without a sheet: a previous total of zero gives no share, rows
without a valid date are left out, and a history of one row is refused. The
suite empties RunHistory before its first case and after its last; the RunHistory
file it imports is written to the temporary folder and deleted. It needs a
workbook built from the current template.

### Button tests

```text
TEST_Buttons.RunButtonTests
```

Checks the sheet buttons (#928). No sheet has a Help button any more, and no
shape runs `ShowSheetHelp`: the help is on the Ribbon (#988). Each sheet
has the command buttons the template lists, in row 2 (Params beside its FX
table), in order from the left, with their
macros, all bound to this workbook (`[0]!Macro` or its name). Every button,
pressed with `M_Main.PressShape`, moves 1.5 pt (2 px) right and down and changes
its fill, and `M_Main.ReleaseShape` puts both back. A mouse click cannot be
made from VBA: a click is simulated by running the macro of the shape by name
in this workbook, with its sheet active and in silent mode, never through its
`OnAction` text, which Excel would take for a workbook named `0`. After a run,
Clear outputs clears the results; the commands that ask first (Commit import,
Clear staging, Download prices, Clear counterparties, Clear bank figures) refuse
in silent mode and change nothing; Validate staging reports; the two triangles of the
navigation bar hide and show it; Randomize inputs changes the FormulaTest
inputs and Restore defaults puts the shipped ones back; Sheet help, the
macro `M_Ribbon.RibbonMacro` gives for `ksHelp`, gives the help of every sheet. Each click leaves the Excel settings as they were. The Import CSV
and Export buttons open a file dialog and are not clicked. The suite puts back
any pressed shape, the navigation bar, the Seed cell of FormulaTest and the
active sheet, and never saves the workbook. The pressed look itself is checked
by eye: a click of each button makes it dip and change colour for an instant.

### Randomized formula tests

```text
TEST_FormulaRandom.RunFormulaRandomTests
```

Runs the comparison of the **FormulaTest** sheet at scale (#165). For each range
set of the sheet's range table (`FormulaTest_Ranges`) it draws 1,000 inputs from
a fixed seed, writes them to a test row of that set, and lets the sheet judge
them: `|Function - Expected| / max(1, |Expected|)` at most
`FormulaTest_Tolerance`. It adds draws at and a step either side of each branch
point the table lists, and for the replacement cost around both
`TH + MTA - NICA` and 0. An error in Expected or Function is a failure. The
suite also checks the two buttons' macros: the shipped inputs come back and
pass, a seed replays its draw, a range table that cannot give a valid draw is
refused with nothing written, no formula on the sheet is volatile, and a
perturbed Expected formula is caught; the report names the seed and the first
failing draw. The inputs, the seed cells, the range table, the tolerance and the
Excel settings are put back, and `restore=` reports that apart from the
comparison.

On the sheet, **Randomize inputs** draws new inputs for every test, as values,
and writes the seed beside the tolerance (cell `H4`); type a seed there and
press the button to replay that draw, or press it again for a new one.
**Restore defaults** writes the 22 shipped input sets back from the table of
defaults on the sheet. The ranges, with the limits of each function's domain
(#42) and the branch points, are visible and editable in the range table below
the tests; a range that leaves a domain, a Min above a Max, or a joint
constraint that no draw can meet (A below D, P and K above minus lambda, E after
S) is refused with a message.

### Benchmark

```text
TEST_Benchmark.RunBenchmark
TEST_Benchmark.RunBenchmark "1000,10000,50000"
```

Not a suite: `Test_RunAll` does not run it and the Excel evidence does not
include it, because its timings depend on the machine. Needs
`TEST_CaseRunner` and a workbook built from the template. It writes synthetic
CRR portfolios of the given numbers of legs (1,000 and 10,000 by default; up
to 1,000,000, which needs memory and time in proportion), in netting sets of
500 legs, alternately unmargined and margined, with interest-rate swaps, FX
forwards and options, credit default swaps, equity forwards and options,
commodity forwards and other-risks forwards, all valid; then the largest size
again on a year of 250 business days and the TARGET calendar, the day count
whose dates the engine counts on its list of closing days (#771); then, last, a
portfolio of 1,000 legs with a
stray comment 100,000 rows below the end of the Trades used range, which
inflates the sheet's used range. For each it times the writing of the inputs
and the engine run, and then what the input fingerprint costs (#771): a
complete Run SA-CCR (`op_s`), the recalculation of the two status cells that
read only the inputs, `Results!C5` and `Dashboard!C5`, which every input edit
also recalculates (`status_s`), one input fingerprint (`fingerprint_s`), the
text of the trades it reads (`text_chars`, `text_s`), and the hash of that
text by `TextHash` and by the method before #771 (`hash_s`, `hash_ref_s`),
which must agree. The line also gives the day count (`year`) and the calendar
the engine read: comparing `run_s` of `bench-10000-target` with `bench-10000`
gives what the business-day count costs. It prints a `BENCH` line such as this
one, with the seconds in the locale's number format,

```text
BENCH case=bench-10000; legs=10000; netting_sets=20; used=10000; withheld=0; errors=0; warnings=0; tradecalc_rows=10000; results_rows=21; year=365; calendar=TABLE; write_s=<seconds>; run_s=<seconds>; op_s=<seconds>; status_s=<seconds>; fingerprint_s=<seconds>; text_chars=<characters>; text_s=<seconds>; hash_s=<seconds>; hash_ref_s=<seconds>
```

and checks that the run completed with every leg used, every netting set
`VALID`, no error on Checks, one Results row per netting set and the `TOTAL
CRR` row, and one TradeCalc row per leg, that Run SA-CCR completed and that
both hashes agree; the used-range scenario also shows
`used_last_row` and checks that the comment did inflate the used range and
that deleting its row gives the used range back its extent. After every
scenario the rows it wrote below the sheets' original extent are deleted and
checked, so a large portfolio does not leave the next scenario, or the
workbook, with an inflated used range. The inputs are
restored. Sizes that cannot be read print a `BENCH_REJECTED=` line and change
nothing. The measured results are under [Portfolio size](#portfolio-size).

```text
TEST_Benchmark.RunCsvBenchmark
TEST_Benchmark.RunCsvBenchmark "10000,100000,100001"
```

Times the [CSV reader](docs/csv/CSV_CONTRACT.md#-the-workbooks-reader) on
synthetic files written to `%TEMP%`, under names not already taken, and
deleted: one Trades file per size (10,000 and 100,000 records, the contract's
limit, by default) and a NettingSets file of 10,000 records. Each prints a
`BENCH_CSV` line with the file's bytes, the seconds to build and write it and
the seconds to read it, and checks the outcome: accepted with every record
within the limit, rejected with `CSV-TOO-MANY-RECORDS` above it. A last
`BENCH_CSV_RESULT=` line says whether every outcome was as expected. It touches no sheet.

<a id="automation-entry-points"></a>

## 🤖 Automation entry points

`M_Main` has entry points for a caller that runs the workbook without the
Ribbon or the staging buttons, such as a script or a test. None of them shows a message box.

### RunSACCR_Silent

`RunSACCR_Silent` runs **Run SA-CCR**, writes its messages to the Immediate
window and raises any failure to the caller. It returns a result line; for the
demonstration portfolio as the template ships it, with the bank sheets empty
(#815), at `v1.3.8`:

```text
RESULT=OK; operation=run; errors=6; warnings=0; trades_used=62; trades_read=65; economic_trades_used=62; economic_trades_read=65; incomplete=2; total_ead_crr=48686745.5146867; total_ead_bcbs=40784020.3398879; inputs=358360D4; run_class=REGULATORY; reconciliation=NONE; trade_reconciliation=NONE; year_convention=365; calendar=TABLE; weekend_mask=96; holiday_table=empty; fx_source=Manual; codes=TR-SHIFTED-PRICE,TR-OTHER-REGIME,TR-FACTOR-REGIME,TR-MATURED,NS-TRADE-INCOMPLETE; cleanup=PASS
```

`RESULT=STOPPED` means the inputs could not be loaded; see Checks. `errors`
and `warnings` count the errors and warnings on Checks, and `incomplete` the
netting sets whose EAD was withheld. `reconciliation` is `DONE` when the bank
figures on BankNettingSets were compared, `NONE` when there are none,
`FAILED` when their settings or headers are unusable (the Reconciliation
summary in C4 says why), and `UNAVAILABLE` in a workbook built from a template
without the two sheets; `trade_reconciliation` says the same for BankTrades
and TradeReconciliation. `total_ead_crr` and `total_ead_bcbs` are the totals
of each regime's `VALID` netting sets, never added together. `inputs` is the
fingerprint of the inputs the results were calculated from, also shown in the
run summary on Results C4. `year_convention`, `calendar`, `weekend_mask` and
`holiday_table` say how the dates became years (#721, #892): the days of the
conventional year, the calendar, the days of the weekend, and the table of
closing days (`unused` with `TARGET`, `empty`, or
its number of entries and fingerprint, such as `3 days, 1A2B3C4D`).
`fx_source` says where the FX rates came from (#745): `ECB reference rate of
2026-09-30` or `Closing price of 2026-09-30` while the table is as
**Download prices** wrote it, `Manual (edited after ECB reference rate
download)` once a rate, a currency or a row changed after the download, and
`Manual` when no download is recorded. The run summary on Results C4 shows the
same. `codes` lists the distinct
[diagnostic codes](docs/DIAGNOSTICS.md) of the errors and warnings on Checks,
comma-separated, and is empty when there are none; `cleanup` is always last.

### ValidateInputs_Silent and ClearOutputs_Silent

`ValidateInputs_Silent` and `ClearOutputs_Silent` run **Validate inputs** and
**Clear outputs** in the same way and return their result line:
`operation=validate` with the same fields as a run, `codes` included, or
`operation=clear` with only `cleanup`. `tools/Check-SACCR-Protection.ps1` uses them for the
[manual protection checks](docs/workbook/WORKBOOK_PROTECTION.md#manual-checks).

### ResultsStatus and the status cells

`M_Main.ResultsStatus()` returns `CURRENT` when the results on the sheets
match the inputs as they are now and the outputs are still those the run
wrote, `EDITED` when the inputs match but an output cell on Results, Checks or
a reconciliation sheet was changed after the run, or **Validate staging**
rewrote Checks, `STALE` when an input
changed since, and `NONE` when there is no valid completed run; `NONE` does not prove that every
output cell is empty, as a protected sheet may keep old values after a failed
clear. Params is read through its workbook names, so an edit is found also
after its tables have moved; descriptions, references and formatting do not
count as edits. The fingerprint also covers the Trades and NettingSets
headers, the type of each value (the number 47756 and the text `'47756`
differ, as do two error values) and the workbook's date system; a header
changed only in case or spacing, which the schema check accepts, does not
count.

Results C5 shows the input status through the formula
`=ResultsStatusText(...)`, which watches the input sheets and Params whole, so
Excel recalculates it when an input changes. It checks the inputs only and
says so: `Inputs unchanged since the last run (inputs …); outputs are checked
when evidence is exported`. Watching the outputs as well would recompute their
fingerprint after every edit, for every row of a large portfolio; an edited
output is reported by `ResultsStatus()` as `EDITED` and refused by the
evidence export. C5 turns red when it reads
`OUT OF DATE`, and reads `Status unavailable:` with the reason when a Params
workbook name is missing or broken. A formula, unlike a macro writing to the
sheet, leaves Excel's Undo history intact. With calculation set to manual,
press F9 to refresh it. Reconciliation C5 does the same for the comparison
with the bank's figures through `=ReconciliationStatusText(...)`, which also
watches BankNettingSets: it reads `OUT OF DATE` once a bank figure, a setting
or an input changes after the run, and `No reconciliation` when there is none
or no current results. TradeReconciliation C5 does the same through
`=TradeReconciliationStatusText(...)`, which watches BankTrades.

### ExportEvidence_Silent

`ExportEvidence_Silent(filePath)` writes the evidence report without a dialog
and returns `RESULT=OK; lines=...; file=...`, or `RESULT=REFUSED; reason=...`
when Excel does not finish recalculating (in manual calculation the export
first brings the cells left to recalculate up to date, as a run does), while
Checks shows a staging validation instead of the run's checks, when
`ResultsStatus()` is not `CURRENT`, when a reconciliation does not match its
bank figures, settings and inputs as they are now (also after every bank
figure was removed), or when an output cell on Results, Checks or a
reconciliation sheet differs from what the run wrote: a completed run stores
the fingerprint of the exported outputs in the hidden name `SACCR_RunOutputs`,
which every operation empties first, and the report gives it as
`RUN;outputs`.

The file is `;`-separated, with a `.` decimal point, CR LF line ends and UTF-8
without a byte-order mark; the first field of every line names its section
(`RUN`, `PARAMS`, `SF_TABLE`, `FX_TABLE`, `HOLIDAY_TABLE`, `RESULTS`, `RECONCILIATION`,
`TRADE_RECONCILIATION`, `CHECKS`, `LIMITATIONS`), and the first line is
`RUN;format;K-SACCR evidence 1`. `RUN;reference_parameter_set` names the set
the template ships; whether the run used it unchanged (`REGULATORY`) or not
(`WHAT-IF`) is in `RUN;run_summary`. `RUN;year_convention`, `RUN;calendar`,
`RUN;weekend_mask`, `RUN;holiday_table` and `RUN;fx_source` are the run's day
count, calendar, weekend days, table of closing days and source of the FX
rates, as in the result line of
`RunSACCR_Silent` (#721, #745): results of two day counts or two sources of
rates are different results. A reconciliation reads `CURRENT` or
`NOT MADE`; its summary says why one was not made. The workbook's file name
is not in the report, as a Save As would change it for the same run. Text
that Excel would read as a formula when the file is opened (starting with
`=`, `+`, `-`, `@`, a tab or a carriage return) is written with a leading
apostrophe; numbers keep their sign. Error values are written by their Excel
names (`#N/A`, `#SPILL!`, ...). A reconciliation's scale and tolerances are in
`RUN` only when it was made, as they are then part of its fingerprint.
`SF_TABLE` and `FX_TABLE` hold the rows the run read (the FX rates in units of
the currency per 1 unit of the reporting currency, as the market quotes them,
#725): from the header of
`SF_Table` or `FX_Table` down to the first blank key, also below the name's
range. `HOLIDAY_TABLE` holds the header of `Holiday_Table` and every closing day in
its 100 rows, also below a blank row, as the engine reads them all.

### ExportReport_Silent

`ExportReport_Silent(filePath)` writes the formatted report of the run
(#259, [`docs/workbook/REPORT.md`](docs/workbook/REPORT.md)) without a dialog:
a PDF or an XLSX workbook, chosen by the extension of `filePath` (`.pdf` or
`.xlsx`, any case). It refuses another extension and the cases of
`ExportEvidence_Silent`, with the same reasons, and returns
`RESULT=OK; format=PDF|XLSX; sheets=N; charts=N; page_setup=OK; file=...` or
`RESULT=REFUSED; reason=...`. A printer driver that refuses a page setting
does not stop a PDF: the line then says `page_setup=FAILED (...)`. A report
that cannot be written raises to the caller, and an older file of the same
name is left as it was. The workbook, its names and its results are not
changed. The **Export report** button of the Ribbon runs `ExportReport`, which
asks for the file and reports the outcome in a message.

### ReadCsv_Silent

`ReadCsv_Silent(kind, filePath)` checks a CSV file of `kind` (`Trades` or
`NettingSets`) against the [CSV input contract](docs/csv/CSV_CONTRACT.md)
without a dialog and writes nothing. It returns
`RESULT=ACCEPTED; records=N; file=...`, or
`RESULT=REJECTED; findings=N; first=CODE|line|record|column; file=...` with
the first finding in the reader's order. An unknown kind and a file that
does not exist or cannot be read raise `ERR_CSV_READ`. The macros
`CheckTradesCsv` and `CheckNettingSetsCsv`, run from the Macros dialog, do
the same for a file chosen in a dialog and show the outcome with the first
ten findings; cancelling the dialog does nothing.

### ImportCsv_Silent

`ImportCsv_Silent(kind, filePath, [replaceEdits])` loads a CSV file of `kind`
(`Trades` or `NettingSets`) into its staging sheet, Import_Trades or
Import_NettingSets, without a dialog. It returns
`RESULT=LOADED; records=N; findings=K; file=...` when the records were
loaded, K being the findings about values to correct on the sheet;
`RESULT=REJECTED; findings=N; first=CODE|line|record|column; file=...` when a
structural finding (see [staging](docs/csv/CSV_CONTRACT.md#-staging)) stopped
the load; or `RESULT=REFUSED; reason=...; file=...` when the sheet has
changes since its last load and `replaceEdits` is not True. The sheet changes
only on `LOADED`; a load that fails while writing puts it back as it was,
formulas included. An unknown kind and a file that cannot be read raise
`ERR_CSV_READ`; a staging sheet or name that is missing, and a value longer
than a cell holds (32,767 characters), raise `ERR_STAGING_WRITE` before the
sheet changes; while an operation is running it raises `ERR_RUN_ACTIVE`. The buttons
**Import CSV** on the two staging sheets do the same for a file chosen in a
dialog, list the findings, and ask before they replace changes.

### ClearStaging_Silent

`ClearStaging_Silent(kind)` puts the staging sheet of `kind` (`NettingSets` or
`Trades`) back as the template ships it, without a dialog (#1091), and returns
`RESULT=CLEARED; sheet=...; rows=N`, N being the rows of the block up to its
last row with a value. The staged rows go with their formats and marks;
Source file, Loaded at and Records are blank, the status reads `EMPTY` and the
fingerprint of the last load is empty, so a new load is not taken for a
replacement of changes. The data columns stay text and unlocked, and the
sheet protected. NettingSets, Trades, Params, the outputs and the run are not
changed; a staging sheet that read `VALID` reads `OUT OF DATE`, as the last
validation judged both blocks. An unknown kind raises `ERR_CSV_READ`, a
missing staging name `ERR_STAGING_WRITE`, and while an operation is running it
raises `ERR_RUN_ACTIVE`. The **Clear staging** buttons on the two staging
sheets and the Clear entries of the Import CSV menu do the same after a
confirmation, No being the default.

### ImportBankCsv_Silent

`ImportBankCsv_Silent(kind, filePath, [replaceExisting])` loads a CSV file of
the bank's own figures, `kind` `BankNettingSets` or `BankTrades`, onto its
sheet without a dialog (#718). It returns `RESULT=LOADED; records=N; file=...`
when the records were written; `RESULT=REJECTED; findings=N;
first=CODE|line|record|column; file=...` when the file does not follow the
[contract](docs/csv/CSV_CONTRACT.md#-the-bank-files), a file with more
records than the contract allows (10,000 netting sets, 50,000 legs) included; or
`RESULT=REFUSED; reason=...; file=...` when the file has no record, or the
sheet holds figures and `replaceExisting` is not True. The sheet changes only
on `LOADED`; an error while it is written puts it back as it was, and
settings that could not be restored are added to the error. An unknown kind,
which includes `Trades` and `NettingSets`, and a file that cannot be read
raise `ERR_CSV_READ`; a missing bank header and a value longer than a cell
holds raise `ERR_STAGING_WRITE` before the sheet changes; while an operation
is running it raises `ERR_RUN_ACTIVE`. The buttons **Import CSV** on the two
bank sheets do the same for a file chosen in a dialog, list the findings and
ask before they replace figures.

### ClearBank_Silent

`ClearBank_Silent(kind)` clears every bank figure and comment of the sheet of
`kind`, `BankNettingSets` or `BankTrades`, without a dialog (#815), and
returns `RESULT=CLEARED; sheet=...; rows=N`, N being the rows that held an
entry. The amount scale and the tolerances are not changed. An unknown kind
raises `ERR_CSV_READ`, a missing bank header `ERR_STAGING_WRITE`, and while an
operation is running it raises `ERR_RUN_ACTIVE`. The **Clear bank figures**
buttons on the two bank sheets and the Clear entries of the Import CSV menu
do the same after a confirmation, No being the default.

### RecordRun_Silent, ExportRunHistory_Silent and ImportRunHistory_Silent

`RecordRun_Silent([replaceExisting])` records the totals of the current run
on `RunHistory` without a dialog (#832): one row per `TOTAL` row of Results,
with the reporting date, the regime, EAD, RC, PFE, the VALID netting sets, the
trade legs calculated in them, the run's input fingerprint and the time of the
record. In the same operation it writes one row per VALID netting set of
Results on `ResultsHistory` (#1011). It returns
`RESULT=RECORDED; rows=N; detail=D; replaced=M; date=yyyy-mm-dd`, with
`; warning=...` at the end when ResultsHistory then holds more than 40,000
rows, or `RESULT=REFUSED; reason=...` when the results are not current,
Results has no `TOTAL` row, the netting sets do not add up to the totals
(EAD, RC, PFE and their count), a sheet would hold more rows than its file
(10,000 on RunHistory, 50,000 on ResultsHistory), or a row has the reporting
date and regime of a new one and `replaceExisting` is not True; replacing
removes the rows of that date and regime from both sheets. An error while
the sheets are written puts both back as they were; while an operation is
running it raises `ERR_RUN_ACTIVE`.

`ExportRunHistory_Silent(filePath)` writes the rows of `RunHistory` as a
[RunHistory file](docs/csv/CSV_CONTRACT.md#-the-runhistory-file) and returns
`RESULT=OK; records=N; file=...`, or `RESULT=REFUSED; reason=...` when the
sheet holds no row; the file is replaced as the evidence report is.
`ImportRunHistory_Silent(filePath, [replaceExisting])` loads such a file onto
the sheet and returns `RESULT=LOADED; records=N; file=...`,
`RESULT=REJECTED; findings=N; first=CODE|line|record|column; file=...` when
the file does not follow the contract, or `RESULT=REFUSED; reason=...; file=...`
when it has no record, or the sheet holds rows and `replaceExisting` is not
True; the rows it writes have the source `IMPORTED` and the file's name. It
leaves ResultsHistory as it is.

`ExportResultsHistory_Silent(filePath)` and
`ImportResultsHistory_Silent(filePath, [replaceExisting])` do the same for
`ResultsHistory` and a
[ResultsHistory file](docs/csv/CSV_CONTRACT.md#-the-resultshistory-file)
(#1011). The import is also refused, `RESULT=REFUSED; reason=...; file=...`,
when a reporting date and regime of the file has no RunHistory row or its
records do not add up to it, so the RunHistory file goes first; a loaded
file adds `; warning=...` before the file when the sheet then holds more than
40,000 rows. The commands of the History group on the Ribbon do the same
after a dialog, and ask before they replace rows.

### ValidateStaging_Silent

`ValidateStaging_Silent()` validates the staging sheets without a message, as
the **Validate staging** button does. Each staging sheet that holds rows is
checked as a CSV file's records are, by
[`CheckStagedRecords`](docs/csv/CSV_CONTRACT.md#-staging); the staged legs
are checked against each other and against the netting sets they refer to:
those of Import_NettingSets when it holds rows, or else those of NettingSets.
With only netting sets staged, each leg on Trades is checked against them.
Checks is rewritten: an `INFO` line with the counts, then one `ERROR` line per
finding with its sheet, row, a link to its cell in Reference, its code,
column, message and CSV line, and the origin `IMPORT`; at most 10,000 are
listed. The cells of the staged findings are marked with a red fill, and the
marks of the last validation are taken off first; a live sheet is never
marked or changed. Each staging sheet that holds rows reads `VALID` or
`INVALID` in its status cell. `RefreshStagingStatus`, which runs when a
staging sheet is activated, turns `VALID` into `OUT OF DATE` once anything
the last validation judged has changed, and back when it matches again
(#210). It returns
`RESULT=VALID; errors=0; nettingsets=N; trades=M`,
`RESULT=INVALID; errors=K; nettingsets=N; trades=M; first=CODE|Sheet!A1`, or
`RESULT=REFUSED; reason=...` when nothing is staged or a staging block holds
a formula; a refusal changes nothing. While an operation is running it raises
`ERR_RUN_ACTIVE`. The run's fingerprints are left as they were: until the next
**Run SA-CCR**, `ResultsStatus()` reads `EDITED` instead of `CURRENT` and the
evidence export refuses.

### CommitStaging_Silent

`CommitStaging_Silent()` replaces NettingSets and Trades with the staged rows
without a confirmation or a message, as the **Commit import** button
(`CommitImport`) does after its confirmation (#211): each input sheet whose staging
sheet holds rows, whole; the other is left as it is. It refuses unless
`StagingValidationCurrent()` is `True`, while Excel has not finished
recalculating, and when nothing is staged. Numbers and integers are written as
numbers, dates as Excel dates and other values as text, so that leading zeros
stay. Each sheet is read back; on any failure the input cells kept before the
write are written back to every sheet touched and read back. It returns
`RESULT=COMMITTED; nettingsets=N; trades=M` (0 for a sheet left as it was),
`RESULT=REFUSED; reason=...` when nothing was written, or
`RESULT=FAILED; error=...; rollback=...` with `NONE` when nothing had been
written, `VERIFIED` when the input sheets read back as they were, or
`FAILED: ...` with what could not be put back. After a commit each committed
staging sheet reads `COMMITTED` and the `VALID` validation is emptied.
Results is not recalculated: `ResultsStatus()` returns `STALE`, and Results C5
reads `OUT OF DATE`, until the next **Run SA-CCR**. While an operation is
running it raises `ERR_RUN_ACTIVE`.

### RestoreRegulatoryParameters_Silent

`RestoreRegulatoryParameters_Silent()` writes the regulatory parameter set
back to Params without a confirmation or a message, as **Restore parameters**
on the K-SACCR tab (`RestoreRegulatoryParameters`) does after its
confirmation (#357): the reference parameters and the conventions
`DaycountConvention` (`ACTUAL`) and `IRBucketOffset` (`YearConvention` and
`Calendar` are settings of the run and are not touched, nor is the table of
closing days), and the rows of the supervisory-factor table, key to
regimes ([scope](docs/workbook/RIBBON.md#-commands)). Only the cells that
differ from the set are written, and each is read back; on any failure the
cells kept before the write are written back and read back. It returns
`RESULT=RESTORED; parameters=N; factor_rows=M` with the parameters and rows
that were changed, `RESULT=UNCHANGED` when Params already holds the set,
`RESULT=REFUSED; reason=...` when a Params name is missing or a factor row
stands below the regulatory rows of the factor table, or `RESULT=FAILED; error=...; rollback=...` with
`NONE`, `VERIFIED` or `FAILED: ...` as for `CommitStaging_Silent`. Results is
not recalculated: `ResultsStatus()` returns `STALE` until the next
**Run SA-CCR**. While an operation is running it raises `ERR_RUN_ACTIVE`.

### DownloadClosingPrices_Silent

`DownloadClosingPrices_Silent([source])` writes the rates of the FX table from
`source`, `Closing price` or `ECB reference rate`, or, when it is omitted, from
the source chosen beside the button (`FX_Source`), without a confirmation or a
message, as the **Download prices** button of the Params sheet
(`DownloadClosingPrices`) does after its confirmation (#721, #745). An unknown
source is refused.

**Closing price.** It looks up the closing price of each currency pair with
`STOCKHISTORY` and writes it as the rate of the currency. The
price is the last closing price up to the reporting date, seven days back at
most; the pair is built from the currency code and the reporting currency, so a
currency appended below the table is looked up too. The formulas live in a
hidden scratch column that is emptied afterwards: no formula stays in the
workbook. A currency that gets no price keeps its rate; the rate of the
reporting currency is set to 1, which a run requires (#745); the date of the prices is written into the hidden name `FX_PriceDate`,
which the sheet shows beside the button, and the fingerprint of the table into
`FX_PriceFingerprint`, so that a run records `Closing price of` the date while
the table is as written, and `Manual (edited after Closing price download)`
once it is not (#745). It needs Microsoft 365 and a
connection and waits `PRICE_WAIT_SECONDS` (30) at most. Excel hands the data of
`STOCKHISTORY` back only when no macro runs, so the button does not wait inside
a macro: it writes the formulas, returns, and a timer (`PollClosingPrices`) writes
the rates when the prices have come. This entry point waits inside the call, so
with real data it refuses with `no price came`; it is meant for tests, with the
faults of `gTestFault`. It returns
`RESULT=PRICED; rates=N; without_price=M` (and `; codes=...`), or
`RESULT=REFUSED; reason=...` with no rate changed: without `STOCKHISTORY` (an
Excel that refuses the formula, or whose cell evaluates to `#NAME?`), or when the
reporting date, the reporting currency or a code was changed while the prices
came in.

**ECB reference rate.** It sends one HTTPS request to the ECB data portal
(`data-api.ecb.europa.eu`, the series `EXR` of the daily euro foreign exchange
reference rates, as CSV) for the currencies of the table that are three-letter
codes and the seven days up to the reporting date, and waits for the answer
inside the call, `PRICE_WAIT_SECONDS` (30) at most. The request carries the
currency codes and the two dates only, through the connection and the proxy
settings of Windows (`MSXML2.XMLHTTP`); no web query and no connection is left
in the workbook. Each currency takes the last fixing on or before the reporting
date, as published, in units of the currency per euro; with another reporting
currency the rate is crossed through the euro (the currency per euro over the
reporting currency per euro, and the euro is 1 over the latter). A currency the
ECB does not publish, such as TWD, keeps its rate, and the reporting currency
takes 1. The rates are written all or
none, with the reporting date into `FX_PriceDate`, the source into
`FX_PriceSource` and the fingerprint of the table it wrote into
`FX_PriceFingerprint`, which a run compares with the table to record the
source or `Manual (edited after ... download)` (#745). It returns `RESULT=PRICED; rates=N; without_price=M`, then
`; codes=...` when some currency got no rate, `; source=ECB`, and
`; fixing=yyyy-mm-dd` when the reporting date has no fixing (a TARGET closing
day) and an earlier one was used; or `RESULT=REFUSED; reason=...` with no rate
changed: no connection, a time-out, an HTTP status other than 200 (404, which
the portal gives when it has no series, is an empty answer), an answer that is
not the CSV expected or has a malformed line, no rate of the reporting
currency, no rate for any currency, or a reporting date, reporting currency or
code changed while the answer was awaited (Params stays editable meanwhile).

With either source, Results is not recalculated: `ResultsStatus()` returns
`STALE` until the next **Run SA-CCR**. While an operation is running it raises
`ERR_RUN_ACTIVE`.

### RebaseFxTable_Silent

`RebaseFxTable_Silent([currency])` expresses every rate of the FX table in units
per 1 unit of `currency`, or of the reporting currency when it is omitted,
without a question or a message (#725), as a change of the reporting currency on
Params offers to do after a question (`ReportingCurrencyChanged`, asked only
outside silent mode and while no operation runs). Each rate is divided by the
rate of that currency, which becomes exactly 1; the rates are relative, so every
conversion is unchanged, and their date and source stay. The rates are written
all or none, with events off; a rate that is a formula, or not a number above
zero, stays and is listed; when the rate of that currency is itself a formula,
the rebase is refused, as it would replace it by 1. The divisor is written with
a decimal point whatever the locale. It returns
`RESULT=REBASED; currency=XXX; divisor=D; rates=N` (and `; not_rebased=...`),
`RESULT=UNCHANGED; currency=XXX` when the rate is already 1, or
`RESULT=REFUSED; reason=...` when the currency is not a three-letter code in the
table with a rate above zero. While an operation is running it raises
`ERR_RUN_ACTIVE`.

### SetNavigationBar_Silent

`SetNavigationBar_Silent(shown)` shows (`True`) or hides (`False`) the
navigation bar on every sheet at once, as the **Navigation bar** toggle of the
K-SACCR tab does (#620, [Ribbon contract](docs/workbook/RIBBON.md#-toggles)):
column A and the bar's two shape groups, with the sheets kept protected and
the workbook's `Saved` flag kept. It returns `RESULT=SHOWN; sheets=N` or
`RESULT=HIDDEN; sheets=N`, N being the worksheets changed,
`RESULT=REFUSED; reason=...` while an operation is running, or
`RESULT=FAILED; error=...`. The state lasts for the session: every save
writes the bar shown.

### ExportCsvTemplate_Silent

`ExportCsvTemplate_Silent(kind, filePath)` writes the blank CSV template of
`kind` (`Trades`, `NettingSets`, `Counterparties`, `BankNettingSets`, `BankTrades`, `RunHistory` or `ResultsHistory`) without a dialog and returns
`RESULT=OK; file=...`, or `RESULT=REFUSED; reason=...` for another kind. The
file is the template of the [CSV input contract](docs/csv/CSV_CONTRACT.md) in
`docs/csv/templates/`, byte for byte: the header line and a line feed, ASCII
without a byte-order mark. It is replaced as the evidence report is: written
whole beside the target first, so that a failed write leaves an older file as
it was, and a read-only file is not replaced. A file that cannot be written
raises to the caller.

### ExportImportSpecification_Silent

`ExportImportSpecification_Silent(filePath, [replaceExisting])` writes the
CSV import specification (#473), as the **Export import specifications**
button does after its dialog, and returns `RESULT=OK; bytes=N; file=...`. The
file is [`docs/csv/K-SACCR_Import_Specification.html`](docs/csv/K-SACCR_Import_Specification.html)
byte for byte: UTF-8 without a byte-order mark, one page with no script and
no external file. A file that exists is replaced only with `replaceExisting`
`True`; otherwise it is left as it is and the result is
`RESULT=REFUSED; reason=the file exists; file=...`. It is written as the
evidence report is, so a failed write leaves an older file as it was and a
read-only file is not replaced; a file that cannot be written raises to the
caller. The workbook is not changed.

<a id="validation-record"></a>

## 🧪 Validation record

A successful import is not certification: record each Excel run with the
[record template](docs/EXCEL_EVIDENCE.md#record-template) of
`docs/EXCEL_EVIDENCE.md`, which `tools/check_excel_evidence.py` validates
against the exact commit.

## ⬆️ Upgrade

Read the notes in the [changelog](CHANGELOG.md) for the changes since the
commit the workbook was built from. Then:

- **Only the VBA changed:** drag the workbook onto `tools/Sync-SACCR-VBA.cmd`
  again, or import the changed modules by hand as above, run
  **Debug → Compile VBAProject** and run the tests that apply.
- **The template changed** (its sheets, layout or workbook names): build a new
  workbook from `src/workbook/SACCR_Template.xlsx` as described under
  [building a workbook from source](#building-a-workbook-from-source), and
  copy your inputs into it. `git diff --stat <old-sha> HEAD --
  src/workbook/SACCR_Template.xlsx` shows whether the template changed. A run
  that stops with `Workbook name '…_Header' is missing or no longer refers to
  the first header cell, in column C, of … - rebuild the workbook from the
  template.` comes from a workbook built from an older template.

Treat a locally modified copy as a fork: diff it against the old and new
source, reapply modifications deliberately and retest them.

## 🧯 Troubleshooting

| Symptom | Check first |
| --- | --- |
| Compile error or missing procedure | All components come from one commit, and only the four default references are set. |
| Ambiguous name | Remove duplicate or older copies of a component. |
| A run stops with `Workbook name '…' is missing or no longer refers to …` | The workbook was built from an older template, or a name was deleted; build it again from `src/workbook/SACCR_Template.xlsx`. |
| A production workbook holds `TEST_` modules | A production synchronization never removes modules; build it again from the template. |
| Garbled accented characters after import | The module was copied from a browser or re-saved in another encoding; import the file from the checkout. |
| Results C5 still reads current after **Use 1904 date system** was switched | Excel need not recalculate C5 when only the date system changes, as no input cell changed. Press Ctrl+Alt+F9, which recalculates every formula, or edit an input: C5 then reads `OUT OF DATE`. A run under the 1904 date system stops with a message, so no result is produced from it; clear the option, check the dates and run again. |
| Different result from a reference | Confirm the commit, the inputs, the Params values and the reference used. |
| Security warning | Verify the source origin and organizational macro settings. |
| `tools/check.py` reports CRLF in Git | Renormalize with `git add --renormalize .` and commit the result separately. |

Suspected security problems follow [`SECURITY.md`](SECURITY.md), not issues.

## 🖥️ Desktop preview (optional)

**K-SACCR Desktop** on the Ribbon (Python app group, #861, #905) copies to the
clipboard the path of the launcher of a Python mock-up of a desktop application,
not completed and not continued after 1.3.7: `desktop\preview\Start-Desktop-Preview.cmd`
in the repository checkout, which needs a Python 3.10+ environment with PySide6
in `.venv`. The workbook starts no program, and nothing else of it depends on
the preview. Setup, how the workbook finds the checkout (`KSACCR_HOME`) and
troubleshooting: [`desktop/preview/README.md`](desktop/preview/README.md).

## 🗑️ Removal

The built workbook is the only thing installed: nothing is registered with
Excel or Windows. Delete the `.xlsm`, the `*.pre-vba-sync.*` backups the
synchronizer wrote beside it, and any evidence files you exported. If you
enabled **Trust access to the VBA project object model** only to build the
workbook, turn it off again.

## 📚 Related documents

- [`README.md`](README.md) — overview and status
- [`CONTRIBUTING.md`](CONTRIBUTING.md) — change and review workflow
- [`tools/README.md`](tools/README.md) — static checks and CI
- [`RELEASING.md`](RELEASING.md) — release sequence
- [`SECURITY.md`](SECURITY.md) — vulnerability and data-handling policy

---

**Installation principle:** use one identifiable commit, compile it, exercise
its real behavior in Excel, and record what was and was not validated.
