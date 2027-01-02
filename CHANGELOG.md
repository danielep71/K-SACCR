<div align="center">

# 📜 Changelog

*Release history for K-SACCR counterparty credit risk in Excel/VBA*

[![Format](https://img.shields.io/badge/Format-Keep_a_Changelog-0969da?style=flat-square)](https://keepachangelog.com/en/1.1.0/)
[![Versioning](https://img.shields.io/badge/Versioning-SemVer-6f42c1?style=flat-square)](https://semver.org/spec/v2.0.0.html)
[![Dates](https://img.shields.io/badge/Dates-YYYY--MM--DD-217346?style=flat-square)](#date-and-version-rules)
[![Staging](https://img.shields.io/badge/Staging-Unreleased_first-d97706?style=flat-square)](#unreleased)
[![Contributing](https://img.shields.io/badge/Changes-Contribution_guide-2ea44f?style=flat-square)](CONTRIBUTING.md)

<br>

**User-visible history · Explicit compatibility · Reproducible evidence · Immutable releases**

</div>

---

All notable changes to **K-SACCR** are documented here.

This changelog follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/)
and [Semantic Versioning](https://semver.org/spec/v2.0.0.html). It records
released behavior and material unreleased changes; it is not a commit log, issue
tracker, or substitute for release evidence.

---

## 🧭 Maintenance policy

- Add material changes under **Unreleased** in the same pull request as the
  behavior or documentation they describe.
- Write from the user's perspective: describe the observable result, contract,
  compatibility impact, and migration need.
- Link the owning issue or pull request when it contains useful engineering
  detail.
- Keep an entry to three lines at most: what changed for the user, the
  compatibility impact if there is one, and the issue. The detail stays in the
  issue and the pull request. Entries written before this rule are not
  rewritten.
- Record only validation actually performed. Static checks are never Excel
  evidence; state what was and was not run in Excel.
- Until a version is released, edit the existing entry of a feature instead of
  appending a new entry that describes a change relative to an unreleased
  state; entries describe the state a user of the release gets.
- Move Unreleased entries into a dated version section only when a release is
  explicitly prepared.
- Do not edit a published release entry except to correct a demonstrable factual
  or link error; annotate material corrections instead of rewriting history.

See [CONTRIBUTING.md](CONTRIBUTING.md) for change and evidence requirements and
[SECURITY.md](SECURITY.md) for private vulnerability reporting.

<a id="date-and-version-rules"></a>

### Date and version rules

| Rule | Standard |
|---|---|
| Version | `MAJOR.MINOR.PATCH`, without the leading `v` in headings |
| Release heading | `## [X.Y.Z] - YYYY-MM-DD` |
| Date | Gregorian calendar date in ISO `YYYY-MM-DD` format |
| Ordering | Unreleased first; released versions newest to oldest |
| Links | Unreleased → comparison with the latest tag; each release → its release page |
| Patch | Backward-compatible correction or hardening |
| Minor | Backward-compatible capability |
| Major | Incompatible public-contract change |

The first release is `1.0.0`, tagged `v1.0.0`. Later releases record every
breaking change under **Compatibility**.

<details>
<summary><strong>Entry categories</strong></summary>

<br>

| Category | Use for |
|---|---|
| **Added** | New supported capabilities, APIs, files, or tests |
| **Changed** | Changes to existing behavior, contracts, tooling, or documentation |
| **Deprecated** | Supported behavior scheduled for removal |
| **Removed** | Removed capabilities or compatibility |
| **Fixed** | Corrected defects |
| **Security** | Safely disclosed security corrections |
| **Documentation** | Material documentation-only changes |
| **Maintenance** | Repository tooling, governance and CI that do not change the workbook |
| **Validation** | Evidence actually produced |
| **Compatibility** | Upgrade or migration effects |
| **Known limitations** | Deliberate, unresolved boundaries |

Use only the categories needed by a release.

</details>

---

<a id="unreleased"></a>

## [Unreleased]

## [1.3.8] - 2027-01-03

A correction of 1.3.7, and the last public release. The SA-CCR rules and every EAD, RC and PFE of the same inputs are those
of 1.3.7. **Check the direction of the FX rates typed in 1.3.0 to 1.3.7.**

### Fixed

- **FX rate prompt** (#1129): on Params it now says units of the currency per 1 unit of the reporting currency, as the
  column header does; 1.3.0 to 1.3.7 said the opposite, and rates typed that way give a wrong EAD. No calculation changes.
- The import specification, on its page and in the workbook, says that an unassigned country code is refused and that
  the bank files are loaded from **Import bank figures** (#1129).

### Documentation

- The website and `docs/GOVERNANCE.md` name the last public release, 1.3.8 after this correction (#1095, #1129).
- Outdated statements corrected in `README.md`, `INSTALLATION.md` (demonstration result line), the CSV, Ribbon,
  protection and desktop documents and three phrases of the 1.3.7 manual source; the released PDF is unchanged (#1096).
- `docs/GOVERNANCE.md` says how the project continues without the maintainer, through a second person with write access,
  and that the Excel runner was unregistered after 1.3.7 (#1096).
- The workbook is published for 1.3.7 only: those of 1.0.0 to 1.3.6 are removed from their releases, whose tags, notes
  and manuals stay. `docs/GOVERNANCE.md` records that `release/1.3.7` is the one release branch left (#1096).
- Outdated or wrong statements corrected in the documents, among them the Excel runner described as active, the last
  Excel run in `README.md`, and the number of buttons of the staging sheets in the source of the 1.3.7 manual.
- `README.md`, Known limitations, asks to check the FX rates typed in 1.3.0 to 1.3.7 (#1129).
- **User manual 1.3.8** (#1129): the correction, and the check of the FX rates when moving inputs from 1.3.7.
- `docs/diagnostics.json` and `docs/DIAGNOSTICS.md` describe 98 codes in full; two named the wrong forbidden character.
- Scripts, desktop preview, website, slides and workflow comments: wrong or outdated texts corrected.
  `Sync-SACCR-VBA.ps1` names the safety backup again when it fails.

### Maintenance

- `.github/dependabot.yml` and its checks are removed: no version update is proposed after the last public release.
  Dependabot alerts and security updates stay on (#1096).

## [1.3.7] - 2026-12-31

The SA-CCR rules and every EAD, RC and PFE are those of 1.3.6.

### Added

- **Clear staging** (#1091): a button on `Import_NettingSets` and `Import_Trades`, and two entries of the Import CSV menu,
  put a staging sheet back as the template ships it after a confirmation, its staged rows, source file path, load time
  and record count gone; NettingSets, Trades and the outputs do not change. Automation: `ClearStaging_Silent`.
- A release step checks that a published workbook names no person and no local folder,
  with `tools/check_package_privacy.py` (#1094).
- A release asset `K-SACCR_X.Y.Z_pseudo-real_example.xlsm`, the release workbook with the pseudo-real portfolio run and
  its history recorded, built and checked on the Excel runner (mode `example`, `tools/Build-SACCR-Example.ps1`; #1093).

### Changed

- **Calculator** (#1092): the Trade check, Netting set check and Status rows are at the sheet's row height and so are the
  inputs beside them; a regime that gives no figure shows `Rejected`, the reason in the Rule and reference column.
  `Calc_Status` and the other named outputs are unchanged.
- **COREP C 34** (#1096): the 218 cells of simplified SA-CCR and of the original exposure method read `Not yet` no more:
  like every cell not filled they are grey, with the reason in a note. No figure changes.

### Fixed

- In manual calculation, the summary tiles of `Reconciliation` and `TradeReconciliation` and the figures of `ReconSummary`
  show the counts and sums of the reconciliation just written by Run SA-CCR, and the cleared state after Clear outputs,
  without F9 (#1096; review of #733).

### Documentation

- `RELEASING.md` has the steps of the last public release: what the audit adds (no other repository named, impersonal
  wording, a finished repository, OpenSSF Silver) and what follows publication: the version updates removed, four
  scheduled workflows disabled, CodeQL, Scorecard and the traffic export kept, the Excel runner unregistered (#1096).
- **Last public release** (#1095): the README, `SECURITY.md`, `CONTRIBUTING.md`, the issue forms and the installation guide
  name 1.3.7 as the last public release; no new version or contribution is taken up here.
- After the first Scorecard run on `main` (#1096): `Pillow`, used only outside CI, is pinned to 13.0.0, which corrects
  known vulnerabilities of 12.3.0; the source archive includes `.github`, so that Scorecard finds the workflows.
- **User manual 1.3.7** (#1095): Clear staging, the changes of the Calculator and COREP sheets, the example workbook; it
  corrects the 1.3.6 manual, which in one place said that 1.3.5 and 1.3.6 give the same inputs the same fingerprint.
- **Screenshots of the 1.3.7 workbook** (#1095, #1096): the pictures of `docs/assets` and of the manual are retaken; the
  staging files are loaded from the public documents of Windows, so that no picture shows a folder of the runner.
- `release/1.3.7` is the active release branch, for 1.3.7, the last public release (#1095): `docs/GOVERNANCE.md`
  and `.github/dependabot.yml` name it.
- Audit corrections (#1096): no other repository is named, the wording is impersonal, a release history replaces the
  roadmap, statements later work made untrue are corrected; CI lints `desktop/` with Ruff, the packages used outside CI
  are pinned in `tools/requirements-local.txt`, and the test coverage and the repeatable build are documented.
- Security-only window until 2027-12-31 (#1096): security reports are accepted and assessed, no new feature is added, and
  no date for a fix or new version is promised ([`SECURITY.md`](SECURITY.md#security-only-window)).
- **OpenSSF Scorecard** (#1096, #974): a workflow scores the repository's supply-chain practices from `main` and publishes
  the result, shown by a badge in the README. The first score appears with the first run on `main`.
- **K-SACCR Desktop** says that it is an unfinished preview, not continued after 1.3.7, in its status bar and its READMEs;
  the texts no longer promise screens or a Python engine (#1096).
- `SECURITY.md` and `CODE_OF_CONDUCT.md` give GitHub's own reporting tools, and no e-mail address: private vulnerability
  reporting for security, **Report content** and **Report abuse** for conduct (#1096).
- The sources of the released manuals and the dated records are impersonal and link to the repository's present name; a
  grey box covers the runner's folder in one picture of three manuals. Each has a dated note; no result changed (#1096).
- The pseudo-real example portfolio is described by what it holds: invented identifiers and names, amounts, dates and
  prices that are not those of any real portfolio, and a realistic size and composition. Its files do not change (#1096).
- The issue forms open with a notice: no new feature or contribution requests are taken up, and a vulnerability goes
  through the Security tab. The labels `good first issue` and `help wanted` leave the catalogue, now of 18 (#1096).
- The remaining third-person wording is gone from `RELEASING.md`, the workflows, the scripts and this changelog, with the
  last mentions of another repository outside the VBA comments; facts and dates are kept (#1096).
- The comments of the VBA modules are impersonal too, and the tip of **K-SACCR Desktop** says that the preview is not
  continued after 1.3.7 (#1096). No code changes.
- The repository audit of 2026-12-30 for v1.3.7 is recorded in `docs/release-audits/`, with the decisions taken and what
  stays open; the counterparty credit risk picture no longer names another project (#1096).

## [1.3.6] - 2026-12-29

### Added

- **Calculator sheet** (#848): one trade in its own netting set, worked out step by step under the CRR and Basel side by side, from the notional to the EAD, with Excel formulas only, so it works with macros disabled; it reads Params as the engine does.
  `tools/calculator_sheet.py` writes it and checks it against the fixtures' expected figures; `TEST_Calculator` compares it with the engine in Excel.

- **Phase benchmark** (#917): the `benchmark` mode of the Excel quick check times every step a user takes (imports, validation, each phase of Run SA-CCR, Reports views, Record run, exports, a second run) on the pseudo-real portfolio and on 1,000 to 100,000 legs cut from it by `tools/benchmark_portfolio.py`, each in its own Excel, with its peak memory.
  Times and machine in `docs/excel-runs/2026-12-23-benchmark-6c87a54.md`, against a threshold of 60 s for a run: Run SA-CCR exceeds it from 50,000 legs and the `.xlsx` report from the pseudo-real portfolio (#1054, #1055).

- **Reports views checked as one piece** (#839): `TEST_ReportViews` clicks every view in sequence with repeats once all five are filled, checking layout, charts, navigation bar and figures; reconciles the views with one another, `Results` and `Limits`; and checks each view with its sources empty.
  The full quick check then loads the pseudo-real portfolio, runs the same reconciliations and records the time of each view switch in `reports-scale.log`, with a picture of each view.
  The Overview's chart *EAD by counterparty type* now labels its axis in millions, readable at bank scale.

- **Pseudo-real portfolio completed** (#916): `examples/pseudo-real` runs on the template with no manual step (its amounts moved onto the template's FX table at the same EUR value), and adds three intragroup banks, seven synthetic netting sets for every COREP C 34 row the workbook fills, and RunHistory and ResultsHistory files of four quarters.
  `tools/example_portfolio.py complete --seed 916` writes them from the files of #847; the bank figures keep their errors and key, the limits every status.
  Checked on the simplified calculation of the bank figures, and in Excel by the quick check on the completed portfolio.

- **Desktop settings closer to Params** (#1003): Supervisory Parameters edits the factor, correlation and option volatility of the factor table, within the engine's ranges, and a changed one makes the run WHAT-IF; FX Rates adds a currency with its rate and names the source and price date of the rates; every Settings table copies to and pastes from Excel, each value checked as a typed one.
  The adapter writes the factors beside their keys in `SF_Table` and an added currency below the last row of `FX_Table` (at most 200), refusing a key the table lacks; the run record and its exports list both.
  The source and date stay in the run record: the workbook keeps calling hand-typed rates Manual. Offscreen tests only: not run on a real Excel.

- **Cover** (#1038): a new first sheet, `Cover`, on which the workbook opens: version, reporting date, currency and regime, the time, EAD and netting sets of the last run, links to Home, Dashboard, Reports and README, and an entity and classification for the printout.
  Formulas only, so it reads the same with macros disabled, when a line says the commands need them; with macros the line is hidden and every save shows it again. The mosaic is cell fills written by `tools/cover_sheet.py`.
  The navigation bar puts Cover and Home side by side; the Cover carries none.

- **Desktop workbook pages** (#1014): Report views, History, Limits, Reconciliation, COREP (CSV export per template) and Basel vs CRR show what the engine workbook wrote, read by the adapter; nothing is recomputed.
  History records the run shown, exports and imports the CSV v7 files and gives them to the engine at each run (portfolio file schema 2); the limit levels are in Run settings.
  Offscreen tests only: not run on a real Excel. Inventory: `docs/desktop/WORKBOOK_COVERAGE.md`.

- **Netting set view** (#838): the Netting set view of Reports shows the SA-CCR breakdown of a netting set you choose, by counterparty and netting set (two drop-downs, the only cells you type on the sheet): RC, add-on of each asset class, multiplier, PFE, alpha, EAD, the unmargined cap of a margined set, and the last five periods of ResultsHistory.
  Every figure is a formula on the netting set's row of Results, with the difference from the engine's output; a selection leaves the results current.

- **Limits** (#837): a new output sheet, `Limits`, and the Limits view of Reports compare each counterparty's EAD with its internal limit: OK, EARLY WARNING, BREACH, ESCALATION, INCOMPLETE or NO LIMIT, at three levels on Params (80%, 100%, 120%).
  Each run lists them from the most critical and adds a Checks line for every BREACH and ESCALATION (`LIMIT-*`, `PRM-LIMITS`).

- **Results history** (#1011): a new protected output sheet,
  `ResultsHistory`, after `RunHistory`, keeps the netting sets of the runs
  you record, for charts and comparisons by netting set, counterparty and
  report category. **Record run** now writes one row per reporting date,
  regime and VALID netting set of `Results` (counterparty, its report
  category and intragroup flag on `Counterparties` at the time of the
  record, margined, RC, PFE, EAD, the six add-ons and the input fingerprint)
  together with the RunHistory rows, under the same rules: it refuses
  results that are not current, asks before replacing the rows of the same
  date and regime on both sheets, and changes both or neither. The netting
  sets must add up to the RunHistory totals (EAD, RC, PFE and the count of
  netting sets), or the record is refused. **Export ResultsHistory file**,
  **Import ResultsHistory file** (Run history menu) and the
  **ResultsHistory** template (Templates menu) carry the sheet in a CSV file
  of its own (ResultsHistory version 1, at most 50,000 records); an import is
  refused when a date and regime of the file has no RunHistory row or does
  not add up to it. Above 40,000 rows (`HD_WARN_ROWS` in `CORE_Config`)
  Record run and an import warn. The CSV contract goes to version 7; the
  other files are unchanged. `CORE_Engine.ResultsHistoryCheck` makes the
  check available to the reports. `RecordRun_Silent` now reports
  `detail=N`, and `ExportResultsHistory_Silent` and
  `ImportResultsHistory_Silent` serve automation and tests;
  `TEST_Reconcile` covers a first record, a replacement, a refusal, a
  mismatch, the export and import, and an import without RunHistory rows
  (29 cases, 335 checks), and `TEST_CsvReader` the two new fixtures (174
  cases, 486 checks); `TEST_MainState` checks the filter and protection of
  the new sheet too (51 cases, 814 checks). The Excel quick check passed on
  the runner.
- **Reports: Top 10** (#836): after a run, the Top 10 view of the `Reports`
  sheet ranks the counterparties of the Overview's run by EAD: each netting
  set counts under the counterparty its `Counterparty ID` names on
  `Counterparties`, ties are ranked by ID, and the ten largest are shown
  with name, ID, category, EAD with a data bar, share and cumulative share,
  under three cards (Top 10 EAD, Portfolio share, Other counterparties) and
  a chart of the share and cumulative share. A summary adds the other
  counterparties and the netting sets not ranked (no counterparty ID or an
  unknown ID, never grouped by name) to the Overview's total, and a closing
  line counts them. Against the latest earlier run of the same regime on
  `RunHistory`, each counterparty shows its previous EAD, rank and change
  from that run's netting sets on `ResultsHistory`, each put under the
  counterparty `NettingSets` gives it today, as `ResultsHistory` records
  the counterparty as text; without that run or its netting sets a note
  says so. The Overview gains the table *Exposure concentration* (largest
  counterparty, top 3, 5 and 10, with count, EAD and share) under its
  history, so the Overview and the Top 10 go on to row 41, and the chart
  *Share of EAD* of the Counterparty type view runs from 0% to 100%. Record
  run and the imports refresh the previous figures without a new run; every
  operation empties the view and an edited input shows it **OUT OF DATE**.
  The figures come from `CORE_Reports`, through `CORE_Engine.ReportTop10`
  and `CORE_Engine.ReportTop10Change`. `TEST_ReportViews` checks the view,
  the previous period and the core functions (17 cases, 85 checks), and
  `tools/test_report_top10.py` holds the template to the names, labels,
  cards, chart, data bar and status formula. The user manual describes the
  view.
- **Reports: Counterparty type** (#835): after a run, the Counterparty type
  view of the `Reports` sheet shows the run of the Overview (its regime and
  reference date) by the report category of each netting set's counterparty
  on `Counterparties`: banks, of which intragroup, NBFI, corporates, CCPs,
  clearing brokers, not classified and a total equal to the Overview's
  cards, with RC, PFE, EAD and share of EAD, and a bar chart *Share of
  EAD*. A line under the table counts the netting sets that are not
  classified (no counterparty ID, an unknown ID or no category) and the
  banks without an intragroup flag. Against the latest earlier run of the
  same regime recorded on `RunHistory`, it shows each category's previous
  EAD and its change from the netting sets of that run on `ResultsHistory`,
  each in the category recorded then; without that run, or without its
  netting sets, a note says so and no change is shown. The Overview gains
  the chart *EAD by counterparty type* under its trend. Record run and the
  imports of RunHistory and ResultsHistory refresh the change without a new
  run; every operation empties the view first and an edited input shows it
  **OUT OF DATE**. The figures come from `CORE_Reports`, through
  `CORE_Engine.ReportCounterpartyType` and
  `CORE_Engine.ReportCounterpartyTypeChange`. `TEST_ReportViews` checks the
  view, the change and the core functions (13 cases, 60 checks), and
  `tools/test_report_counterparty_type.py` holds the template to the names,
  labels, charts and status formula.
- **Reports: Overview** (#834): after a run, the Overview view of the
  `Reports` sheet shows three cards (Total EAD, Replacement cost, Potential
  future exposure) with the EAD, RC and PFE of the `TOTAL` row of `Results`
  of the default regime of Params (the first `TOTAL` row when that regime has
  no netting set), the same figures as the Dashboard, under a line with the
  reference date, the regime and the currency. Against the latest earlier
  period of the same regime recorded on `RunHistory` (#832) it shows the
  change as an amount and a percentage, and a line chart and table of EAD,
  RC and PFE by reference date: up to nine earlier periods and the run.
  Without an earlier period it says so and shows no change and no trend;
  without current results it shows no figure, as the Dashboard. Record run
  and an import of a RunHistory file refresh the change and the trend
  without a new run; every operation empties the view first, and an edited
  input shows it **OUT OF DATE**. The figures are computed by a new core
  module, `CORE_Reports`, reached through `CORE_Engine.ReportOverview`. The
  table *Exposure concentration* of the reference design comes with #836;
  the chart *EAD by counterparty type* came with #835. A new suite,
  `TEST_ReportViews` (10 cases, 43 checks), checks the view; `Test_RunAll`
  now runs fifteen suites after the harness, and `tools/test_report_overview.py`
  holds the template to the names, cards, chart and status formula.
- **Reports sheet** (#833): a new protected output sheet, `Reports`, after
  the `Dashboard`, holds the reports of the last run one view at a time:
  **Overview**, **Counterparty type**, **Top 10**, **Limits** and **Netting
  set**. A bar of five tabs under the title chooses the view; the active tab
  is teal, the others grey. Each view has its own block of columns, and one
  routine shows that block and hides the other four, restores its widths,
  shows only its charts and shapes and selects its top, so the report always
  sits in the same place under the bar; a second click on the active tab
  changes nothing. Each view shows a placeholder until its issue fills it
  (#834–#838); the layout and the pattern of the views, from reference
  designs, are in `docs/workbook/REPORTS.md`. The Go to menu, the
  navigation bar, Home, the README sheet and Sheet help list the sheet.
  `TEST_MainState` checks every view and a repeated click (51 cases, 809
  checks) and `TEST_Buttons` clicks two tabs (11 cases, 32 checks), the
  counts the evidence policy now expects; the sheet review of the quick
  check pictures each view; `tools/test_reports_sheet.py` holds the
  template to the routine's constants.
- **Run history** (#832): a new protected output sheet, `RunHistory`, after
  `Checks`, keeps the totals of the runs you choose to keep, so that two
  periods can be compared. **Record run** (K-SACCR tab, new **History** group)
  writes one row per `TOTAL` row of `Results`: the reporting date (Params
  `AsOfDate`), the regime, EAD, RC and PFE, the VALID netting sets the total
  covers, the trade legs calculated in them, the input fingerprint of the run
  and the time of the record. It refuses results that are not current (out of
  date, edited, or no run) and asks before replacing a row with the same
  reporting date and regime. The netting set, status and regime columns of
  `TradeCalc`, from which it counts the legs, are part of the check of edited
  outputs, so a leg changed after the run makes the results `EDITED`, and
  the refusal names `TradeCalc`; `TEST_MainState` checks it (50 cases, 758
  checks, the count the evidence policy now expects). Nothing on the sheet is typed; **Clear outputs**
  leaves it as it is.
- **Export RunHistory file** and **Import RunHistory file** carry the history
  to the next workbook as a CSV file with a contract of its own (RunHistory
  version 1); an import replaces the rows of the sheet, after asking, only
  when the whole file follows the contract, and marks them `IMPORTED` with the
  file's name. The blank template is on the **Templates** menu. The CSV
  contract goes to version 6: it adds the RunHistory file, a key of two
  columns (reporting date and regime) and the `datetime` type
  (`yyyy-mm-dd hh:mm:ss`). The other files and their versions are unchanged.
- `RecordRun_Silent`, `ExportRunHistory_Silent` and `ImportRunHistory_Silent`
  for automation and tests; `TEST_Reconcile` covers the record, the
  replacement, the refusals, a failed write, the export and the import
  (26 cases, 294 checks), and `TEST_CsvReader` the two new fixtures
  (168 cases, 466 checks).
- A **Help** group on the K-SACCR tab (#988), before Python app: **Sheet
  help** shows the help of the sheet you are on, the text the Help button of
  every sheet showed until now, and **README** and **Checks** open those
  sheets. The Ribbon has a new icon for Sheet help.
- **References between the input sheets** (#864): the CSV contract declares,
  beside each file's key, the columns that hold another file's key, with the
  severity and code of an orphan and of a row that no row names: a trade
  leg's netting set (ERROR `TR-NETTING-SET`, and `CSV-NETTING-SET-UNKNOWN` on
  import, as before) and a netting set's counterparty (WARNING
  `NS-COUNTERPARTY-UNKNOWN`, as before; a blank ID is not linked). The
  workbook (the generated `CORE_CsvSchema`), the Python reference
  (`check_references`) and the table in `CSV_CONTRACT.md` read the same
  declaration, and the gate fails when they differ or when a declared code is
  not in the diagnostics registry. The contract stays at version 6: no file
  gains or loses a column.
- **Run SA-CCR** and **Validate inputs** write, for each reference that does
  not hold together, one INFO line `REF-SUMMARY` with the number of orphans
  and of rows that no row names, and a counterparty that no netting set names
  is a new INFO line, `CP-NO-NETTING-SET`, with its row. A reference that holds
  together gives no line, so a clean run still reads "No issues found." No
  EAD, status or run class changes.
- **Drop-downs on the referring columns** (#864): `Counterparty ID` on
  NettingSets offers the IDs of Counterparties, and `NettingSetID` on Trades
  the IDs of NettingSets, through the new workbook names `Counterparties_IDs`
  and `NettingSets_IDs`, which follow the rows of their sheet. A value outside
  the list is kept with a warning, and an import is never blocked: the run
  judges the value.
- **Desktop application, Light and Dark themes** (#944, preview of v2.0.0):
  Settings, Application, **Theme** offers **Light**, the current style, and
  **Dark**, a black window with light text, very dark grey cards, tables and
  fields with visible edges, and light blues in place of the navy. The theme
  applies at once to every page and dialog and is saved for the next start;
  `Follow Windows`, or any other saved value, opens in Light with a note.
  `--theme Dark` starts in Dark. Light looks exactly as before. Every text and
  background pair of both themes reaches 4.5:1, and a test finds no colour
  written outside the tokens (`tools/test_desktop_shell.py`,
  `tools/test_desktop_settings.py`). The preview in `desktop/preview`, a
  mock-up, is unchanged.
- **Desktop application, traceable results** (#698, preview of v2.0.0): the
  Excel/VBA adapter reads back the parameter list of the Params sheet as the
  run left it, from `Params_Code` down to the first row without a code, as the
  table `parameters` of the result (`AsOfDate` as an ISO date). The Run record
  tab of Results, the JSON export and the HTML report show the parameter set
  the run used. The Dashboard page and the report also show the add-on of each
  asset class summed per regime (CRR and BCBS never added together) and the
  number of netting sets by status, values the engine supplied and the
  dashboard already read but did not show. No figure is calculated by the
  application.
- **Desktop application, the remaining Settings pages** (#950, preview of
  v2.0.0): **Run Settings** gains the **Table of closing days**, added with a
  calendar, kept sorted and without repeats, at most the 100 the workbook
  holds, with Remove, Remove all and Reset to template, and a warning when
  the chosen Bank holidays ignore the table. **Supervisory Parameters** shows
  the 16 regulatory parameters and the 26 supervisory factors with their
  references, read-only until **Edit**; a parameter off its regulatory value
  makes the run **WHAT-IF**, named in a banner, until **Restore regulatory
  values**, except the convention IRBucketOffset, which the engine does not
  compare either: its change is noted and the run stays REGULATORY. The supervisory factors are shown, not edited, since the engine
  contract carries parameters only. **FX Rates** shows the units of each
  currency per 1 unit of the reporting currency, requoted when the currency
  changes, with a rate editable per currency and **Reset to template**. The
  three tables are saved in the user's settings, version 1 still: a file
  written before them loads as it did. A run sends every supervisory
  parameter as the page shows it, so that a workbook whose Params holds other
  values still runs with them, and the edited closing days and rates, rebased
  on the run's reporting currency, to the Excel/VBA engine; a table of closing
  days or rates never edited leaves the engine workbook's own in place. The pages write no colour of
  their own and are dark with light content in the Dark theme. Every column
  of the tables can be dragged wider or narrower: it starts at the width of
  its contents and keeps the user's width when the table is refreshed
  (`tools/test_desktop_settings.py`). Static checks and offscreen tests only:
  not run on a real Excel.

- **Desktop portfolios in SQLite** (#865): the desktop application keeps each
  portfolio in one SQLite file, `portfolio.sqlite` in the data folder by
  default or the **Portfolio file** chosen on Calculation, with the runs made
  on it. The tables are generated from the CSV contract
  (`docs/desktop/portfolio-schema.sql`, gate `tools/portfolio_schema.py`, run
  by `tools/check.py`); values are kept as the contract's text, so the
  pseudo-real examples go through the database and come back byte for byte.
  The foreign keys the contract now marks `"database": "enforced"` are the
  database's own, so a trade on a missing netting set, and in the application
  also a netting set naming a counterparty that is not on Counterparties, is
  refused: add the counterparty first, or leave the ID blank. The workbook is
  unchanged and keeps its warning `NS-COUNTERPARTY-UNKNOWN`. Each change on an
  input page is saved in one transaction; a run keeps its identifier, inputs
  with their SHA-256, run settings, the parameters sent and used, and the run
  document. The file records its schema version; a file of an earlier version
  or contract is copied next to itself, then migrated, and a later one is
  refused unchanged. **Back up** on Calculation copies the open file. A
  portfolio folder of an earlier version is read into a new file once. See
  `docs/desktop/PORTFOLIO_DATABASE.md`; `tools/test_portfolio_store.py`
  (25 tests) and the desktop tests. Offscreen tests only: not run on a real
  Excel.

### Changed

- **The quick check's run at scale reads `Checks` and the bank reconciliations** (#864, #916): it runs Validate inputs before the run, fails on any reference line of `Checks` after either, and records the rows of each reconciliation result.
  `examples/pseudo-real/README.md` now gives the run of the completed files.

- **Pseudo-real portfolio rebalanced on review** (#916): `example_portfolio.py rebalance` gives the profile of a universal bank: about 32% banks (8% of the group), 20% NBFIs, 30% corporates, 15% CCPs and 3% clearing brokers of the CRR EAD; every EAD of the earlier files stays.

- **Pseudo-real national codes no register holds** (#916): `example_portfolio.py recode` gives the 205 national codes the office code `000` and a check digit that fails the Italian VAT number and the French SIREN and VAT key; 16 of them had a valid Italian check digit, so they could have been a real company's. No other value changes.

- **Export report writes an `.xlsx` in under a minute at bank scale** (#1055): column A is wrapped and the ratio format set over ranges of rows rather than cell by cell, and the input and output fingerprints are computed once for the export.
  At 100,000 legs the export goes from 344 s to 48 s, on the pseudo-real portfolio from 66 s to 10 s (`docs/excel-runs/2026-12-25-benchmark-d6f5e99.md`); same sheets, values and formats.

- **Run SA-CCR ends in seconds at bank scale** (#1054): the 18 status cells no longer fingerprint every input twice at the end of an operation; the fingerprints are computed once, checked again after Excel recalculates (a volatile input may have moved) and then released.
  At 100,000 legs the end of a run goes from 80 s to 9 s and the run from 160 s to 91 s (`docs/excel-runs/2026-12-24-benchmark-46a301a.md`); same results and statuses.

- `NS-NO-TRADES` gives the netting set's row on its sheet, and an INVALID
  netting set that no trade leg names now has the line too, so that the
  summary counts every such set (#864). `TEST_InputValidation` covers the
  orphans, the rows that no row names, the summary in a run and in Validate
  inputs, references that hold together, IDs in another case or with spaces,
  and the drop-downs (221 cases, 421 checks). The pseudo-real examples of
  #847 hold together: no orphan and no unreferenced row in either reference.

- The sheets no longer carry a **Help** button (#988): the help of a sheet is
  on the Ribbon only, through **Sheet help**. The other sheet buttons, the
  navigation bar and the charts, cards and tiles stay where they are. The
  subtitle of Counterparties points to Sheet help. `TEST_Buttons` checks that
  no sheet holds a Help button and runs Sheet help on every sheet (10 cases,
  29 checks).

### Fixed

- **Desktop Run Settings are readable**: the calendar of a date shows every day, a date field shows the whole date,
  and the fields and labels of the form keep their own width instead of running across the page.
- **Report changes refuse a previous period whose detail disagrees** (#1035): Counterparty type and Top 10 compare
  only when the ResultsHistory netting sets add up to the RunHistory totals; the desktop labels amounts shown in
  thousands or millions.
- **The Reports view tests leave no row on ResultsHistory** (#1017). The
  case `overview-refresh` of `TEST_ReportViews` runs Record run, which since
  #1011 writes `RunHistory` and `ResultsHistory` together, but the suite
  emptied `RunHistory` only, so one test row (counterparty *Test case
  overview-refresh.crr*) stayed on `ResultsHistory` after `Test_RunAll` and
  in the pictures of the quick check. The suite now empties both sheets
  before the first case and after the last, as `TEST_Reconcile` does, and a
  new check, `history-cleared`, shows that Record run wrote
  `ResultsHistory` and that neither sheet keeps a row (10 cases, 43
  checks). Test code only: no macro, template or calculation changes.
- **The desktop start tells why PySide6 cannot be imported** (#1012). A failed
  Qt import used to print "PySide6 is not installed" whatever the cause, which
  sent the user to install a package that was there: after an upgrade that did
  not finish, the `PySide6` folder had lost its `__init__.py`. The start of
  `python -m ksaccr_desktop` and the preview's `--check` now print the Python
  in use and its version, the exception as it was raised, what was found of
  PySide6 (not found, a folder without `__init__.py`, or installed and
  failing) and the next step: install it, or remove every Qt package of that
  Python and install it again. The exit code stays 2. The diagnosis is
  `desktop/ksaccr_app/qt_import.py`, tested without PySide6 by
  `tools/test_qt_import.py`; `Start-Desktop-Preview.cmd` no longer tells the
  user to install a PySide6 that may be installed. `desktop/Start-Desktop.cmd`
  is a double-click start of the application: it finds the checkout from its
  own folder, runs the new `--check` and opens the window without a console.
- **COREP C 34.03 meets the EBA 4.2 validation rules** (#922; decisions 19 and
  20 of `docs/corep/C34.md`). The CMV of every row is also netted per category
  sub-set, the number of risk categories of the leg's transaction, so a row of
  trades in one category, or in two, three or more, no longer shows more CMV
  than its total row (rules v09815_m and v09816_m to v09824_m, column 0050).
  The largest-currency and largest-pair rows count a transaction, and its
  notional, in the currency or pair of its largest leg only, so a
  cross-currency swap no longer counts in two currency rows (v09817_m and
  v09819_m, columns 0030 and 0040); their CMV and add-on stay those of their
  hedging sets. Some C 34.03 cells change on portfolios with trades in several
  risk categories or cross-currency swaps; no input, EAD, RC, PFE, C 34.02.a
  or C 34.06 cell changes. `tools/corep.py` evaluates every active rule on the
  test portfolios, and `TEST_Corep` on the sheet after a run of the
  demonstration portfolio (10 cases, 30 checks).

### Documentation

- **Last public release**: the README states that 1.3.6 is the last public release of K-SACCR; development continues
  privately, and this repository keeps the released versions, their source and their history.
- **Documentation aligned with the code** (#1015): commands name a generic checkout, `C:\path\to\K-SACCR`, and `check_local_paths` in `tools/check.py` refuses a workstation or home folder; README and INSTALLATION give the rows each input sheet's validation covers.
  TestCatalogue marks T15, T19, T21, T24, T25 and T28 `Independent` as `tests/` does, with T15 at the R package's figure; a test compares the sheet with `tests/expected`.
- **Screenshots of the 1.3.6 workbook** (#1015): `docs/assets` and the 1.3.6 manual's pictures retaken by the screenshots mode, which adds Cover, Counterparties, Limits, COREP C 34.02, the five Reports views and the two history sheets after three recorded quarters.
  `tools/screenshots.py --manual` refreshes the manual's copies from the same run; the README shows the new pictures and that the workbook opens on the Cover.
- The user manual for 1.3.6, `docs/user-manual/v1.3.6/`, started from the 1.3.5 manual, which stays as
  released. New chapters describe the Reports sheet with its bar of five views and the Overview (#833, #834),
  the four other views as planned (#835 to #838), and the RunHistory and ResultsHistory sheets with Record
  run, its refusals, the sum check and the export and import of their files (#832, #1011); a new section
  describes the references between the input sheets, the `REF-SUMMARY` and `CP-NO-NETTING-SET` lines and the
  drop-downs (#864). The manual covers Sheet help in place of the Help buttons (#988), the K-SACCR tab in
  eleven groups, COREP C 34.03 under the EBA validation rules without its known gaps (#922), the CSV contract
  version 7 and K-SACCR Desktop as a preview of v2.0.0 (#944, #698, #950, #865). The other screenshots are those of
  the 1.3.5 manual; Reports, RunHistory and ResultsHistory have pictures from the Excel quick check. The README, the
  repository structure and the CSV contract link to it.
- The desktop application's README (`desktop/ksaccr_desktop/README.md`) has a Setup section:
  it creates the checkout's `.venv` and installs PySide6 into it, the environment its start
  command uses, as the desktop preview does. Its Start section says to `cd` into `desktop`
  first and what the "not recognized" error means.
- The website's download buttons, checksum link, status line, certification note (fourteen suites), release
  link and user manual link point to release 1.3.5, now published.
- The VBA house style asks for a descriptive loop counter (`TradeIndex`,
  `RowIndex`) in every loop that is added or changed, instead of a single
  letter. Existing loops keep their counters until they are changed; there is
  no bulk rename.
- The GitHub settings table records that auto-merge is off, by decision, and
  that the CodeQL default setup is now off.
- The release guide has a wiki step (#1006): once a release is published, the
  wiki is brought to it (the version it states, the pages of what changed, the
  screenshots, links to `main` only) and its commit is recorded with the
  release evidence; the maintainer checklist has a row for it and the
  governance names it. The wiki, which still stated 1.2.0 on most pages, was
  brought to 1.3.5.

### Maintenance

- **Netting set view checked on every netting set** (#838): `TEST_ReportViews` case `views-every-set`, with CRR and with Basel
  as the default regime, compares the view of every VALID netting set of the demonstration portfolio with its Results row.
- **Less work per pull request** (#1022): `tools/sync_readme_counts.py` writes the test counts of the
  README from the evidence policy, `tools/check.py` fails when they differ, and the contributing rules
  limit an entry to three lines and leave the user manual to the release.
- The Excel quick check on the self-hosted runner leaves no Excel running, with a window
  or hidden (#999). A last step, **Close every Excel on the runner**
  (`tools/Close-SACCR-Excel.ps1`), runs whenever the job took the Excel runner lock,
  also after a failure, right before the lock is released; a job that could not take the
  lock ends nothing, as the Excel running is then another job's. It ends every `EXCEL`
  process on the machine, also one opened by hand, by decision; an opened
  workbook's unsaved work is lost. The run log and the job summary list each process
  ended, with its ID, its start time and whether it had a window, never the window's
  title. The step fails, and names the process, when an Excel is still running after it.
  `tools/check_workflows.py` requires the step, and `tools/test_close_excel.py` runs the
  script against stand-in processes (skipped without `pwsh`).
- CodeQL moves to `github/codeql-action` 4.39.6 for `init` and `analyze` together, and Dependabot
  groups the action's steps into one pull request, as CodeQL fails when they run different versions.
- Set `release/1.3.6` as the active development branch and the target for
  Dependabot, after release 1.3.5; `release/1.3.5` is retained and takes no new work.
- A new commit on a pull request cancels only the static-checks run of the
  commit it replaces. Pushes to `main` and the release branches and manual runs
  each have a run of their own and no longer cancel one another, so every push
  keeps its **Repository integrity** result. `tools/check_workflows.py` checks
  the concurrency group.
- **Keep milestones issue-only** is recorded as schedule-only, with no pull request event
  (#1033): an HTTP error fails with an annotation naming its kind, and a watch job, also run daily by
  `labels-drift.yml`, fails when the scheduled scan is missing, late or unsuccessful.
- **Keep milestones issue-only** no longer has a `pull_request_target`
  trigger. GitHub refuses that event on public repositories by default, so
  every pull request event ended in `startup_failure` from 2026-12-03 (#967);
  the policy that would allow it stays as it is. The daily run, unaffected,
  clears any milestone a pull request carries, so one set by mistake stays at
  most until the next run.
- Code scanning moves to a versioned CodeQL workflow, `.github/workflows/codeql.yml`:
  it adds JavaScript (the label scripts) to the workflows and the
  Python tools and runs the `security-extended` query suite. Pull requests into
  `main` and the release branches are analyzed without uploading results; pushes to
  `main` and a weekly run upload them. The default setup is turned off when the
  workflow reaches `main`. It is not a required check.
- A weekly, read-only check, **Detect settings drift** (`settings-drift.yml`),
  compares the live rulesets and merge settings with
  `docs/setup/repository-settings.json` and fails on any difference (#978).
  What its token cannot read, the merge settings and the bypass lists, is
  listed as not checked; `tools/check_settings.py` is run with an
  administrator's token before an integration. `tools/check.py` validates the
  manifest, and `tools/check_workflows.py` keeps the workflow read-only.

## [1.3.5] - 2026-12-08

### Added

- Input screens of the desktop application (#697, `desktop/ksaccr_app/portfolio.py`,
  `desktop/ksaccr_desktop/input_pages.py`):
  - Counterparties, Netting Sets and Trades pages: a filtered, sortable list, and New, Edit and Delete through a
    form generated from the CSV contract (its fields, order, allowed values and required fields), with keyboard
    navigation;
  - every check is the contract's reference implementation (`tools/csv_contract.py`): a record that breaks the
    contract is not stored and stays in its form with each finding's code and message, the fields at fault
    marked; a trade needs its netting set first; a netting set or counterparty that others refer to is neither
    deleted nor renamed; a netting set on an unknown counterparty is stored with the engine's warning
    `NS-COUNTERPARTY-UNKNOWN`; *Check the portfolio* adds the rules between the legs of economic trades;
  - the portfolio is the contract's CSV files in the portfolio folder (Calculation; by default `portfolio` in the
    data folder, followed when either folder changes), saved after each change and read by a run; a save that
    fails is undone and told; the portfolio folder opens while an economic trade still misses a leg, so that its
    entry can be finished; Import accepts a folder only when every file keeps the contract and every rule between
    records holds, an earlier version included, and Export writes files the contract reads back byte for byte;
    demo mode shows a synthetic portfolio and never saves it;
  - what cannot be entered is documented in `desktop/ksaccr_app/README.md`;
  - `tools/test_desktop_portfolio.py` (18 tests, round trips of IR, FX and economic trades and netting-set
    configurations) and 9 window tests.
- Results and Reports screens of the desktop application (#698, `desktop/ksaccr_desktop/results_pages.py`):
  - Results shows the netting sets of a run and, for the one selected, its hedging sets, buckets and trades as
    the engine supplied them; the checks; and the record of the run (engine, version and host, times, settings,
    parameter overrides, input files with their SHA-256 and fingerprint, evidence; the error of a run that did
    not finish);
  - Reports saves the run as JSON and as an HTML report and opens a saved run again: `run_export.load_run`
    gives back its record and result, and a test checks that the dashboard and the drill-down of the opened run
    are those of the run itself; an opened run says so, and a bad file or folder is told in words;
  - values of the engine's tables are shown digit for digit; only RC, PFE and EAD follow the amount units;
  - 3 export tests and 5 window tests.
- Settings of the desktop application (#950, `desktop/ksaccr_app/app_settings.py`, `engines.py`,
  `desktop/ksaccr_desktop/settings_pages.py`):
  - the Settings page holds Run Settings (reporting date, currency, regime, conventions, calendar, weekend) and
    Application (engine workbook, macro trust mode, data folder, theme, amount units); Supervisory Parameters and
    FX Rates are still planned and say so;
  - the settings are saved at every change in the user's own file outside the repository
    (`%APPDATA%\\K-SACCR\\settings.json`; `--settings FILE` chooses another); every entry is checked on load and
    one that is not valid falls back to the default with a note in words;
  - Run without `--demo` builds the Excel/VBA engine of the chosen workbook and the request of the input folder;
    a missing workbook, folder, Excel or file is told in words and nothing is started. The macro trust mode is
    the existing one (Trust Center by default; the session-only mode is an explicit choice with a warning);
  - the amount units (Units, Thousands, Millions) scale the figures of the Dashboard and name the unit in its
    headings; the engine's values and the exports stay unscaled;
  - `tools/test_desktop_settings.py` and 3 window tests.
- Desktop application shell (#695, `desktop/ksaccr_desktop`, started with `python -m ksaccr_desktop --demo`):
  - a sidebar with the eight sections (Dashboard, Counterparties, Trades, Netting Sets, Calculation, Results,
    Reports, Settings), keyboard navigation (arrows, Ctrl+1 to Ctrl+8, F5 to run, Ctrl+B for the sidebar), a
    sidebar that narrows below 900 px, and high-DPI scaling without rounding;
  - style tokens in one place (`tokens.py`), shared with the workbook where the two meet: the header colour and
    the first font are those of `docs/workbook/sheet-style.json`; the Qt style sheet is built from them and
    writes no colour of its own; a test checks that every text and background pair reaches 4.5:1;
  - empty, loading and error states that are told in words, never by colour alone; a page that is not built
    yet says it is planned and names its issue;
  - `DemoEngine`: a deterministic demonstration engine with invented figures, so that the application runs
    without a workbook or Excel; the Calculation page starts, follows and cancels a run on it and the Dashboard
    shows its result;
  - `--screenshots FOLDER --scale 1.5` saves the eight pages as on a high-DPI screen (scale 1 to 4, named
    `01-dashboard@1.5x.png`), so the look on the Windows candidate is recorded with one command per scale
    (`desktop/ksaccr_desktop/README.md`); the scale replaces the one the display is set to in Windows, so
    `--scale 1.5` gives the same pictures on a screen at 100 % or 150 %, and each file is named after the scale
    the window actually had;
  - `tools/test_desktop_shell.py` (23 tests; the 10 window tests need PySide6 and run on Qt's offscreen platform);
  - not in this change: the Counterparties, Trades, Netting Sets, Results, Reports screens (#697,
    #698), the dark theme (#944) and the Windows screenshots of the candidate.
- Run workflow of the desktop application, application layer (#698, `desktop/ksaccr_app`; the screens follow
  #695 and #697):
  - `RunService` runs the engine on a worker thread, reports each step, cancels on request and allows one run
    at a time; the record of a run holds the engine and its version, the settings, the SHA-256 of every input
    file and the checks;
  - the engine contract gets two optional arguments, `cancel` (a `CancelToken`) and `progress`, and a sixth
    error code, `RUN-CANCELLED`, all within contract version 1; the Excel adapter ends its Excel process on a
    cancel and reports eight steps;
  - `run_export` writes a run as JSON, which `load_json` reads back, and as a self-contained HTML report
    that escapes every value and recalculates nothing;
  - `python -m ksaccr_app.run_cli` runs the engine from a terminal and prints the steps, until the screens exist;
  - `dashboard.py` reads the dashboard out of a result: the engine's totals, the netting sets with their RC, PFE
    and EAD, the sum of each add-on column, status and check counts, the provenance of the figures, and the
    drill-down from a netting set to its hedging sets, buckets and trades and from a trade back to its line;
    it recalculates nothing, and a figure the engine did not supply is shown as missing, never filled in;
    `run_cli` prints it after a run;
  - `tools/test_desktop_app.py` (23 tests) and 5 new engine tests.
- The Excel/VBA adapter runs the workbook's `Auto_Open` macro after opening it, as Excel does for a user (#696),
  called as a VBA macro: `RunAutoMacros`, which `tools\Check-SACCR-Protection.ps1` uses, also looks for Excel 4.0
  (XLM) macros, and the first real run stopped on "Excel 4.0 (XLM) macros have been disabled". Without it the sheets are not protected for the user
  interface only, and the adapter's writes and the macros' writes to the input sheets were refused.
  `live_check` prints the engine's detail and the error behind it.
- The engine contract of the desktop application and its Excel/VBA adapter (#696, `desktop/ksaccr_engine`):
  - `contract.py` holds version 1 of the contract (`RunRequest`, `RunResult`, five stable error codes);
  - `ExcelVBAEngine` runs a copy of the engine workbook in an Excel process of its own, invisible, through
    the silent entry points (`ImportCsv_Silent`, `ImportBankCsv_Silent`, `ValidateStaging_Silent`,
    `CommitStaging_Silent`, `RunSACCR_Silent`, `ExportEvidence_Silent`), writes the settings to Params by
    parameter code, and reads Results, HedgingSets, Buckets, TradeCalc and Checks by column header;
  - after every outcome it closes the copy without saving, quits Excel, and ends that process if it has not
    exited; the processes it starts are recorded, so an Excel left by a crashed session is ended at the next
    start, and only if it is still an Excel;
  - it changes no security setting: the macros run only if the Trust Center allows them, or in that one Excel
    session if the user chose `SESSION_LOW`; where a policy blocks them the run stops with `ENGINE-UNAVAILABLE`;
  - `docs/desktop/ENGINE.md` documents the requirements, macro trust, failure messages and the tests;
    SECURITY.md records the decision of 2026-12-07;
  - `tools/test_desktop_engine.py` runs the flow against a fake Excel (32 tests) and ties the adapter to the
    workbook source; `python -m ksaccr_engine.live_check` is the check on a real Excel, which no pull
    request runs. `pyproject.toml` gives mypy the `desktop` folder as its module path.

- Desktop preview: a Settings group in its navigation splits the workbook's Params sheet in three
  pages (#871): **Run Settings** (reporting date, reporting currency,
  default regime, day count, calendar and its closing days), **Supervisory Parameters** (the
  regulatory parameters and the supervisory-factor table with their references, read-only until
  **Edit**, with a WHAT-IF banner when a value leaves the regulatory set) and **FX Rates** (the FX
  table, its source and price date); the earlier Settings page becomes **Application**. The values
  are the template's, from `desktop/preview/demo_params.json`, which `tools/preview_params.py`
  extracts and `tools/check.py` keeps up to date. The settings are saved per user, outside the
  repository (`%APPDATA%\K-SACCR\preview_settings.json`), at every change and loaded at the next
  start; the template's values apply to anything not saved, and an invalid entry is ignored with a
  note. Closing days are picked with a calendar, kept sorted and never duplicated, with **Remove all**
  and **Reset to template**; **Reset all settings to template** is on the Application page. The
  navigation groups fold, and the pages fit 125 and 150% scaling. No workbook change.
- **The K-SACCR tab, the navigation bar and the row heights reorganised** (#905), on the
  screenshots of 2026-12-03:
  - **Ribbon.** The split button **Run** is named **Run SA-CCR**. The bank's figures leave the
    Import CSV menu for a new **Reconciliation** group: an **Import bank figures** menu
    (BankNettingSets file, BankTrades file), a **Clear bank figures** menu and an **Open** menu of
    the five bank and reconciliation sheets. Navigate opens with a large **Dashboard** button. A
    new **COREP** group lists the eight C 34 sheets, and the Go to section Reporting is named
    COREP. The Desktop group is named **Python app** and its button **K-SACCR Desktop**. The
    keytips and the contract are in `docs/workbook/RIBBON.md`.
  - **Navigation bar.** The frozen rows of a sheet hold, after Start and Inputs, as many more whole
    sections as fit, never one cut by the freeze line; the rest scrolls below, as before
    (`tools/navigation_bar.py`).
  - **COREP tab color.** The eight C 34 sheets have a teal tab (`008080`), a role of their own
    (Regulatory report) in `docs/workbook/protection.json` and `sheet-style.json`, protected as an
    output sheet.
  - **Buttons.** The button groups of the title rows, and the Help button of Params, sit 3 pixels
    higher.
  - **Row heights.** Commit import, the CSV import of Counterparties, BankNettingSets and
    BankTrades, and their Clear commands give every row they write or clear the template's height,
    20.1 points
    (`INPUT_ROW_HEIGHT`); four rows of NettingSets that the template saved at 28.5 points are 20.1.
  - **Validation.** `python tools/check.py` passes. The Excel check is listed in the pull
    request.
- **A default currency list for the reporting currency** (#875): the euro, then the 29
  currencies of the ECB reference rates by code, written once in `docs/csv/currencies.csv` and
  held, with their English names, on the hidden `Lists` sheet (`Lists_Currency`). The reporting
  currency of Params is now a drop-down of the list instead of any three letters, and the Run
  Settings page of the desktop preview offers the same list as `EUR - Euro`; a saved reporting
  currency outside the list is ignored with a note. The FX table keeps its own rows, and a run still
  adds the reporting currency at 1 when the table lacks it. The `check_csv_contract` gate keeps the
  file, the sheet, the name, the drop-down and `demo_params.json` equal.
- **Desktop preview: Bank holidays and a read-only calendar beside the table of closing days**
  (#877). On Run Settings the workbook's Calendar setting is shown as **Bank holidays**, with the
  neutral names `CALENDAR`, `CALENDAR+TABLE` and `TABLE` (the workbook's codes are saved, so
  saved settings stay valid). The closing days become two panels: the **Table of closing days**,
  as before, and the **Calendar**: TARGET for now, with its closing days from the reporting date
  for 50 years from the Python reference `tools/business_calendar.py`, a weekend holiday in grey,
  grey as a whole when Bank holidays is `TABLE`, a table day it closes too marked under
  `CALENDAR+TABLE`, and **Copy to table**. No workbook change.
- **Day count: a weekend mask** (#892). A new run setting, `WeekendMask` on Params below `Calendar`,
  holds the days of the weekend of the business-day calendars (`TARGET`, `TARGET+TABLE`, `WEEKENDS`,
  `WEEKENDS+TABLE`). The mask is a sum of bits: Monday 1, Tuesday 2, Wednesday 4, Thursday 8,
  Friday 16, Saturday 32, Sunday 64. The default 96 (Saturday and Sunday) leaves every
  result as before, and 48 is a Friday and Saturday weekend.
  - **Input.** The cell takes a whole number from 0 to 126; a note beside it names the closed days.
  - **Reading.** The engine reads it with the new worksheet function `SACCR_WeekendMask`, which
    accepts a mask as a number or as day names. It refuses 127, which would leave no business day, and a text of seven 0s and 1s such as
    `"0000011"` (Excel's `NETWORKDAYS.INTL` form), which as a number would be another mask. Both are
    refused with `PRM-WEEKEND`.
  - **Counting.** `SACCR_BusinessDays` takes the mask as an optional argument, and the engine's fast
    count (#771), the ACTUAL denominator and the evidence (`weekend_mask`) follow it. `TABLE` and
    `NONE` count weekends by definition and are unchanged.
  - **A parameter like the others** (#894). `WeekendMask` is in the parameter vocabulary: a broken
    workbook name stops the run with `PRM-NAME` instead of being read as 96, a change of the mask
    changes the input fingerprint, so results become stale, and the evidence carries
    `PARAMS;WeekendMask`.
  - **Dashboard.** The texts of the run block are written as text, so an input fingerprint of
    digits only, such as `01031052`, is no longer turned into a number (#894).
  - **Desktop preview.** Run Settings shows the Weekend as seven checkboxes, Saturday and Sunday by
    default, and keeps one day open. The Calendar panel lists WEEKENDS' closed days in the same form
    as TARGET's holidays.
  - **Python reference.** It counts with the mask, and the cross-check reads `WeekendMask`.
- **Day count: the denominator `ACTUAL`, the ACT/ACT ISDA convention** (#885). `YearConvention`
  on Params gains `ACTUAL`. The days counted in each calendar year are divided by the days the
  calendar counts in that whole year, and the results are summed. The years are split on 1 January
  as ISDA does, and a year wholly inside the period counts 1. With `NONE` or an empty `TABLE` this
  is ACT/ACT ISDA exactly: 1 November 2003 to 1 May 2004 gives 61/365 + 121/366 = 0.497724380567.
  With a business-day calendar each year has its own business days (`WEEKENDS` about 261, `TARGET`
  about 256), so the numerator and the denominator are always counted the same way. A date before
  the reporting date is measured in calendar days over 365 or 366. The note beside the cell reads
  "ACT/ACT ISDA convention" when `ACTUAL` is chosen, and the desktop preview shows the same note
  under Days of the year. The Python reference (`year_fraction`), the cross-check and the test-case
  check follow. The calendar note of Params now names `NONE` and `WEEKENDS` too (#884).
- **Default FX table: the euro and the 29 ECB currencies, with a pair label** (#887). The FX table
  of Params now holds the same currencies as the currency list of #875: EUR first, then AUD to ZAR,
  at the ECB fixings of the template's reporting date, 2026-09-30. The 10
  currencies that are new to the table are CZK, HUF, IDR, ILS, ISK, MYR, PHP, RON, THB and TRY.
  TWD is removed: the ECB does not publish it, so Download ECB rates could not fill it. A locked
  column F shows the pair of each row, `ReportingCcy/code` (`EUR/USD`), as a label only: the engine
  and Download prices do not read it. The desktop preview shows each row as its Currency Pair, with
  a wider description and the rate column named Closing or Fixing after the source of the rates,
  and a rate now keeps its 15 significant digits on the page; six digits had saved IDR 20315.34 as
  20315.3 after an edit. The pseudo-real example keeps the rates its figures were built on. The
  prompt of the closing days now names the three calendars that read the table (#884).
- **Day count: the calendars `NONE` and `WEEKENDS`** (#884). Params `Calendar` gains three
  codes. `NONE` counts every calendar day and ignores the table of closing days even when it holds
  days, so Actual/365 is an explicit choice. `WEEKENDS` counts Monday to Friday with no holiday,
  and `WEEKENDS+TABLE` closes the table's days too, so the table holds only the bank's own
  holidays. The existing codes `TABLE`, `TARGET` and `TARGET+TABLE` keep their meaning, and
  `WEEKENDS` has no first year (the 1999 limit is TARGET's). The evidence's `holiday_table` is
  `unused` for every calendar that does not read the table. The Python reference
  (`tools/business_calendar.py`) and the cross-check follow. On the desktop preview, Bank holidays
  gains **NO HOLIDAYS** and the Calendar panel offers **TARGET** and **WEEKENDS**. Together they
  make the saved code. WEEKENDS shows the number of weekend days instead of rows, and a panel that
  does not count says so.
- **Desktop preview: the table of closing days refreshes after Copy to table, and reads and writes
  CSV files** (#882). After **Copy to table** the table showed its old rows until the page was
  rebuilt; it now shows the copied days at once, and saves them once. **Export CSV** writes the
  table as `date;description` in UTF-8 with a byte-order mark, which Excel opens; **Import CSV**
  reads such a file and replaces the table or adds to it, a day already there keeping its
  description. A file with a bad line (a date that is not `yyyy-mm-dd`, a date twice, another
  number of fields, text that starts like a formula) is refused whole, with the line of each
  problem. No workbook change.
- **Two fixes from the review of the integration into main** (#879): the C 34.03 reference
  (`tools/corep.py`, #666) now reads the engine's hedging-set keys (`IR|EUR|STD`, `FX|EUR/USD|STD`,
  `CO|ENERGY|STD`) and an FX pair in either order, so a currency's legs and add-ons fall in the
  same row; and **Reset to template** on the preview's closing days restores the template's days,
  not the saved ones, after a restart.
- Reach the desktop preview from the Ribbon (#861). **Desktop preview**, in a Desktop group of the
  K-SACCR tab, finds the repository checkout (`KSACCR_HOME`, a folder chosen earlier and stored in
  the workbook, the folders above the workbook, or a folder picker) and helps start the
  PySide6 mock-up of the v2.0.0 desktop application, `desktop/preview/ksaccr_desktop_preview.py`
  (from the design branch of #694): the launcher `desktop\preview\Start-Desktop-Preview.cmd` to
  open: its full path is copied to the clipboard, as Excel copies a cell, and a message says to
  paste it in the File Explorer address bar or in Run (Windows+R). The group is the last of the tab. The workbook starts no program,
  since managed endpoints block Office macros that do (decision of 2026-11-30). The launcher runs the
  script's new `--check` with the checkout's `.venv` (exit 0 ready, 2 PySide6 missing, 3 demo data
  missing), says what to install when something is missing, and otherwise starts the preview with
  `pythonw.exe`, without a console; start-up errors of the preview go to
  `%TEMP%\K-SACCR_desktop_preview.log`. `SECURITY.md` describes the launcher and its trust boundary,
  and now also the ECB request of **Download prices**. `tools/test_desktop_preview.py` tests the
  check without PySide6, the launcher and that no VBA starts a process.
- Rework the Counterparties sheet (#863, first of two parts). It follows Params in the tabs, the
  navigation bar, Home and **Go to**; its frozen rows have the height of Params, NettingSets and
  Trades, with the table header on row 4 and its rows from row 5, and the explanations that took rows
  4 to 6 are in the message of a new **Help** button, which runs `ShowSheetHelp`, the macro every
  sheet's Help button will run. The LEI column accepts only 20 capital letters or digits, and the
  Country column offers a drop-down of the ISO 3166-1 alpha-2 codes, held on a new hidden, protected
  `Lists` sheet. A country must now be an assigned code: `ZZ`, well formed but not assigned, is a
  `CSV-TYPE` finding of a Counterparties file and a `CP-COUNTRY` ERROR of a run. The list is
  `docs/csv/iso3166-1.csv` (249 codes, from `pycountry` 26.2.16), which the gate keeps equal to the
  `Lists` sheet and to the generated `CSV_COUNTRY_CODES`. The quick-check scripts and the tests leave
  the hidden sheet out of the navigation bar, the Home links and the sheet review.
- **A Help button on every sheet** (#863, second part). Every visible sheet has a **Help** button
  in the title row, right of its other buttons. It runs `ShowSheetHelp`, which shows the sheet's
  text in a message box. The hidden `Lists` sheet has none.
  - **Place** (#926). The button has the same fixed place on every sheet: 1,256 px from the left
    edge of the sheet, 8 px right of the widest row of buttons (Import_NettingSets), so that it
    shows at 100% zoom on a 1920 px screen at 125% scaling. It no longer moves with the cells, and
    it no longer covers the title of TestCatalogue, where Excel had cut the column offset of the old
    button row to the edge of column E.
  - **Contents.** Each text says what the sheet is for, how to fill or read it and its rules, drawn
    from the sheet's own explanation and from its description on README.
  - **Length.** Each text stays under 1,000 characters, so that a message box shows it whole.
  - **COREP sheets.** Their texts say that a run does not fill their white cells yet: the writer comes
    with #666.
  - **Unchanged.** The explanation rows of the other sheets stay where they are.
  - **Tests.** `test_sheet_help.py` checks that every visible sheet has a button and a text, and
    `test_template_buttons.py` checks the place of each button, and the fixed place of Help (#926).
- **The sheet buttons show a click** (#928). A click on a button of a sheet (the commands, Help and
  the two triangles of the navigation bar) moves it 2 px right and down and gives it a lighter fill
  if it is dark, a darker one if it is light, for 0.12 s; it then goes back, Excel draws it again,
  and only then does the command run, so that a long run, a question, a file dialog or the Help
  message never shows the button pressed. `M_Main.PressFeedback` and `M_Main.ClickDeferred` start
  every button macro: the second runs the command once more through `Application.OnTime`, a quarter
  of a second after the click has returned, so that Excel has drawn the button back. The Ribbon, the Macros dialog, automation and silent mode press
  nothing and run at once. Help prints its text in silent mode instead of opening a message box.
  - **Tests.** The new Excel suite `TEST_Buttons` (9 cases, 27 checks) checks the place and macro of
    every button, bound to this workbook, the press and release of every button, and simulated
    clicks of the commands that open no file dialog. `test_button_press.py` checks that every
    button macro starts with the press, and the rules of the press and of the simulated click.
- Add a pseudo-real example portfolio in `examples/pseudo-real` (#847): 613 counterparties, 728
  netting sets and 18,091 trade legs of a realistic size and composition (invented identifiers and
  English names; amounts, dates and prices that are not those of any real portfolio; synthetic
  credit, commodity, equity, other-risk, CCP and clearing-member
  supplements), with invented bank netting-set and trade-level figures for the reconciliation, which
  carry typical errors on purpose, a key of those errors, the FX table the figures assume, and
  counterparty limits that give every status of the limits of #837. `tools/example_portfolio.py`
  builds the files from Trades and NettingSets input files and sets the limits from a run; the
  input files, any mapping and the seed are never in the repository. A run of the files in Excel 365
  64-bit (2026-11-30) imported them without a finding and calculated every netting set
  `VALID` with no error or warning; the reconciliation shows exactly the errors of the key. The files
  are examples, not validation evidence. `tools/test_example_portfolio.py` checks the script and
  that the committed files are valid and consistent.
- Make the examples of the import specification consistent with the demonstration: the example
  NettingSets file names `CP-ALPHA`, a counterparty the template holds, and the example
  Counterparties file describes it, so a run of the examples gives no `NS-COUNTERPARTY-UNKNOWN`
  warning (#847).

- **Investment-firm flag for the detailed C 34.06 sector** (#873). Counterparties gains the optional
  column **Investment firm** (`G`, after Intragroup; Y, N or blank for not provided), and its CSV
  file becomes version 2 with the field `investment_firm` after `intragroup`
  (`K-SACCR_Counterparties_v2.csv`, CSV contract version 5); a version 1 file is still read, with
  the flag blank. A run checks the flag as it checks Intragroup (`CP-INVESTMENT-FIRM`, ERROR for a
  value other than Y, N or blank). For a counterparty whose netting sets give the sector OFC, C 34.06
  column 0040 now reports `eba_qTE:qx2024` Investment firms with Y and `eba_qES:qx2009` Financial
  corporations other than credit institutions and investment firms with N, instead of the aggregate
  `eba_qSR:qx2042`; with a blank flag the sector stays empty and a WARNING `C34-INVESTMENT-FIRM` names
  the counterparty, if it is in the top twenty. The other sectors are unchanged and no SA-CCR rule
  reads the flag, so every EAD is unchanged. The columns from Internal EAD limit to Comment move one
  to the right, and the status formulas watch `Counterparties!$C:$L`. The demonstration portfolio and
  the example files give the flag to their OFC counterparties (the pseudo-real generator draws it
  without the seed, so a seed still gives the same other files). `docs/corep/C34.md` records the
  decision of 2026-11-30 as decision 17. `TEST_Corep` has 7 cases and 23 checks,
  `TEST_InputValidation` 217 and 400, `TEST_CsvReader` 162 and 446.

- **COREP C 34 sheets filled by every run** (#666, third of three parts). After a run that
  completes, the 212 white cells of `C_34.02.a(0001)`, `C_34.02.a(0002)`, `C_34.03(0001)` and
  `C_34.06` hold the figures that `docs/corep/C34.md` defines, computed by the new module
  `CORE_Corep` from Results, TradeCalc, HedgingSets and the NettingSets, Trades and Counterparties
  inputs, as `tools/corep.py` computes them; C8 of every COREP sheet shows how many CRR netting sets
  were read and how many were withheld. The cells are located by their row and column codes inside
  the `Corep_...` names, codes and LEIs are kept as text, and the cells waiting for #850 and #851 are
  never touched. Every run, validation and Clear outputs first empties the filled cells; a writer
  error empties them and fails the run. The cell list of `CORE_Corep` is generated from
  `docs/corep/c34-mapping.json` by `python tools/corep.py --vba` and checked by `--check`. New suite
  `TEST_Corep` (6 cases, 21 checks): the figures of the Python reference portfolios, then a run of
  the demonstration portfolio against Results, Clear outputs and a failed run. The sign of C 34.03
  column 0060 stays negative; no EBA Q&A asks otherwise. By the decision of 2026-12-05
  (#912, decision 18 of `docs/corep/C34.md`), the CMV of C 34.03 nets credit and equity legs per
  single-name or multi-name sub-set of each hedging set, so that rows 0190 and 0230 equal the sums
  of rows 0210 and 0220, and of 0250 and 0260, as EBA rule v09821_m requires; a hedging set that
  mixes single-name and index legs of opposite sign now shows both, not their net. `TEST_Corep`
  gains the portfolio of #912 and the additive check after a run of the demonstration portfolio
  (8 cases, 25 checks). The EBA list of validation rules of framework 4.2 (checked on 2026-12-05) has
  no active rule on the sign of column 0060, so it stays negative; `docs/corep/C34.md` lists the
  rules on C 34.03 and two known gaps that can raise warnings: column 0050 of the rows of trades in
  one or several categories, and the transaction count and notional of the currency rows.

- **COREP C 34 aligned with the EBA instructions before the writer** (#903, before the third part
  of #666), on the decisions of 2026-12-04, recorded in `docs/corep/C34.md`:
  - **Results** gains the column **EAD pre-CRM** (`AD`, before Status in `AE`): alpha times the
    replacement cost and the PFE computed as if no collateral were held (`C = 0`, with the
    multiplier recomputed), which C 34.02.a reports in column 0150. Its total follows the regime
    totals. Every report and filter that lists the Results columns follows.
  - **C 34.03** takes the notional of each economic trade once (the larger leg in the reporting
    currency; an FX swap counts one notional), the current market value of a currency or pair from
    its own hedging set, ranks currencies and pairs by the sum of the absolute MtM, ties by code,
    and puts a CDO among the multi-name credit derivatives.
  - **C 34.06** ranks the twenty counterparties by exposure value, writes the national code (0035)
    only when column 0020 holds the LEI, and keeps the sign of column 0060 negative as the layout
    defines it. The sheets note that the incurred CVA loss is taken as zero.
  - **Four new run warnings** (`docs/DIAGNOSTICS.md`): `CP-LEI-REQUIRED` (a BANK counterparty without
    a LEI), `C34-CODE-MISSING` (a top-20 counterparty without a code), `C34-SECTOR` (a top-20
    counterparty without one sector) and `C34-UNRANKED` (CRR netting sets without a counterparty,
    with their exposure value, when at least one is linked). The EAD is unaffected.
  - `tools/corep.py` computes the same figures and its tests cover the issue's example portfolio.
    New VBA tests: the pre-CRM EAD of a portfolio with a NICA and the four warnings.
  - The example files of the import specification link every netting set to a counterparty the
    template holds: `00731` to `CP-DELTA` and `NS-CCP` to a new demo counterparty `CP-CCP` (Example
    CCP, with an LEI), sector OFC; the example Counterparties file describes the same three. A run of
    the examples gives no warning.

- Add the eight COREP C 34 sheets to the template (#666, second of three parts):
  `C_34.02.a(0001)`, `C_34.02.a(0002)`, `C_34.02.b(0001)`, `C_34.02.b(0002)`, `C_34.03(0001)`,
  `C_34.03(0002)`, `C_34.06` and `C_34.10`, after ReconSummary, each laid out as the EBA template with
  its row and column codes and labels. A cell a run will fill is white; a cell waiting for the
  simplified SA-CCR or the original exposure method reads `Not yet: #850` or `Not yet: #851` on
  orange; a cell K-SACCR does not fill is grey with the reason in a note; a cell without a datapoint
  is hatched. The sheets are empty until part C writes them; each has a workbook name over its
  value cells, the status cell of Results, a link on Home and README, a **Reporting** section in
  **Go to** and the navigation bar, and a protected Output role. `tools/test_corep_sheets.py` checks
  every sheet against `docs/corep/c34-layout.json` and `c34-mapping.json`. The decisions of
  `docs/corep/C34.md` were confirmed on 2026-11-28: C 34.06 now writes the EBA DPM member codes of its
  enumerated cells (type of code `eba_qCO:qx2000`/`qx2001`, the six sectors `eba_qSR:...`, the CCP type
  `eba_qTE:qx2057`/`qx2058`/`qx2059`, the residency `eba_GA:` and the country), taken with their
  hierarchies from the EBA DPM glossary and checked by `tools/corep.py`; the exchange-traded flag
  and the CCR-scope statement that would fill more of C 34.02.b and C 34.10 are #858. No VBA or
  calculation change.
- Specify the COREP C 34 sheets that K-SACCR fills (#666, first of three parts).
  `docs/corep/c34-layout.json` records, from the EBA reporting framework 4.2 annotated table layouts
  (named with their SHA-256), the rows, columns and datapoint IDs of C 34.02.a and C 34.02.b (both
  z-axes), C 34.03 (SA-CCR and simplified SA-CCR), C 34.06 and C 34.10. `docs/corep/c34-mapping.json`
  classifies each of their 816 reportable cells: 212 FILLED from the run's CRR results, 218 NOT_YET
  (simplified SA-CCR, #850; original exposure method, #851) and 386 NOT_FILLED with the reason
  (risk-weighted amounts, IMM, SFTs, the SA/IRB split, the output floor, initial margin and default
  funds). `docs/corep/C34.md` defines each filled cell and lists the decisions to confirm;
  `tools/corep.py` checks the two files and computes the filled cells, with its tests. No workbook,
  VBA or calculation change.

- Check the counterparty input in every run (#831, second part). **Run SA-CCR** and **Validate
  inputs** check the Counterparties sheet with the rules of the CSV contract and write each finding
  to Checks: `CP-ID`, `CP-ID-DUPLICATE`, `CP-NAME`, `CP-CATEGORY`, `CP-INTRAGROUP`, `CP-LIMIT`,
  `CP-LEI` (form and MOD 97-10 check digits) and `CP-COUNTRY` are ERROR lines, and a netting set
  whose Counterparty ID is not on the sheet is a WARNING, `NS-COUNTERPARTY-UNKNOWN`. None of them
  withholds an EAD or changes the run class, and an empty sheet gives no line. The Counterparties
  sheet is now an input sheet of the run: its layout is checked as NettingSets' and Trades', and
  its rows enter the input fingerprint and the status cells of Results, the Dashboard and both
  reconciliations, so an edit there shows the results as out of date; the demonstration
  portfolio's fingerprint changes again. The README sheet describes the sheet in step 3 and in
  the sheet list. `TEST_InputValidation` checks every code, the empty sheet, a valid sheet, the
  unchanged EAD and run class, Excel error values, a row with a comment only, and Validate inputs
  (202 cases, 373 checks). An error value is invalid in every field, never blank, and a row with a
  comment only is not a counterparty and gives no line (Codex on #855). The released 1.3.0
  user manual is not changed.
- Describe the counterparties in a **Counterparties** sheet and link each netting set to one (#831,
  first part), as decided on 2026-11-28. The sheet, after NettingSets, holds the
  counterparty ID and name (required), the report category (BANK, NBFI, CORPORATE, CCP or
  CLEARING_BROKER; blank means not classified), the intragroup flag, an internal EAD limit (0 or
  more; blank means no limit, 0 is a limit of zero), the LEI (ISO 17442, its check digits tested
  with ISO 7064 MOD 97-10), the national code of a counterparty without an LEI (COREP C 34.06 reports
  the type of code, LEI or national code; decision of 2026-11-28), the country (ISO 3166-1 alpha-2) and a
  comment. It is loaded directly
  from `K-SACCR_Counterparties_v1.csv` as the bank sheets are: **Import CSV**, **Export CSV
  template** and **Clear counterparties** on the sheet and in the Ribbon (`ksImportCounterparties`,
  `ksClearCounterparties`, `ksTemplateCounterparties`, `ksGoCounterparties`), and a file with any
  finding is refused whole. NettingSets gains a last column, **Counterparty ID**, and its CSV file
  version 3 the column `counterparty_id`; files of version 1 and 2 are still read, with the column
  blank. The CSV contract is version 4, with the value types `lei` and `country`; the demonstration
  portfolio links its netting sets to five counterparties. No calculation changes: the column is not
  read by SA-CCR, and the checks of the link come in the second part of #831. `TEST_CsvReader`
  has 159 cases and 435 checks; 573 cases and 2619 checks in all. The navigation bar lists
  Counterparties under Inputs, so row 4 of the sheets that freeze four rows is 40.65 points high
  instead of 30.

- **Desktop preview: one professional style for every page** (#897). It was chosen on
  2026-12-02 from four mock-ups of Run Settings. The pages keep their contents and behaviour; only
  the style sheet and a few object names change.
  - **Headings.** The title of a card is a navy bar with white bold text.
  - **Labels.** The labels of the forms are bold navy.
  - **Tables.** The column headers are navy with white bold text, and the rows alternate with a
    light blue tint.
  - **Buttons.** All buttons are rounded with a navy border and bold navy text; the main action of
    a panel (Run SA-CCR, New trade, Add closing day, Copy to table, Download ECB rates, Add
    currency) is filled navy.
  - **Navigation.** The page shown is a solid blue bar with bold text.
  - **Test.** `test_desktop_preview.py` opens every page and checks the bars, the labels, the
    alternating rows and the main buttons.

### Fixed

- **Review findings left open by the v1.3.5 audit** (#956):
  - **workbook:** a cell typed or pasted while a button is drawn pressed keeps the workbook marked as changed:
    `Workbook_SheetChange` counts the changes (`M_Main.NoteSheetChange`) and `PressFeedback` gives back the saved
    state only when none came during the press (`M_Main.RestoreSavedAfterPress`); `TEST_Buttons` has the new
    case `buttons.press-saved` (10 cases, 30 checks);
  - **COREP Help:** the Help of the eight C 34 sheets and their notes in `docs/workbook/protection.json` no
    longer say that the writer is still to come: the white cells are written by every run that completes, from
    the VALID CRR netting sets, C8 gives how many were read and withheld, and every run, Validate inputs and
    Clear outputs empty them first;
  - **FX stamp:** the stamp beside Download prices names the source of the rates of the template, "ECB
    reference rates of 2026-09-30" (#887); the source chosen for the next download is still Closing price;
  - **`PRM-WEEKEND`:** its message and its catalogue entry add that a blank cell or 0 counts as 96;
  - **Excel/VBA adapter of the desktop application:** events are off while the settings, the FX table and the
    holidays are written, so that a reporting currency no longer opens the rebase question in the hidden Excel;
    the registry of the dedicated processes keeps their creation time and ends a stale entry only when it
    matches, so that a reused process ID is never ended; a watchdog ends the dedicated process when closing
    it blocks longer than the exit wait; a progress callback that raises never stops the close;
  - **run service and record:** the inputs are copied before the run and the engine reads the copies, so that
    the SHA-256 of the record are those of the bytes read; the record and both exports carry the FX rates and
    the holidays of the request, telling the workbook's own table from an empty one;
  - **Dashboard of the desktop application:** the add-on shares are per regime, CRR first, then BCBS, as
    `docs/workbook/DASHBOARD.md` describes, and never add the two regimes together;
  - one test per finding, each failing without its fix. Found by the automated review of #936, #945, #947 and
    #948.
- **Two findings of the review of the integration of 1.3.5** (#959), in the desktop application (preview of
  v2.0.0):
  - a run that sets a new reporting currency and brings no FX rates rebases the workbook's FX table on it
    (`RebaseFxTable_Silent`), as the question the events no longer ask would have offered; before, the
    rate of the new currency stayed different from 1 and the run stopped; a refused rebase stops the run
    with the workbook's reason;
  - the registry of the dedicated Excel processes names the application that started each one: while it
    runs, its Excel is kept, so that a second instance on the same data folder never ends a run in
    progress;
  - saving the portfolio is all or none: when writing one of its files fails, the files already written are
    put back as they were, so that an import never leaves the folder mixing the old portfolio with the new.

- **Help and the navigation triangles no longer ask to save on closing** (#928). The pressed look of a sheet
  button moves and recolours the shape, which marks the workbook as changed, and putting the shape back
  does not clear the mark: clicking Help in a saved workbook made Excel ask to save on closing.
  `PressFeedback` now gives the workbook back the saved state it had before the press; a change the command
  makes afterwards still marks it. Found by the automated review of #929.

- **A sheet button no longer runs its command while still drawn pressed** (#928). `ClickDeferred` scheduled
  the command for `Timer + 0.25` seconds, but `Application.OnTime` rounds its time to the nearest second, so
  a click in the first quarter of a second ran the command at once, and its message could cover the button
  still drawn pressed. The command now runs at the first whole second at least 0.25 seconds ahead, which
  OnTime does not round: the wait is between 0.25 and 1.25 seconds. `tools/test_button_press.py` checks
  the expression.

- **COREP C 34.06 and the Dashboard read the QCCP flag as the run does.** The run accepts a CCP's QCCP flag
  written as `TRUE`, `YES`, `1`, `FALSE`, `NO` or `0`, and so on. C 34.06 counted only the letters `Y` and `N`,
  so column 0050 was left blank for such a flag. The Dashboard counted every flag other than `Y` as a
  non-qualifying CCP. Both now use `CORE_Util.TryBool`, as the investment-firm flag already did; the Python
  references `tools/corep.py` and `tools/dashboard.py` do the same. The EAD is unaffected. `TEST_Corep` adds
  the case `corep-qccp-flag` (9 cases, 27 checks). The automated review of the integration PR #933 found the
  issue.

- **Export evidence and Export report no longer refuse right after a run** (#930). Both refused as soon
  as Excel reported its calculation unfinished, which Excel can do just after a run with nothing left
  to calculate. In the certification of 833d219, `TEST_Report` run on its own was refused the
  PDF export ("Excel has not finished recalculating") and failed 6 checks, while the same suite passed
  inside `Test_RunAll`, so the evidence was `EVIDENCE_INVALID`. The export now recalculates every dirty
  cell first, as a run does, and refuses only a recalculation that never reports done.
  `TEST_Report` checks that refusal through a new test seam (56 checks). `TEST_Reconcile` now expects
  an export in manual calculation with a recalculation pending to succeed, and `INSTALLATION.md`
  describes the new behaviour; the full quick check of bd87311 had failed on the old expectation.

### Documentation

- The user manual for 1.3.5, `docs/user-manual/v1.3.5/`, started from the 1.3.0 manual, which stays as
  released. New chapters describe the Counterparties sheet (#831, #863, #873) and the COREP C 34 sheets
  (#666, #903, #912); the manual covers the Help buttons and the pressed look of the sheet buttons (#863,
  #926, #928), the K-SACCR tab in nine groups (#905) with K-SACCR Desktop as a preview (#861), the day count
  with `ACTUAL`, `NONE`, `WEEKENDS` and the weekend mask (#884, #885, #892), the reporting-currency list and
  the FX table of the ECB currencies (#875, #887), the CSV contract version 5 and the exports that
  recalculate first (#930). The screenshots are those of 1.3.0, without the one of the K-SACCR tab, whose
  nine groups the text describes. The README, the repository structure and the CSV contract link to it.
- The README roadmap follows the milestones as reorganised on 2026-12-07:
  - v1.3.7 is removed: the pseudo-real portfolio (#916) and its benchmark (#917) move
    to v1.3.6, which becomes the certified release, due by 22 January 2027; the calculator sheet
    (#848) moves to v1.4.0; the demonstration package (#918) is kept outside the repository;
  - v2.0.0 is the Python desktop application on the Excel/VBA engine, from December 2026, and takes
    in the issues of v2.0.0-preview (#694, #695, #696, #698);
  - the standalone Python engine (#450–#459) and the switch of the desktop application to it (#700)
    move to the new v2.1.0.

- The Markdown files were reviewed against the release branch and brought up to date:
  - README: twelve `SACCR_*` functions, the CSV contract version 5, the v1.3.6 Limits and Dashboard row, the latest Excel run, and the ECB request among the approved exceptions;
  - RELEASING, INSTALLATION and the Ribbon contract: the nine Ribbon groups, the full command list, the sheet buttons, the Templates menu and the K-SACCR Desktop command;
  - SECURITY and the assurance case: the bank and counterparty files, the temporary files of the suites, and the ECB answer as its own trust boundary;
  - the CSV contract, the evidence guide, the repository structure, the methodology support matrix and test-case format (`Calendar`, `WeekendMask`, `ACTUAL`, `exposure_value_pre_crm`), the tools guide (the lock of a local certification, the benchmark of a quick run, the helper scripts, every tool test), and the FX step of the pseudo-real example.

- The v1.3.5 row of the README roadmap lists what the release delivers:
  - the COREP C 34 sheets, with the sheets a run fills, those waiting for #850 and #851, and those K-SACCR cannot fill;
  - the EBA alignment;
  - the counterparty input;
  - the day-count conventions and the ECB FX table;
  - the example portfolios and the sheet buttons.
  The milestone description now covers all 17 issues.

- The README roadmap follows the plan of 2026-12-05: v1.3.5 by 13 December 2026; v1.3.6 by 23 December; two new
  milestones, v1.3.7 by 22 January 2027 (the completed pseudo-real portfolio #916, the
  benchmark #917, the demonstration package #918 and the calculator sheet #848) and v2.0.0-preview
  by 29 January (the desktop application run on the Excel/VBA engine: #694, #695, #696, #698); then
  v1.4.0 by 31 March, with #220 first and the web calculator #849, v1.5.0 by 30 April, v1.6.0 by 31
  May and v2.0.0 by 30 June 2027, with the Python engine (#450) starting in February. It replaces
  the plan made earlier the same day, in which the versions ran one after another and the desktop
  application started in March, and the plan of 2026-11-28. The rows name what was added: the COREP
  C 34 sheets and the counterparty input in v1.3.5 (#666, #831), example portfolios (#847), a single-trade calculator (#848, #849) and the COREP cells of the simplified
  SA-CCR and of the original exposure method (#850, #851). The audit report of v1.3.0 records that
  the notifications were handled and the milestone of the desktop application and the
  Python engine was renamed.
- `SECURITY.md` states the two approved exceptions to the rule that workbook macros start no
  program, create no shell object and call no Windows API: `RtlMoveMemory` of `kernel32` in
  `M_Ribbon` (#216) and the `MSXML2.XMLHTTP.6.0` request for the ECB reference rates in `M_Main`
  (#745), kept by decision of 2026-12-05. No other exception is allowed without a new decision.
- The milestone of the Python desktop application and the standalone Python engine is v2.0.0, renamed
  from v1.7.0 on 2026-11-30: the README roadmap, the Ribbon's tip of Desktop preview,
  RIBBON.md and the open issues say v2.0.0; released entries and the v1.3.0 audit keep the name they
  had.
- The website's download buttons, checksum link, status line, certification note and release link
  point to release 1.3.0, now published, and its validation list says which CRR rules are validated:
  those of the production reconciliation (#667) and of the R package `SACCR` (#100).
- `docs/desktop/ARCHITECTURE.md` records the architecture of the v2.0.0 desktop application
  (#694):
  - the platform: PySide6 on Windows 64-bit, under the LGPL, packaged as a folder;
  - the layers: no SA-CCR arithmetic in the screens;
  - version 1 of the engine contract: the CSV contract files and the Params codes in, named result
    tables and five stable error codes out;
  - the Excel/VBA adapter: a copy of the workbook in a dedicated hidden Excel instance, driven
    through the existing silent entry points and always cleaned up;
  - what stays Excel-dependent, local data, the minimum feature set, accessibility, the engine
    selector with rollback, and coexistence with the Python engine of v2.1.0.
  It is design only.

### Maintenance

- Set `release/1.3.5` as the active development branch and the target for
  Dependabot, after release 1.3.0; `release/1.3.0` is retained and takes no new work.
- **One Excel at a time on the runner machine.** The machine hosts more than one self-hosted
  runner; an Excel quick check crashed with RPC 0x800706BE after 3 minutes while
  another runner drove Excel. The quick check job now takes the machine-wide Excel runner lock right
  after its checkout and releases it in a last step that always runs (`tools/ExcelRunnerLock.ps1`;
  it replaces the mutex
  `Local\SACCR-ExcelAutomation`). A job waits up to 90 minutes while another holds the lock, takes
  over a lock whose job is gone, then waits up to 10 minutes for an Excel already open and fails
  without closing it; the job's time limit grows from 120 to 220 minutes. No administrator rights, no
  new program or setting. Script tests only so far.
- **The protection checks on a desktop in use** (#869). On a desktop in use check 13 failed three
  times, passing on the runner for the same commits: the edit saved before the last reopen was not in
  the reopened workbook, and Excel windows stayed open afterwards. `Check-SACCR-Protection.ps1` now
  releases every Excel object it holds when it closes a workbook, so that Excel can exit, and waits up
  to 30 seconds for it; refuses a workbook that opens read-only; checks that every save reached the
  file (Excel reports it saved and the file's time stamp moved), stopping with a message that names
  the problem; and ends every Excel it started that still runs when it finishes, on success and on
  failure, never during the run: ending one during the run made the next `Workbooks.Open` fail on the
  runner. `Verify-SACCR-Branch.ps1` waits up to 30 seconds for its own Excel to exit before the
  protection checks start. A sheet-review picture that stays empty says whether a window of another
  program was in front of Excel or none was, and `EXCEL_EVIDENCE.md` says that a run on a desktop in
  use is not reliable and the runner is the reference. `Certify-SACCR.ps1` now runs unattended: it
  opens the development workbook with its macros enabled for its own Excel session only (the Trust
  Center is not changed) and runs the protection checks with `-Unattended`, so that the production
  workbook no longer asks to enable content; a compile command that does not turn grey fails the run
  instead of asking. `-Attended` keeps the earlier behaviour. It also takes the machine's Excel runner
  lock (`tools/ExcelRunnerLock.ps1`, tied to its own PowerShell process) before it uses Excel and
  releases it after the protection checks, so a certification and a runner job never drive Excel at
  the same time; inside a workflow job, which holds the lock already, it does not take it again. On
  a desktop in use the certification of 833d219 still asked to enable macros and stopped check 13
  on a read-only reopen: a cell written by the checks schedules a refresh of the K-SACCR tab with
  `Application.OnTime`, and the workbook closed at once was reopened by Excel to run it, under the
  Trust Center setting. The protection checks now leave Excel idle for five seconds before each close,
  and a read-only reopen names the windows of the Excel sessions still running.
- **A gate for the template's XML attribute types and its macro names** (#856). On #855 a template
  edit wrote a row height, 76.5, into `customHeight`, a boolean, and a private test helper took the
  name of a button's macro. Excel opened the file, then failed with error 1004 "Cannot run Visual
  Basic macro because of a syntax error", and only the full Excel quick check showed it.
  `check_template_types`, part of `tools/check.py`, now refuses both without Excel:
  - **Types.** Each attribute of the template's sheets that the OOXML schema types narrowly must fit
    its type, or the gate names the sheet, where, the attribute and the value:
    - a boolean is `0`, `1`, `true` or `false`, for example `customHeight`, `hidden`,
      `showGridLines` and the flags of `sheetProtection`;
    - a number is a number, such as `ht`, `width`, `s` or `zoomScale`;
    - a cell reference, a range or a list of ranges is one;
    - a cell type `t` is one of the schema's codes.
  - **Macros.** Each macro that a sheet button or the Ribbon runs is defined by exactly one procedure
    of the standard modules of `src/` and `tests/modules/`, whatever its visibility.
  - **Duplicates not refused.** Other procedures of the same name in different modules are not
    refused: the project has 76 such private helpers, which VBA allows.

## [1.3.0] - 2026-11-28

### Added

- Take two release checks with the documentation screenshots (#616), named `check-*.png` so that
  they never reach `docs/assets`: TradeReconciliation with bank figures per leg loaded through
  `ImportBankCsv_Silent`, unfiltered and filtered to the Notional measure (#819, #821), and the
  Dashboard cards with every notional and MtM on Trades times 70, an EAD near a billion (#810).

- Test when the progress indicator writes the status bar, and the refusal of Clear bank figures
  while an operation runs, as the maintenance audit of 2026-11-27 found missing (#807, #815). The
  rule of `M_Main.WriteProgress` is now the pure function `CORE_Util.ProgressWriteDue`, which
  `TEST_MainState` checks (`progress.write`, 50 cases, 738 checks); `TEST_Reconcile` checks the
  refusal through the test seam `gTestFault = "running"` (`bank.clear`, 24 cases, 249 checks).
  The README describes the indicator. 558 cases and 2566 checks in all.

- Add **Clear bank figures** to BankNettingSets and BankTrades, and ship both sheets
  empty (#815): the bank figures of the demonstration portfolio stayed after a real one was
  committed and spoiled its reconciliation, with no clear way to remove them. A rounded button
  beside Import CSV on each bank sheet, and Clear BankNettingSets... and Clear BankTrades... in
  the Import CSV menu of the Ribbon (`ksClearBankNettingSets`, `ksClearBankTrades`), clear every
  figure and comment after a confirmation, No being the default; the amount scale and the
  tolerances stay. `ClearBank_Silent(kind)` is the automation entry point; `TEST_Reconcile` checks
  it (`bank.clear`, 24 cases, 247 checks); a sheet of comments alone is cleared too (Codex on #817).
- Show the progress of the long commands in Excel's status bar (#807): the
  command, a bar of 20 blocks, the percentage and the step. **Run** and Validate inputs follow
  the engine's phases and its trades; **Import CSV**, for the four files, and the Check macros
  follow the file record by record; **Validate staging** follows the rows of each staging sheet
  and its later checks; **Export report** counts one step per section and the save, and names the
  chart being pictured. The bar reaches 100% when the command is done and is given back to Excel
  when its message is closed, and on a failure. Excel paints it while the command runs and takes
  no keyboard or mouse input meanwhile. The CSV reader and the engine report their progress to a
  late-bound object they are given (`ThisWorkbook`), so the core layer gains no call to Excel; the
  silent entry points and the tests give none and show nothing. The text is a pure function,
  `CORE_Util.ProgressText`; `TEST_MainState` checks it (`progress.text`, 49 cases, 731 checks).
- Give the K-SACCR Ribbon tab icons of its own (#803): a navy
  rounded tile, the header fill `1F3864` of the workbook's tables, with a white glyph, for Run,
  Validate inputs, Clear outputs, Import CSV, Validate staging, Commit import, Templates, Export
  evidence, Export report, Restore parameters, Go to and the Navigation bar toggle, in place of the
  built-in Office icons, and for every entry of the Import CSV, Templates and Go to menus, one
  glyph for each kind of file or sheet. `tools/ribbon_icons.py` draws them at twice their size on the Ribbon; the
  template carries them as images of its Ribbon part (`tools/ribbon_template.py`), and the
  `ribbon-icons` and `ribbon-template` gates check them.
- Add **Export report** to the K-SACCR Ribbon tab (#259), the last of three parts: a button
  beside Export evidence in the Evidence group runs `ExportReport`, enabled in the same cases as
  Export evidence, while Results is current. `TEST_MainState` checks its enabled states (724
  checks). README, INSTALLATION, SECURITY and the Ribbon contract document the command, and the
  Home and README sheets name it. After a check by hand in Excel, the PDF's charts are
  pictured with the Dashboard shown, as Excel exported them empty from a sheet it did not show, and
  the report takes the font, header fill, tab colors and hidden gridlines of the K-SACCR sheets.
- Finish the formatted run report after a check by hand in Excel (#259): the PDF's charts
  are pictured with the Dashboard zoomed to 300%, at three times the screen's resolution, and laid
  out in rows that never cross a page (the Charts sheet is printed at a computed zoom, with a page
  break before a row that would cross one; every report sheet gets the same margins). The report
  no longer has a Limitations sheet, which was found of no use: the limitations stay in the
  evidence CSV. `TEST_Report` checks that no such sheet is written (still 54 checks).
- Keep the PDF of a real portfolio short (#259): a real portfolio gave 163 pages. The PDF now shows
  of the reconciliation of trade legs only the 50 rows with the result `DIFFERENCE` and the largest
  absolute difference, under the summary that counts every row by result, and of Checks at most 10
  rows of each code, under the summary by code; a line says what is left out each time, and the
  XLSX keeps every row (`report.json`: `pdf_trade_limit`, `pdf_rows_per_code`; `tools/report.py`;
  `CORE_Export.ReportDifferencesNote` and `ReportChecksNote`).
- Write the formatted run report (#259), the second of three parts: `ExportReport` and
  `ExportReport_Silent` write a report of the last run as a PDF or an XLSX, chosen by the file's
  extension, in the order and formats of `docs/workbook/report.json`. The report is built in a new
  workbook, so the K-SACCR workbook, its names and its results are left as they are; it refuses in
  the cases of Export evidence and replaces an older file only once the new one is saved. The XLSX
  holds values only; the PDF writes its numbers as text that does not depend on the regional
  settings, pictures the Dashboard's ten charts and shows the reconciliation rows that are not
  `MATCH`. `CORE_Export` writes the text, groups Checks by code and gives the report's
  limitations; `TEST_Report` (5 cases, 54 checks) checks them, an XLSX read back from its file, a
  PDF and three failures. The Ribbon command follows.
- Specify the formatted run report of the Export report command (#259), the first of three parts.
  `docs/workbook/REPORT.md` and `docs/workbook/report.json` define a report of the last run as a PDF or
  an XLSX: the run, the Dashboard (with its ten charts in the PDF), the totals and status per regime,
  Results per netting set, Checks by code and then by row, both reconciliations and the limitations.
  The command will refuse in the same cases as Export evidence and leave the workbook unchanged. The
  PDF shows the rows of a reconciliation that are not `MATCH` and says how many it leaves out; the
  XLSX has every row. A PDF writes its numbers as text that does not depend on the regional settings
  of the machine. `tools/report.py` holds these rules, `tools/test_report.py` pins them and
  `tools/test_report_spec.py` checks the specification against the template. No VBA, no template and
  no result changes; the writer and the Ribbon command follow.

- **The benchmark on the self-hosted runner** (#771). A run of the Excel quick check started by
  hand may give benchmark sizes (`1000,10000`, for example): the quick check then also runs
  `TEST_Benchmark.RunBenchmark` after the sheet review, through the new `TEST_Suite.Benchmark`,
  into `benchmark.log`, which the artifact carries, and adds the BENCH lines to its summary. The
  benchmark never changes the result of the quick check, and a pull request never runs it.
  `Verify-SACCR-Branch.ps1 -Quick -BenchmarkSizes` refuses sizes that are not a list of at most
  ten whole numbers.

- **Hide and show the navigation bar from the sheet** (#777). A small triangle at the far left of
  B1 of every sheet does what the Ribbon's Navigation bar toggle does, on every sheet at once: ◀
  while the bar is shown hides it, ▶ while it is hidden shows it again, in the same place. The bar
  in column A is narrower (width 18 instead of 21.75) and the margin column B narrower (2 instead
  of 4); every sheet freezes at least columns A and B, so the triangle stays in view when the
  sheet scrolls, and the titles move from B1 and B2 to C1 and C2, without indent, so the freeze
  line never crosses them. `tools/navigation_bar.py` draws the triangles with the bar and checks
  them; `TEST_MainState` (`navigation.bar-toggle`) checks the triangle shown on every sheet after
  a hide, a save and a show.

- **The same height of frozen rows from sheet to sheet** (#777). Moving from one sheet to another no
  longer makes the view jump. Every sheet has the same title band (rows 1 to 3 at 24, 26.1 and 30
  points). Home, the three input sheets, Dashboard, ReconSummary, FormulaTest and README freeze rows
  1 to 4, 110.1 points high. The tables (Results, HedgingSets, Buckets, TradeCalc, Checks,
  TestCatalogue, Basel_vs_CRR) start their column header at the same point, 110.1 points down, with
  the same height, 63.75 points: 173.85 points are frozen on all seven. The two staging sheets freeze the same 235.35 points, the two bank sheets the
  same 205.5 and the two reconciliation sheets the same 269.85. `tools/test_frozen_rows.py` checks it.

- A **Dashboard** sheet, the first output tab (#675): the last run in one page, with four cards at
  the top (EAD, RC and PFE per regime, and the share of the ten largest netting sets) and tables
  and ten charts below. It holds key figures per regime, EAD by counterparty sector and clearing
  role, the add-on by asset class, the composition of EAD, the ten largest netting sets with the
  concentration, the maturity profile and the trades by asset class. It also shows data quality,
  the reconciliation and the path from notional to EAD. Each regime is shown on its own, and each
  table states its unit. The status cell turns red when the inputs change. The figures are defined
  in [`docs/workbook/DASHBOARD.md`](docs/workbook/DASHBOARD.md), with a Python reference in
  `tools/dashboard.py`. The Go to menu, the navigation bar, Home and README list the sheet. Every run
  writes it after its reconciliations; every operation empties it first, so a run that fails leaves
  none. `TEST_Dashboard` (6 cases, 65 checks) checks every block against the output sheets.
- Independent values for more of the rules of #100. The R package `SACCR` 3.4 (`IMPL-R-SACCR`)
  reproduces at full precision six checks of the ported catalogue, T15, T19, T21, T24, T25 and T28,
  which are now `independent`. Because a case named `illustrative-*` holds only illustrative
  values, their CRR files move to `swaption-forward-1pct`, `credit-quality-step`,
  `negative-ir-forward` and `other-risks`; the BCBS files of the last two stay in
  `illustrative-negative-ir-forward` and `illustrative-other-risks`. T15 now holds the package's
  figure, 1,879,212.63 USD, instead of CRE99's rounded 1,879,000. `TEST_Formulas` has a case,
  `formula-test.independent`, that checks 14 of the 22 FormulaTest rows against the values
  `tools/rsaccr_formulas.R` computes with the package (11 cases, 131 checks). The methodology lists
  the rows and rules no external source covers, and records why Open Source Risk Engine 1.8.17 is
  not registered as a source: its SA-CCR analytic adds interest-rate effective notionals with their
  signs and without maturity buckets, leaves credit default swaps out, swaps volatility and time in
  an option delta and reports the netting set's value in USD (`tools/ore_saccr_probe.py`).
- Record on every run how its dates became years and where its FX rates came from (#721, #745), so
  that two results are never compared without it. The run summary on Results C4 adds
  `| year 365 days, calendar TABLE | FX Manual` (with the entries and fingerprint of the table of
  closing days when the calendar uses one); the result line of `RunSACCR_Silent` adds
  `year_convention`, `calendar`, `holiday_table` and `fx_source`; the evidence report adds the same
  four `RUN` lines. `fx_source` is `ECB reference rate of 2026-09-30` or `Closing price of
  2026-09-30` while the FX table is as **Download prices** wrote it, `Manual (edited after ECB
  reference rate download)` once a rate, a currency or a row changed after the download, and
  `Manual` when no download is recorded: Download prices now stores the fingerprint of the table it
  wrote in the hidden cell `FX_PriceFingerprint` (Params!AQ28), which a run compares with the
  table; a rebase on a new reporting currency keeps a downloaded table downloaded. The record of
  the download is part of the input fingerprint, so results show as out of date after a new
  download even with the same rates. `tools/rsaccr_portfolio.py` gains `--year-convention` and
  `--calendar`, and `compare` refuses an evidence file of a run on another day count, calendar or
  holiday table, or one that does not say which. Two `independent` CRR cases on a year of 250
  business days on the TARGET calendar, `rsaccr-portfolio-rs-010-y250-target` and
  `rsaccr-portfolio-rs-011-y250-target`, carry the figures of the R package `SACCR` for the
  netting sets of the two default-convention cases of the same name (`cases --unchecked`:
  `TEST_Cases` is their first comparison with the workbook); a fixture may set `Calendar`, and the
  accuracy contracts list both cases as held out. The README sheet names the day count and the FX
  source among the parameters and lists `SACCR_BusinessDays`; the Home columns C and D are back to
  55 and 150. `TEST_Cases` has 41 cases and 261 checks, `TEST_MainState` 711 checks and
  `TEST_Reconcile` 239.

- Reworked the three input sheets (#756). `Params`, `NettingSets` and `Trades` have the
  header on row 5, below an empty row 4, data from row 6 and rows 3 to 5 30 points high, and freeze
  rows 1 to 4 (the header scrolls with the data), as `Home` does, whose rows 3 and 4 are as high,
  so that the frozen rows are the same height and the view does not jump from one sheet to the next; `Params` also keeps the `Code` column in view. The
  workbook names move with the rows, so no code or test reads a row number. The
  column headers are short (`Margined`, `Client clearing role`, `Remargin freq. (BD)`, `Large or
  illiquid`, `Net VM`, `Hedging-set label`, `Strike (K)`, ...), on the staging sheets too, and every
  header of `NettingSets` and `Trades` carries a note: what the field is, the values allowed, what a
  blank means, when it is required, the CSV field name and the regulatory reference. The input
  columns are 15 wide. The expected headers that stop a run when a column moved (#35),
  `NS_HEADERS`, `TR_HEADERS`, `BN_HEADERS` and `BT_HEADERS`, are now generated into
  `CORE_CsvSchema` from the `sheet_header` of `contract.json`, so a rename is one edit to the
  contract and the template. The Python tests, the protection matrix, the sheet-style rules and
  `Check-SACCR-Protection.ps1` find header rows, tables and parameter cells from their workbook names
  (`tools/template_layout.py`), not from row numbers, so rows moved in Excel need no code change;
  the gates also accept what Excel writes on save (row heights rounded to a pixel, default
  attributes left out, the font of the notes). `test_header_notes.py` checks the notes, the frozen
  rows and the staging headers.
- Put the filter buttons on the header row of the five output sheets (#754): `Results`,
  `HedgingSets`, `Buckets`, `TradeCalc` and `Checks`, as `Trades` and the two reconciliation sheets
  have them. They are in the template, over the table down to the last row of the sheet, so that a run of any size is inside the filter, and the sheets stay
  protected with the permission to filter, the only one added (no sorting: the cells are
  results). Run SA-CCR, Validate inputs and Clear outputs keep the buttons and apply again a
  filter the user set, so that the new rows follow the rule. `PROTECT_FILTERING`, the protection
  matrix, `WORKBOOK_PROTECTION.md` and check 5 of `Check-SACCR-Protection.ps1` follow;
  `TEST_MainState` gains `outputs.filter-buttons` (31 checks), and `test_output_filters.py` checks the
  template.

- Test the FX convention of #725 in every place the engine uses a rate. `TEST_InputValidation`
  gains `fx-rate-multi-currency`, a netting set in four currencies (a USD swap with its MtM in
  USD, a EUR swap with its MtM in GBP, a EUR/JPY forward with its notional in JPY, at 1.25 USD,
  160 JPY and 0.85 GBP per EUR), which checks the adjusted notionals, the replacement cost, both
  add-ons and the exposure value, and `fx-rate-old-convention-value`, which shows that a rate
  kept from the old convention (0.80 for the same market) gives another input, not a rounding
  difference. `tools/test_fx_quote.py` derives every expected value of both cases separately
  from the engine, from the rules and the market quote. The engine converts only the notional
  and the MtM: option prices are ratios and collateral is entered in the reporting currency.

- Offer to rebase the FX table when the reporting currency changes (#725). The rates are units
  of each currency per 1 unit of the reporting currency, so after a change of the reporting
  currency on Params they are still those of the old one, and a run stops because the new
  reporting currency is not 1. The workbook now asks, with No as the default, whether to rebase
  the table: every rate is divided by the rate of the new reporting currency, which becomes 1;
  the conversions are unchanged, and the date and source of the rates stay. A rate that is a
  formula or not a number above zero stays and is listed; a formula as the rate of the new
  reporting currency refuses the rebase. Nothing is asked in silent mode or
  while an operation runs; `RebaseFxTable_Silent` does it for automation. The run's error
  `FX-REPORTING-RATE` now says what to do: accept the rebase, press Download prices, or divide
  every rate by that of the reporting currency. `TEST_MainState` gains `params.rebase-fx-table`.

- Let the user choose the source of the rates that Download prices writes (#745). A list
  beside the button on Params (`FX_Source`, D59) holds `Closing price`, the default and the
  behavior until now, and `ECB reference rate`: the euro foreign exchange reference rates of
  the ECB, asked of its data portal with one HTTPS request from VBA (`MSXML2.XMLHTTP`, the
  connection and proxy settings of Windows, no web query or connection left in the file) that
  carries only the three-letter codes of the table and the seven days up to the reporting
  date. Each currency takes the last fixing on or before the reporting date, as published;
  with another reporting currency the rate is crossed through the euro. A currency the ECB
  does not publish keeps its rate and is listed. The rates are written all or none; no
  connection, a time-out, an HTTP error, an answer that is not the CSV expected (a proxy's
  sign-in page, a decimal comma, a malformed line), no rate of the reporting currency, or a
  reporting date, reporting currency or code changed while the answer was awaited is
  refused with the reason and changes nothing. The source of the rates downloaded is kept in
  the hidden name `FX_PriceSource` and stated beside the button with their date ("ECB
  reference rates of 2026-09-30", "Closing prices of 2026-09-30"), and the confirmation and
  the message name it. `DownloadClosingPrices_Silent` takes the source as an optional
  argument. `TEST_MainState` gains `params.ecb-answer` and `params.download-ecb-rates`, which
  read the sample answer of `tests/fixtures/ecb/EXR_D_sample.csv` through the fault
  `ecb-answer` and cover the refusals with the faults `ecb-offline`, `ecb-http`, `ecb-timeout`,
  `ecb-edit` and `ecb-write`, so that the quick check needs no network; `test_params_layout.py` checks the
  template, the request and that the sample is the fixture. Restore parameters does not change
  the source: like the FX table, it is an input. Last price is not offered yet, and the source
  is not yet recorded on the run and in the evidence.

- Take the second round of changes to the Params sheet into the template, and add Download prices
  (#721). The parameters are in a new order, with Regime first (row 8), and the two day-count
  codes are renamed: `DaycountConvention` for the numerator (`ACTUAL`, row 25, formerly
  `DayCountNumerator`) and `YearConvention` for the days of the year (row 26, formerly
  `DayCountConvention`), in the workbook names, the engine, the fixtures, the checks and the docs. The
  headers of the tables are new too: Currency Code and Currency Description for the FX table and
  Bank Holiday for the table of closing days, which the engine checks. The FX table holds the euro and the
  20 currencies most traded against it, with the Refinitiv closing prices as rates.
  The new **Download prices** button, beside the FX table (`DownloadClosingPrices`), looks up
  the closing price of each pair with `STOCKHISTORY` (Microsoft 365 and a connection) after a confirmation
  with Cancel as the default: the last price up to the reporting date, seven days back at most, becomes the
  rate of the currency, as a value. A currency that gets no price and the reporting currency keep their rate,
  and the date of the prices is shown in G59 (the hidden cell `FX_PriceDate`, AQ27). The pair is built in
  code from the currency code and `ReportingCcy`, so a currency appended below the table is looked up
  too. The price formulas live in a hidden scratch column (AR) that is emptied afterwards, so no formula and
  no data request stays in the workbook. The macro refuses, changing no rate, in an Excel without
  `STOCKHISTORY` (also when the cell evaluates to `#NAME?`) and when the reporting date, the reporting
  currency or a code is changed while the prices come in. `DownloadClosingPrices_Silent` is its entry point
  and `params.download-closing-prices` its case (17 checks, 627 in TEST_MainState; the test faults
  `prices-fixed` and `prices-none` stand for prices that came and for none). Excel hands the requests of `STOCKHISTORY` back only when no macro runs, so the
  button writes the formulas and returns, and a timer (`PollClosingPrices`, each second, 30 seconds at
  most) writes the rates when the prices have come, with the wait in the status bar; saving or closing the
  workbook meanwhile ends the lookup without changing a rate. When no price comes for any currency it
  changes no rate and no date and says what the first cell showed. Two repairs of the sheet that
  the move of rows had broken: the hidden list of years is 366, 365, 364, 360, 252 and 250 again, and the
  validations follow their cells (Regime keeps its list, the currency check covers only the reporting
  currency, the code and rate checks cover the FX table). The table of closing days is 100 rows again, the
  rows under the FX table are editable, and the instruction for new currencies is back under the last row. The rate header E60 is 10 pt, the one exception to the 11 pt of every header (`header_size_exceptions` in
  `sheet-style.json`). The texts of the Home sheet are rewritten (the descriptions of the steps are
  broken into lines). The formats given to the cells are kept: the
  reporting date in bold blue and centred, the day-count numerator and the added rates centred, the currency
  codes in bold, the heading Bank Holiday
  centred, and the added currency rows as high as the first ones.

- Take further changes to the Params sheet into the template (#721, follow-up). The list of day-count
  denominators is 366, 365, 364, 360, 252 and 250 (365.25 and 264 are removed, 364 is added) and is kept
  in the hidden cells AQ20:AQ25; the engine, the checks and the docs follow. The note of `Calendar`
  runs over two rows, so every row below it moved down by one: the factor table starts on row 31, the FX
  table on row 60 and `SF_Table`, `FX_Table` and `Holiday_Table` follow (the macros find them by name;
  the validations on Trades, the editable cells, the check script and the matrix follow). The prices are
  values: the new **Download prices** button looks them up with `STOCKHISTORY` (Microsoft
  365 and a connection) and writes them as the rates; the template holds no such formula, because an unfinished data request keeps
  Excel from reporting its calculation done and a run in manual calculation then refuses to start. The validated zone of the FX table holds the
  reporting currency and 20 others (rows 61 to 81). The
  illustrative rates are the euro against the dollar 1.1328, the pound 0.8536 and the yen 178.29. The
  table of closing days moved from G:H to I:J.

- Add the `ReconSummary` sheet, after `TradeReconciliation`, with one row per measure of the two
  reconciliation sheets (#720). Each row shows the rows shown, the Match and Difference counts, the other
  results, the sum of the bank figures, of the calculator figures and of the absolute differences, the
  largest absolute difference and the sheet row where it is. The sums are formulas over the rows the
  filters of `Reconciliation` and `TradeReconciliation` leave (`SUBTOTAL(103, ...)` as the tiles do), so
  they change with a filter and need no macro. A factor (multiplier, M, supervisory duration and delta,
  maturity factors) has no sum, only its counts and its largest difference, in six decimals. The amounts
  are in units of the reporting currency (the bank figures times the amount scale). The
  sheet holds formulas only and is protected as an output sheet (role Output). It has its own button in
  the Reconciliation section of the Go to menu and of the navigation bar, and a link on Home, and the measures it lists are
  tested against those of `CORE_Reconcile`. The workbook now has 20 sheets.

- Put sample bank figures on `BankNettingSets` and `BankTrades` of the template (#720), so that a first
  Run SA-CCR shows a reconciliation as the other input sheets show a run. Seven netting sets (the printed
  figures of CRE99 examples 1 to 5, in thousands as the sample inputs, one EAD changed by 10% and one
  netting set the calculator does not have) and four trade legs (a printed adjusted notional and delta,
  an MtM changed on purpose and one leg the calculator does not have). The rows give Match, Difference,
  Missing in calculator and, for the other sample netting sets, Not in bank file. Clear the cells to start
  from empty bank sheets.

- Lift the limits of the bank files (#718, follow-up). The files were limited to the rows the template
  formats, 200 netting sets and 500 legs; they now hold up to 10,000 netting sets (as `NettingSets`)
  and 50,000 legs, the limits of the contract (`CSV-TOO-MANY-RECORDS` above them, as before). The
  template is unchanged: its first 200 and 500 rows keep the dropdowns, the warning on a repeated ID
  and the number formats; a load writes every record, text as text, with the number formats of the
  first row in the rows below, which have no dropdown or warning, as the committed rows of the input
  sheets. A reconciliation writes one row per figure, 11 per trade leg, to a sheet of 1,048,576 rows;
  one that does not fit is not made and the run message says how many rows it needs. The contract,
  the generated modules, the import specification page and the contract page follow. New checks:
  a file of 250 records is written whole (`TEST_Reconcile`), the "too many records" cases use
  10,001 and 50,001 records, and a reconciliation too long for its sheet (test seam
  `reconcile-rows`); `TEST_Reconcile` is 23 cases and 237 checks. Loading and reconciling files of
  these sizes has not been timed.

- Choose the days of the year and the calendar on Params (#721, follow-up). The first parts of
  #721 offered a convention `CAL365` or `BD250`; it is replaced by the usual day counts. Years are
  the ACTUAL days between the reporting date and the date, counted on a calendar, over the days of a
  conventional year. `DayCountConvention` (yellow, unlocked, a list) is the denominator: 366, 365
  (the default), 365.25, 264, 360, 252 or 250. `Calendar` (yellow, unlocked) decides which days are
  counted: `TABLE` (the default) counts every day except those of the table of closing days, so an
  empty table gives calendar days and every result is as before; `TARGET` counts the business days of
  the EUR TARGET rule; `TARGET+TABLE` closes the days of the table too. The numerator is a new locked
  cell, `DayCountNumerator` (`ACTUAL`, the only one for the moment); it takes the row of `DaysPerYear`,
  which is retired, so a fixture sets `DayCountConvention` where it set `DaysPerYear`. Business days
  are normally used only with a denominator of 252 or 250, which the notes of the cells say. The
  convention and the calendar are settings of the run, like the reporting date: they do not change its
  class, and Restore parameters leaves them (it still writes `DayCountNumerator` back). The new
  `params-day-count-numerator` and `params-table-calendar-valid` cases and the changed ones bring
  `TEST_InputValidation` to 195 cases and 336 checks. The Python reference
  (`tools/business_calendar.py`, `counted_days` and `years_between`), the cross-check
  (`tools/rsaccr_crosscheck.py`), the fixture checker, the methodology page, TEST_CASES,
  INSTALLATION and the protection matrix follow.

- Support the day count in the independent cross-check and document it (#721, third part).
  `tools/rsaccr_crosscheck.py` reads the day count of a fixture's parameters and translates its
  dates into the ACTUAL days after the valuation date on the calendar over the days of the year, as
  the engine does; a date that is not after the valuation date keeps the calendar-day measure. A
  fixture holds no table of closing days, so `TABLE` and `TARGET+TABLE` read an empty one; any other
  parameter is `Unsupported`. The methodology page states the day count, the calendar rule with its
  range of validity, its sources and what was not re-read, the support matrix and the
  regulatory-versus-what-if note follow, TEST_CASES says that the accuracy contracts are on calendar
  days over 365 and no case of the catalogue runs on business days, and INSTALLATION describes
  Restore parameters. A case on business days with the package's figures needs a run of the workbook
  on that day count and is not committed yet.

- Read the day count on Params and use it (#721, second part of the engine). Reference parameters
  below the others, `DayCountConvention` and `Calendar`, with list validations and workbook names, and
  a table of closing days (`Holiday_Table`, 100 rows of date and description, unlocked) at the right of
  the FX table. S, E, M, T and the time to a reset date are the days after the reporting date, up to
  and including the date, that the calendar counts, over the days of the year; business days come from
  `SACCR_BusinessDays`, with the whole years before the year of the date kept for the run, so that a
  call spans one year at most. The floors in business days (`BusinessDaysPerYear`) are unchanged. A date
  that is not after the reporting date keeps the calendar-day measure, which only the checks for a
  matured or expired trade and the floor of S read. The order of start and end date is checked on the
  dates, not on the years (two dates can be the same number of days apart, and the floor of the
  supervisory duration then applies), and an option with no counted day left before its expiry is
  rejected with `TR-EXPIRED` instead of failing the option delta. The day count is listed on the
  evidence export with the other parameters (the closing days in a new `HOLIDAY_TABLE` section, every
  row with a date) and is part of the fingerprint of the inputs together with the table. A convention or
  a calendar that is not allowed, a TARGET calendar with a reporting date before 1 January 1999, and an
  entry of the table that is not a date from 1 March 1900 stop the run with the new Checks codes
  `PRM-DAYCOUNT`, `PRM-CALENDAR` and `PRM-HOLIDAY`. The rows of Params from the supervisory-factor table
  down moved by two, so the table of factors is at `C30:K56` and the FX table at `C59:E64`; the
  protection matrix, `sheet-style.json`, the protection check and the FX test follow. The prompt of the
  FX rate cells, which still gave the rate the other way round after #725, now reads units of the
  currency per 1 unit of the reporting currency.

- Add the business-day count to the worksheet functions (#721, first part of the
  engine). `SACCR_BusinessDays(StartDate, EndDate, [Holidays], [UseTarget])` counts the
  business days in (start, end], the first date excluded and the last included as in the
  Python reference (`tools/business_calendar.py`), negative for a reversed interval. Saturday
  and Sunday are never counted; the EUR TARGET closing days come from a rule, not a yearly list
  (1 January, Good Friday, Easter Monday, 1 May, 25 and 26 December, with Easter by the
  Anonymous Gregorian algorithm; 1999 and 2001 close also on 31 December and 1999 not on the
  other four, and the rule starts on 1 January 1999); `Holidays` is a date, a range or an array of
  extra closing days (a weekend date or a duplicate counts once, blank entries are skipped), and
  `UseTarget` False counts weekends and the table only, with no range of validity. A date
  before 1 March 1900 and, under the rule, an interval that touches a year before 1999 are
  `#NUM!`; text in the table is `#VALUE!` and an error value in it is passed on. Nothing in the
  calculation reads it yet: the day count on Params and the holiday
  table follow in the next parts. A VBA `Date` is accepted in the table as a serial number, alone or in
  an array. `TEST_Formulas` gains a case (10 cases, 117 checks; 115 on
  32-bit VBA) that repeats the Python reference's checks (Easter 2008, 2026 and 2038, the business
  days of 2024 to 2028, 2000 and 2001 and of ten years, a table with a Friday, a Saturday and a
  duplicate, dates before 1999 and the errors), every year from 2000 to 2099 and 300
  pairs of dates with a table against a count made day by day with Gauss's Easter rule.

- Load the bank's own figures from a CSV file (#718, second part). **BankNettingSets
  file...** and **BankTrades file...** in the Import CSV menu of the K-SACCR tab, and an
  Import CSV button on each bank sheet, read a file against the contract of the first
  part and replace the figures of the sheet with its records. There is no staging
  sheet: the whole file is accepted or nothing changes. A file with a finding, one with
  more records than the sheet holds (200 netting sets, 500 legs) and a header-only file
  change nothing, and the dialog lists the findings; a sheet that holds figures asks
  before they are replaced. An ID keeps its leading zeros (the cells are text), a figure
  is read with the point of the file in every locale and written as a number, and a blank
  figure is an empty cell, so the reconciliation does not compare it. The amount scale and
  the tolerances above the table are not touched. A failure while the sheet is written puts
  it back as it was (`gTestFault` `bank-write`). **BankNettingSets template...** and
  **BankTrades template...** in the Templates menu, and an Export CSV template button on
  each bank sheet, write the blank files. `ImportBankCsv_Silent` is the entry point for tests.
  `TEST_Reconcile` gains two cases (23 cases, 230 checks): the figures of a file give
  the same Reconciliation rows as the same figures typed, the leading zeros, the empty
  cells, the rejected, oversized and empty files, the write failure and the four templates.
  The Ribbon contract, the template buttons test and `check_csv_contract` follow.

- Specify the CSV files of the bank's own figures (#718, first part). Version 3 of
  the CSV contract adds `BankNettingSets` and `BankTrades` (version 1 of each): one
  record per netting set or per trade leg, with an ID, for `BankNettingSets` the
  regime (`BCBS` or `CRR`, required), the EAD, RC, PFE, the add-ons and the
  multiplier, and for `BankTrades` the figures of TradeCalc, in the columns of the two
  sheets and in their order, with a free comment. A blank figure is not compared
  and is no finding; the amount scale and the tolerances stay on the sheet, and an
  amount in a file is in the scale of the sheet. The limits are the rows of the
  sheets, 200 netting sets and 500 legs; a longer file is rejected whole
  (`CSV-TOO-MANY-RECORDS`), never truncated. An ID that is not on NettingSets or
  Trades is no finding of the file: the reconciliation reports it as `MISSING IN
  CALCULATOR`. The contract, the Python reference, the two blank templates
  (`K-SACCR_BankNettingSets_v1.csv`, `K-SACCR_BankTrades_v1.csv`), the field
  tables of `CSV_CONTRACT.md`, the import specification page, the generated
  `CORE_CsvSchema` and `CORE_ImportSpec` modules and the fixtures
  (`tests/csv`) follow the new files, and `check_csv_contract` compares the sheets'
  header rows and validation lists with them. The import itself, which loads a file
  onto the sheet, is the next part of the issue; the exported specification page
  is now `K-SACCR_Import_Specification_v3.html`.

- Make Clear outputs easy to find (#719). The command was only an item in the
  drop-down menu of the Run split button, and no sheet had a button for it. It is
  now a button of its own in the Calculation group of the K-SACCR tab, beside Run,
  and every output sheet (Results, HedgingSets, Buckets, TradeCalc, Checks,
  Reconciliation and TradeReconciliation) carries a Clear outputs button in its
  title row, like the Import buttons of the staging sheets. Both call the same
  macro as before and behave as before: the five output tables and both
  reconciliations are emptied, and the inputs, Params and the evidence record stay.
  `test_template_buttons.py` checks the template (a button and a shape of the
  macro on each output sheet, shape identifiers unique in the workbook) and the
  Ribbon source (a button of the Calculation group, mapped to the macro).

- Add the Python reference of a business-day count on the EUR TARGET calendar
  (#721), the first step of an alternative to the calendar-day year. The module
  `tools/business_calendar.py` gives the TARGET closing days of every year by
  rule (1 January, Good Friday, Easter Monday, 1 May, 25 and 26 December, with
  Easter from the Gregorian computus, so that no yearly list has to be
  extended), a table of extra closing days that can be added to it or used
  alone, the count of business days between two dates (the first date excluded,
  the last included), a fingerprint of the calendar for the evidence of a run,
  and the day count that turns dates into years (the days counted on a calendar
  over the days of a conventional year). The rule is valid from 1 January 1999, when TARGET
  opened; earlier dates are refused. Its tests, `test_business_calendar.py`, run
  in `tool-tests`: the Easter dates against a second method and against known
  dates, the closing days of 1999 to 2001 and of 2025 and 2026, the business days
  of every year from 2000 to 2099 against a count made day by day, and a
  weekend holiday counted once. Nothing in the workbook changes yet: the engine,
  Params, the worksheet function and the evidence follow in the same issue.

- Run the quick Excel check of a pull request automatically (#713). The workflow
  `excel-quick.yml` runs `Verify-SACCR-Branch.ps1 -Quick` on a
  self-hosted Windows runner for a pull request from a branch of this repository,
  or by hand, and posts the result in the pull request, one comment per commit.
  The sheet pictures and the text results go into an artifact, kept for 14 days,
  without the workbooks and with the machine's paths replaced. It is a
  pull-request check, never release evidence; the certification stays manual.
  `tools/Run-SACCR-QuickCheck.ps1` takes an Excel mutex so that two runs never
  drive Excel at once, and verifies the commit the workflow checked out
  (`Verify-SACCR-Branch.ps1 -Commit`), so that a branch that moves on while a
  run waits cannot give a commit a result it did not earn. The workflow invariants gain a rule: only this workflow
  may run on a self-hosted runner, and only for branches of this repository or
  by hand, and its steps run with the execution policy `Bypass` of their own
  process, which a Windows desktop's default policy would otherwise block.
  `docs/EXCEL_EVIDENCE.md` and `docs/GOVERNANCE.md` describe it.

- Checks diagnostics (#81): append stable Code/Field columns, preserve CSV staging
  identifiers, emit one row per trade violation, and include distinct codes in
  silent run/validation results. Add a registry gate and code-based validation
  assertions; see [diagnostic compatibility notes](docs/DIAGNOSTICS.md). The
  template ships the Code and Field headers, and the description of Checks
  explains both; a workbook with the older six-column Checks is upgraded in
  place at its first run.

- Add an optional counterparty sector to NettingSets (#674), for the run's
  breakdown of exposure by sector in the Dashboard (#675) and the run report
  (#259). The new last column T, **Counterparty sector**, takes the FINREP
  counterparty sectors `CB` (central banks), `GG` (general governments), `CI`
  (credit institutions), `OFC` (other financial corporations), `NFC`
  (non-financial corporations) and `HH` (households); blank means not
  classified, and a CCP, recognised from its clearing role, needs none. No
  SA-CCR rule reads it, so no figure changes. A run rejects any other value
  with `NS-CODE` on the field `Counterparty sector`, as for the other coded
  fields, and the CSV checks with `CSV-ALLOWED`. The template has the column
  with its validation list and input message, unlocked for input, and a
  sector for each netting set of the demonstration portfolio; the NettingSets
  note and the README sheet describe it, and the status formulas of Results,
  Reconciliation and TradeReconciliation C5 watch `NettingSets!$C:$T`.
  `Import_NettingSets` stages it in column U. CSV: the column makes
  NettingSets files version 2, with the template `K-SACCR_NettingSets_v2.csv`,
  and the contract version 2; Trades files stay version 1. A NettingSets file
  whose header is exactly the version 1 column set, in any order, is still
  read, with the sector blank; any other header is judged against version 2.
  The contract lists the version 1 columns and template (`earlier_versions`),
  and `tools/csv_contract.py`, `CORE_CsvReader` and the import specification
  follow; the `check_csv_contract` gate also checks each file's version, its
  earlier versions and that `NS_NCOLS` and `TR_NCOLS` are the contract's column
  counts. The input fingerprint covers the new column, so the demonstration
  portfolio's `inputs=` changes. Tests: the fixture `valid/netting-sets.csv`
  is version 2, with sectors, and `valid/netting-sets-v1.csv` keeps the version
  1 file; five CSV cases cover the sector codes and version 1 headers
  (`TEST_CsvReader` 132 cases, 345 checks); `TEST_Import` gains
  `commit.netting-sets-sector` (39 cases, 236 checks) and
  `TEST_InputValidation` the cases `netting-set-sector` and
  `netting-set-unknown-sector` (183 cases, 321 checks). Upgrade: a workbook
  built from an earlier template stops at the NettingSets header check until
  it is rebuilt from the new template; NettingSets CSV files of version 1 need
  no change.

- Add a navigation bar to every sheet (#615): column A, a 4-wide margin until
  now, is widened, frozen and filled with the title band's colour, and holds
  a bar of linked shapes that opens every sheet, also with macros disabled
  and on the protected sheets. The bar lists the sheets in the sections of
  the Ribbon's Go to menu, with its tooltips: Inputs sits in rows 1 to 3,
  frozen on every sheet, so it never scrolls; the other sections follow below
  the frozen rows, with Start (Home) last, and scroll with the rows. The
  current sheet is highlighted, and the bar is not printed. No table, header
  or input cell moves, and no row height changes; FormulaTest now freezes
  rows 1 to 3 as every other sheet does. `tools/navigation_bar.py` draws the
  bar into the template from `customUI14.xml`, deterministically, and the
  new `navigation-bar` gate checks it. Protection check 14 also follows every
  link of every sheet's bar with macros disabled, and counts only the cell
  links of Home. The Home sheet mentions the bar.

- Compare a workbook run with the R package `SACCR` 3.4 on a larger synthetic
  portfolio (#352): `tools/rsaccr_portfolio.py` draws a deterministic portfolio
  of netting sets the package represents as the engine does, writes it as the
  two CSV files of the input contract, runs the package on it, and compares
  each netting set's Results in the workbook's evidence export with the
  package's figures, listing every difference for classification. It is not a
  gate and needs R. Every FX pair of the portfolio contains EUR, the notional
  currency: the engine rejects an FX trade whose notional currency is not a
  currency of its pair.

- Register the R package `SACCR` 3.4 as an independent implementation,
  `IMPL-R-SACCR`, and add six test cases of class `independent` (#100):
  `rsaccr-portfolio-rs-004`, `-010`, `-011`, `-014`, `-018` and `-024`,
  netting sets of the #352 portfolio on which a workbook run agreed with the
  package on every figure. Together they cover every asset class, interest
  rate and equity options, and margined netting sets with threshold, MTA and
  NICA. `tools/rsaccr_portfolio.py cases` writes them. The traceability table
  now counts an `independent` value as validation, as the completeness policy
  already did, and gives the CRR rules their outputs name the status
  "validated by an independent implementation", and those they only depend
  on, "exercised by an independent implementation"; credit, commodity (without
  the offset of opposite positions) and other risks are validated under CRR
  for the first time. `TEST_Cases` has 39 cases and 243 checks.

- Record the comparison with the R package `SACCR` 3.4 in the methodology
  (#352): the 24 fixture values it computes agree; on a workbook run of the
  seed-352 portfolio, 37 of 40 netting sets agree on every figure and the 13
  differences come from the package's commodity add-on and its multiplier
  with posted collateral. No K-SACCR defect was found. Six of the netting
  sets that agree are the independent test cases of #100.

- Run the derivations in `tests/derivations/` in `python tools/check.py`
  (#537): the new `check_derivations` gate runs every script's `expected()`
  and fails when a script and the expected file it produced disagree, when a
  derived output is not recorded, when an output cites a script that does not
  derive it, and when an illustrative output names no derivation. The
  client-clearing script no longer returns its potential future exposure,
  which no expected file records; the three scripts also return the
  netting-set status their files record.

- Add accuracy contracts for EAD, RC, PFE and the add-ons (#537) in
  `tests/accuracy-contracts.json`: each states the claimed tolerance and
  splits the cases that test it into calibration and held-out cases. The new
  `check_accuracy_contracts` gate checks them against the expected files'
  tolerances. See [accuracy contracts](docs/methodology/TEST_CASES.md#accuracy-contracts).

- Add reproducible randomized inputs to the **FormulaTest** sheet (#165): a
  **Randomize inputs** button draws every input of every test within its
  range, as values, from a seed that is written beside the tolerance (type a
  seed and press the button to replay the draw); **Restore defaults** writes
  the 22 shipped input sets back from a table on the sheet. The ranges, with
  the limits of each function's domain and the branch points, are in a named,
  editable table (`FormulaTest_Ranges`); a range that leaves a domain or that
  no joint constraint can meet is refused with a message. No formula on the
  sheet is volatile. The generator is the new production module
  `M_FormulaTest`, and the new suite `TEST_FormulaRandom` (19 cases, 47
  checks), run by `Test_RunAll`, makes 1,000 draws of each of the 14 range
  sets from a fixed seed and draws at and around their branch points, judged
  by the sheet's own comparison, and checks the buttons, the refusals and a
  perturbed Expected. The evidence policy, the README counts and the component
  list of INSTALLATION.md follow (11 suites, 502 cases, 2,100 checks).

- Record the differences an Excel run measures and check them against the
  accuracy contracts (#537): the case runner prints a `MEASURED=` line for
  each numeric comparison, and the evidence validator requires, for a passing
  `TEST_Cases`, one line for every output of a contract family, with the
  expected value of the expected file and a difference within the contract's
  bound or the case's rounding. `tools/measured_differences.py` prints the
  largest difference of each family from a log. The lines are printed by the
  suite's own run, not by `Test_RunAll`.

- Add a **Navigation bar** toggle to the Navigate group of the K-SACCR tab
  (#620): it hides and shows column A and the navigation bar on every sheet at
  once, so that wide sheets such as Trades and TradeCalc get the space back.
  The sheets stay protected, and the workbook's Saved flag is kept, so the
  toggle never asks to save. Hiding lasts for the session: `ThisWorkbook`
  shows the bar before every save and hides it again after, also when the
  save does not happen, as a cancelled Save As, so a saved file, also opened
  with macros disabled, always has its bar. The toggle's state is
  read from the workbook, so it is right after a VBA state reset. New
  callbacks `RibbonToggle` and `RibbonGetPressed`, macros
  `ShowNavigationBar`, `ToggleNavigationBar` and `NavigationBarShown`, and the
  automation entry point `SetNavigationBar_Silent`. `CORE_Config` names the
  bar's shape groups, and the `navigation-bar` gate checks those names
  against the template. The Ribbon contract gains a Toggles table, checked
  by the contract tests; `TEST_MainState` gains the case
  `navigation.bar-toggle`.

- Sign every release file. Publishing a release starts the workflow **Sign
  release assets** (`.github/workflows/release-signing.yml`): it checks the
  assets against `SHA256SUMS.txt`, signs each file with Sigstore keyless
  signing under the workflow's GitHub identity and attaches
  `<file>.sigstore.json`; it can also be run by hand for a published release.
  INSTALLATION shows how a user verifies a signature with cosign, RELEASING
  attaches the assets before publishing, and SECURITY and the assurance case
  say what a signature proves.

- Review every sheet in the quick Excel run (#706). After `Test_RunAll`,
  `tools/Review-SACCR-Sheets.ps1` runs Clear outputs and pictures every sheet,
  runs the demonstration portfolio and pictures every sheet again, into the
  bundle's `sheets` folder, and checks both states against the new
  `docs/workbook/sheet-style.json`: Aptos and vertical centering in every
  cell, no `####`, no date without the `yyyy-mm-dd` format, gridlines off and
  the tab color of the sheet's role. `sheet-review.txt` records the result,
  which is part of the quick run's. The gate `check_sheet_style` checks the
  style file and the template's tabs without Excel.
  The quick run of 2026-11-15 at `369abf4`, which passed with the review, has
  a dated record in the new `docs/excel-runs/`; four of its pictures are in
  `docs/assets/screenshots/` and in a gallery of the root README's status.

### Changed

- Stop Export evidence from flickering, and show the progress of Commit import
  (#814): Export evidence checks the run and writes the CSV with screen updating off, and
  says its two steps in the status bar; Commit import shows the staged rows read, each input sheet
  written and formatted, column by column, and the rows read back (#807, #811).
- Show the Dashboard's amounts in units of the reporting currency, as on the input and output
  sheets, with a thousands separator and no decimals (#810). Each family of
  amounts used to take a scale of thousands, millions or billions from its largest amount; on a
  real portfolio a gross positive value above a billion put an EAD of about 500 million at `0.5`.
  `Dashboard_Scale` now gives the factor 1 and the currency (`EUR`), which the cards and titles
  name; the charts' axes and labels show whole units. `docs/workbook/dashboard.json`, its Python
  reference, `CORE_Dashboard`, `TEST_Dashboard` and the report's Dashboard section follow.
- Run a smoke check of every pull request in Excel instead of the quick check
  (#801): the build, the compile and the calculation suites (`TEST_Suite.Smoke`: the harness,
  `TEST_Formulas`, `TEST_Cases`, `TEST_Aggregation` and `TEST_Invariants`), a few minutes instead
  of 8 to 16. The full quick check (every suite, the sheet review and the protection checks) runs
  by hand, mode `full` of the workflow, and before a release with the certification
  (`tools/Verify-SACCR-Branch.ps1 -Smoke`, `tools/Run-SACCR-QuickCheck.ps1`,
  `.github/workflows/excel-quick.yml`).
- Put Home at the top of the navigation bar of every sheet, above Inputs (#798): the
  Start and Inputs sections form the bar's top block, within the frozen rows, which hold it without
  a taller row; the other sections follow below in the order of the Go to menu
  (`tools/navigation_bar.py`, `docs/workbook/RIBBON.md`).
- Count issues and pull requests apart when the label sync refuses to delete a label in use (#787).
  The refusal and the run summary gave one combined count, such as "12 issue/PR records"; they now
  say "9 issues, 3 pull requests", a zero count included, followed by the lowest ten numbers as
  before. The guard itself does not change: any use still refuses every change. The usage record
  of each label, which the drift report also carries, gains `issues` and `pulls` next to `count`.

- **The target date is required on every issue.** The issue audit
  (`tools/check_issues.py`) reports an open issue without a target date, as it already did for one
  without a start date, and the three issue forms make the **Target date** field required. The date
  must be a real `YYYY-MM-DD` date no later than the milestone's deadline, the deadline day itself
  included. Traffic alerts, which the automation opens without a milestone or planning dates, are
  the one exception. Every open issue already has a target date, so no finding appears today.

- **Business days counted on a list of closing days** (#771). On a business-day convention
  (TARGET or TARGET+TABLE) the engine counted each date of a trade by a call of
  `SACCR_BusinessDays`, which recomputed a year of TARGET closing days and read the whole table
  every time. It now builds once the sorted list of the closing weekdays of 1 January 1999 to
  31 December 2100, TARGET and the table, and counts a date as its weekdays less the closing
  weekdays before it, by binary search; the list is rebuilt only when the table changes, and a
  date outside the window is counted as before. Every count is the same: `TEST_Formulas` (12
  cases, 135 checks) compares it with `SACCR_BusinessDays` on every day of the window and on 2,000
  intervals, with and without a table, and `tools/test_closing_list.py` with the calendar's
  Python reference. `TEST_Benchmark` adds the largest size on a year of 250 business days and
  TARGET, and every BENCH line gives the day count and the calendar.

- **Faster fingerprints, same values** (#771). `CORE_Util.TextHash`, which every fingerprint
  uses (inputs, outputs, reconciliation, staging, FX and holiday tables), adds the bytes three at
  a time and takes the modulus once per three, where it took it after every byte. Every
  intermediate value stays below 2^53 and every quotient is exact, so every fingerprint, stored
  ones included, is unchanged. The status cells of Results, Dashboard and the reconciliation
  sheets recompute the input fingerprint on every recalculation, so the gain is paid back on each
  input edit. `TEST_MainState` (47 cases, 717 checks) compares the new hash with the previous
  method, kept in the tests, on edge cases found by `tools/test_text_hash.py`; `TEST_Benchmark`
  prints the time of both on the inputs it writes.

- **Fewer small costs in a run** (#771). `CORE_Engine.ProcessTrades` sets the lambda format of
  the commodity rows of TradeCalc (#708) once per run of consecutive commodity rows instead of
  once per row, and `CheckEconomicTrades` receives the trades block by reference instead of a
  copy. The formats and results are unchanged: `TEST_MainState` (48 cases, 719 checks) checks
  after a run of the demo portfolio, whose commodity rows come in runs of one, three and five,
  the last at the end of TradeCalc, that every commodity lambda shows as 0.0000 and every other
  as the column's percentage.

- Explain the row of CSV field names of the two staging sheets (#731). D8 of
  `Import_NettingSets` and `Import_Trades` now carries a note: the cells of row 8
  give the name each column has in the first line of a CSV file for the sheet, as
  the CSV contract defines it, to prepare or check a file; the workbook does not
  read the row (the header row is found by its name, and the rows start below it).
  `test_template_buttons.py` checks the note, its comments and VML parts, and that
  the only VML left in the template belongs to notes.

- Replace the form-control buttons of the sheets with rounded-rectangle shapes
  linked to the macros (#727). Import CSV, Validate staging, Commit import and
  Export import specifications on the two staging sheets, Randomize inputs and
  Restore defaults on FormulaTest, and Clear outputs on the seven output sheets are
  now shapes: navy with white bold text for the commands, light blue with navy text
  for the secondary one of a sheet, in the colors of the headers. Each sheet's shapes
  are one group, anchored once in the title row right after the title and after the
  frozen columns of the sheet (a group across the freeze would be cut when the sheet
  scrolls), with an equal gap whatever the column widths, so they sit further left
  than the buttons did and never cover the title. The form controls, their VML drawings, control properties,
  relationships and content types are gone from the template, and so are the
  fallback shapes of the old buttons in the drawings. The shapes keep stable names
  (`btn_ImportCsv`, `btn_ValidateStaging`, ...), are locked with the sheet and run
  their macros on a protected sheet. `test_template_buttons.py` checks that no form
  control is left, that every sheet has its shapes with their macros, geometry,
  colors and labels, that they sit in the title row clear of the title and with an
  equal gap, and that the macros exist.

- Open the workbook the way it is used (#726). Every sheet is saved at a zoom of
  100% (three had 90%), and `Auto_Open` gives every visible sheet that zoom again
  through `ApplyOpeningView`, so a copy saved at another zoom opens like the
  template; the sheet that was active stays active, events are off meanwhile and
  the Saved flag is kept. `RibbonOnLoad` selects the K-SACCR tab, so the commands
  are in view when the workbook opens. The relative tolerance of `BankNettingSets`
  and `BankTrades` defaults to 1% (0.01) instead of 0.01%; a workbook that holds a
  value keeps it. `test_template_defaults.py` checks the template and the macro
  source, and `TEST_MainState` checks the zoom of every sheet after the opening view.

- Select the K-SACCR tab again after an add-in took it (#726). With think-cell
  installed, its tab loads after ours and the workbook opened on it. `RibbonOnLoad`
  now also schedules `ActivateRibbonTab`, which selects the K-SACCR tab once more
  3 seconds later, only while this workbook is the active one, so another open
  workbook keeps its tab and a tab the user chooses after that moment is left alone;
  `Workbook_BeforeClose` cancels a selection still scheduled so that it cannot
  reopen the workbook. `test_template_defaults.py` checks the source.

- Quote the FX rates of Params as the market does (#725, behavior change). The rate
  column of the FX table is now units of the currency per 1 unit of the reporting
  currency, so that EUR/USD 1.16 is entered as 1.16 with a EUR reporting currency;
  it was units of the reporting currency per unit, which asked for 0.86. The engine
  divides a notional or an MtM by the rate where it multiplied. The header of the
  column changed, so a workbook that still has the old one is refused by the layout
  check, with a message that tells the user to invert every rate and rename the
  header: the rates are never converted silently. The illustrative rates of the
  template are market-style (USD 1.16, GBP 0.86, JPY 172, CHF 0.93). The case
  `fx-rate-market-quote` of `TEST_InputValidation` runs a trade in USD at 1.25 and
  checks the adjusted notional against the EUR one divided by 1.25, and
  `test_fx_quote.py` checks the header, the rates and the division. Fixtures and
  cases in their calculation currency keep the rate 1 and are unchanged.

- Make the two reconciliation sheets easier to read and to work on (#720).
  Bank figure, Calculator figure and the difference are shown in one number
  format with two decimals (they were `#,##0.00########`, which displayed the
  calculator's unrounded value next to the bank's two decimals), and the factor
  rows (the multiplier on Reconciliation, M, the supervisory duration, the delta and the
  maturity factors on TradeReconciliation) in a format with six, chosen by the
  `Measure` column through a conditional format that covers the whole column, so that a sort, a filter or a long reconciliation keeps it.
  The difference column is the absolute difference, `|calculator - bank|`, and the
  relative difference keeps the sign; a bank figure of 0 has no relative difference, so
  its direction is not shown. Both sheets carry an AutoFilter on the header row
  (from the header row to row 100,000), and a run applies a filter the user set to the new rows; a reconciliation of more than 99,994 rows gets a new filter over all its rows, without the old criteria. The
  sheets are never protected (role Working in the editability matrix, `PROTECT_NONE`
  in `CORE_Config`): the user can sort, filter, add columns and write notes, and a
  run or Clear outputs rewrites only the table. The gate of the matrix knows the
  role, and `test_reconciliation_sheets.py` checks the template. The summary tiles of the
  same issue are in the next entry.

- Show a summary of the reconciliation as tiles above the table of the two
  reconciliation sheets (#720). Eight tiles in two rows (Last reconciliation, Rows
  shown, Figures compared, Match, Difference, Not in bank file, Missing in
  calculator and Duplicate rows) and a ninth for the other results (withheld, invalid
  input, regime mismatch, and on TradeReconciliation excluded and not applicable,
  with their counts, or None). Each tile is a navy label shape and a value shape
  beside it, in the style of the sheet buttons (the value of Match green and that of
  Difference red), as one group right of the frozen columns, free of the column
  widths and row heights. A value shape is linked to a helper cell (`textlink`), and
  the helper cells (columns Q to V of rows 1 to 5, hidden, name
  `Reconciliation_Tiles` and `TradeReconciliation_Tiles`) hold the formulas: counts
  of the visible rows with `SUBTOTAL(103, ...)` to the last row of the sheet (a
  reconciliation longer than the AutoFilter limit is counted whole), so the tiles
  follow a filter and need no macro, and `0` or `None` when the table is empty. The shapes are part of
  the template, locked, and outside the navigation-bar group. The header row moved from
  row 6 to row 10 (and later to row 11) to make room (the name `Reconciliation_Header`, the frozen panes, the
  AutoFilter, the conditional formats and `sheet-style.json` follow; the macros find
  the table by its name). The Rows shown tile counts the rows of the table that the
  filter leaves, not the rows of the bank sheet: a distinct count of bank rows
  would recalculate over the whole table at each edit. The per-measure table of
  amounts of the issue is not part of this change.

- Give the Excel suites one shared lifecycle, `TEST_Kit` (#536). It owns the
  case, check and failure counts, the completeness check against the
  expected counts, and one log format: every suite prints `SUITE=` with its
  module name, `MODE=`, its `CASE` and `FAILURE` lines and
  `RESULT=...; cases=...; checks=...; failures=...; restore=...`.
  `TEST_Formulas`, `TEST_MainState`, `TEST_Reconcile`, `TEST_CsvReader` and
  `TEST_Import` no longer define their own `Check` and `Fail`, and the case
  runner counts through `TEST_Kit` too. At the end of every suite `TEST_Kit`
  checks that the Excel settings and the test seams are as the suite found
  them, puts back any that differ and reports `restore=FAIL`;
  `caller_state=RESTORED` of `TEST_MainState` becomes `restore=PASS`, and
  `TEST_Formulas`, `TEST_Reconcile`, `TEST_CsvReader` and `TEST_Import` now
  report a restoration too. A suite refuses to start on a dirty workbook: a
  hidden name marks the suite running and is removed at its end, so a mark
  left by a run that did not finish, an unfinished suite or an armed test
  seam stops the next suite with the reason and
  `RESULT=FAIL; ...; restore=NOT_RUN`; `TEST_Kit.ClearAbortedRun` removes
  the mark once the workbook has been checked. `TEST_MainState` gains the
  case `suite.dirty-workbook-refused` (40 cases, 602 checks). The evidence
  policy (schema 3) identifies suites by their `SUITE` line and drops
  `header`, `mode_line`, `restoration` and `first_case`;
  `check_excel_evidence.py` and its tests follow.

- Set `release/1.3.0` as the active development branch and the target for
  Dependabot updates.
- Record in GOVERNANCE that `release/1.1.0` and `release/1.2.0` were deleted
  in an authorized cleanup; their tags, releases and assets remain, and
  their content is in `main`.

### Fixed

- Show a reconciliation as out of date at once after **Clear bank figures**, also in manual
  calculation (Codex on #841). The command cleared the bank table with calculation off and put the
  user's mode back without recalculating the status cells, so in manual calculation
  Reconciliation still read "Reconciliation current" beside the old comparison. It now
  recalculates them, as Run SA-CCR does; `TEST_Reconcile` checks it (252 checks).
- Keep one quick-check comment per commit and mode (#828). The report of the smoke check of a pull
  request replaced the report of the full quick check run by hand on the same commit (#824), as
  both carried the marker `excel-quick-check:SHA`. The marker now names the mode (`full`, `smoke`,
  `screenshots`), and a re-run of the same mode still updates its own comment. The comment and the
  documentation of the quick check speak of the self-hosted runner and the maintainer.

- Sum only the rows compared in the tiles of Reconciliation and TradeReconciliation, as ReconSummary
  does (#821): Sum of bank figures, Sum of calc. figures and Sum of abs. diff.
  counted every row shown of the measure, also those with a figure on one side only, so that the
  two sums covered different rows (5,969.47 for the bank against 89,480,300.66 for the calculator
  in the documentation example, which holds 15 netting sets the bank file does not have). They now
  count MATCH and DIFFERENCE only: 5,869.47 and 5,974.09, 104.62 apart.

- Show the measure and its figures in the tiles of Reconciliation and TradeReconciliation (#819).
  Measure shown, Sum of bank figures, Sum of calc. figures, Sum of abs. diff. and Largest abs. diff.
  read `#N/A` after every reconciliation: the hidden cell X1, which finds the first visible row,
  gave the SUBTOTAL of the visible rows alone as the lookup array of MATCH, and Excel did not
  evaluate it row by row. It is now multiplied by the condition that the row holds a result, as in
  the formulas of ReconSummary, and the documentation picture of Reconciliation is retaken.

- Keep the column headers of NettingSets and Trades in view, and format every committed row, after a
  report on a real portfolio of 920 netting sets (#811). The header is now on row 4, the
  last of the frozen rows, and the data starts on row 5: the empty row 4 is gone, the frozen rows
  and their heights and the navigation bar are as they were (#798). Commit import gives every row
  it writes the format of the first data row (`FormatInputRows`): the template formats 200
  netting sets and 5,000 trade legs, the contract allows 10,000 and 100,000. The data validation
  and the duplicate-ID highlight of both sheets now cover the contract's limit. `TEST_Import`
  checks the format of 233 committed netting sets (`commit.format`, 40 cases, 242 checks).
- Refuse a formatted report whose Dashboard was changed after the run, and hold the operation guard
  while a report is written (#259, Codex on #805): the run now records the fingerprint of the
  Dashboard's data table (`SACCR_RunDashboard`), which the report checks besides the rules of
  Export evidence (`ReportProblem`); and the export, which yields to Excel while it pictures the
  charts, no longer lets a Run or Clear outputs start in the middle. `TEST_Report` checks the
  refusal (55 checks).
- Complete the report of an Excel check run by hand on a branch with no open pull request, such as
  the release branch: Windows PowerShell 5.1 turns the empty list of pull requests into an empty
  string, and the report stopped on reading its number, with the warning "The report could not be
  completed" (`Select-QuickPullNumber` in `tools/QuickCheck-Report.ps1`).
- Refresh the K-SACCR tab only while its workbook is active (#773). A refresh scheduled with
  `OnTime` (`ScheduleRefresh`) invalidated the Ribbon whenever Excel was next idle; with another
  workbook active, Excel looked for the tab's callbacks there and stopped on "Cannot run the
  macro 'RibbonGetEnabled'", a message that kept Excel busy until it was closed. Since the
  Dashboard (#675) this happened in every quick check, right after the sheet review created its
  picture workbook, and could happen to a user who switched workbooks after an edit.
  `RefreshRibbon` now leaves the Ribbon alone while another workbook is active;
  `Workbook_Activate` refreshes it on the way back. An invalidation is served at the next redraw,
  so the sheet review also activates the workbook and leaves Excel idle for two seconds before
  it creates its picture workbook, letting a refresh the suites left pending run there. Every script that starts Excel also
  registers an OLE message filter, `tools/Excel-BusyRetry.ps1`, which retries for up to two
  minutes a call Excel rejects while busy (`RPC_E_CALL_REJECTED`); when a call is still
  rejected, the verify log names the windows of that Excel and pictures its dialogs. Each script
  removes the filter once its Excel is closed (`Unregister-ExcelBusyRetry`), so it does not
  outlive the Excel it was registered for. The pictures of Excel's dialogs are off unless
  `Verify-SACCR-Branch.ps1` runs with `-DialogPictures`: Norton's behavioural protection blocked
  the script as IDP.Generic while the code that captures a window's image was compiled on every
  run, so it is compiled only on request.

- Make the sums of ReconSummary comparable (#720): the sums of the bank's and the calculator's
  figures, the sum of the absolute differences and the largest of them now count only the rows
  compared, MATCH and DIFFERENCE. They counted every row shown, also those with a figure on one
  side only (missing at the bank or in the calculator), so the two sums covered different rows:
  with 66 notional rows of which 3 compared, the calculator's sum held 63 notionals the bank did
  not have. The note above the tables and the two headers ("Sum of bank figures compared",
  "Sum of calculator figures compared") say so; `test_reconciliation_sheets.py` checks the
  formulas. Found by hand in Excel.

- Set the rate of the reporting currency to 1 when Download prices writes the rates (#745), with
  either source. The row of the reporting currency has no pair, so it kept the rate it had: after
  the reporting currency was changed, to USD for example, USD kept its rate against the euro and
  a run refused the table, which needs 1 for the reporting currency. The 1 is written with the
  other rates and put back with them when the lookup fails. `TEST_MainState` sets that rate to
  1.5 before each lookup and checks that it comes back as 1. Found by hand in Excel.

- Post the report of the automatic quick Excel check on a pull request that has
  no comment yet (#713): Windows PowerShell 5.1 returns an empty string for the
  empty list of comments, which the upsert read as a comment without a body and
  stopped with a warning, so the report reached the job summary and the
  artifact but not the pull request. A test covers an empty string and a
  comment without a body.

- Correct the formatting the first sheet review found (#708), with the
  decisions of 2026-11-15:
  - column A, the navigation bar, is vertically centered like every other
    cell; `tools/navigation_bar.py` writes its style that way;
  - every table header is bold white 11 pt on navy (`1F3864`); the output
    sheets' headers were blue, and NettingSets, Params and two single headers
    had other sizes;
  - header rows are as tall as their wrapped text, so no header line is cut
    (HedgingSets, Buckets, TradeCalc and the taller 11 pt headers);
  - Params shows the day counts as integers and the IR bucket correlations as
    percentages, like every other correlation;
  - on TradeCalc a commodity option's lambda, a price shift, is a number, not
    a percentage;
  - long text wraps: the counterparty descriptions of NettingSets and Results
    (Results rows take the height of their text after a run), the CSV field
    names of the staging sheets and the Checks note, now across its table;
  - the title bands of NettingSets and Results reach the end of their table;
  - the effective supervisory factor column of Buckets is wide enough for its
    header, which broke inside a word;
  - BankNettingSets and BankTrades center the absolute tolerance like the
    other two parameters;
  - after Clear outputs the test catalogue reads NOT RUN, with no color, and
    its summary says the tests have not run;
  - the README sheet's title reads README.

  `check_sheet_style` now checks every font, the vertical alignment of every
  cell format, the look and height of every header row, and that no shared
  formula refers to another sheet, which Excel refuses to open; the source gate
  rejects module-level code after the first procedure, which Excel refuses;
  the sheet review selects `A1` before each picture.

- Keep the workbook's Saved flag when `ProtectWorkbook` protects the sheets
  again (#620): `Auto_Open` runs it at every opening with macros enabled, and
  protecting again marked the workbook changed. This removes one reason for
  Excel to ask to save a workbook that was only opened; Excel can still ask
  after macros are enabled, for a reason outside this change. `TEST_MainState`
  gains the case `protection.keeps-saved`.
- Accept each regime's credit scale only (#659): the ratings `AAA` to `CCC`
  are rows of the BCBS factor table (CRE52.72) and the credit quality steps
  `CQS1` to `CQS6` rows of the CRR one (Art. 280c(5), Table 3), and both were
  accepted under either regime. A single-name credit trade on the other
  regime's scale is now rejected with `TR-FACTOR-REGIME` on its sub-class. The
  template's Params table marks the rating rows `BCBS` and the step rows
  `CRR`, the engine's regulatory parameter set does the same, and the README
  sheet's guidance names the regime of each scale. The demo netting set
  `NS-GAMMA`, under CRR, now enters trades `B01` and `B02` as `CQS3` instead
  of `BBB`: the factor is the same (0.54%), so its figures do not change. A
  workbook whose Params still marks these rows `BOTH` runs as `WHAT-IF`, with
  each row listed on Checks, until **Restore parameters** writes the
  regulatory regimes; the Checks line of a factor row that differs from the
  regulatory set now names its regimes and the regulatory ones, which it did
  not, so a row that differs only in its regimes showed the same numbers
  twice. `TEST_InputValidation` gains the cases `credit-rating-under-crr` and
  `credit-step-under-bcbs`; the cases on one reference with two sub-classes,
  `TEST_Aggregation` and the benchmark portfolio, all under CRR, use credit
  quality steps with the same factors.

- Reject in the CSV checks an FX trade whose notional currency is not a
  currency of its pair (#678). A run rejects such a trade (`TR-FX-NOTIONAL`),
  but the CSV checks did not know the rule, so the trade passed the import,
  the staging validation and the commit, and failed only at the run. The new
  context rule `fx-notional`, code `CSV-CONTEXT-FX-NOTIONAL`, reports it on
  `notional_currency` once both currencies of the pair have a rate; a blank
  notional currency is the reporting currency, and the pair is read as the
  engine reads it, in either order. `tools/csv_contract.py`, the workbook's
  reader and so the staging validation judge it alike, with the engine's
  message, now held in `CORE_Engine.FxNotionalText`. The engine rule and its
  message do not change. `tests/csv/context.json` gains the case
  `context-fx-notional` (`TEST_CsvReader` has 124 cases and 317 checks), and
  the `validate.context` case of `TEST_Import` stages such a trade.

### Documentation

- Bring two stale statements of the workbook up to date (#827). The Home sheet says what the
  evidence of each regime is: the published CRE99 examples for Basel; an independent implementation
  and a bank's production reconciliation for CRR where they cover a rule, illustrative values
  elsewhere. Its row is taller for the longer text. The import specification page names the
  Templates menu of the K-SACCR tab for the blank templates, instead of the Export CSV template
  buttons that 1.2.0 removed from NettingSets and Trades.

- Add the user manual for 1.3.0, `docs/user-manual/v1.3.0/` (#686), written from the 1.2.0
  manual, which stays as released. It describes every change of 1.3.0 that a user sees: the
  navigation bar of every sheet, with `Home` at its top and the rest scrolling with the rows, and
  its two toggles (#615, #620, #777, #798); the Ribbon's icons, **Clear outputs** and **Export
  report**, the opening view and the progress in the status bar (#719, #726, #803, #807, #814);
  the 21 sheets and the protection matrix; the day count, the FX rates quoted the market way, the
  rebase and **Download prices** (#721, #725, #745); each regime's credit scale (#659); the short
  input headers, the header on row 4 and the formatted committed rows (#756, #811); the
  counterparty sector and NettingSets CSV version 2 (#674); the FX notional rule (#678); the Code
  and Field columns of Checks (#81); the Dashboard and its amounts in units (#675, #810); the
  formatted run report (#259); the bank files, **Clear bank figures** and the empty bank sheets,
  the default tolerances, the reconciliation tiles and ReconSummary, whose sums count only the rows
  compared (#718, #720, #815, #819, #821); the independent implementation and the production
  reconciliation as validation evidence (#100, #667, #668); and *Moving inputs from 1.2.0*. It
  uses copies of the screenshots of #616. The README lists its source and the website links it;
  the website's download buttons move to 1.3.0 when the release is published, as for every
  release. No workbook, code or test changes.

- Record the maintenance audit of 2026-11-27 for v1.3.0 in `docs/release-audits/`, a new folder for
  the dated report of the audit that opens every release. `RELEASING.md` says where the report goes
  and that an actionable issue is assigned to the maintainer. `docs/assets/README.md` names the
  commits the documentation images were taken from (#616). The README roadmap describes the two
  parallel tracks of v1.7.0: a Python desktop application, first on the Excel/VBA engine and then
  on the Python engine (#694–#700), and the standalone Python engine (#450–#459).

- Retake the documentation screenshots with a script on the self-hosted runner
  (#616): the Excel quick check has a mode `screenshots`, run by hand, that runs the smoke check
  and then `tools/Take-SACCR-Screenshots.ps1`, which prepares the template, the staged example
  files, a run of the demonstration portfolio and the bank figures of the reconciliation through
  the workbook's silent entry points and pictures each sheet to the rows and columns of its plan;
  `tools/screenshots.py` reduces the artifact's pictures to the palette of `docs/assets`. All the
  sheet images are retaken on 2026-11-27, and the README now also shows the Ribbon (without the
  tabs of other add-ins), Home, the Dashboard, the two staging sheets and ReconSummary; BCBS-EX3
  is entered at 5,300, beyond the relative tolerance of 1% (#726), so that it still shows a
  DIFFERENCE.

- State in the methodology where the business-day convention of the day count comes from (#721).
  Articles 279a to 279c of the CRR consolidated text in force on 2026-11-26
  (26.06.2026) were checked word for word: T (279a(1)(a)), S and E (279b(1)(a)), M (279c(1)(a)) and
  OneBusinessYear (279b(1)(a), 279c(1)(a) and (b)) are expressed "using the relevant business day
  convention" ("pertinente convenzione sui giorni lavorativi"), with no calendar or divisor named.
  The methodology now cites each point, calls 250 business days a model assumption in the unit the
  text requires, and calls the default ACTUAL/365 on an empty calendar the engine's historical
  default rather than a convention the CRR approves. It no longer says the phrase was not re-read,
  and gives the example of a bank's engine that counts S and E in business days over 250, with the
  settings that reconcile with it.

- **A maintenance audit before every release.** `RELEASING.md` has a new first step, run before the
  scope is fixed. It audits the closed issues of open milestones, the open issues, the PR comments
  and review threads, the notifications and the repository's wording against the evidence: the
  code, the merged PRs, the CI and Excel results. It corrects what the evidence supports and
  reports what it cannot settle, and ends with a report of coverage, changes and open findings. It
  changes no code and publishes nothing. The maintainer checklist has a matching gate, and the later
  steps move one number down.

- Document the CSV import of the bank sheets (#718, third part). The import
  specification page has a section on how a bank file is loaded (as a whole, with a
  question before figures are replaced, text for the identifier, regime and comment,
  numbers for the figures, a blank figure not compared, scale and tolerances left on the
  sheet) and says that the two bank templates are written from the Templates menu;
  `CSV_CONTRACT.md` has a section on the bank files; the README macro table has the two import
  entries and the four templates; INSTALLATION describes `ImportBankCsv_Silent`. The
  page and the generated `CORE_ImportSpec` module follow, and a test checks the page.

- State in GOVERNANCE when the PR that brings `main` back into the release
  branch needs no new automated review: its head is the integration merge
  commit, its diff against the release branch is empty and the integration
  PR's review covered the same tree. Repository integrity still runs, and a
  sync that changes any file is reviewed as usual (#704).

- Add a slide guide to SA-CCR, `docs/assets/SACCR_Counterparty_Credit_Risk.pptx`:
  76 slides with speaker notes, from the nature of counterparty risk and the
  rulebook through the workbook's calculation chain, with worked examples, to
  the other uses of the exposure, calibration and limitations. The assets
  README describes it and the methodology links it.

- Describe in GOVERNANCE how the project continues without its one
  maintainer: a successor designated in the maintainer's GitHub account who, after
  the maintainer's death and GitHub's waiting period, transfers the repository and
  maintains it there; what a lasting incapacity leaves (a fork); the
  OpenSSF Best Practices entry; and nothing else to hand over (no signing
  key, no custom domain, one analytics-only secret).

- The website's download buttons, checksum link, status line, certification
  note and release link point to release 1.2.0, now published.

- Add the OpenSSF Best Practices badge to the README: the project
  (bestpractices.dev, project 16605) meets the passing level.

- Correct the Markdown files found wrong or stale in a review of all of them
  against the code on 2026-11-11. The traceability table no longer calls five
  CRR rules validated by an independent implementation when no output of the
  `rsaccr-portfolio-*` cases names them: supervisory duration and delta, the
  maturity factor, the MPOR and the supervisory factors are exercised by it,
  and keep their validation by the production reconciliation. The README's
  roadmap and v1.3.0 progress follow the milestones (#220 in v1.4.0, the new
  v1.3.5), and the Excel evidence, test-case, clearing-coverage, CSV
  contract, Ribbon, release, security, repository-structure, tooling and
  third-party documents say what the code does now. Twenty-five entries of
  the diagnostic registry that held a fragment of their message now state
  their meaning.

- Add a security assurance case, `docs/ASSURANCE_CASE.md`: the security
  requirements, the threats and trust boundaries, how secure design
  principles are applied and how the common weaknesses of this software are
  countered, with the evidence for each, and the residual risks. SECURITY.md
  and the README link it.

- Correct documentation that no longer matched the workbook or the tooling:
  the `RunSACCR_Silent` example line and its `codes` field, the event handlers
  of `ThisWorkbook`, the macros, entry points and Ribbon callbacks listed in
  INSTALLATION, the formula rule of the CSV contract, the equity reference of
  `SACCR_FactorAggregation`, the Home row and the re-protecting operations of
  the protection matrix, the Ribbon controls that stay enabled and the labels
  it can show, the README `Test_RunAll` output, now an executed run, and the
  roadmap section of the current milestone, v1.3.0.

- Correct three labels of the CCR framework SVG and PNG: the derivatives, SFT and CCP capital boxes.

- Describe the navigation bar and Home on the template's README sheet (#664).
  The Sheets section gains a Navigation bar row: what column A holds, that the
  links work with macros disabled, that the bar is not printed, and that the
  Ribbon's Navigation bar toggle hides it for the session only (#615, #620).
  The section also lists Home and README, so it names all 19 sheets in tab
  order; the rows below move down three rows, and the reference card picture
  with them.

- Recognise a production reconciliation as validation evidence (#668).
  - **The evidence.** The comparison with a bank's production SA-CCR engine on
    the bank's own portfolio is recorded in an issue, without naming the bank or
    publishing its data. It validates, for its regime, each rule the portfolio
    exercises once every difference on that rule is explained.
    `docs/methodology/TEST_CASES.md` defines it.
  - **The first one.** #667 covers CRR at 30 June 2026: about 900 netting sets,
    about 4,300 trades. The traceability table marks the CRR rules it exercises
    as validated by production reconciliation: EAD and alpha, RC, multiplier,
    PFE, supervisory duration, option delta and the lambda shift of
    interest-rate options, maturity factors and MPOR, interest-rate, FX and
    equity aggregation, and their supervisory factors.
  - **The rest.** The cap of margined netting sets and the rules the portfolio
    does not exercise keep their status. The README and the methodology state
    the CRR evidence accordingly; the statements about the released v1.2.0 are
    unchanged.

### Maintenance

- Make the Excel evidence record prove that a failed run is never silent.
  `TEST_Harness.RunTestsWithSkippedCase` runs the harness without its last case, beside
  `RunTestsWithInjectedFailure`; `TEST_Suite.Certify` runs both after the suites, into
  `harness-injected.log` and `harness-skipped.log`, each ending with the suite failure error that
  reached it. The evidence policy (schema 4) lists them as `negative_runs`, and the record (schema
  3) binds each to its log: `PASS` when it failed as designed (its mode, a failed `RESULT` with the
  expected completeness and counts, the one failure named, the error reaching the caller), `FAIL`, a
  test failure, when it did not. `--check-policy` checks the runs against the harness and
  `TEST_Suite.NegativeEntries`; `write_excel_evidence.py` records them; `docs/EXCEL_EVIDENCE.md`
  describes them.

- Tighten the issue audit and the issue forms. Every open issue
  needs a start date, a real `YYYY-MM-DD` date not after its target date, from the new required
  **Start date** field of the bug, feature and documentation forms or from a `Planned start date`
  line under Planning dates. A dependency section with nothing in it is a finding, and so is a
  target date whose milestone has no due date, which cannot be checked; a target on the due date
  itself stays allowed. Blocked issues that wait for one
  another are reported as a cycle (only a `blocked` issue is taken to wait for the open issues its
  section names, as a section may name related ones). The 31 open issues pass the new rules.

- Tighten the repository's workflows and checks. Dependabot
  waits 14 days after a release for GitHub Actions too, as for pip (`check_workflows.py` requires
  it on both). `mypy` also reports unreachable code (`warn_unreachable`); it found nothing. Repository
  integrity runs for every pull request, whatever its base, and pushes are still checked on `main` and
  `release/**`. Issue triage also runs when a milestone is opened, edited, closed or deleted. The label
  sync and drift jobs that read the issues collection declare `pull-requests: read`, without which the
  collection omits pull requests and a label that only pull requests carry could be pruned. The label
  scripts write names in code spans whose fence is longer than any backtick they hold, and the refusal to
  prune names up to ten of the issues and pull requests that still carry a label (`and others` beyond
  that). The milestone workflow reads a pull request again after removing its milestone, and its job
  summary lists each pull request and the title of the milestone removed.

- Add a quick, unattended mode to the branch verification for pull-request
  checks (#618): `tools/Verify-SACCR-Branch.ps1 -Branch NAME -Quick`, or
  `quick` as the second argument of the `.cmd`, builds the development
  workbook, opens it with its macros enabled for that Excel session only,
  compiles it, runs `Test_RunAll` once (`TEST_Suite.Verify`, into
  `summary.log`) and runs the 14 protection checks with the new
  `Check-SACCR-Protection.ps1 -Unattended`, with no prompt, in
  `saccr-verify-SHORTSHA`; a compile error, which opens a dialog in the VBE,
  closes that run's Excel after 60 seconds and fails the run instead of
  waiting for an operator. The suites do not run on their own and no
  evidence record is written, so the folder is not an evidence bundle and
  the summary says so: a quick run is a pull-request check, never a release
  certification. The summary of both modes now records the mode and the
  duration. Without `-Quick`, and in `Certify-SACCR.ps1`, nothing changes.

- Verify github.com repository pages through the GitHub API in the weekly
  external-link audit (#649): GitHub answers scripted requests to its web pages
  with rate limits and, for pages such as the stargazers, 403 or 404 that a
  browser does not see, so the audit reported correct README links as broken
  or inconclusive. The repository for a listing page (with its feature on,
  for issues, the wiki or discussions), a commit listing, a
  comparison, an issue, a milestone, a release and a file at a ref are
  checked by API, a ref with slashes at every
  split, and so is a user page; a page the API does not confirm is fetched
  from the web before it is reported. The README links are unchanged.

- Harden the R cross-check translator and comparison (#352): reject distinct
  electricity references and incomplete options, normalize credit subclasses,
  report missing mapped results as errors, and return failure on differences.
  The validation it supports is recorded under #100.

- Add advisory VBA identifier checks, a dependency-direction gate with explicit
  #220 exceptions, and ASCII checks outside string literals (#538). Share lexer
  primitives across the existing VBA checks without changing their findings.

- Keep clone traffic in history and badges without clone-only alerts (#593).
  Separate collection and alert permissions, bound API retries, and rebuild from
  fresh remote history before retrying a rejected push.

- Extend workflow guards to action version comments, hash-locked pip installs,
  runtime consistency and the active Dependabot branch (#542).
  Add a dedicated Python 3.10.19 compatibility test job, an offline Markdown
  link gate (#592), and a weekly external-link audit maintaining one report issue.

- Check open issues for closed milestones, invalid or conflicting target dates,
  and targets beyond milestone deadlines (#539). Add an optional target-date
  form field and pin the triage and integrity workflow runtimes explicitly.

- Refuse all label synchronization changes when any label scheduled for deletion
  is still used by an open or closed issue or PR (#540). Dry-run and drift reports
  identify the labels and usage counts; failed usage reads also prevent mutation.

- Isolate PR milestone reconciliation by pull request, so events for different
  PRs cannot cancel each other while pending (#541). Declare the issues read
  permission explicitly and check the concurrency and permission contract.

## [1.2.0] - 2026-11-07

### Added

- Add `tools/Verify-SACCR-Branch.ps1` and its launcher
  `Verify-SACCR-Branch.cmd`: for the branch of a pull request, it fetches and
  checks out the branch, runs `Certify-SACCR.ps1` on it in a new bundle folder
  and prints a summary to report (the commit, the `Test_RunAll` summary and
  the 14 protection checks), also written to `verify-summary.txt`.

- Keep the K-SACCR tab's enabled states and Status labels current (#216).
  `RibbonGetEnabled` follows the state table of the Ribbon contract, through
  the pure `M_Ribbon.EnabledFor`: nothing while an operation runs
  (`M_Main.OperationRunning`), Validate staging only with rows staged, Commit
  import only with a `VALID` staging sheet, Export evidence only with current
  results; a status that cannot be read enables the control, and the macros
  keep refusing on their own. The tab is refreshed after every macro that
  changes a state it shows, from the Ribbon, a staging button, the Macros
  dialog or a staging sheet's handlers, after any cell edit, which can
  change Results C5, and when the workbook or a sheet is activated. After a VBA state reset `M_Ribbon` rebuilds the Ribbon object
  from its pointer with `RtlMoveMemory` of `kernel32`, the project's first
  Windows API declaration: the pointer is kept with the session's window
  handle in the hidden name `ksRibbonPointer`, written without marking the
  workbook changed, used only in that session and removed before every save
  by the new `ThisWorkbook` events. README and SECURITY describe the
  declaration. `TEST_MainState` gains the state table and the pointer's
  format and save handling (37 cases, 571 checks).

- Add **Restore parameters** to the K-SACCR tab (#357):
  `RestoreRegulatoryParameters` writes the regulatory parameter set
  `CRE52-CRR-2026-10-09` back to Params, through the macros' protection and
  with no maintenance unlock, after a confirmation that lists each value it
  overwrites, Cancel being the default. It restores the reference parameters,
  the conventions `DaysPerYear` (365) and `IRBucketOffset` (TRUE), and the 26
  rows of the supervisory-factor table; the reporting date, currency and
  regime, the FX table and the alpha overrides are inputs and stay. The values
  come from the engine's own set: `CORE_Engine.RegulatoryFactorRows` and
  `RegulatoryParameterCodes` now serve both the run classification and the
  restore. A failed write puts Params back and checks it; a factor row
  below the regulatory rows, right below them or further down above the FX
  table, refuses the restore. Results then reads `OUT OF DATE` and the
  evidence export refuses until the next run.
  `RestoreRegulatoryParameters_Silent` serves automation. `TEST_MainState`
  gains three cases (35 cases, 542 checks): restore and repeat, the three
  failure paths, and the refusal.

- Add a Home sheet, the first sheet of the workbook, which it opens on
  (#330). Home says what K-SACCR calculates and what it does not cover,
  lists the six steps of a run with the Ribbon commands they use, and links
  to every sheet, grouped as on the Go to menu. The links are worksheet
  hyperlinks, so they work with macros disabled. Home is protected like
  README and holds no input. **Go to** and its Home entry now open it. The
  README sheet moves to the last tab, after Basel_vs_CRR, so the tabs run
  from Home through the inputs and outputs to the reference sheets; the Go
  to menu and the Home links list README last too, under Reference and
  tests. The
  defined names of the template keep their sheet scopes.

- Put the K-SACCR Ribbon tab in the workbook (#214, #215). The template
  carries `src/workbook/customUI14.xml` as its `customUI/customUI14.xml`
  part, which the build's `SaveAs .xlsm` keeps, so every built workbook has
  the tab; `tools/ribbon_template.py --write` embeds it and the
  `ribbon-template` gate checks it. The new standard module `M_Ribbon`
  answers the callbacks: `RibbonAction` runs the `M_Main` macro of a
  command, `RibbonGoTo` opens a sheet by its CodeName, `RibbonGetLabel`
  reads Results C5 and the staging status cells, and `RibbonGetEnabled`
  enables every command until #216. Its pure maps `RibbonMacro` and
  `RibbonSheet` are checked against the contract. Both VBA
  configurations of `tools/vba-projects.json` list `M_Ribbon` and the
  Ribbon, so the call checker resolves every callback.

- Define the workbook's K-SACCR Ribbon tab (#213):
  `src/workbook/customUI14.xml` and its contract
  `docs/workbook/RIBBON.md`. Six groups: Calculation (a Run split button
  with Validate inputs and Clear outputs), CSV import, Evidence, Parameters,
  Status (Results and both staging statuses) and Navigate (a Go to split
  button reaching every sheet). The contract gives every control its ID,
  label, tips, keytip, icon, callback and macro or sheet, and the enabled
  states. `tools/test_ribbon_contract.py` checks that the source and the
  contract agree, that every macro is a public `M_Main` procedure and that
  every sheet has a Go to entry. The Ribbon is not yet in the template: its
  embedding and callbacks follow (#214, #215).

### Changed

- Recalculate the status cells when Restore parameters ends (#357): in
  manual calculation Results C5 kept reporting the last run as current
  after a restore, and so did the Ribbon, which left Export evidence
  enabled, although the export itself refused. `RestoreParameters` now
  recalculates them before it restores the Excel settings, as each
  operation does. `TEST_MainState` runs the restore in manual calculation
  and reads Results C5 (37 cases, 572 checks).

- Schedule the Ribbon refresh also for a workbook whose file name holds an
  apostrophe, such as `O'Brien.xlsm` (#216): `M_Ribbon.ScheduleRefresh`
  doubles the apostrophe in the workbook-qualified macro name, as Excel
  requires, so the labels and enabled states follow an operation there too.

- Extend the automated protection checks to Home (#218):
  `tools/Check-SACCR-Protection.ps1` check 2 also types into Home, and check
  14, with macros disabled, checks that the workbook opens on Home and that
  each of its links opens its sheet. The Ribbon refresh is no longer
  scheduled while Excel is hidden, as under automation, which may close the
  workbook before it runs. The `USAGE` notes of `M_Main` name the Ribbon
  commands instead of the removed sheet buttons, and `.gitignore` also
  excludes Java keystores, KeePass databases and private SSH keys.

- Show Results after a completed run (#589). Run, from the Ribbon or the
  macro, used to leave the user on the sheet where it was started; it now
  opens Results before the completion message, which still points to Checks
  when there are errors or warnings. A run that stops and Validate inputs
  still open Checks, Clear outputs keeps the active sheet, and a silent run
  activates no sheet. README and the Ribbon contract say where each
  operation leaves the user.

- Remove the calculation and export buttons from the sheets now that the
  K-SACCR Ribbon tab carries every command (#217): Run SA-CCR, Validate
  inputs and Clear outputs on Trades, Results and TestCatalogue, Export CSV
  template on NettingSets and Trades, and Export evidence on Reconciliation,
  12 buttons with their drawings and control parts. The 8 buttons of
  Import_NettingSets and Import_Trades stay, next to the rows they act on.
  The README sheet and the sheet notes, the reconciliation status texts,
  README, INSTALLATION, RELEASING, the CSV contract and the Ribbon contract
  point to the Ribbon. The macros and their silent entry points are
  unchanged.

- Name every recognised clearing-role code in the NettingSets header
  (#560): "Client clearing role (N / CM / CLIENT)" becomes "Client clearing
  role (N / CM / CLIENT / CCP; MULTI rejected)", so the header shows `CCP`,
  supported since 1.0.2, and says that `MULTI` is recognised only to reject
  the netting set. `NS_HEADERS`, the template's NettingSets and
  Import_NettingSets headers, the CSV contract's `sheet_header`, its field
  table and the import specification change together; the CSV column
  `clearing_role` and the contract version do not. The two header cells use
  an 8-point font so the longer text fits the unchanged row and column. The
  input fingerprint covers the headers, so it changes for the same inputs:
  the demonstration portfolio gives `inputs=119D94E2` (INSTALLATION). Upgrade: a run
  compares the input headers, so a workbook built from an earlier template
  stops at NettingSets F6 with the VBA of this version. Build a new
  workbook from the current template and move the inputs into it, or,
  in a copy, unprotect NettingSets and Import_NettingSets and type the new
  header in NettingSets F6 and Import_NettingSets G9.

- Accept a zero notional on every path (#561). The engine already accepted
  it, but the CSV contract rejected it (`CSV-RANGE`) and the Trades
  validation required a number above zero, so the same leg could be typed
  but not imported. A zero notional is now valid on the sheet (its
  validation and the column description say "zero or more"), in the
  engine, in the CSV contract, the reference validator and the import
  specification: the leg adds nothing to the add-on and its MtM still
  counts in V (CRR Art. 275(1); CRE52.10). A negative notional stays
  rejected, and the engine now says "notional must not be negative".
  `TEST_InputValidation` gains two cases, for a zero and a negative
  notional (179 cases, 314 checks); the CSV bounds case and the invalid
  Trades fixture now test a negative notional. The CSV contract stays
  version 1: its columns are unchanged.

- Set `release/1.2.0` as the active development branch and the target for
  Dependabot updates; `release/1.1.0` is closed and takes no new work.

### Documentation

- Add the user manual for 1.2.0, `docs/user-manual/v1.2.0/` (#218),
  started from the 1.1.0 manual, which is not changed: the K-SACCR Ribbon tab
  in place of the chapter on the buttons, the Home sheet and the map of the
  19 worksheets, Restore parameters, where each command leaves the user, the
  two input-contract corrections kept apart from the Ribbon changes,
  *Moving inputs from 1.1.0*, the test summary (ten suites, 460 cases, 1,921
  checks), the checklists, the troubleshooting table and the quick-reference
  card. The CSV contract's link to the manual now points to the 1.2.0
  manual.

- Add a Ribbon walk-through to RELEASING.md (#218): the checks of the K-SACCR
  tab that certification cannot make, from packaging and every command to the
  enabled states, a VBA reset, Restore parameters, the CSV workflow and the
  saved file, with a row in the maintainer checklist. README lists the Ribbon
  contract and the 1.2.0 manual source; INSTALLATION and src/README name the
  Ribbon where they named the removed buttons.

- Say in the README that K-SACCR is one part of a broader counterparty credit
  risk framework, near the title and in *Where K-SACCR belongs* (#555).

- Describe an unlisted multi-name credit position as not supported in the
  methodology (#580). The support matrix and the list of unsupported rules
  told the user to enter the credit quality step of the weighted factor or a
  quoted index, which gives the wrong factor or the single-name correlation;
  they now agree with the Basel_vs_CRR sheet: a basket is not relabelled or
  rounded, and a factor-table row added after a maintenance unlock gives a
  `WHAT-IF` run.

- The website's download buttons, checksum link, status line, certification
  note and release link point to release 1.1.0, now published.

## [1.1.0] - 2026-11-05

### Security

- Migrate traffic API collection to a dedicated GitHub App with step-scoped
  credentials, configuration checks and documented key rotation (#502).

### Maintenance

- Name a task branch for new behavior `feat/<issue>-<slug>`, beside
  `fix/<issue>-<slug>`, `docs/<slug>` and `chore/<slug>` (CONTRIBUTING,
  GOVERNANCE).

- State the `P1` rule in every issue form and in the pull request template:
  `P1` only for a confirmed calculation bug, wrong results for valid inputs
  (#506). The rule now applies to closed issues too: #35, #36, #37, #41,
  #194 and #204 change from `P1` to `P2`; #38, #39 and #195 keep `P1`.
- Close four false negatives in the VBA call checker (#504).
  It now matches project names case-insensitively, checks a literal macro
  target qualified by a standard module whatever its name, checks the
  arguments of recursive calls, and reports a class without a default
  instance used as an object (`VBA-CALL-005`). K-SACCR's own modules give no
  new finding. The checker stays advisory.
- Add weekly grouped Dependabot updates for Python tools in `/tools`, with a
  14-day cooldown and pull requests targeting the active release branch.
- Read a statement such as `Check .Name = x, "message"` inside a `With`
  block as a call whose first argument is a `With` member, as VBA does, not
  as an assignment to `Check.Name` (#498). `Check.Name = x`, without the
  space, stays an assignment. The VBA call checker now reports no finding
  on `release/1.1.0`, and its advisory CI step passes.

### Added

- Run the Excel certification of a commit with one command (#535).
  `tools/Certify-SACCR.ps1`, or `Certify-SACCR.cmd` double-clicked, takes the
  candidate SHA from a clean checkout and records the environment as found.
  It builds a development workbook from the template and the source, opens it
  following the Trust Center macro setting and waits for the operator to
  enable content. It then compiles it and runs `TEST_Suite.Certify`, which
  runs the harness and every suite once each, on its own, and `Test_RunAll`,
  writing each report to its own UTF-8 log with `CANDIDATE=` and the SHA as
  its first line. The Immediate window's 200-line limit no longer cuts a log.
  `tools/write_excel_evidence.py` writes `host.json` from the logs and
  validates the bundle; the exit code is the validator's. The script never
  changes the macro setting or VBA-project access, and the manual procedure
  stays as the fallback. `test_write_excel_evidence.py` covers passing,
  failed, incomplete and interrupted runs, a failed compile, an open
  workbook and a log edited after the record.
- Run the 14 manual protection checks without a person at the keyboard
  (#535). `tools/Check-SACCR-Protection.ps1`, which `Certify-SACCR.ps1` runs
  after the suites, builds a production workbook from the same checkout. It
  checks the protection as a user meets it with the macros disabled, and
  the operations through the macros' silent entry points with the macros
  enabled, saving and reopening where a check says so. It writes
  `protection-checks.txt` into the bundle, and the certification passes
  only when the 14 checks pass. `M_Main` gains `ValidateInputs_Silent` and
  `ClearOutputs_Silent`, and `tools/import_spec.py --examples DIR` writes
  the example files.

- Describe the CSV files for a user who has only the workbook (#473, part
  1): `docs/csv/K-SACCR_Import_Specification.html`, one standalone page with
  no script and no external file, generated from the contract by
  `tools/import_spec.py`. It gives the contract version, the file format, the
  header, the value types, blank fields and empty files, the limits, every
  column of both files, the rules between fields, between records and
  against Params, the findings, and an example of each file as CSV text to
  copy: synthetic records kept in the contract, with a leading-zero
  identifier, quoted text, characters HTML escapes, an economic trade, an
  option, a trade settled to market and a CCP netting set. The
  `check_csv_contract` gate fails when the page differs from the contract or
  the examples would not import together into the template, judged against
  its Params. **Export import specifications** on `Import_NettingSets` and
  `Import_Trades` (`ExportImportSpecification`) saves the page, byte for
  byte, to a file the user chooses: a file that exists is replaced only after
  a confirmation, a failed write or a read-only file leaves it as it was, and
  the page can then be opened. The workbook is not changed, so the export
  works with the protection on and whatever the inputs hold.
  `ExportImportSpecification_Silent` does the same for automation.
  `CORE_ImportSpec`, generated with `CORE_CsvSchema`, holds the page and the
  example files. `TEST_Import` runs 2 more cases: the export with its
  refusals and failures, and the example files loaded and validated
  together.
- Protect the workbook against accidental edits (#420, #421). Every sheet
  and the workbook structure are protected, without a password, in the
  template and so in every workbook built from it; the protection holds with
  macros disabled too. Only the cells of the editability matrix
  [`docs/workbook/protection.json`](docs/workbook/protection.json),
  described in [`WORKBOOK_PROTECTION.md`](docs/workbook/WORKBOOK_PROTECTION.md),
  can be changed: the input columns of `NettingSets`, `Trades`, the staging
  sheets and the bank sheets, to the bottom of the sheet, their headers
  locked; on Params only the reporting date, the reporting currency, the
  default regime and the FX table with the rows below it, while the
  reference regulatory parameters stay locked and are now filled grey
  instead of yellow, as the Params and README notes say; the bank amount
  scale and tolerances and the test inputs of `TestCatalogue` and
  `FormulaTest`. The input and bank sheets allow sorting and inserting rows,
  `Trades` and `Basel_vs_CRR` filtering with their AutoFilter, the staging
  sheets inserting rows and README opening its row groups. `Auto_Open` and every
  operation run `ProtectWorkbook`, which protects each sheet for the user
  interface only, so that the macros keep writing every sheet, and protects
  again a sheet or the structure unprotected for maintenance; loading and
  clearing a staging block keep its values unlocked and its CSV line column
  locked. Values and other formats are unchanged. The
  `check_workbook_protection` gate checks every cell, the saved protection
  and the `PROTECT_` lists of `CORE_Config` against the matrix, and that no
  locked cell has the yellow input fill. `TEST_MainState` runs 3 more cases,
  checks sample cells of the matrix in the workbook and makes sheets
  unwritable through the test seam `gKeepProtection`; `TEST_Import` checks
  the locks of a loaded block and of the committed input sheets.
  `WORKBOOK_PROTECTION.md` describes the maintenance unlock, the limits, the
  upgrade of an existing workbook and the manual checks a release candidate
  passes (#422), which the release procedure now includes.
- Commit the staged rows into the input sheets (#211): **Commit import** on
  both staging sheets (`CommitImport`), after a confirmation that gives each
  input sheet's rows now and the staged rows that replace them, Cancel being
  the default; `CommitStaging_Silent()` for automation. The staging note
  names the button. It refuses unless `StagingValidationCurrent()` is
  `True`, and replaces whole each input sheet whose staging sheet holds
  rows, down to the last row with a value or a formula, even one that
  returns empty text (#512), leaving the other as it is. It writes numbers
  and dates as numbers and dates and other values as text, so that leading
  zeros stay, as a user typing them would: a run on committed rows gives the
  same result line, input fingerprint and EADs as a run on the same rows
  typed by hand. It reads each sheet back. On any failure it puts the input
  cells back, a text that starts with `=` as text, checks them, and reports
  that apart from the error. Each committed staging sheet then reads
  `COMMITTED`, and Results reads `OUT OF DATE` until the next run.
  `TEST_Import` runs 8 more cases: refusals, a failed write and read-back
  put back, a failed put-back reported, a commit of both sheets, a commit of
  Trades only, a formula below the data, a commit run against the same rows
  typed by hand, and the Excel settings and results a commit leaves, also
  when its cleanup fails.
- Close the import test gaps found in the #212 audit. `TEST_Import` runs 4
  more cases and checks more in one: a load, a refused load and a
  validation give the calculation mode, events and screen updating back; a
  `VALID` validation no longer holds once a trade ID is typed on `Trades`
  or an FX rate changes, and holds again once it is put back; a 15-digit notional
  commits as that number exactly; netting sets staged with a `Trades` file
  of its header only validate against the committed legs and commit
  `NettingSets` alone; the import specification's examples, committed or
  typed by hand, give the same run line and the same Results, HedgingSets,
  Buckets, TradeCalc and Checks tables; and the link of a finding on Checks
  leads to its staging cell. No production code changed.
- Show `OUT OF DATE` on a staging sheet whose `VALID` validation no longer
  applies (#210). Activating a staging sheet compares what the last
  validation judged with the current staging blocks, `NettingSets`, `Trades`
  and Params: a sheet that reads `VALID` reads `OUT OF DATE` once any of them
  changed, also with events off, and `VALID` again once it matches. The
  fingerprint of every validation, whatever its result, is kept in the hidden
  name `SACCR_StagingChecked`. The status is for the user; the commit (#211)
  checks `StagingValidationCurrent()`. `TEST_Import` runs 2 more cases:
  repeated validation and the status refresh.
- Validate staged trades against Params (#209). **Validate staging** now
  recalculates the workbook first, as a run does, so that a formula input is
  judged by its current result also in manual calculation, and **Commit
  import** recalculates before it checks that the validation still holds
  (#519; `TEST_Import` runs 1 more case). It reads
  Params, the FX table and the supervisory-factor table as a run reads them,
  and judges the staged legs with the engine's own rules: a maturity, option
  expiry or STM reset not after the reporting date, a notional, MtM or FX-pair
  currency without a rate, a missing factor row, and `OT` or a factor row
  limited to a regime under another regime (`CSV-CONTEXT-*`, each on its
  cell). With only netting sets staged, a staged regime override is applied
  to the legs on Trades. When a run would stop at Params, one
  `CSV-CONTEXT-PARAMS` finding gives its error on its Params cell and no
  staging sheet is `VALID`. The rules and their messages are shared between
  the engine and the staging validation (`CORE_Engine`), and the engine's
  results are unchanged; reading Params leaves the last run's messages,
  counters and fingerprints as they were. `StagingValidationCurrent()` tells
  whether the last `VALID` validation still matches the staged blocks, the
  input sheets and Params, for the commit (#210, #211). In the staging
  fingerprints an empty text reads as a blank cell, so that clearing a cell
  an empty CSV field was loaded into is not taken for an edit. The rules are in
  `context_rules` of the contract, with `check_context` in the reference and
  `tests/csv/context.json`; `TEST_CsvReader` runs 12 more cases and
  `TEST_Import` 4 more.
- Test the workflow invariants (#493): `tools/check_workflows.py`, run by
  `test_check_workflows.py` in `tool-tests`, reads every workflow and
  `dependabot.yml` with PyYAML and fails on an unpinned action, a checkout that
  persists credentials, a missing `permissions` or `timeout-minutes`, a write
  permission outside the declared list, a change to the Repository integrity
  job or its triggers, a label reconciliation outside the default branch, a
  change to the milestone workflow, or Dependabot blocks that miss an
  ecosystem, set a milestone, lack the assignee or lack exactly `P3`. It also
  runs the milestone script against a fake API. PyYAML 6.0.3 is hash-locked in
  `tools/requirements-quality-ci.txt`, which the Repository integrity job now
  installs before `check.py`.
- Keep milestones on issues only (#493): the `Keep milestones issue-only`
  workflow removes a pull request's milestone when it is opened, reopened,
  edited or given one, and clears any left on open or closed pull requests
  daily. It runs trusted inline code with no checkout and `pull-requests:
  write` in its job only. Its license, first MIT, is the repository's MPL-2.0
  since 2026-12-30.
- Audit the open issues on every issue event (#485): the read-only
  `Issue triage` workflow runs `tools/check_issues.py`, which requires the
  assignee, exactly one priority (`P1` only with `bug`), a milestone,
  catalogue labels and a dependency section, and `blocked` only while a
  named prerequisite is open or an external condition holds; traffic alerts
  need no milestone or dependency section. The `issue-config` gate checks
  the forms, and the bug and documentation forms gain the dependencies field
  the feature form already had.
- Build a development workbook in one step: `tools/Sync-SACCR-VBA.cmd`
  started without a workbook saves the template as
  `test-results\K-SACCR_Development.xlsm` and synchronizes it with the sheet
  code, through the synchronizer's new `-FromTemplate`, so a workbook can no
  longer keep the sheets of an older template or empty sheet modules. A
  dropped workbook is synchronized as before.
- Define version 1 of the Trades and NettingSets CSV input contract (#206):
  `docs/csv/contract.json` and `docs/csv/CSV_CONTRACT.md` specify the columns,
  types, allowed values, blank rules, encoding, `;` as the field separator,
  quoting, header and version policy, limits and finding codes, with blank templates generated from the
  contract. `tools/csv_contract.py` is the reference implementation, tested
  on synthetic valid and invalid fixtures in `tests/csv/`, and the new
  `check_csv_contract` gate keeps the contract consistent with the engine's
  headers, the template's validation lists, the templates and the fixtures.
  No workbook import yet: that is #207 to #211.
- Add an **Export CSV template** button to `Trades` and `NettingSets` (#206).
  It writes the blank template of the CSV input contract, the header line and
  a line feed, to a file the user chooses; the file is the committed template
  in `docs/csv/templates/` byte for byte. `ExportCsvTemplate_Silent` does the
  same without a dialog for automation and tests. The evidence export and the
  template export share one writer, which writes the new file whole before it
  replaces an older one. `check_csv_contract` also compares the header lines
  in `CORE_Config` with the contract. `TEST_Reconcile` gains the case
  `export.csv-templates`: 21 cases, 180 checks.
- Add the workbook's CSV reader (#207): `CORE_CsvReader` reads a Trades or
  NettingSets file under the CSV input contract and reports every finding
  with its code, line, record and column, or returns the records of an
  accepted file as their raw text. It decodes UTF-8 itself and checks numbers
  and dates as text, so the outcome does not depend on the Windows locale,
  and it writes nothing; staging the records is #208. The contract gains a
  file size limit of 128 MiB, checked from the size before reading
  (`CSV-TOO-LARGE`), and states that keys compare in upper case one character
  at a time, as the engine compares IDs. `tools/generate_csv_vba.py` writes
  the contract into `CORE_CsvSchema` and the fixtures and the new inline
  cases of `tests/csv/cases.json` into the generated suite `TEST_CsvReader`,
  which expects exactly the findings of the reference implementation.
- Check a CSV file from the workbook (#207): the macros `CheckTradesCsv` and
  `CheckNettingSetsCsv`, run from the Macros dialog, read a chosen file with
  the CSV reader and show whether it follows the contract, with its record
  count or its first findings, as many as the message box shows whole;
  `ReadCsv_Silent` does the same for automation. Nothing is written to the
  workbook. A file whose header is one field holding a comma or a tab, such
  as Excel's comma-separated save, gets one `CSV-DELIMITER` finding instead
  of a finding per column. `TEST_Benchmark` gains
  `RunCsvBenchmark`, which times the reader on synthetic files of up to the
  record limit. The reader now trims the zeros of a number and of its
  exponent in one pass, and raises `ERR_CSV_READ` also when the path itself
  is malformed (#446).
- Add the staging sheets `Import_NettingSets` and `Import_Trades` after
  Trades (#208), where a CSV file will be loaded for checking and correction
  before it replaces NettingSets or Trades. Each has the source file, load
  time, record count and status at the top, then a header row with a
  `CSV line` column and the contract's columns in contract order (75 pt high
  on Import_NettingSets, so that its longest headers show whole), their CSV
  names above, and data columns formatted as text so that every value stays
  as written. `check_csv_contract` checks their headers and anchors against
  the contract. Rebuild the workbook from the template: a workbook built from
  an older template has no staging sheets, and a sheet-module synchronization
  stops on the missing modules.
- Load a CSV file onto a staging sheet (#208): the **Import CSV** button on
  Import_Trades and Import_NettingSets (`ImportTradesCsv`,
  `ImportNettingSetsCsv`; `ImportCsv_Silent` for automation) reads a chosen
  file and writes its records as text, each with its CSV line, so that
  leading zeros, dates and formula-like text stay as written. A structural
  finding (encoding, syntax, delimiter, header, field count, size or record
  limit) loads nothing; findings about values are listed and the records
  stay on the sheet to be corrected. The sheet shows the file, the load time,
  the record count and LOADED, then EDITED after a change; a new load asks
  before it replaces changes, found by fingerprint even with events off,
  and a formula counts as a change even when its value is the text it
  replaced (#468),
  and a load that fails while writing puts the sheet back, formulas
  included. A value longer than a cell holds (32,767 characters) loads
  nothing. Trades, NettingSets, Results and the run fingerprints are not
  changed. The reader gains a staging mode that keeps the records of a file
  with value findings only, checked against the reference implementation for
  every fixture and case. A blank record is never kept, whether written as
  an empty line or as delimiters only (#467). `Test_RunAll` runs ten suites,
  the new `TEST_Import` among them.
- Check the legs of a Trades portfolio against each other and against the
  netting sets they refer to (#209, part 1). The contract gains
  `portfolio_rules`, the engine's own rules between records: a leg's netting
  set must exist, and an economic trade must have exactly one MtM leg, a MtM
  of 0 on its other legs, one netting set, one settlement type and reset
  date, and only options when two legs share an asset class. Each has its
  finding code (`CSV-NETTING-SET-UNKNOWN`, `CSV-ECON-*`). `CheckPortfolio` in
  the VBA reader and `check_portfolio` in the reference judge them alike, and
  `tests/csv/portfolio.json` pins their findings, checked by
  `check_csv_contract` and `TEST_CsvReader`.
- Validate the staging sheets (#209, part 2): the **Validate staging** button
  on Import_Trades and Import_NettingSets (`ValidateStaging`;
  `ValidateStaging_Silent` for automation) checks the staged rows against the
  contract, as a file's records are checked (`CheckStagedRecords`), and the
  staged legs against each other and against the netting sets they refer to:
  the staged ones, or those on NettingSets when none are staged. With only
  netting sets staged, the legs on Trades are checked against them. Checks
  gains an **Origin** column: `RUN` for the lines of Run SA-CCR and Validate
  inputs, `IMPORT` for those of a staging validation, which replace them: a
  summary, then one `ERROR` line per finding with its sheet, row, code, CSV
  line and a link to its cell. The staged cells with a finding are marked in
  red and the marks of the last validation are removed; the staging sheet's
  status reads `VALID` or `INVALID`. A formula in a staging block, or nothing
  staged, refuses the validation. Trades, NettingSets, Results and the run
  fingerprints are not changed, but until the next run `ResultsStatus()` reads
  `EDITED` instead of `CURRENT` and the evidence export refuses, saying that
  Checks shows a staging validation. `tests/csv/staged.json` pins the findings
  about staged rows, checked by `check_csv_contract` and `TEST_CsvReader` (111
  cases, 304 checks); `TEST_Import` covers the validation and Excel error
  values in staged cells (#476): 17 cases, 89 checks. The evidence report's
  `CHECKS` section gains the Origin column. Rebuild the workbook from the
  template: an older template has no Origin column or Validate staging button.

### Changed

- Lay out the messages of Validate staging, Commit import, Import CSV and the
  exports in short lines and blocks instead of one long sentence that the
  message box wraps (#211): counts per staging sheet, what was found, what
  follows, and a file path on a line of its own. The first Checks line of a
  staging validation keeps its single-line form.
- Reconcile the live issue labels from the default branch only (#493): a
  manual run of the label synchronization on another branch no longer applies
  that branch's manifest, and the governance drops the sync from a reviewed
  release ref; label changes take effect on integration into `main`.
- Keep the workflow token out of `.git/config` in the daily traffic export
  (#493): the checkout no longer persists credentials, and the token reaches
  git only in the push to `traffic-history`, as a masked authorization header
  on that one command.
- Reserve `P1` for a confirmed calculation bug, wrong results for valid
  inputs, used only with `bug` (#485); other defects are `P2`. The
  descriptions of `documentation`, `help wanted`, `question` and `wontfix`
  are now in the first person, and `P3` also names setup work. The bug form
  and the governance labels table follow.
- Give both jobs of the label synchronization workflow a five-minute
  timeout, as the drift workflow has, and assign Dependabot's update pull
  requests to `danielep71` (#485).
- Move the issue-label manifest to schema version 2: `.github/labels.json`
  holds only `schema_version`, `prune` and `labels`, `.github/label-policy.json`
  is gone, and the two label scripts and workflows no longer take `--policy`.
  The 20 labels, their colours and descriptions are unchanged.
- Require pull requests into `release/**` to be up to date with their target
  branch before merging, with **Repository integrity** passing on the updated
  candidate. An Excel verification of a VBA or template change survives such
  an update only when the incoming changes leave the VBA and the template
  untouched, as the pull-request checklist now says; release certification
  still runs on the exact candidate commit.
- Set `release/1.1.0` as the active development branch and the target for Dependabot updates; preserve released history through immutable tags and published artifacts.
- Correct texts a workbook user sees. A rejected CSV file's message points
  to **Export import specifications** on `Import_NettingSets` or
  `Import_Trades` for the codes and rules, not to a repository file; the
  Checks message of a reporting-currency rate other than 1, the
  `ERR_FORMULA_DOMAIN` description and the evidence report's LIMITATIONS no
  longer cite issue numbers. In the template, `Params` states that
  DaysPerYear and IRBucketOffset are conventions that do not make a run
  WHAT-IF; the staging sheets say that Commit import replaces each input
  sheet whose staging sheet holds rows; the README says which buttons and
  macros protect an unprotected sheet again, lists `CORE_CsvReader`,
  `CORE_CsvSchema` and `CORE_ImportSpec`, and gives the CSV import steps.
  The import specification states that a number has no leading zero.
- Retry the recalculation before a run, a staging validation and a commit
  up to three times when Excel does not report it finished. A
  certification run saw Excel report a completed `Calculate` as unfinished
  and refuse two runs as if the user had interrupted them; only a
  recalculation that never finishes now refuses the operation.

### Documentation

- Add a manual protection check that a staging validation stays current
  across save and reopen, and that an edit made before saving refuses
  Commit import after reopening (#208).
- The user manual for 1.1.0 is prepared in `docs/user-manual/v1.1.0/`,
  from the 1.0.2 manual, which is not changed. It adds a chapter on the CSV
  import from end to end: the blank templates, the import specification page
  and its examples, the file format, limits and finding codes, the staging
  sheets and their statuses, correcting staged values, Validate staging and
  its findings on Checks, Commit import and the run after it. A chapter on
  the workbook protection gives what each sheet lets a user change, what is
  refused and the maintenance unlock and relock, after which a run on changed
  reference parameters is `WHAT-IF`. It also updates the map of the 18
  worksheets, the buttons, the Origin column of Checks, the user journey,
  moving inputs from 1.0.2, the evidence export refusals, the silent CSV
  entry points, the known limitations, the checklists, the troubleshooting
  table, the test summary (ten suites, 453 cases, 1,855 checks), the glossary
  and the quick-reference card. The CSV contract's link to the manual now
  points to the 1.1.0 manual.
- State how the staging and input sheets hold a CSV file up to the import
  limits (#206, #207): rows are written as many as the file has, the value
  columns are unlocked to the last row, and the validation lists bound only
  typing. Loading, validating and committing at the limits is not yet timed.
- Walk a user through a CSV import in the README (#212): prepare the files
  from the import specification or the templates, import, correct, validate,
  commit and run, and what makes a validation no longer current. The known
  limitations and the CSV contract state that a commit replaces whole sheets,
  with no incremental merge, and calculates nothing. The published-workbook
  check of `RELEASING.md` now unprotects Results deliberately on its copy
  before changing an EAD cell, since a protected cell cannot be typed into,
  and imports, validates, commits and runs the two example files of the
  import specification.
- Correct counts that had gone stale: `RELEASING.md` asks for the harness
  and the nine policy suites throughout (it also said seven and eight), and
  its tag message takes the suite count from the run; `tools/README.md`
  counts ten production modules since `CORE_ImportSpec`. The workflows, the
  Dependabot configuration, `pyproject.toml`, the governance, the Excel
  evidence validator and its record, the VBA house style, the repository
  structure, the tooling README and the VBA call checker with its tests no
  longer name the projects they were taken from.
- Describe the current branch rulesets in the governance (#485): no ruleset
  has a bypass, release branches accept squash and merge commits, and
  `traffic-history` has its own ruleset. After an integration into `main`,
  the release branch is brought up to date through a pull request merged
  with a merge commit, since a direct push is refused.
- Record the repository's code security settings in the governance table:
  CodeQL default setup for the workflows and the Python tools, secret scanning
  with push protection, and Dependabot security updates, whose pull requests
  target `main` and are applied on the release branch instead.
- Show the release plan in the README roadmap as a timeline, drawn by GitHub
  from Mermaid text and dated: released versions on their release dates and
  planned ones up to their milestones' due dates; the milestones stay the
  source of the planned dates, which are planning targets. The v1.1.0 scope
  also lists #468 and #473.
- Follow the repository's rename to `danielep71/K-SACCR`: the links in the
  README, INSTALLATION, governance, methodology, issue templates and
  website, the website address <https://danielep71.github.io/K-SACCR/>
  (GitHub Pages does not redirect the old one), the clone commands and the
  repository named in the Excel evidence policy. Released user manuals and
  release entries keep the old name; GitHub redirects their links.
- Show the counterparty credit risk framework K-SACCR belongs to (#462):
  a diagram under "What this project is", from the two exposure engines
  to the ordinary and CCP capital branches and their aggregation, with CVA
  as a separate market-risk memo item. `docs/assets/CCR_framework.svg` is
  described in `docs/assets/README.md`.
- Bring the README roadmap in line with the milestones: v1.7.0 is the
  standalone Python engine (#450–#459); securities financing transactions,
  risk-weighted assets, capital, default-fund contributions to CCPs and CVA
  risk are outside K-SACCR, so the v1.8.0 to v1.10.0 rows are gone. The limitations, the
  methodology scope, the clearing coverage, the website and the diagram of
  where SA-CCR is used say the same.
- Describe CRR Article 305(4) as unsupported in the source register (#445):
  K-SACCR does not model its conditions for multi-level client structures,
  and rejects a declared `MULTI` structure for that reason, as decision 6 of
  the clearing coverage says. The rejection is an implementation boundary,
  not a treatment the article prescribes.
- State default-fund contributions, the own funds requirements for exposures
  to CCPs, the cap of Art. 303(2) and CRE54.40, and risk-weighted assets as
  outside K-SACCR, with no tracker in this repository (#483). Decision
  15 of the clearing coverage records it; the clearing coverage, the support
  matrix, the README and the two framework diagrams name no other project,
  and the diagrams' PNG renderings are updated.
- Correct the READMEs against the repository: the v1.1.0 work already on the
  release branch; the README sheet's link to the reference card, which points
  to C116 since the staging sheets moved its rows; the ten production and
  thirteen test modules of the synchronizer's configurations; the CSV tool
  tests in `tool-tests`; the action pins;
  and the margin-agreement structures, declared and rejected since #39.
- Count the release website as updated only once its change is integrated
  into `main` and the Pages deployment shows the new release, and add the
  README roadmap section of the current milestone to the places updated when
  a new release branch is created (#434).
- Correct the references of illustrative expected values: the MPOR outputs of
  the CCP cases cite `CRR-CCP` and `CRE54`, the CCP articles' own sources; the
  Basel commodity add-on cites CRE52.69, CRE52.70 and CRE52.72 instead of the
  basis and volatility multiplier of CRE52.73; T21 cites `CRR-RTS` with rule
  `CRR-RTS.5`, as T20 does; T19 gets a CRR locator; the unmargined swap cites
  CRE52.10; and the notes of T15, T19 and T21 no longer call their Python
  implementation independent. The CCP derivation script now prints the
  non-qualifying case its expected file cites. No expected value changes.
- Correct inconsistencies found in a repository audit: the expected files
  without a catalogue ID and their origins in `tests/README.md`, the boundary
  fixtures and the clearing fixtures among the regime differences, the CCP
  articles K-SACCR applies, the 10-day CCP MPOR floor in the parameter table,
  the CCP label of the CRR diagram, the core's host independence as a goal
  with known deviations, the number of CSV files `TEST_Reconcile` writes, the
  harness and nine policy suites of the release certification, the website
  update after publication, every place that names the active branch, the CI
  steps beyond `check.py`, the `check_test_cases` rules, the roadmap rows of
  v1.2.0 and v1.3.0, and a broken link in the VBA house style.
- Correct documentation found inconsistent in the 1.1.0 audit: `check.py`
  needs Node.js 20 or later for the label catalogue; after a commit
  `ResultsStatus()` returns `STALE` while Results C5 reads `OUT OF DATE`;
  `DaysPerYear` and `IRBucketOffset` do not make a run `WHAT-IF`; a `number`
  has no leading zero; the gate table lists `generated-csv-modules`, the
  protection gate's tests and the module role prefixes; the security notes
  cover Import CSV, Commit import, Export import specifications and the
  files of `TEST_Import` and the CSV benchmark; `tests/README.md` lists
  `TEST_Import` and `context.json`; the repository structure lists
  `ExportImportSpecification`, every core module `M_Main` calls and
  `tests/derivations/`; the README roadmap draws released versions on their
  release dates; and the manual's evidence-gate caption and quick-reference
  card match the workbook.
- Describe measurements, screenshots, sources and test derivations without
  referring to the author in the third person: the derivation notes of the
  illustrative cases say "derived within the project"; the `derived_by` field
  of each expected value still records the account that derived it. Process
  rules that name the maintainer's role are unchanged.
- Record the authorized retirement of historical branches `release/1.0.1`
  and `release/1.0.2`, preserving all commits in `main`, published tags and
  release artifacts, and retaining `traffic-history` for automation.
- Correct the branch governance: retain and safely fast-forward the active
  release branch after integration into `main`, describe the separate deletion
  ruleset with no branch exclusions or bypass actors, and record
  `release/1.0.0` as deleted with its tag preserved.
- Align the v1.1.0 roadmap with the approved CSV/staging and workbook-protection
  scope, the released v1.0.2 baseline and combined closeout under #212;
  distinguish planned work from released functionality.
- The website's download buttons, checksum link, status line and release
  links point to release 1.0.2, now published.

## [1.0.2] - 2026-10-23

### Added

- `TEST_Aggregation` adds a mixed clearing population (#361): one CRR
  portfolio with an ordinary, a clearing-member, a client and a CCP
  netting set, margined with daily remargining and holding the same swap,
  and a CCP netting set without its QCCP status. It checks that each
  `VALID` set takes its own role's MPOR floor (10, 5, 5 and 10 business
  days), so no role is calculated as another; that `TOTAL CRR` is the sum
  of the four `VALID` sets' EADs and reads
  `4 of 5 netting set(s) VALID; 1 withheld`; that the invalid set is
  `INVALID: 1 input error(s)`; and that the CCP line on Checks names one of
  two CCP sets `VALID` with its EAD. Totals: `TEST_Aggregation` 12 cases and
  15 checks; all suites 288 cases and 1,283 checks.
- NettingSets: trade exposures to a central counterparty (#112, part (a)).
  Client clearing role `CCP` is the bank's trade exposure, as clearing
  member, to a CCP, for its own trades and for client trades it must
  reimburse on the CCP's default; client trades it need not reimburse are
  not entered. Two columns after Margin agreements are required for `CCP`
  and must be blank for every other role: *QCCP (Y/N)* in R (under `CRR` a
  CCP authorised or recognised under EMIR, Art. 4(1)(88); under `BCBS` a
  QCCP of CRE50.3) and *CCP retains VM, collateral not protected (Y/N)* in
  S, which needs Margined = Y. A missing, invalid or misplaced value makes
  the netting set `INVALID`, with an error on Checks. A margined `CCP` set
  has an MPOR floor of 10 business days in both regimes [CRE54.8(2); CRR
  Art. 304(3)(b)], plus N - 1, doubled with disputes and raised by an
  override that is not below it; the large or illiquid flag still sets 20
  days, a conservative limitation, although the 5,000-trade floor does not
  apply to trade exposures. With retained VM each trade takes the larger of
  the netting set's MPOR and the lower of one year and its remaining
  maturity, at least 10 business days, in its own margined maturity factor
  [CRE54.8(3); CRR Art. 304(3)(d)]. The exposure value stays in the regime's
  EAD total. Checks gives each `CCP` set an INFO line with its role, floor,
  rule and risk-weight rule, stated and not applied (2% for a QCCP; for a
  non-qualifying CCP the standardised weight, to be determined outside
  K-SACCR), and each regime with `CCP` sets an INFO line with their number,
  how many are `VALID`, and their EAD. A blank or invalid QCCP value leaves
  the status unknown: the INFO line says so and names no risk-weight rule.
  Before this change, from the start of
  this release, role `CCP` rejected the netting set as not supported; that
  interim status `INVALID: facing a CCP, not supported` no longer exists.
  Default-fund contributions, their own funds requirements and the cap of
  Art. 303(2) / CRE54.40 are not calculated (#400). A CCP entered as the
  counterparty of a role-`N` netting set is still calculated as bilateral.
  The template has the columns, their dropdowns and input messages, and
  guidance; the status formulas of Results, Reconciliation and
  TradeReconciliation C5 watch `NettingSets!$C:$S`. Upgrade: a workbook
  built from an earlier template stops at the NettingSets header check until
  it is rebuilt from the new template, or the two columns are added after
  Margin agreements with the new headers, `NettingSets!$C:$Q` is changed to
  `NettingSets!$C:$S` in those three formulas, and `CCP` and `MULTI` are
  added to the validation list of column F; with R and S blank every other
  netting set keeps its result. Tests: the illustrative fixtures
  `illustrative-ccp-trade-exposure` (CRR and BCBS, MPOR 10, the same EAD),
  `illustrative-ccp-retained-vm` (CRR and BCBS, trade maturity factors 0.3,
  1.0592 and 1.5) and `illustrative-ccp-non-qualifying`, with values from
  `tests/derivations/ccp_trade_exposure.py`; 16 `TEST_InputValidation`
  cases replace the two of the interim rejection. The fixture format gains
  `qccp`, `ccp_retains_variation_margin` and the `ccp` role, and the
  expected format the trade quantity `maturity_factor_margined` (margined
  netting sets only). The source register adds `CRE50`, with a registered
  copy. Totals: `TEST_Cases` 33 cases and 186 checks,
  `TEST_InputValidation` 177 cases and 308 checks.
- Tests for client clearing (#359): two illustrative numerical cases, a
  listed equity index future and call option in a margined netting set where
  the bank is the clearing member (`illustrative-clearing-member-listed`,
  daily remargining, MPOR 5 in both regimes) or the client
  (`illustrative-clearing-client-listed`, weekly remargining, MPOR 9 under
  CRR and 14 under BCBS), each under CRR and BCBS, with MPOR, RC, the
  option's delta, the equity add-on, multiplier, EAD, cap flag and status;
  their values come from `tests/derivations/clearing_listed.py`, a separate
  Python implementation, and stay illustrative until reviewed by someone
  other than the code's author. `TEST_InputValidation` adds the clearing
  member's large-or-illiquid floor (20 days in both regimes, the
  conservative limitation), the client's floor doubled by disputes (10 under
  CRR, 20 under BCBS) and an MPOR override below and above the clearing
  member's floor. `tools/check_test_cases.py` accepts `CRE54.<paragraph>`
  rule IDs. It was decided that there will be no independent reviewer,
  so these values stay illustrative and #359's criterion on independently
  reviewed values is recorded as not met (decision 8 of the clearing
  coverage). Totals: `TEST_Cases` 24 cases and 71 checks,
  `TEST_InputValidation` 143 cases and 235 checks.
- NettingSets: Client clearing role `MULTI` declares a multi-level client
  structure (a client clearing for its own clients), whose conditions apply
  at every level (CRE54.14(3); CRR Art. 305(4)) and are not modelled: the
  netting set is `INVALID: multi-level client structure, not supported`,
  with an error on Checks, instead of taking an ordinary role's floor. The
  template's dropdown, input message and guidance list it; as for `CCP`, an
  existing workbook needs the new template, or `MULTI` added to the
  validation list of NettingSets column F, to enter it (#359).
- Checks: every `CM` and `CLIENT` netting set gets an INFO line naming its
  role, the MPOR floor and the rule applied, the BCBS client's 10 days marked
  as the conservative interpretation, and the 20 days of the large or
  illiquid flag when it raises the floor; an unmargined one says that no
  floor applies. The role and method are thus in the run's evidence without a
  new Results column (#359).
- Basel_vs_CRR (#389): eight rows completed or qualified after a
  review: Basel's lambda is one value per currency for IR options, and the
  engine accepts an entered lambda for other options only as a technical
  shift; listed credit indices and other multi-name positions under CRR
  Art. 280c(5)(b), with the engine's limits; the BCBS client's 10 days as an
  adopted conservative interpretation, the dispute difference, the clearing
  perimeter and the specific client-clearing tests; the CRR conditions on
  basis hedging sets; the conditions of the optional reductions for sold
  options and sold protection, whose omission gives an EAD not lower than
  with them, not necessarily higher; the CRE52.74 FAQ on one RC and add-ons
  by MPOR; and the cap columns on Results. Three rows are added, as grouped
  on the wiki page: equity and commodity adjusted notional, variable notional
  or quantity, and multiple exchanges and leverage. The Source check header says it records a text
  check, not numerical validation; column J is wider and the edited rows
  taller. The methodology's wording on the omitted reductions is aligned.
- TestCatalogue T07 (CRE99 Example 3 on the demo) says why the demo is
  1.38 below the published 5,406: its 9-month leg is 274 days, 0.7507 years,
  because no date gives 0.75 years at 365 days; tolerance 2 covers this
  input difference, not engine rounding, and the case `cre99-example-3`
  reproduces the example exactly with `DaysPerYear` 360. The 274-day input
  is kept.
- Results: a conditional format highlights in light red every netting-set
  row whose status is `INVALID` or `INCOMPLETE`, so withheld EADs stand out;
  `VALID`, `NO TRADES` and the `TOTAL` rows are not highlighted. It is part of
  the template: a workbook that only receives the synchronized VBA keeps its
  Results sheet without it.
- Trades: settled-to-market trades (#360). Two columns before Comment,
  *Settlement type (N/STM)* in AB and *Next reset date* in AC; Comment moves
  from AB to AD. `STM` declares that the contract settles its outstanding
  exposure and resets its value to zero on set dates (daily variation margin
  alone is not `STM`; the qualification is the user's). Its remaining
  maturity M is then the time to the next reset date, floored at 10 business
  days in the maturity factor [CRE52.37(5), CRE52.48; CRR Art. 279c(1)(a),
  (2)], while S, E and the option expiry T keep their meaning, so a settled
  option can expire after its reset date. The reset date must be after the
  reporting date (the MtM is the value after that day's settlement) and not
  after the maturity as entered; a reset on the maturity date is accepted.
  Blank or `N` with a reset date, `STM` without one, another code, a reset
  that is not a date, and legs of one economic trade that differ in
  settlement type (blank and `N` alike) or reset date are rejected, the
  trade `EXCLUDED` and its netting set `INCOMPLETE`. An `STM` trade in a
  margined netting set makes it `INVALID: STM requires unmargined treatment;
  mixed margined/unmargined netting sets are not supported`, a limitation of
  the engine (an all-`STM` set is misclassified; a mixed set needs the
  CRE52.74 treatment, not implemented). With both columns blank every trade
  keeps its result. The template has the columns, their dropdown and date
  validation, and a sentence on README D19; the status formulas of Results,
  Reconciliation and TradeReconciliation C5 watch `Trades!$C:$AC`.
  Upgrade: a workbook built from an earlier template stops at the Trades
  header check until it is rebuilt from the new template, or two columns
  are inserted before Comment with the new headers and `Trades!$C:$AA` is
  changed to `Trades!$C:$AC` in those three formulas. Tests: the
  illustrative fixtures `illustrative-settled-to-market-daily` (equity index
  future and call reset the next business day: MF 0.2) and
  `illustrative-settled-to-market-periodic` (a five-year swap, an equity call
  and a Brent forward reset in 30 days, the swap keeping its bucket by E, the
  forward's reset on its maturity), each under CRR and BCBS, with values from
  `tests/derivations/settled_to_market.py`; 20 `TEST_InputValidation` cases
  for the rules. The fixture format gains `settlement_type` and
  `next_reset_date`, and the expected format the trade quantities
  `remaining_maturity` and `maturity_factor` (unmargined netting sets only).
  The R cross-check translates a settled-to-market trade with M as the time
  to its reset, and skips the cases it cannot represent. Totals: `TEST_Cases`
  28 cases and 131 checks, `TEST_InputValidation` 163 cases and 267 checks.

### Fixed

- `tools/Sync-SACCR-VBA.ps1` drops exported member attributes, such as
  `Attribute Worksheet_Change.VB_Description = "..."`, from the code it
  writes into a document module (#394). They are not valid as code, so a
  synchronized worksheet or workbook module with one would not compile. The
  lines around them, and comments and strings that name `Attribute`, are
  kept, with or without a module header, CRLF or LF, and for member names
  with code-page letters such as `Évaluer`. The header scan now matches
  only `Attribute VB_<name> =`, so a member whose name starts with `VB_` can
  no longer be taken for the header and cut the code above it. No module in
  the repository has a member attribute today. Synchronization only: no
  SA-CCR calculation changes.
- `tools/check_test_cases.py` validates the fields of a numerical fixture
  that depend on each other with the engine's rules (#401). Each field was
  checked alone, so a fixture the engine would reject could pass the gate
  while its expected figures described a calculation that never happens: an
  ordinary trade with a next reset date, a settled-to-market trade without
  one, or with one on or before the valuation date or after M (the maturity
  date, else the end date, else the option expiry); a settled-to-market trade
  in a margined netting set; and, for the CCP inputs of #112, `qccp` or
  `ccp_retains_variation_margin` missing for role `ccp` or given for another
  role, or retained VM on an unmargined netting set. Such an input is now
  accepted only where every expected file of the fixture declares the
  engine's outcome, `trade_status` `EXCLUDED` or a `netting_set_status`
  starting with `INVALID`; a reset on M stays valid. `TEST_CASES.md` states
  the rule. Tooling only: no fixture, expected value or calculation changes.

### Documentation

- Independent review is no longer required anywhere: the project has one
  maintainer and no reviewer (decision 8 of the clearing coverage). An
  `independent` value is now one computed by an external implementation the
  maintainer did not write, registered as a source (for example the R
  package SACCR of #352); it names that implementation in `derived_by`, and
  `reviewed_by` may be null. `tools/check_test_cases.py` no longer requires
  `reviewed_by` for it, and now requires its `source` to be an external
  implementation, registered with an ID starting `IMPL-`; a `published`
  value cannot cite one. Decision 8, the methodology, the tests README,
  the `derivation` texts of the expected files and the reference-class
  comment in `TEST_CaseRunner` say the same (#411). `TEST_CASES.md` says
  that acceptance criteria ask for `published` values where a registered
  source prints them and otherwise for `illustrative` values from a
  derivation separate from the code under test, never for independent
  review; CONTRIBUTING and the bug and feature issue templates say the
  same.
- The user manual for 1.0.2 is prepared in `docs/user-manual/v1.0.2/`,
  from the 1.0.1 manual: trade exposures to a CCP and the NettingSets
  columns `QCCP (Y/N)` and `CCP retains VM, collateral not protected (Y/N)`;
  settled-to-market trades and the Trades columns `Settlement type (N/STM)`
  and `Next reset date`, with Comment moving two columns right; the role
  `MULTI`; the INFO lines on Checks for client clearing and CCPs and the CCP
  subtotal per regime; the highlighted Results rows; moving inputs from
  1.0.1; the known limitations; the test counts; and CRE50 and CRR Articles
  300–311 among the sources. The worksheet-function table of section 10.2,
  whose signatures overflowed into the next column in the 1.0.0 and 1.0.1
  PDFs, is a list with the full signatures, `SACCR_MaturityFactor`'s
  included, and a note that arguments in square brackets are optional
  (#379); the built PDF has no line wider than the page. The 1.0.0 and
  1.0.1 manuals are not changed.
- `docs/methodology/CLEARING_COVERAGE.md` specifies the input contract for
  CCP trade exposures (#112), which the NettingSets entry under Added
  implements. Role `CCP` becomes the
  clearing member's trade exposure to a CCP, calculated with SA-CCR, with two
  NettingSets columns after Margin agreements: *QCCP (Y/N)* in R and *CCP
  retains VM, collateral not protected (Y/N)* in S, required for `CCP` and
  blank otherwise. A margined `CCP` set has an MPOR floor of 10 business days
  in both regimes; with retained VM each trade takes the larger of that MPOR
  and the lower of one year and its remaining maturity, floored at 10
  business days. The combined large-or-illiquid flag stays, as a
  conservative limitation; client trades the member need not reimburse are
  not entered. QCCP status follows the netting set's regime (EMIR under
  CRR, CRE50 under BCBS). Checks names each `CCP` set's role, MPOR rule and
  risk-weight rule (2% for a QCCP, stated and not applied; for a
  non-qualifying CCP, a standardised weight to be determined outside
  K-SACCR), and each regime's CCP EAD subtotal. Default-fund contributions, own funds requirements and the
  Art. 303(2) cap are left for a later issue. Decisions 9 to 14 record the
  choices.
- `docs/methodology/CLEARING_COVERAGE.md` records the input contract for
  settled-to-market trades (#360), which the Trades entry under Added
  implements: the columns, the seven rules and their rationale, the upgrade
  and the tests. The methodology's scope, status and traceability tables,
  `TEST_CASES.md` and the README's capability table describe it.
- The README's Regimes section says why the toolkit has two regimes: `CRR`
  is the default and binding for EU institutions; `BCBS` does not replace it
  but shows the effect of the EU deviations, traces results to the Basel
  standard and supports Basel monitoring and non-EU group entities, with a
  link to the wiki's "Why two regimes".
- The source descriptions are more exact. The consolidated CRR text has no
  legal effect; the methodology implements Articles 274–280f, and Articles
  273a, 281 and 282 are context only. The client's 10-day MPOR floor under
  `BCBS` cites the conditions of CRE54.15, the 4% risk weight of
  CRE54.16, the bilateral treatment of CRE54.17 and the OTC scope of
  CRE54.8(2). BCBS 279 (March 2014, revised April 2014) is now copied in
  `docs/methodology/sources/` with its hash, as the BIS terms allow
  non-commercial redistribution; the sources README says the copies stay
  under their publishers' terms, not the repository's licence. Only `published` and `independent` values qualify as
  numerical-validation references; CRR provisions were checked against the
  registered sources, and CRR-specific numerical validation remains
  incomplete.
- The `RunSACCR_Silent` result line in `INSTALLATION.md` gives the input
  fingerprint the demonstration portfolio has today, `3B2754CA`, as seen in a
  workbook built from the template with the CCP columns of NettingSets
  (#112), whose headers are part of the fingerprint. The 1.0.1 release
  workbook gives `7B68D18F`; `74A6C31F` and `409B031E` (the template with
  the settled-to-market columns, #360) were recorded before later changes to
  the template's inputs. The 1.0.0 and 1.0.1 user manuals are released and
  keep the older value in an example they label illustrative.
- The README shows the total downloads of the release assets as a badge
  linked to the latest release.
- The website's download button starts the download of the 1.0.1 workbook
  instead of opening the release page, a second button downloads the user
  manual (PDF), and the SHA-256 note links `SHA256SUMS.txt`. A short script
  starts these downloads in a hidden frame, so the page no longer visibly
  passes through GitHub; without JavaScript the links work as before.
- `docs/methodology/CLEARING_COVERAGE.md` records what K-SACCR does for
  client clearing, CCPs and listed derivatives (#358): the arrangements and
  their MPOR floors under both regimes, QCCP and non-QCCP treatment,
  products, collateral and segregation, settlement and reset, the mapping of
  each supported rule to its input, code and test, the cases still to be
  rejected, and the decisions: a `BCBS` client keeps 10 days as a
  conservative interpretation of CRE54.2; CCP-facing netting sets get their
  own role, QCCP, retained-VM and protection inputs, with CCP trade EAD in the
  EAD totals and risk weights and capital outside them; the single *large or
  illiquid* flag stays as a conservative limitation; settled-to-market trades
  get a settlement type and a next reset date; and a declared CCP-facing
  netting set is rejected until CCP support exists, an interim rejection the
  CCP trade exposures under Added replace. A netting set facing a CCP but entered with role N
  is still calculated as bilateral, as the support matrix says. The source
  register adds `CRR-CCP`, Articles 4(1)(88)–(91) and 300–311 of the
  consolidated CRR, with a registered extract. The documentation itself
  changes no calculation.

## [1.0.1] - 2026-10-18

### Added

- `tools/rsaccr_crosscheck.py` and `tools/rsaccr_run.R` compare the expected
  values of the test cases with the CRAN package `SACCR` 3.4, an independent
  CRR2 implementation (#352). With R 4.3.3, `SACCR` 3.4 and `Trading` 3.2, the
  24 numeric values it can compute, from 12 of the 15 fixtures, agree within
  each expected file's tolerance. Two fixtures are not run because they need
  a commodity option or the `IRBucketOffset` parameter, which the package
  lacks; the third has a matured trade, for which the engine withholds the
  netting set's EAD. It is not a gate:
  it needs R, and agreement between two implementations does not show that
  either is right.

### Changed

- The comments of every core, workbook and test module were checked against
  the code and corrected where stale, wrong or unclear; local variables and
  parameters follow the house-style naming (descriptive PascalCase, single
  lower-case letters for loop counters only). No behaviour changes: each
  module's change reproduces its previous code under the rename map, and the
  eight suites pass unchanged. The evidence-policy gate reads the case-ID
  parameter of `TEST_InputValidation.StartCase` and the `Test_RunAll` suite
  list regardless of the names' letter case.
- Results C5 says what it checks when the inputs match the last run:
  "Inputs unchanged since the last run (inputs …); outputs are checked when
  evidence is exported", instead of "Results current". `ResultsStatus()`
  returns a new state, `EDITED`, when the inputs match but an output cell on
  Results, Checks or a reconciliation sheet was changed after the run; the
  evidence export refuses it as before (#315). C5 does not watch the outputs:
  their fingerprint would be recomputed after every edit. `TEST_MainState`
  gains the case `results.edited-output`: 28 to 29 cases, 491 to 501 checks.

- The benchmark `TEST_Benchmark` covers all six CRR asset classes (#309):
  its mix of 21 legs adds an other-risks (OT) forward on three indices, long
  and short, to the interest-rate, FX, credit, equity and commodity legs.
  On a Windows Excel host, 1,000 and 10,000 legs and the
  inflated used range passed with every leg used and every netting set
  `VALID` (23 checks, restoration PASS). `INSTALLATION.md` gives those
  timings, states that the published larger sizes were measured on the
  five-class mix, and that the timings measure the engine with all its
  outputs, not the reconciliation or the evidence export.

- The source round trip binds an export to its workbook (#313).
  `Export-SACCR-VBA.ps1` writes `export-manifest.json` with the workbook's
  SHA-256, taken before opening and checked after closing, and the SHA-256 of
  every exported file. `compare_vba_export.py --workbook` checks both against
  it and reports `binding=VERIFIED`, `FAIL` (which fails the result) or
  `UNVERIFIED` for an export without a manifest. Before, `--workbook` only
  printed a digest, so an export from one workbook could be presented with
  another. A release workbook now needs `binding=VERIFIED`.

- The workbook's own texts no longer refer to the source repository or its
  issues, for a user who receives only the workbook. TestCatalogue calls its
  computed illustrative values "separate unreviewed calculation" instead of
  "Python value, not in repository", says a source was "not checked" rather
  than "not registered", and points to the input-validation tests run before
  release instead of a test module and an issue number; Basel_vs_CRR drops
  the issue numbers (#38, #39) and the test-module name. README C3 drops
  "VBA engine v1.0.0", a version stamp that was no longer true. Only the
  text of 13 cells changes.

### Fixed

- Exporting evidence over an existing report no longer deletes it before the
  new one is written (#312). The report is written whole to a new file beside
  it, then replaces the older file, which is put back with its attributes if
  the replacement fails; the first error is reported, not one from the
  cleanup. A read-only file is still left as it is. `TEST_Reconcile` injects a
  failure before the new file is opened, while it is written and while the
  older file is replaced, and checks that the older file is unchanged and
  still hidden: 19 to 20 cases, 144 to 162 checks.
- A failed reconciliation now keeps its cause in the run message: the
  message read the error after the cleanup of the reconciliation sheet had
  cleared it, so it said only "failed:". `TEST_Reconcile` checks it with
  an injected failure (#318); its checks go from 140 to 144.
- The PowerShell commands in `docs/EXCEL_EVIDENCE.md`, `tools/README.md` and
  the scripts' own help run through `powershell.exe -ExecutionPolicy Bypass
  -File`, as `Sync-SACCR-VBA.cmd` does: on a machine whose execution policy
  disables scripts, the 1.0.0 export command was refused.
- The Excel evidence policy names `TEST_InputValidation`'s first case as its
  log prints it, `input-trade-middle-row-without-id`, and the policy gate
  reads it from `StartCase` in the same way. With the 1.0.0 policy the
  validator rejected every real log of that suite; the 1.0.0 certification
  records this as its deviation.

### Documentation

- Three explainers in `docs/assets/`, drawn for this repository:
  `SACCR_aggregation.svg`, how a netting set is aggregated from trade to EAD,
  in the README's "How a run works" and on the website;
  `SACCR_EAD_tree.svg`, the exposure value broken down into its inputs, in
  the methodology; and `SACCR_RC_PFE.svg`, the replacement cost of a margined
  netting set and the PFE multiplier, also in the 1.0.1 user manual. Each has
  a PNG for the Wiki.
- The 1.0.1 user manual, in `docs/user-manual/v1.0.1/`, is written for
  someone who receives only `K-SACCR_1.0.1.xlsm` and `SHA256SUMS.txt`.
  Installation is now checking the workbook's SHA-256, unblocking and
  opening it, keeping the delivered file as a reference copy and moving
  inputs to a new version. Building from source, the development workbook,
  the regression-suite inventory, the release certification steps and
  every reference to the source repository and its hosting service are
  gone; troubleshooting sends a damaged workbook back to the reference copy
  instead of a rebuild. It also covers this release's changes (the Results
  C5 text, the `EDITED` state, the export that keeps the older file, the
  1904 date-system recalculation) and the replacement-cost and PFE
  explainer. The 1.0.0 manual is unchanged.
- The roadmap, the support matrix and the diagram of where the CRR uses
  SA-CCR plan CCP exposures and default funds (#112) in v1.0.2, Clearing coverage and CCP completeness,
  instead of v1.7.0, as the milestones now do.
- `docs/VBA_HOUSE_STYLE.md` names local variables and parameters in
  PascalCase, spelled out (`NotionalAmount`), and keeps a single lower-case
  letter for loop counters only. A renaming to these rules is the one name
  change a formatting-only change may make, and comments are kept true: a
  change updates every header, `INPUTS` name and line comment it makes stale.
- `RELEASING.md` makes two checks deferred from the 1.0.0 release standing
  steps of every release (#308): the source round trip of the certified
  development workbook, beside the production one, and the published
  workbook used as a user would, from download and hash check to a refused
  export after an edit. They are first carried out on 1.0.1.
- A diagram of where the CRR uses the SA-CCR exposure value (counterparty
  credit risk, CCPs, large exposures, leverage ratio, CVA risk, output floor),
  with the K-SACCR milestone or scope of each, in the README roadmap and
  `docs/assets/SACCR_uses_in_CRR.svg`.
- The website shows the same diagram in a section of its own, with the
  leverage-ratio and output-floor adjustments; on narrow screens it keeps a
  readable size and scrolls sideways. The website also points those who
  download the workbook to its SHA-256 check and unblocking in
  `INSTALLATION.md`, and its "Build the workbook" button reads "Build from
  source" and opens the build steps.
- The website opens with a banner under the navigation: a photograph supplied
  for the project, `docs/assets/SACCR_banner.webp`, behind the text "SA-CCR for
  derivatives, Basel CRE52 · EU CRR", set as HTML.
- Troubleshooting in `INSTALLATION.md` explains that Results C5 can keep its
  earlier status after only the workbook's date system is switched, until a
  full recalculation (Ctrl+Alt+F9), and that a run under the 1904 date system
  stops (#317). The behaviour is unchanged: Excel raises no event for the
  change, and a volatile C5 would recompute the input fingerprint on every
  edit.

## [1.0.0] - 2026-10-17

First release. Everything below is new in it; engineering detail is in the
linked issues and pull requests.

### Changed

- Refresh the project website with a deep-blue and azure palette, pale blue
  surfaces, and coordinated navigation, links, and example-card accents (#284).

### Added

- Add the Google Search Console verification tag to the project
  website, enabling ownership verification after deployment (#287).

- Public GitHub Pages project website with a workflow overview, workbook
  screenshot, published Basel example, explicit validation limits, and links
  to source and documentation (#279).

#### Calculation

- SA-CCR exposure at default under the EU CRR or Basel CRE52, chosen per
  netting set with the Params `Regime` as default: replacement cost, the PFE
  multiplier, the add-ons of interest rate, FX, credit, equity, commodity and,
  under CRR only, other risks, and EAD = alpha x (RC + PFE). A margined
  netting set's EAD is capped at its unmargined EAD, with C = NICA in the cap
  in both regimes (CRE52.2, CRE52.10; #39).
- Interest rate (#33, #191): maturity buckets by end date, bucket 1 ending at
  exactly 1 year under CRR (Art. 280a(3), Table 2) and below 1 year under Basel
  (CRE52.57(3)); `IRBucketOffset` TRUE takes the formula with offsets across
  buckets, FALSE the sum of absolute bucket values (CRE52.57(5)), which is
  Basel only: a CRR netting set with interest-rate trades is then `INVALID`.
  Inflation is entered as interest rate with a risk factor such as `EUR-INFL`,
  in its own hedging set (CRR Art. 277(4)(a), 277a(1)); any other interest-rate
  risk factor is a three-letter currency code.
- Credit and commodity factors: CRR single names by credit quality step
  `CQS1` to `CQS6` (Art. 280c(5)), Basel by rating `AAA` to `CCC` (CRE52.72);
  an unrated name is entered as `CQS3`, or `CQS5` where Art. 128 applies
  (Art. 280c(5)(a)). Climatic conditions are a CRR commodity hedging set with
  an 18% factor (Art. 277a(1)(e)(v), 280e(5)).
- Options: CRR lambda shift for interest-rate and commodity options (`CRR-RTS`
  Art. 5). An interest-rate or credit option needs the start date of its
  underlying, for a Bermudan the earliest exercise (CRE52.31(2), CRE52.42(2));
  an expiry after maturity is rejected (#40). An FX option is entered in
  market quote order: EUR, GBP, AUD, NZD, USD, CAD, CHF, JPY, then other
  currencies alphabetically (CRE52.59 FAQ1).
- Economic trades entered as legs (#38): rows sharing an Economic trade ID
  form one transaction, with the MtM on exactly one leg flagged Y. Legs in
  different asset classes map one transaction to several risk categories (CRR
  Art. 277(3); CRE52.28); legs in one class must all be options and form an
  option combination (CRR Art. 274(6); CRE52.42(4), CRE52.43). A malformed
  economic trade rejects every leg.
- Every run is `REGULATORY` or `WHAT-IF` (#41): the Params values, the
  supervisory-factor table and alpha overrides are compared with the built-in
  parameter set `CRE52-CRR-2026-10-09`, and each difference is listed on Checks
  as a "What-if:" warning. `DaysPerYear` and `IRBucketOffset` are conventions
  and do not change the class.
- Results do not depend on the order of the trade rows (#37); references and
  labels are compared trimmed and in upper case, with no aliases.

#### Netting sets and margining

- MPOR floors (#39): 10 business days bilateral; 5 for client clearing, for the
  clearing member (CM) in both regimes and for the client (CLIENT) under CRR
  only (CRE54.8, CRE54.12, CRE54.14; CRR Art. 279c(1)). After margin disputes
  the MPOR is 2 x (F + N - 1) in both regimes, as CRE52.51(3) gives; under CRR
  this is higher than Art. 285(4)-(5), 2F + N - 1, when remargining is not
  daily (a recorded decision). A large or illiquid set, flagged by the user,
  takes 20 + N - 1 (CRE52.51; CRR Art. 285). A margined netting set of more than
  5,000 trades with the flag N gives a warning, since the floor follows from
  the previous quarter's count.
- Variation margin (#39): VM received on an unmargined netting set is
  rejected; VM posted on one is a one-way agreement, kept in C under Basel and
  rejected under CRR, where the set must be margined (CRR Art. 272(7a)).
- Several margin agreements in one netting set, or one agreement over several
  netting sets, are declared as `MIXED` or `SHARED` and rejected (CRR Art.
  274(4), 275(3); CRE52.74–.75).

#### Inputs and validation

- Malformed inputs are rejected instead of silently changing the portfolio
  (#35, #147, #194): a trade row without a Trade ID, a repeated Trade ID or
  netting-set ID, a missing MtM, an error value such as `#N/A`, and values
  outside the stated ranges, also when pasted. Blank optional fields take
  their documented defaults.
- The run stops when the layout or parameters are ambiguous (#35): a missing
  sheet, workbook name or expected column header (compared ignoring case,
  spaces and line breaks), a parameter or supervisory-factor key listed twice
  with different values, rows below a blank row of a Params table, an FX rate
  of the reporting currency other than 1 (#41), or a reporting currency that
  is not three letters A to Z.
- Dates (#40): a date, a 1900-system serial or text in ISO `yyyy-mm-dd` form;
  other text rejects the trade, or as the reporting date stops the run, and a
  workbook in the 1904 date system stops the run. An FX trade needs FX rates
  for both currencies of its pair, and its notional currency is one of them.
- Inputs are read with `Range.Value2`, so results do not depend on the number
  format (#196); a run recalculates the workbook first, and a recalculation
  that does not finish stops it with `ERR_RECALC_PENDING` (#195, #204).
- Data validation with input messages on Params, the factor and FX tables,
  NettingSets and Trades, and repeated keys shown in red.

#### Results and run status

- One Results row per input netting set with a status: `VALID`, `INVALID`,
  `INCOMPLETE` (a rejected trade; the EAD is withheld rather than computed on
  the remaining trades) or `NO TRADES` (#36). Results ends with one total row
  per regime present in the inputs, `TOTAL CRR` and/or `TOTAL BCBS`, each
  summing that regime's `VALID` netting sets and saying how many are covered; there is no total across regimes, and `TOTAL`,
  `TOTAL CRR` and `TOTAL BCBS` are reserved IDs (#198).
- Results are recognised as out of date (#36, #152, #197): a completed run
  stores a fingerprint of its inputs in the hidden name `SACCR_RunInputs`, and
  a status formula on Results reads `OUT OF DATE` once an input, a header or
  the date system changes; formatting does not count.
- Every run and validation first clears the output sheets; the macros restore
  Excel's settings as they found them and refuse a second operation (#36,
  #43). Errors: `ERR_RUN_ACTIVE`, `ERR_CLEANUP_FAILED`, `ERR_CHECKS_WRITE`,
  `ERR_PARAMS_LAYOUT`, `ERR_FORMULA_DOMAIN`, `ERR_RECALC_PENDING`,
  `ERR_EXPORT_WRITE`, `ERR_OUTPUT_LAYOUT`.
- `RunSACCR_Silent` returns a result line: `RESULT`, `operation`, `errors`,
  `warnings`, `trades_used`, `trades_read`, `economic_trades_used`,
  `economic_trades_read`, `incomplete`, `total_ead_crr`, `total_ead_bcbs`,
  `inputs`, `run_class`, `reconciliation`, `trade_reconciliation`, `cleanup`.

#### Reconciliation and evidence export

- Reconciliation with a bank's own figures (#45): per netting set,
  `BankNettingSets` (EAD, RC, PFE, add-ons, multiplier) against Results on
  `Reconciliation`; per trade leg, `BankTrades` against TradeCalc on
  `TradeReconciliation`, with the leg's Economic trade ID. Results: `MATCH`,
  `DIFFERENCE`, `MISSING IN CALCULATOR`, `NOT IN BANK FILE`, `DUPLICATE`,
  `REGIME MISMATCH`, `WITHHELD`, `INVALID INPUT`, and per leg `EXCLUDED` and
  `NOT APPLICABLE`. Amounts are scaled (`BankNS_Scale`, `BankTR_Scale`) and
  compared within an absolute or relative tolerance (`BankNS_AbsTol`,
  `BankNS_RelTol`, `BankTR_AbsTol`, `BankTR_RelTol`); figures of different
  regimes are never compared. Status formulas use the fingerprints
  `SACCR_ReconInputs` and `SACCR_TradeReconInputs`.
- **Export evidence** on `Reconciliation` (#45) writes one CSV file, `;`
  separated, `.` decimal point, UTF-8 without byte-order mark, CR LF: run
  summary and fingerprints, parameters, the factor and FX tables, results,
  both reconciliations, Checks and the limitations. It refuses while a
  recalculation is pending, the results or a reconciliation are not current,
  or an output cell was edited after the run (`SACCR_RunOutputs`).
  `ExportEvidence_Silent` returns `RESULT=OK` or `RESULT=REFUSED; reason=...`.

#### Worksheet functions

- Ten `SACCR_*` worksheet functions in `SACCR_Formulas`, listed in
  `docs/PUBLIC_API.txt`. All but `SACCR_NormCDF` return `Variant` and give
  `#NUM!` for a value outside its domain, `#VALUE!` for text or a Boolean where
  a number is needed, and `#REF!` for ranges of different sizes or shapes; an
  error value in an input is passed on (#42).

#### Workbook and sheets

- Template `src/workbook/SACCR_Template.xlsx` with 16 sheets: README, Params,
  NettingSets, Trades, Results, HedgingSets, Buckets, TradeCalc, Checks,
  BankNettingSets, Reconciliation, BankTrades, TradeReconciliation,
  TestCatalogue, FormulaTest and Basel_vs_CRR, and no VBA project: the
  workbook is built by saving it as `.xlsm` and importing the source (#58).
- Every table is located through workbook names (`Params_Code`,
  `NettingSets_Header`, `Results_Header` and the other `*_Header` names), so
  rows and columns can move (#141, #253). The demonstration portfolio holds
  the CRE99 examples; FormulaTest checks each `SACCR_*` function against
  Excel's own formulas.
- The project is named K-SACCR; the repository keeps the name
  VBA-SACCR-Toolkit and identifiers keep the `SACCR` prefix. Licensed under
  the Mozilla Public License 2.0.

#### Testing and Excel evidence

- Eight suites run in Excel, together through `TEST_Suite.Test_RunAll`:
  `TEST_Harness` (4 cases, 6 assertions), `TEST_Formulas` (9, 82),
  `TEST_MainState` (28, 491), `TEST_Cases` (20, 39), `TEST_InputValidation`
  (133, 209), `TEST_Aggregation` (11, 11), `TEST_Invariants` (4, 23) and
  `TEST_Reconcile` (19, 140): 228 cases and 1,001 checks on 64-bit Excel
  (`TEST_Formulas` has 80 checks on 32-bit).
- A benchmark for the supported portfolio size, `TEST_Benchmark.RunBenchmark`,
  run on its own in a development workbook (#291): it times the writing of the
  inputs and the engine run on synthetic CRR portfolios of 1,000 and 10,000
  legs, or other sizes up to 1,000,000, and on 1,000 legs with an
  inflated Trades used range, and checks that every leg is used and every
  netting set is `VALID`. It is not a suite: `Test_RunAll` and the Excel
  evidence do not include it. Measured on 2026-10-17: 50,000 legs in 8.5 s
  and 500,000 legs in 114 s; the results are in INSTALLATION under Portfolio
  size.
- Numerical test cases as JSON fixtures, from which `TEST_Cases` is generated
  (#59, #44): the CRE99 examples are published references, the others
  illustrative. A failure-injection mode proves the suites catch a wrong value.
- Excel evidence bound to an exact commit (#46): `docs/EXCEL_EVIDENCE.md` gives
  the manual procedure, `.github/excel-evidence-policy.json` the expected
  suites and counts, and `tools/check_excel_evidence.py` validates a record.
  `TEST_MainState` and `TEST_Reconcile`, run on their own, keep the macros'
  run messages out of their report, which otherwise overran the VBE
  Immediate window's 200 lines and lost its header and first cases.
  A source round trip (`Export-SACCR-VBA.ps1`, `compare_vba_export.py`) checks
  a built workbook's code against a commit (#34).

#### Tooling and repository

- `python tools/check.py` runs the static gates before every push and in CI:
  Git storage and line endings, exported VBA integrity, component locations,
  VBA jump, conditional-compilation and public-API checks, test-case files,
  the generated case module, the evidence policy, the changelog and
  whitespace. None compiles VBA or runs Excel.
- `tools/Sync-SACCR-VBA.ps1` builds a production or development workbook from
  the source (#34), with drag-and-drop `.cmd` launchers.
- CI with Ruff, mypy and actionlint; Dependabot; issue forms and a PR
  template; label sync and drift workflows; a daily traffic export.

#### Documentation

- README with screenshots of the workbook, quick start, regime differences and
  limitations; INSTALLATION with supported hosts and the build procedure;
  CONTRIBUTING, SECURITY, RELEASING and a Contributor Covenant code of conduct.
- Methodology in `docs/methodology/`: source register (CRR, `CRR-RTS`, CRE52,
  CRE54, CRE99, EBA Q&A 2023_6962) with copies of the texts, assumptions and
  decisions, support matrix, traceability table and test-case format.
- `docs/GOVERNANCE.md` (branch policy, labels, review), repository structure,
  VBA house style and `docs/assets/README.md` for the images: a one-page EAD
  reference card (also shown on the workbook's README sheet), workbook
  screenshots and the social preview.
- A user manual, as pandoc Markdown with its build instructions in
  `docs/user-manual/v1.0.0/`; its PDF will be attached to the 1.0.0 release.

### Differences from the prototype workbook

The prototype `SACCR_Calculator.xlsm` (engine v1.1.0) gives different results
in these cases:

- The Basel cap of a margined netting set uses C = NICA, not VM + NICA (#39).
- Under CRR an interest-rate trade ending exactly 1 year after the reporting
  date is in bucket 1, not bucket 2 (#191).
- A credit or equity entity or a commodity given two sub-classes makes the
  netting set `INVALID`; the prototype took the first trade's, so results
  depended on row order (#37).
- A netting set with a rejected trade is `INCOMPLETE` with its EAD withheld;
  the prototype reported an EAD on the remaining trades (#36).
- Results has a total per regime; the prototype's single `TOTAL` added CRR and
  Basel EADs together (#198).
- A reporting-currency FX rate other than 1 stops the run instead of giving a
  warning (#41).
- Inputs the prototype read as defaults are rejected: a missing MtM (was 0),
  an error value (was blank), non-ISO date text (read with the regional
  settings), an option without start date (S = 0). A Currency- or
  Accounting-formatted input is no longer rounded to four decimals (#35, #40,
  #194, #196).

### Notes for pre-release builds

For a workbook built from `release/1.0.0` or `main` before the release:

- Rebuild it from `src/workbook/SACCR_Template.xlsx`: the sheet layout and the
  named output headers (`*_Header`) changed (#141, #253).
- Module names: `M_Config`, `M_Engine`, `M_Util` and `M_Formulas` are now
  `CORE_Config`, `CORE_Engine`, `CORE_Util` and `SACCR_Formulas`.
- The result line's `total_ead` is replaced by `total_ead_crr` and
  `total_ead_bcbs`; `SACCR_*` functions return `Variant` with worksheet errors.
- The results fingerprint format changed: Results show `OUT OF DATE` until run
  again. Evidence records of schema 1 are no longer accepted.

### Known limitations

- Only Basel rules covered by a published CRE99 output are validated; no CRR
  rule is validated in this release. No automated check compiles VBA or runs
  Excel.
- Excel evidence is manual and covers one 64-bit Windows host; 32-bit is
  best effort, untested; Excel for Mac and for the web are not supported.
- Digital options are not supported in this release (#120). Option legs of one
  economic trade are calculated as an ordinary option combination: neither the
  CRR payoff-sized collar nor the BCBS cap of the effective notional is
  applied.
- The optional reductions for sold options and sold credit protection are not
  applied, which gives a higher exposure value.

---

[Unreleased]: https://github.com/danielep71/K-SACCR/compare/v1.3.8...HEAD
[1.3.8]: https://github.com/danielep71/K-SACCR/releases/tag/v1.3.8
[1.3.7]: https://github.com/danielep71/K-SACCR/releases/tag/v1.3.7
[1.3.6]: https://github.com/danielep71/K-SACCR/releases/tag/v1.3.6
[1.3.5]: https://github.com/danielep71/K-SACCR/releases/tag/v1.3.5
[1.3.0]: https://github.com/danielep71/K-SACCR/releases/tag/v1.3.0
[1.2.0]: https://github.com/danielep71/K-SACCR/releases/tag/v1.2.0
[1.1.0]: https://github.com/danielep71/K-SACCR/releases/tag/v1.1.0
[1.0.2]: https://github.com/danielep71/K-SACCR/releases/tag/v1.0.2
[1.0.1]: https://github.com/danielep71/K-SACCR/releases/tag/v1.0.1
[1.0.0]: https://github.com/danielep71/K-SACCR/releases/tag/v1.0.0
