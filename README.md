<div align="center">

# 🏦 K-SACCR

### Independent SA-CCR exposure calculation and validation in Excel VBA

**EU CRR and Basel CRE52 · Trade-to-EAD audit trail · Regulatory or what-if runs · Published-example regression · No real portfolio data**

<br>

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-64--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](#requirements)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](#requirements)
[![Regimes](https://img.shields.io/badge/Regimes-EU_CRR_%C2%B7_Basel_CRE52-1f3a5f?style=for-the-badge)](#regimes)
[![Release](https://img.shields.io/badge/Release-1.3.6-2ea44f?style=for-the-badge)](#status)
[![Excel suites](https://img.shields.io/badge/Excel_suites-17%2F17_PASS-2ea44f?style=for-the-badge)](#validation)
[![Regression](https://img.shields.io/badge/Regression-703_cases_%C2%B7_3438_checks-2ea44f?style=for-the-badge)](#test-suites)
[![License](https://img.shields.io/badge/License-MPL_2.0-2ea44f?style=for-the-badge)](LICENSE)
[![OpenSSF Best Practices](https://www.bestpractices.dev/projects/16605/badge)](https://www.bestpractices.dev/projects/16605)

<br>

[![Last commit](https://img.shields.io/github/last-commit/danielep71/K-SACCR/main?style=flat-square&label=last%20commit&color=217346)](https://github.com/danielep71/K-SACCR/commits/main)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-SACCR%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=flat-square&label=clones)](https://github.com/danielep71/K-SACCR)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-SACCR%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=flat-square&label=visitors%20(14d))](https://github.com/danielep71/K-SACCR)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-SACCR%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=flat-square&label=visits)](https://github.com/danielep71/K-SACCR)
[![Downloads](https://img.shields.io/github/downloads/danielep71/K-SACCR/total?style=flat-square&label=downloads&color=217346)](https://github.com/danielep71/K-SACCR/releases/latest)
[![P1 issues](https://img.shields.io/github/issues/danielep71/K-SACCR/P1?style=flat-square&label=P1&color=B60205)](https://github.com/danielep71/K-SACCR/issues?q=is%3Aissue%20is%3Aopen%20label%3AP1)
[![P2 issues](https://img.shields.io/github/issues/danielep71/K-SACCR/P2?style=flat-square&label=P2&color=D93F0B)](https://github.com/danielep71/K-SACCR/issues?q=is%3Aissue%20is%3Aopen%20label%3AP2)
[![P3 issues](https://img.shields.io/github/issues/danielep71/K-SACCR/P3?style=flat-square&label=P3&color=FBCA04)](https://github.com/danielep71/K-SACCR/issues?q=is%3Aissue%20is%3Aopen%20label%3AP3)
[![Stars](https://img.shields.io/github/stars/danielep71/K-SACCR?style=flat-square&color=bf8700)](https://github.com/danielep71/K-SACCR/stargazers)

<br>

**No add-in · No external reference · No DLL · No installer · Reviewable source for every calculation**

Part of a broader framework, [K-Risk Engines](https://danielep71.github.io/K-Risk-Engines/)

[Project website](https://danielep71.github.io/K-SACCR/)
&nbsp;·&nbsp;
[Quick start](#quick-start)
&nbsp;·&nbsp;
[How a run works](#how-a-run-works)
&nbsp;·&nbsp;
[Regimes](#regimes)
&nbsp;·&nbsp;
[Validation](#validation)
&nbsp;·&nbsp;
[Worksheet Functions](#worksheet-functions)
&nbsp;·&nbsp;
[Limitations](#limitations)
&nbsp;·&nbsp;
[Methodology](docs/methodology/README.md)
&nbsp;·&nbsp;
[Wiki](https://github.com/danielep71/K-SACCR/wiki)

---

<p align="center">
  <img width="100%"
       alt="K-SACCR: CRE99 Example 5 netting set, PFE multiplier, regime choice and the published regression cases"
       src="docs/assets/SACCR_social_preview.png">
</p>

---

</div>

> [!IMPORTANT]
> **Version 1.3.6** is the current release: the
> [1.3.6 GitHub Release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.6)
> carries the workbook and the user manual. The engine
> implements EU CRR and Basel CRE52. Basel rules are **validated** by the
> published CRE99 examples. The CRR rules that two sources exercise are
> validated: a bank's production SA-CCR engine on a real portfolio
> ([#667](https://github.com/danielep71/K-SACCR/issues/667)) and an
> independent implementation, the R package `SACCR`
> ([#100](https://github.com/danielep71/K-SACCR/issues/100)). The other CRR
> rules are tested against illustrative values, not validated: see
> [Validation](#validation) and the [methodology](docs/methodology/README.md#assumptions-and-scope).
>
> **1.3.6 is the last public release.** Development continues privately after
> it: later versions are not published in this repository, which stays public
> with its releases, source and history.

> [!NOTE]
> The workbook is **not stored in the repository as a macro-enabled file**. It
> is built from the macro-free template `src/workbook/SACCR_Template.xlsx` and
> the exported VBA source, so every line of calculation code is reviewable in a
> pull request.

## ✨ What this project is

**SA-CCR**, the Standardised Approach for Counterparty Credit Risk, is the
regulatory method for the exposure at default (EAD) of derivatives:

```text
EAD = alpha × (RC + PFE)         alpha = 1.4
PFE = multiplier × AddOn_aggregate
```

**K-SACCR** is an independent Excel/VBA implementation for reproducing,
testing and reconciling that calculation. You enter netting sets and trades;
the engine maps each trade to its asset class, hedging set and bucket, computes
every intermediate quantity, and writes the result per netting set with the
full trail behind it.

It is built for people who need to **check** an SA-CCR number rather than
only produce one:

- each trade's adjusted notional, supervisory delta, maturity factor and
  effective notional is visible on `TradeCalc`;
- each hedging set and bucket is visible on `HedgingSets` and `Buckets`;
- every rejected input is listed on `Checks` with the reason, and the netting
  set's EAD is withheld instead of being computed from a partial portfolio;
- every rule is traced to its CRR article and CRE52 paragraph in the
  [methodology](docs/methodology/README.md#traceability).

<a id="where-k-saccr-belongs"></a>

### Where K-SACCR belongs

K-SACCR is one calculator of a counterparty credit risk framework: it
produces the exposure value of derivatives, the **K-SA-CCR** box of step 1,
including the trade exposures to CCPs (v1.0.2). The other parts of the
framework are outside K-SACCR and not supported: the exposure of securities
financing transactions, risk-weighted assets and capital, default-fund
contributions to CCPs with the cap of Art. 303(2), and CVA risk. The
[roadmap](#roadmap) keeps K-SACCR to the derivatives exposure. K-SACCR is
part of a broader framework, [K-Risk Engines](https://danielep71.github.io/K-Risk-Engines/).

<p align="center">
  <a href="docs/assets/CCR_framework.svg">
    <img width="100%"
         alt="Counterparty credit risk from exposures to capital requirements: two exposure engines, ordinary and CCP capital branches, aggregation, and CVA as a separate market-risk memo item"
         src="docs/assets/CCR_framework.svg">
  </a>
</p>

This is an architecture diagram, not a source and not evidence of an
implemented calculation: today K-SACCR calculates only the exposure value of
its own box ([details](docs/assets/README.md#ccr-framework)).

<a id="methodology-at-a-glance"></a>

### Methodology at a glance

The reference card below collects the formulas and supervisory parameters on
one page, with the points where CRR and Basel differ. Select it to open the
full-size SVG; the [methodology](docs/methodology/README.md) remains the
authoritative description.

<p align="center">
  <a href="docs/assets/SACCR_EAD_reference.svg">
    <img width="100%"
         alt="SA-CCR EAD calculation reference: netting-set exposure, trade-level inputs, asset-class parameters, aggregation, and CRR versus Basel differences"
         src="docs/assets/SACCR_EAD_reference.svg">
  </a>
</p>

---

## 🎯 Core capabilities

Most SA-CCR numbers come out of systems whose intermediate steps cannot be
inspected. This toolkit is the opposite:

| Area | Capability |
| --- | --- |
| Regimes | EU CRR (default) and Basel CRE52 in one engine, chosen per netting set |
| Asset classes | Interest rate, FX, credit, equity, commodity; other risks under CRR |
| Instruments | Linear derivatives; European, American, Bermudan and Asian options; CDO tranches and nth-to-default; basis and volatility transactions |
| Multi-risk trades | Economic trades entered as legs, one per risk category, with one MtM leg |
| Settled-to-market trades | Declared with settlement type `STM` and the next reset date, which sets the remaining maturity (floored at 10 business days) while the contractual dates keep their roles ([input contract](docs/methodology/CLEARING_COVERAGE.md#settled-to-market-input-contract)) |
| Netting sets | Unmargined and margined; VM, NICA, threshold, MTA; MPOR from floor, remargining frequency, large or illiquid flag, disputes and override; cap at the unmargined EAD |
| Client clearing | Clearing-member and client roles with the 5-business-day MPOR floor where the regime allows it, and a clearing member's trade exposures to a CCP with the 10-day floor, its QCCP status and retained variation margin; the CCP risk weight is stated, not applied (see the [clearing coverage](docs/methodology/CLEARING_COVERAGE.md)) |
| CRR specifics | Other-risks class (8%), climatic commodity hedging set (18%), credit quality steps, lambda-shifted option delta (`CRR-RTS` Art. 5) |
| Run classification | Every run is `REGULATORY` against parameter set `CRE52-CRR-2026-10-09`, otherwise `WHAT-IF` with each difference on Checks |
| Input validation | Unreadable or locale-dependent dates, the 1904 date system, duplicate IDs, codes, FX pairs, Excel error values, moved columns and broken names reject the trade or netting set or stop the run; nothing is silently read as blank |
| Reconciliation | A bank's own figures per netting set and per trade leg, compared with the engine's ([how](#3-run)) |
| Evidence export | One CSV file per run, refused while anything is out of date ([how](#3-run)) |
| Worksheet functions | Twelve `SACCR_*` functions for the building blocks, returning Excel errors for invalid inputs |
| Deployment | Plain exported VBA and a macro-free template; no add-in, DLL or extra VBA reference, and no COM object but the late-bound `MSXML2.XMLHTTP.6.0` request of **Download prices** ([details](SECURITY.md#runtime-risk-surface)) |
| Testing | Seventeen Excel suites (703 cases, 3438 checks), `Test_RunAll` summary, static checks in CI, and a validator for the Excel evidence record |
| Scale | 500,000 synthetic trade legs in 1,000 netting sets calculated in under two minutes on the supported 64-bit Excel host, every leg used; no fixed trade limit ([portfolio size](INSTALLATION.md#portfolio-size)). The whole **Run SA-CCR**, reconciliations, reports and COREP included, takes 17.8 s on the pseudo-real portfolio and 90.6 s at 100,000 legs ([phase benchmark](docs/excel-runs/2026-12-24-benchmark-46a301a.md)) |

The [support matrix](docs/methodology/README.md#support-matrix) lists what is
supported, what the user must enter in a given form, and what is out of scope.

---

<a id="quick-start"></a>

# ⚡ Quick start

To use the released workbook without building it, download
`K-SACCR_1.3.6.xlsm` from the
[1.3.6 release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.6)
and check it as in [INSTALLATION.md › Released workbook](INSTALLATION.md#released-workbook),
then go to [section 3](#3-run). The steps below build the workbook from source.

## 1. Clone and check

```sh
git clone https://github.com/danielep71/K-SACCR.git
cd K-SACCR
git switch --detach v1.3.6
python tools/check.py
```

`v1.3.6` is the released source; for current development, switch to the
[active release branch](docs/GOVERNANCE.md#branches) instead.

Use a clone, not **Download ZIP** or GitHub's **Raw** view: a clone checks the
VBA out with the CRLF line endings the VBE expects. The checks need Python 3.10
or later, with no packages, and Node.js 20 or later, which validates the label
catalogue.

## 2. Build the workbook

1. Open `src/workbook/SACCR_Template.xlsx` and save it as an **Excel
   Macro-Enabled Workbook (`.xlsm`)** outside the checkout.
2. In Excel, enable **Trust access to the VBA project object model**.
3. Close the workbook and drag it onto `tools/Sync-SACCR-VBA.cmd`, or pass
   its path to the launcher. It asks which
   workbook to build: **P**roduction, the engine and the sheet macros from
   `src/`, or **D**evelopment, which adds the test modules of `tests/modules/`
   that [section 4](#4-test-development-workbook) needs. It then asks whether
   to replace the code of the worksheet and `ThisWorkbook` modules as well;
   answer **Y** when building from the template. They hold only
   `Option Explicit`, except the two staging sheets', which show `EDITED`
   after a manual change and refresh their status when activated, and
   `ThisWorkbook`'s, which refreshes the Ribbon tab and keeps the navigation
   bar and the Ribbon's pointer right across a save. The tests write to the
   input and output sheets:
   never run them on real data.
4. Open the VBE (**Alt+F11**) and run **Debug → Compile VBAProject**.

For a development workbook, steps 1 and 3 can be one: with the Trust
setting on, double-click `tools/Sync-SACCR-VBA.cmd`. Started without a
workbook, it builds `test-results\K-SACCR_Development.xlsm` from the template,
replacing an earlier one, and fills it with the development modules and the
sheet code.

The manual import order, references and troubleshooting are in
[`INSTALLATION.md`](INSTALLATION.md).

## 3. Run

The template ships with a demonstration portfolio: the five CRE99 examples and
further illustrative netting sets. The workbook opens on its `Cover`: the
version, the reporting date, the last run and links to the main sheets (#1038):

<p align="center">
  <img width="90%"
       alt="Cover sheet after a run of the demonstration portfolio: the version, the reporting date and currency, the default regime, the last run with its CRR EAD and netting sets, links to Home, the Dashboard, Reports and README, the Entity and Classification lines, and a blue mosaic on the right"
       src="docs/assets/SACCR_Cover.png">
</p>

`Home` gives the steps of a run and a link to every sheet:

<p align="center">
  <img width="100%"
       alt="Home sheet: what the workbook does, the steps of a run, and a link to every sheet grouped as inputs, staging, outputs, reconciliation, reference and tests"
       src="docs/assets/SACCR_Home.png">
</p>

Every command is on the workbook's **K-SACCR** Ribbon tab, which also shows
the status of the results and of both staging sheets and reaches every sheet
through **Go to** ([Ribbon](docs/workbook/RIBBON.md)). The two staging sheets
also carry rounded shapes that act as buttons for their own commands (#727).
The workbook opens on this tab, selected again a moment later when an add-in
such as think-cell takes it, with every sheet at a zoom of 100% (#726).
The header of every output sheet, Results, HedgingSets, Buckets, TradeCalc and
Checks, carries the filter buttons, which work on the protected sheet and are
kept by a run (#754). Long commands, Run, Validate inputs, Import CSV, Validate
staging, Commit import, Export evidence and Export report, show their progress
in Excel's status bar: the command, a bar of 20 blocks, the percentage and the
step. Keyboard and mouse wait until they end, and the status bar is given back
afterwards ([progress](docs/workbook/RIBBON.md#progress), #807).

<p align="center">
  <img width="100%"
       alt="The K-SACCR Ribbon tab, selected among Excel's tabs: the Calculation, CSV import, Evidence, Parameters, Status and Navigate groups; the status reads no results and both staging sheets empty"
       src="docs/assets/SACCR_Ribbon.png">
</p>

| Command | Macro | Does |
| --- | --- | --- |
| **Run SA-CCR** (Calculation) | `RunSACCR` | Validates the inputs, calculates, writes every output sheet and opens Results; a run that stops opens Checks |
| **Validate inputs** (Run SA-CCR menu) | `ValidateInputs` | Checks the inputs and lists the findings on Checks, which it opens, without calculating |
| **Clear outputs** (Calculation, and on every output sheet) | `ClearOutputs` | Empties the output sheets; the inputs, Params and the evidence record stay |
| **Export evidence** (Evidence) | `ExportEvidence` | Writes the evidence report of the current run to a CSV file |
| **Export report** (Evidence) | `ExportReport` | Writes a formatted report of the current run, as a PDF or an XLSX workbook chosen in the Save As dialog: the Dashboard, the totals, Results, Checks by code, and the reconciliations, with dates and numbers that do not depend on the regional settings. It refuses in the cases of Export evidence and leaves the workbook as it was ([report](docs/workbook/REPORT.md)) |
| **Restore parameters** (Parameters) | `RestoreRegulatoryParameters` | After a confirmation that lists what it overwrites, puts the reference parameters, the two conventions and the factor table on Params back to the regulatory set, so that the next run is `REGULATORY`; the reporting date, currency, regime, FX rates, the source of the rates and alpha overrides are not changed ([scope](docs/workbook/RIBBON.md#-commands)) |
| **K-SACCR Desktop** (Python app) | `OpenDesktopPreview` | Finds the repository checkout and copies the path of the launcher `Start-Desktop-Preview.cmd` of the Python desktop preview of the planned v2.0.0 application to the clipboard, to paste in File Explorer; Excel starts no program. The launcher checks the `.venv`, PySide6 and the demo data and says what to install ([setup](desktop/preview/README.md), [scope](docs/workbook/RIBBON.md#-commands)) |
| **Download prices** (on Params, beside the FX table) | `DownloadClosingPrices` | After a confirmation with Cancel as the default, writes the rates of the FX table from the source chosen beside the button: the closing price of each pair on the reporting date (`STOCKHISTORY`, Microsoft 365), or the ECB euro reference rate, the last fixing on or before that day, crossed through the euro for another reporting currency (an HTTPS request with the currency codes and the dates only). The source and the date of the rates are shown beside the button; a currency with no rate keeps its own, the reporting currency takes 1, and without a connection no rate is changed (#721, #745) |
| *(a change of the reporting currency on Params)* | `ReportingCurrencyChanged` | Asks, with No as the default, whether to rebase the FX table on the new reporting currency: every rate is divided by its rate, so that it is 1 and the others are in units per 1 of it. Without the rebase, or a new Download prices, the next run stops, as the reporting currency must be 1 (#725) |
| **NettingSets template**, **Trades template**, **BankNettingSets template**, **BankTrades template** (CSV import, Templates menu; the two bank ones also on their sheets) | `ExportNettingSetsCsvTemplate`, `ExportTradesCsvTemplate`, `ExportBankNettingSetsCsvTemplate`, `ExportBankTradesCsvTemplate` | Writes the blank CSV template of the [input contract](docs/csv/CSV_CONTRACT.md): its header line only |
| **Import CSV** (on Import_Trades and Import_NettingSets) | `ImportTradesCsv`, `ImportNettingSetsCsv` | Loads a CSV file into the staging sheet as text, each record with its CSV line, for checking and correction; the input sheets are not changed |
| **Clear Import_NettingSets...**, **Clear Import_Trades...** (Import CSV menu) and **Clear staging** (on Import_NettingSets and Import_Trades) | `ClearNettingSetsStaging`, `ClearTradesStaging` | Puts the staging sheet back as the template ships it after a confirmation, No being the default: the staged rows, the source file, the load time and the record count go and the status reads `EMPTY`; NettingSets, Trades, the outputs and the run are not changed, and a staging validation no longer holds (#1091) |
| **BankNettingSets file...**, **BankTrades file...** (Reconciliation, Import bank figures menu) and **Import CSV** (on BankNettingSets and BankTrades) | `ImportBankNettingSetsCsv`, `ImportBankTradesCsv` | Replaces the bank figures of the sheet with the records of a CSV file that follows the [contract](docs/csv/CSV_CONTRACT.md#-the-bank-files); a file with a finding, with more records than the sheet holds (10,000 netting sets, 50,000 legs) or with none changes nothing and the findings are listed; a sheet that holds figures asks first. There is no staging sheet |
| **BankNettingSets...**, **BankTrades...** (Reconciliation, Clear bank figures menu) and **Clear bank figures** (on BankNettingSets and BankTrades) | `ClearBankNettingSets`, `ClearBankTrades` | Clears every bank figure and comment of the sheet after a confirmation, No being the default; the amount scale and the tolerances stay. The template ships both bank sheets empty (#815) |
| **Counterparties file...** (Import CSV menu), **Import CSV**, **Export CSV template** and **Clear counterparties** (on Counterparties) | `ImportCounterpartiesCsv`, `ExportCounterpartiesCsvTemplate`, `ClearCounterparties` | Replaces the counterparties with the records of a CSV file that follows the [contract](docs/csv/CSV_CONTRACT.md#-the-counterparties-file), as for a bank file: a file with a finding changes nothing, a sheet that holds counterparties asks first, and there is no staging sheet; writes the blank template; or clears the sheet after a confirmation (#831) |
| **Record run** (History) | `RecordRun` | Records the totals of the current run on RunHistory, one row per regime, for the comparison of two periods, and its VALID netting sets on ResultsHistory, which must add up to those totals (#1011); refuses results that are not current and asks before replacing the rows with the same reporting date and regime on both sheets (#832) |
| **Export RunHistory file...**, **Import RunHistory file...** (History, Run history menu) and **RunHistory template** (Templates menu) | `ExportRunHistoryCsv`, `ImportRunHistoryCsv`, `ExportRunHistoryCsvTemplate` | Write the rows of RunHistory to a CSV file of the [contract](docs/csv/CSV_CONTRACT.md#-the-runhistory-file), and replace them, after asking, with the records of such a file when the whole file follows the contract |
| **Export ResultsHistory file...**, **Import ResultsHistory file...** (History, Run history menu) and **ResultsHistory template** (Templates menu) | `ExportResultsHistoryCsv`, `ImportResultsHistoryCsv`, `ExportResultsHistoryCsvTemplate` | The same for ResultsHistory, with a [file of its own](docs/csv/CSV_CONTRACT.md#-the-resultshistory-file); an import is also refused when a reporting date and regime of the file has no RunHistory row or its netting sets do not add up to it, so import the RunHistory file first (#1011) |
| **Validate staging** (on Import_Trades and Import_NettingSets) | `ValidateStaging` | Checks the staged rows against the input contract and each other, and the legs against the netting sets they refer to, staged or live; lists the findings on Checks with the origin `IMPORT`, each linked to its cell, and marks the cells; the input sheets are not changed |
| **Commit import** (on Import_Trades and Import_NettingSets) | `CommitImport` | After a confirmation that gives each input sheet's rows now and the staged rows that replace it, replaces NettingSets and Trades with the staged rows of a `VALID` validation that still holds; an input sheet whose staging sheet holds no rows is left as it is. On a failure the input sheets are put back and checked. Results reads `OUT OF DATE` until the next run |
| **Export import specifications** (on Import_Trades and Import_NettingSets) | `ExportImportSpecification` | Saves the [CSV import specification](docs/csv/K-SACCR_Import_Specification.html): one HTML page, readable offline and printable, that describes every column and rule of both files and gives an example of each to copy. A file that exists is replaced only after a confirmation; the page can then be opened. The workbook is not changed |
| **Dashboard** (Navigate), the **Open** menu (Reconciliation) and the **COREP** menu (COREP) | — | Open the Dashboard, the bank and reconciliation sheets, and the eight COREP C 34 sheets, as Go to does (#905) |
| **Sheet help** (Help) | `ShowSheetHelp` | Shows the help of the active sheet in a message box: what it is for, how to fill or read it and where its figures come from; the sheets carry no Help button since #988. **README** and **Checks** (Help) open those sheets |
| From the Macros dialog (Alt+F8) | `CheckTradesCsv`, `CheckNettingSetsCsv` | Checks a CSV file against the input contract and lists its findings; writes nothing |

<a id="importing-a-portfolio-from-csv"></a>

### Importing a portfolio from CSV

1. **Prepare the files.** On `Import_NettingSets` or `Import_Trades`, press
   **Export import specifications** for the description of both files with an
   example of each, or use **Templates** on the K-SACCR tab for the header
   line alone. Write the files with a program that follows the
   [contract](docs/csv/CSV_CONTRACT.md): `;` between fields, `.` as decimal
   point, dates as `yyyy-mm-dd`, UTF-8. A file saved by Excel in a locale with
   a decimal comma is rejected.
2. **Import.** Press **Import CSV** on `Import_NettingSets`, then on
   `Import_Trades`, and choose the file. Each record lands on the staging
   sheet as text, with its CSV line; the input sheets are not changed. Row 8
   holds the CSV field name of each column, explained in a note on D8 (#731).
   A file with a structural problem, such as a missing column or another
   delimiter, is not loaded and the message says why.
3. **Correct.** Edit the staged cells; the sheet reads `EDITED`. A file can
   also be corrected outside Excel and imported again.
4. **Validate.** Press **Validate staging**. Each finding is listed on Checks
   with the origin `IMPORT` and a link to its cell, which is marked in red.
   Correct and validate again until both staging sheets read `VALID`.
5. **Commit.** Press **Commit import** and confirm. `NettingSets`, `Trades`
   or both are replaced whole by the staged rows; a staging sheet without rows
   leaves its input sheet as it is. Results now reads `OUT OF DATE`.
6. **Run.** Press **Run SA-CCR** to calculate the committed portfolio.
7. **Clear.** Press **Clear staging** on each staging sheet, or the Clear
   entries of the Import CSV menu, before the workbook is shared: the staged
   rows and the path of the source file go, and the sheet reads `EMPTY` as the
   template ships it (#1091).

A change to the staged rows, the input sheets or Params after the validation
makes it no longer current: the staging sheet reads `OUT OF DATE`, and the
commit refuses until the next validation.

<details>
<summary><b>CSV staging</b>: the example files of the import specification on Import_NettingSets and Import_Trades</summary>

<br>

<p align="center">
  <img width="100%"
       alt="Import_NettingSets sheet after Import CSV of the example file: the buttons, the source file, the time it was loaded, three records, the status LOADED, the CSV field-name row and the three staged netting sets as text, each with its CSV line"
       src="docs/assets/SACCR_Import_NettingSets.png">
</p>

<p align="center">
  <img width="100%"
       alt="Import_Trades sheet after Import CSV of the example file: the buttons, the source file, the status LOADED, the CSV field-name row and the staged trade legs as text, each with its CSV line"
       src="docs/assets/SACCR_Import_Trades.png">
</p>

</details>

To compare the results with your bank's own figures, enter them on
`BankNettingSets`, one row per netting set with its regime, in the amount scale
set at the top of the sheet. **Run SA-CCR** then writes the comparison to
`Reconciliation`: one row per netting set and figure, matched by ID and never
across regimes, `MATCH` within the absolute or the relative tolerance (1 unit
and 1% by default, set at the top of the sheet, #726) or
`DIFFERENCE`, and a row for every netting set that cannot be compared, with
the reason: missing on either side, listed twice, of another regime, withheld
or unusable. `BankTrades` and `TradeReconciliation` do the same per trade leg,
by Trade ID, against `TradeCalc`: notional, MtM, M, supervisory duration,
adjusted notional, delta, maturity factors, effective notionals and the
stand-alone add-on, with `EXCLUDED` legs and `NOT APPLICABLE` figures. Each
leg's row also shows its Economic trade ID from Trades, so legs can be grouped
as the bank groups its trades.

The bank's figures can be typed on the two bank sheets or loaded from a CSV file:
**BankNettingSets file...** and **BankTrades file...** in the Import CSV menu of the
K-SACCR tab, or the Import CSV button of the sheet, replace the figures with those of a
file that follows the [CSV contract](docs/csv/CSV_CONTRACT.md) (10,000 netting sets or
50,000 legs at most), or change nothing and list what is wrong with the file.

Both sheets show eight summary tiles above the table (the time of the last
reconciliation, the rows shown, the figures compared and the count of `MATCH`,
`DIFFERENCE`, `NOT IN BANK FILE`, `MISSING IN CALCULATOR` and `DUPLICATE`) and
one tile for the other results. The tiles are rounded shapes linked to cells, so
their counts follow the filter and need no macro to refresh. A fourth row gives the sums of the bank
and calculator figures and of the absolute differences, and the largest absolute
difference, of the measure the filter shows: filter the `Measure` column to one measure
to read them. Like ReconSummary, they count only the rows compared, `MATCH` and
`DIFFERENCE`, so that both sums cover the same rows (#821).

**Export evidence** then writes the run to one CSV file, separated by `;`
with a `.` decimal point and UTF-8, whatever Excel's regional settings: the
run's identity and input fingerprint, the parameters, supervisory-factor and
FX tables, Results, both reconciliations, Checks and the report's
limitations, each line starting with its section. It refuses while the
results or a reconciliation are out of date, or after an output cell was
edited, so the file always describes the inputs as they are and what the
run wrote.

<details>
<summary><b>Evidence file</b>: the start of the CSV written by Export evidence</summary>

<br>

<p align="center">
  <img width="100%"
       alt="Evidence CSV opened in a text editor: RUN lines with the format, run summary, result and reconciliation status, input and output fingerprints, reporting date, currency, default regime, totals and status per regime, Checks counts, reconciliation summary and tolerances, then the PARAMS lines and the start of the SF_TABLE section"
       src="docs/assets/SACCR_Evidence_CSV.png">
</p>

</details>

## 4. Test (development workbook)

In the Immediate window:

```vb
Test_RunAll
```

Expected summary in Windows Excel 64-bit. The format and counts are those of
the shared suite lifecycle (#536); the timings, which vary, are from the quick
run of `feat/165-randomized-formula-tests` at 009a92d on 2026-11-19, and for
`TEST_Dashboard` from the quick run of `feat/675-dashboard-writer` at c0d1b8f on
2026-11-23, for `TEST_Report` from the quick run of `feat/259-report-writer` at
20ed2af on 2026-11-26, and for `TEST_Corep` from the quick run of
`feat/666-corep-writer` at f686780 on 2026-12-05, and for `TEST_Buttons` from the quick
run of `feat/928-button-press-look` at 88cc85e on 2026-12-06, and for `TEST_ReportViews` from the
quick run of `feat/834-report-overview` at 9a72925 on 2026-12-16:

```text
SACCR TEST SUMMARY 2026-11-19 09:36:50
  PASS  TEST_Harness          completeness=COMPLETE; cases=4; assertions=6; failures=0; cleanup=PASS  (0,0 s)
  PASS  TEST_Formulas         cases=12; checks=149; failures=0; restore=PASS  (0,1 s)
  PASS  TEST_MainState        cases=53; checks=839; failures=0; restore=PASS  (27,8 s)
  PASS  TEST_Cases            cases=41; checks=261; failures=0; restore=PASS  (7,4 s)
  PASS  TEST_InputValidation  cases=221; checks=421; failures=0; restore=PASS  (28,4 s)
  PASS  TEST_Aggregation      cases=12; checks=15; failures=0; restore=PASS  (3,3 s)
  PASS  TEST_Invariants       cases=5; checks=26; failures=0; restore=PASS  (1,6 s)
  PASS  TEST_Calculator       cases=30; checks=170; failures=0; restore=PASS  (0,0 s)
  PASS  TEST_Reconcile        cases=30; checks=390; failures=0; restore=PASS  (10,7 s)
  PASS  TEST_CsvReader        cases=174; checks=486; failures=0; restore=PASS  (0,3 s)
  PASS  TEST_Import           cases=44; checks=281; failures=0; restore=PASS  (37,2 s)
  PASS  TEST_FormulaRandom    cases=19; checks=47; failures=0; restore=PASS  (3,1 s)
  PASS  TEST_Dashboard        cases=6; checks=70; failures=0; restore=PASS  (6,5 s)
  PASS  TEST_Corep            cases=10; checks=30; failures=0; restore=PASS  (6,1 s)
  PASS  TEST_Report           cases=6; checks=61; failures=0; restore=PASS  (19,8 s)
  PASS  TEST_ReportViews      cases=25; checks=154; failures=0; restore=PASS  (16,0 s)
  PASS  TEST_Buttons          cases=11; checks=32; failures=0; restore=PASS  (16,2 s)
RESULT=PASS; suites=17; passed=17; failed=0; seconds=126,6
```

The suites assert the [stable diagnostic codes](docs/DIAGNOSTICS.md) of #81
rather than message texts.

The suites rewrite inputs, outputs and Params and restore them afterwards: run
them in a development workbook.

---

<a id="how-a-run-works"></a>

# 🔄 How a run works

```text
Params ─┐
        ├─► validate ─► trades ─► hedging sets ─► asset-class ─► netting set
NettingSets              │          and buckets     add-ons         EAD
Trades ─┘                │                                           │
                         ▼                                           ▼
                      Checks                         Results · HedgingSets
                 (errors, warnings,                  Buckets · TradeCalc
                  what-if differences)                       │
                                                             ▼
BankNettingSets · BankTrades ─────────────────► Reconciliation · TradeReconciliation
                                                             │
                                                             ▼
                                                  Export evidence (CSV)
```

1. **Parameters.** Reporting date and currency, regime, supervisory factors,
   correlations, option volatilities and FX rates are read from Params through
   named ranges. A value outside its range, a missing reporting date or
   currency, or a broken name stops the run; a missing numeric parameter takes
   its regulatory default with a warning.
2. **Netting sets.** Margining, collateral, threshold, MTA, clearing role and
   MPOR inputs are read and checked, and so is the optional counterparty
   sector (FINREP: `CB`, `GG`, `CI`, `OFC`, `NFC`, `HH`), which no SA-CCR
   rule uses.
3. **Trades.** Each trade gets its dates in years (S, E, M, T), adjusted
   notional, supervisory delta, maturity factor and effective notional. An
   invalid trade is excluded with all its reasons.
4. **Aggregation.** Trades are grouped into hedging sets and buckets; add-ons
   are aggregated per asset class with the regime's correlations.
5. **Exposure.** RC, multiplier, PFE and EAD per netting set, with the cap for
   margined netting sets. A netting set with a rejected trade or an invalid
   input reports `INCOMPLETE` or `INVALID` and no EAD.
6. **Reconciliation and evidence.** Bank figures, when entered, are compared
   with Results and TradeCalc, and **Export evidence** writes the run to a CSV
   file ([details](#3-run)).

Steps 3 to 5 in one picture: each trade is assigned to its netting set, asset
class and hedging set, then the figures are aggregated back from the trade to
the exposure value (select it to open it full size):

<p align="center">
  <a href="docs/assets/SACCR_aggregation.svg">
    <img width="100%"
         alt="How SA-CCR aggregates a netting set: trades are assigned to a netting set, an asset class (IR, FX, CR, EQ, CO and, under CRR only, OT) and a hedging set; each trade's adjusted notional, supervisory delta and maturity factor give its effective notional, which is netted within the hedging set (by maturity bucket for interest rates, by entity for credit and equity, by commodity type) and multiplied by the supervisory factor; within each hedging set, credit and equity entities and commodity types are combined with their correlations; every asset class sums its hedging-set add-ons, and the asset classes add up to the aggregate add-on, the PFE and EAD = 1.4 x (RC + PFE)"
         src="docs/assets/SACCR_aggregation.svg">
  </a>
</p>

| Sheet | Role |
| --- | --- |
| `Cover` | The front page the workbook opens on (#1038): the version, the reporting date, currency and regime, the time, EAD and netting sets of the last run, links to Home, the Dashboard, Reports and README, and the entity and classification typed for the printout; formulas only, so it reads the same with macros disabled, when a line says the commands need them |
| `Home` | Start page: what the workbook does, the steps of a run and a link to every sheet |
| `Params` | Run parameters, supervisory-factor table, FX rates as the market quotes them: units of the currency per 1 unit of the reporting currency, such as EUR/USD 1.16 with EUR as reporting currency, an amount being divided by its rate (#725) |
| `Counterparties` | Counterparty input (#831): ID, name, report category, intragroup flag, internal EAD limit, LEI, national code and country, which a netting set names in the Counterparty ID column of NettingSets. No SA-CCR rule reads it; **Run SA-CCR** and **Validate inputs** check it: an invalid field is an ERROR line on Checks (`CP-*`), a netting set naming an ID that is not on the sheet a WARNING (`NS-COUNTERPARTY-UNKNOWN`) and a counterparty that no netting set names an INFO line (`CP-NO-NETTING-SET`), with a `REF-SUMMARY` line for each reference between the input sheets that does not hold together (#864); none of them changes an EAD. The Counterparty ID column of NettingSets offers the IDs of this sheet, and NettingSetID on Trades those of NettingSets, a value outside the list being kept with a warning. Sheet help on the Ribbon explains the columns; the Country column offers the ISO 3166-1 codes of the hidden `Lists` sheet (#863) |
| `NettingSets` · `Trades` | Inputs |
| `Import_NettingSets` · `Import_Trades` | CSV staging: a file's records as text, to check and correct before they replace the inputs |
| `Dashboard` | The last run in one page: EAD, RC and PFE per regime, netting sets and trade legs, EAD by counterparty sector and clearing role, add-on by asset class, the ten largest netting sets and the concentration, the maturity profile, data quality, reconciliation and the path from notional to EAD, with their charts; each regime apart ([contract](docs/workbook/DASHBOARD.md)) |
| `Reports` | The reports of the last run, one view at a time (#833): **Overview**, **Counterparty type**, **Top 10**, **Limits** and **Netting set**, chosen in the bar of tabs under the title; the other views' columns are hidden, so the report always sits under the bar. Each view shows a placeholder until its issue fills it (#834–#838); the layout is in [`docs/workbook/REPORTS.md`](docs/workbook/REPORTS.md) |
| `Results` | One row per netting set: RC, add-ons by asset class, multiplier, PFE, EAD, MPOR, cap flag, status; a TOTAL row per regime over its `VALID` netting sets; run summary and stale-result indicator |
| `Limits` | The EAD of each counterparty against its internal limit and the three levels of Params (#837): a summary per status, then the counterparties from the most critical (`ESCALATION`, `BREACH`, `EARLY WARNING`, `INCOMPLETE`, `OK`, `NO LIMIT`) with utilisation, headroom and a note; written by every run |
| `HedgingSets` · `Buckets` | Effective notionals and add-ons per hedging set and bucket |
| `TradeCalc` | Every trade-level quantity, or the reasons a trade was excluded |
| `Checks` | Errors, warnings and what-if differences |
| `RunHistory` | The recorded totals of chosen runs (#832): one row per reporting date and regime with EAD, RC, PFE, the netting sets and legs they cover, the input fingerprint and the time of the record; written by **Record run** and **Import RunHistory file** only, never typed, and left as it is by **Clear outputs** |
| `ResultsHistory` | The netting sets of the recorded runs (#1011): one row per reporting date, regime and VALID netting set with the counterparty, its report category and intragroup flag at the time of the record, margined or not, RC, PFE, EAD, the six add-ons and the input fingerprint; its rows add up to the RunHistory row of their date and regime; written by **Record run** and **Import ResultsHistory file** only, never typed, and left as it is by **Clear outputs**. Above 40,000 rows Record run and an import warn; the file holds at most 50,000 |
| `BankNettingSets` · `Reconciliation` | A bank's own figures per netting set, and their comparison with Results |
| `BankTrades` · `TradeReconciliation` | The same per trade leg, against TradeCalc |
| `ReconSummary` | One row per measure of the two reconciliation sheets: rows shown, results, and over the rows compared (MATCH and DIFFERENCE) the sums of the bank's and the calculator's amounts, the sum and the largest of the absolute differences, following the filters |
| `C_34.02.a(0001)` · `C_34.02.a(0002)` · `C_34.02.b(0001)` · `C_34.02.b(0002)` · `C_34.03(0001)` · `C_34.03(0002)` · `C_34.06` · `C_34.10` | The COREP C 34 templates laid out as the EBA lays them out, with their row and column codes: white cells for a run to fill, orange cells waiting for the issue they name (#850, #851), grey cells not filled with the reason in a note; empty until the run writes them (#666, [specification](docs/corep/C34.md)) |
| `Calculator` | One trade in its own netting set, entered on the sheet, worked out step by step under the CRR and Basel CRE52 side by side, from the notional in the reporting currency to the EAD (#848): Excel formulas only, reading Params as the engine does, so it works with macros disabled and changes as you type; the Trade check, Netting set check and Status rows show `OK`, or `Rejected` when a regime gives no figure, with the reason beside the check that fails, in the Rule and reference column, and a credit sub-class of one regime is read as its equivalent row in the other. CCP netting sets and several margin agreements are not covered |
| `TestCatalogue` · `FormulaTest` | Reference-test catalogue; worksheet-function examples, with a seed, a range table and buttons to randomize their inputs reproducibly |
| `Basel_vs_CRR` | The two regimes side by side |
| `README` | In-workbook guide: conventions, methodology summary, worksheet functions and the reference card; the last tab |

The Dashboard gives the last run in one page, each regime apart:

<p align="center">
  <img width="90%"
       alt="Dashboard after a run of the demonstration portfolio: cards for EAD, RC and PFE per regime and the share of the ten largest netting sets, the run and its fingerprint, the key figures per regime, the counts, the units, and EAD by counterparty sector with its chart"
       src="docs/assets/SACCR_Dashboard.png">
</p>

<details>
<summary><b>Dashboard</b>: the tables and charts below the first page</summary>

<br>

<p align="center">
  <img width="90%"
       alt="Dashboard after the same run, lower part: the further tables per regime with their bar charts"
       src="docs/assets/SACCR_Dashboard_Charts.png">
</p>

</details>

Reports gives the last run one view at a time, behind a bar of five tabs. With
earlier periods recorded on RunHistory and ResultsHistory by **Record run**,
each view compares the run with the previous period:

<p align="center">
  <img width="90%"
       alt="Reports sheet on the Overview view after two earlier quarters and the current one are recorded: the total EAD, RC and PFE of the CRR netting sets with their change, the chart of the three quarters, EAD by counterparty type, the change against the previous period, the history of the totals and the exposure concentration"
       src="docs/assets/SACCR_Reports_Overview.png">
</p>

<details>
<summary><b>Reports</b>: the Counterparty type, Top 10, Limits and Netting set views, and the two history sheets</summary>

<br>

<p align="center">
  <img width="90%"
       alt="Reports sheet on the Counterparty type view: the share of EAD per counterparty type in a bar chart, and per type RC, PFE, EAD, share and the change against the previous quarter, with the intragroup part of the banks"
       src="docs/assets/SACCR_Reports_CounterpartyType.png">
</p>

<p align="center">
  <img width="90%"
       alt="Reports sheet on the Top 10 view: the EAD of the ten largest counterparties, their share and the EAD of the others, a chart of share and cumulative share, and the ranking with the previous EAD, rank and change"
       src="docs/assets/SACCR_Reports_Top10.png">
</p>

<p align="center">
  <img width="90%"
       alt="Reports sheet on the Limits view: the counts of escalation, breach and early warning, the counterparties per status, and the counterparties with a limit, ranked by utilisation"
       src="docs/assets/SACCR_Reports_Limits.png">
</p>

<p align="center">
  <img width="90%"
       alt="Reports sheet on the Netting set view for NS-GAMMA: RC, PFE and EAD, the add-on by asset class, the margin and cap, the previous periods from ResultsHistory, and the exposure calculation recomputed against the engine with a difference of zero"
       src="docs/assets/SACCR_Reports_NettingSet.png">
</p>

<p align="center">
  <img width="100%"
       alt="RunHistory sheet after three recorded quarters: per reference date and regime, the EAD, RC, PFE, netting sets, trade legs, input fingerprint, time of recording and source"
       src="docs/assets/SACCR_RunHistory.png">
</p>

<p align="center">
  <img width="100%"
       alt="ResultsHistory sheet after the same records: per reference date, regime and netting set, the counterparty, its category, intragroup and margined flags, RC, PFE, EAD and the six add-ons"
       src="docs/assets/SACCR_ResultsHistory.png">
</p>

</details>

Results after a run of the demonstration portfolio: the run summary and
stale-result indicator, RC and the add-ons per asset class, then the
multiplier, PFE, EAD, the cap for margined netting sets and the status, with a
TOTAL row per regime:

<p align="center">
  <img width="100%"
       alt="Results sheet after a run, left part: one row per netting set with regime, margining, trade count, MPOR, V, C, RC, add-ons by asset class, aggregate add-on and multiplier, and TOTAL CRR and TOTAL BCBS rows"
       src="docs/assets/SACCR_Results_AddOns.png">
</p>

<p align="center">
  <img width="100%"
       alt="Results sheet after a run, right part: PFE, alpha, margined EAD, unmargined cap, EAD, cap applied, the basis of the cap and EAD pre-CRM per netting set; the two INCOMPLETE netting sets, whose trades were rejected, are shaded"
       src="docs/assets/SACCR_Results_EAD.png">
</p>

The demonstration portfolio enters dates as calendar dates over 365 days a
year, so `BCBS-EX3` shows 5,405 against the 5,406 printed in CRE99: its WTI
trade has M = 0.7507 rather than the printed 0.75. The regression case enters
exactly 0.75 years and matches 5,406
([details](docs/assets/README.md)).

Checks lists every trade the run rejected, with its row and reason, and every
netting set whose EAD is withheld as a result:

<p align="center">
  <img width="100%"
       alt="Checks sheet after the demonstration run: six ERROR lines, four for the three trades excluded, with their Trades row and reason, and two for the netting sets whose EAD is withheld, and INFO lines on the counterparties: one that no netting set names, the summary of the references between the input sheets, and a limit of zero"
       src="docs/assets/SACCR_Checks.png">
</p>

Limits compares the EAD of each counterparty with its internal limit on
Counterparties, at the three levels of Params:

<p align="center">
  <img width="100%"
       alt="Limits sheet after the demonstration run: the count and EAD per status, then each counterparty with its category, netting sets, EAD, limit, utilisation, headroom and status; Delta Industries is EARLY WARNING, with a limit of zero"
       src="docs/assets/SACCR_Limits.png">
</p>

A run also fills the COREP C 34 sheets, laid out as the EBA templates:

<p align="center">
  <img width="100%"
       alt="COREP sheet C 34.02.a, z-axis 0001, all CCR exposures: the SA-CCR row filled by the run with the number of counterparties and transactions, notional amounts, market values, margins, RC, PFE and exposure values; the cells of the other methods wait for their issues"
       src="docs/assets/SACCR_Corep_C34_02a.png">
</p>

<details>
<summary><b>Calculation detail</b>: TradeCalc, HedgingSets and Buckets</summary>

<br>

<p align="center">
  <img width="100%"
       alt="TradeCalc sheet, left part: per trade, netting set, asset class, status, hedging set, bucket, effective supervisory factor, notional and MtM in reporting currency, S, E, M, T, supervisory duration, adjusted notional and supervisory delta"
       src="docs/assets/SACCR_TradeCalc_Inputs.png">
</p>

<p align="center">
  <img width="75%"
       alt="TradeCalc sheet, right part: per trade, adjusted notional, supervisory delta, unmargined and margined maturity factors, effective notionals, IR bucket, stand-alone add-on, lambda and regime"
       src="docs/assets/SACCR_TradeCalc_AddOns.png">
</p>

<p align="center">
  <img width="100%"
       alt="HedgingSets sheet: per netting set and hedging set, the IR maturity-bucket effective notionals D1 to D3, systematic and idiosyncratic components, hedging-set add-on, unmargined add-on, basis and supervisory factor"
       src="docs/assets/SACCR_HedgingSets.png">
</p>

<p align="center">
  <img width="85%"
       alt="Buckets sheet: per netting set, hedging set and maturity bucket, entity or commodity type, the trade count, supervisory factor, correlation, effective notionals and entity add-ons, unmargined and margined"
       src="docs/assets/SACCR_Buckets.png">
</p>

</details>

<details>
<summary><b>Reconciliation</b>: bank figures on BankNettingSets, compared on Reconciliation and summed on ReconSummary</summary>

<br>

<p align="center">
  <img width="100%"
       alt="BankNettingSets sheet: the buttons Import CSV, Export CSV template and Clear bank figures, the amount scale, absolute and relative tolerance, and the bank's EAD for BCBS-EX1 and BCBS-EX3 and a row for an unknown netting set, each with its comment"
       src="docs/assets/SACCR_BankNettingSets.png">
</p>

<p align="center">
  <img width="100%"
       alt="Reconciliation sheet: tiles with the counts of each result, the measure shown (EAD) and the sums of the two rows compared, 5,869.47 for the bank and 5,974.09 for the calculator; the bank's EAD for BCBS-EX1 is a MATCH, for BCBS-EX3 a DIFFERENCE of 104.62 (1.9740%, beyond the relative tolerance of 1%), an unknown bank netting set is MISSING IN CALCULATOR, and every other netting set is NOT IN BANK FILE, each with its note"
       src="docs/assets/SACCR_Reconciliation.png">
</p>

<p align="center">
  <img width="100%"
       alt="ReconSummary sheet: one row per measure of the two reconciliations, with the rows shown, the count of each result and, over the rows compared, the sums of the bank's and the calculator's amounts and the sum and the largest of the absolute differences"
       src="docs/assets/SACCR_ReconSummary.png">
</p>

</details>

<details>
<summary><b>Input sheets</b>: the README guide, Counterparties, NettingSets, Trades and Params with its supervisory-factor table (yellow cells are inputs)</summary>

<br>

<p align="center">
  <img width="100%"
       alt="README sheet in the workbook: the seven How to use steps (enable macros, parameters, netting sets, trades, run, review, regime) and the sign and input conventions for direction, sub-class, risk factor, notional, dates, nature and options"
       src="docs/assets/SACCR_README_sheet.png">
</p>

<p align="center">
  <img width="100%"
       alt="Counterparties sheet: one row per counterparty with its name, report category, intragroup and investment-firm flags, internal EAD limit, LEI, national code, country and comment"
       src="docs/assets/SACCR_Counterparties.png">
</p>

<p align="center">
  <img width="100%"
       alt="NettingSets sheet: the five CRE99 examples and further illustrative netting sets, with margining, clearing role, MPOR, collateral and regime override columns"
       src="docs/assets/SACCR_NettingSets.png">
</p>

<p align="center">
  <img width="100%"
       alt="Trades sheet: one row per trade leg with netting set, asset class, sub-class, risk factor, instrument, direction, option type, nature, notional, MtM and dates"
       src="docs/assets/SACCR_Trades.png">
</p>

<p align="center">
  <img width="62%"
       alt="Params sheet: reporting date and currency, alpha, multiplier floor, MPOR floors, IR correlations, default regime and CRR lambda thresholds, each with its CRE52 or CRR reference"
       src="docs/assets/SACCR_Params.png">
</p>

<p align="center">
  <img width="100%"
       alt="Params sheet, supervisory-factor table: per SF_Key the asset class, category, supervisory factor, correlation, supervisory option volatility, commodity hedging set, the regimes it applies to and its CRE52 or CRR reference; the climatic commodity and other-risk rows apply under CRR only"
       src="docs/assets/SACCR_Params_Supervisory.png">
</p>

</details>

---

<a id="regimes"></a>

# ⚖️ Regimes

EU CRR is the baseline and the default; Basel CRE52 is implemented as the
differences from it. The regime is set on Params and can be overridden per
netting set, and every result reports the regime it used.

The toolkit supports two regimes: `CRR` (default, binding for EU institutions)
and `BCBS` (Basel CRE52). The Basel regime does not replace the CRR. It shows
the effect of the EU-specific deviations, traces results back to the
international standard, and supports Basel monitoring exercises and non-EU
group entities. See
[Why two regimes](https://github.com/danielep71/K-SACCR/wiki/Basel-vs-CRR#why-two-regimes).

| Topic | EU CRR | Basel CRE52 |
| --- | --- | --- |
| Asset classes | Six, with other risks (Art. 277(1)(f), 280f; 8%) | Five (CRE52.72); other-risk trades are rejected |
| Commodity hedging sets | Adds climatic conditions (Art. 277a(1)(e); 18%) | Energy, metals, agricultural, other |
| Single-name credit factor | By credit quality step (Art. 280c(5)); ratings are rejected | By rating AAA to CCC (CRE52.72); credit quality steps are rejected |
| IR and commodity option delta | Lambda shift of `CRR-RTS` Art. 5 | CRE52.40 |
| IR maturity bucket 1 | End date up to and including 1 year (Art. 280a(3)) | Under 1 year (CRE52.57(3)) |
| IR aggregation across buckets | Formula with offsets only (Art. 280a(3)) | With offsets, or sum of absolutes (CRE52.57(5)) |

The [regime differences](docs/methodology/README.md#regime-differences) table
gives the locators and test cases of each row; the `Basel_vs_CRR` sheet shows
them in the workbook.

<details>
<summary><b>In the workbook</b>: the Basel_vs_CRR sheet</summary>

<br>

<p align="center">
  <img width="100%"
       alt="Basel_vs_CRR sheet, first 11 comparison rows: for each area the Basel CRE52 rule, the EU CRR rule, whether they differ, the effect on the numbers, the workbook treatment, the tests that cover it and the source check"
       src="docs/assets/SACCR_Basel_vs_CRR.png">
</p>

</details>

---

<a id="validation"></a>

# ✅ Validation

## Evidence classes

| Class | Meaning | Used for |
| --- | --- | --- |
| `published` | Printed in Basel CRE99 (BCBS 279 Annex 4a), checked against the text | T01–T14: validates Basel rules |
| `independent` | Computed by an external implementation by another author, registered as a source: the R package `SACCR` 3.4 (`IMPL-R-SACCR`) | The eight `rsaccr-portfolio-*` cases, two of them on 250 business days of the TARGET calendar: validates CRR rules (#100, #352, #721) |
| `illustrative` | A derivation separate from the code under test, a hand calculation or a format example | Every other expected value; never counted as validation |
| `production-reconciliation` | A comparison with a bank's production SA-CCR engine on the bank's own portfolio, recorded in an issue without naming the bank or publishing its data | #667: validates the CRR rules a real portfolio exercises |

The `independent` values come from the R package `SACCR` 3.4, an external
implementation registered as a source. On a synthetic portfolio of 40
netting sets and 384 trades in every asset class, a workbook run agreed with
it on every figure of 37 netting sets; the 13 differences in the other three
come from the package (its commodity add-on and its multiplier with posted
collateral). Six of the agreeing netting sets, which together cover every
asset class, options, and margined netting sets with threshold, MTA and NICA,
are test cases of class `independent` (#100, #352). No independent review is
required; the project has no separate reviewer.

## Production reconciliation (CRR)

K-SACCR has been compared with a bank's production SA-CCR engine on the
bank's portfolio, under the CRR, at the reporting date of 30 June 2026
([#667](https://github.com/danielep71/K-SACCR/issues/667)):

- **Portfolio:** about 900 netting sets, margined and unmargined, some
  client-cleared, and about 4,300 trades in about 39,000 legs.
- **Products:** interest-rate, inflation and OIS swaps; caps and floors
  decomposed into caplets and floorlets; bond options and futures; FX forwards,
  swaps and options; equity options.
- **Comparison:** netting set by netting set (EAD, RC, PFE, add-on by asset
  class, multiplier) and trade by trade (supervisory duration, delta,
  maturity factor, bucket).
- **Result:** every difference is traced. The day-count convention (business
  days of 252 a year at the bank, calendar days of 365 and 250 business days in
  K-SACCR by default; K-SACCR now also offers business days over 252 or 250) explains those of the add-ons; the remaining ones come from
  treatments of the comparison engine. No defect was found in K-SACCR.
- **Not covered:**
  - the cap of margined netting sets;
  - credit, commodity and other risks;
  - CDO, basis and volatility transactions, settled-to-market trades;
  - every rule under BCBS.

  The [traceability table](docs/methodology/README.md#traceability) gives the
  status of each rule.

The bank, its engine and its data are confidential and are not in the
repository. The evidence is a check at one date; it complements the
reproducible cross-check with the registered R package `SACCR` (#100)
([evidence policy](docs/methodology/TEST_CASES.md#production-reconciliation)).

## Published CRE99 examples

| Example | Published values checked | EAD (USD) |
| --- | --- | ---: |
| 1 · interest-rate swaps and a swaption | Adjusted notional, option delta, IR add-on | 569,000 |
| 2 · credit derivatives | Multiplier | 381,000 |
| 3 · commodity forwards | — | 5,406,000 |
| 4 · IR and credit, one netting set | Replacement cost, aggregate add-on | 936,000 |
| 5 · margined, weekly remargining | MPOR 14 business days, aggregate add-on, multiplier | 1,879,000 |

## Test suites

| Suite | Covers | Cases | Checks |
| --- | --- | ---: | ---: |
| `TEST_Harness` | Worksheet-function regression with a completeness and cleanup verdict | 4 | 6 |
| `TEST_Formulas` | Domain and Excel-error contract of every worksheet function, and the engine's calendar against `SACCR_BusinessDays` | 12 | 149 |
| `TEST_MainState` | Excel state, stale-result detection, failure paths of the workbook macros, the output-table names, the workbook protection, Restore regulatory parameters, the Ribbon's states, the navigation bar toggle, the refusal of a dirty workbook and Download prices from both sources and the rebase of the FX table and the filter buttons of the output sheets, and the text hash that every fingerprint uses, and the lambda format of the commodity rows of TradeCalc, and the text of the progress indicator and when it is written, and the views of the Reports sheet (#833) | 53 | 839 |
| `TEST_Cases` | The numerical cases, generated from `tests/fixtures/` and `tests/expected/` | 41 | 261 |
| `TEST_InputValidation` | Rejection of malformed inputs and the input conventions, FX conversion in several currencies included, and the counterparty input (#831, #863, #873), the COREP C 34 run checks (#903, #873) and the references between the input sheets with their drop-downs (#864) | 221 | 421 |
| `TEST_Aggregation` | Row-order independence, offsets and a mixed clearing population | 12 | 15 |
| `TEST_Invariants` | Relations every result must satisfy | 5 | 26 |
| `TEST_Calculator` | The Calculator sheet against the engine (#848): one trade alone in its netting set per asset class, options, a CDO tranche, basis and volatility trades, a trade settled to market, margined and unmargined netting sets with each clearing role, the MPOR floors and override, the unmargined cap and closing days of the Params table, under each regime: the status, RC, add-on, multiplier, PFE and EAD within a relative 1e-9, and the trades one regime rejects | 30 | 170 |
| `TEST_Reconcile` | Netting-set and trade-leg reconciliation, the evidence export and the CSV templates, and Clear bank figures, which gives the cleared rows their height back, and Record run with the RunHistory and ResultsHistory files, and the summary tiles of both reconciliation sheets and ReconSummary after a run and Clear outputs in manual calculation (#1096) | 30 | 390 |
| `TEST_CsvReader` | The VBA CSV reader against every fixture, case, portfolio case, staged case and context case the reference implementation pins | 174 | 486 |
| `TEST_Import` | Loading a CSV file into the staging sheets: text kept as written, findings, edits, failure and the live sheets left alone; validating them: findings on Checks with links and marks, corrections and repeated validation, the evidence export refused, error values, the rules against Params, whether a validation is still current and the OUT OF DATE status; committing them: refusals, failures put back and verified, typed values, a sheet left alone and the button in silent mode; the CSV line locked and the staged values unlocked, the committed input sheets protected; formula inputs recalculated in manual calculation; a formula below the data inside the commit; committed rows run as the same rows typed by hand; what a commit leaves of the Excel settings and of the results, also when its cleanup fails; the import specification saved byte for byte, an existing file refused or replaced, failed writes leaving it as it was, and its example files validating together; the Excel settings after a load and a validation, live Trades and FX changes after a validation, a 15-digit notional, netting sets committed alone with a header-only Trades file, the counterparty sector committed from a version 2 file and left blank by a version 1 file, and the output tables of committed rows against the same rows typed by hand, and the format and height of committed rows below the template's formatted ones; clearing a staging sheet back to the template's empty one after a load, after a commit and when empty, leaving the input sheets, the run and the outputs alone, and refused in silent mode and while an operation runs | 44 | 281 |
| `TEST_FormulaRandom` | The FormulaTest sheet at scale: 1,000 reproducible random draws of each range set and draws at and around its branch points, each judged by the sheet's own comparison; the shipped inputs restored, a seed replayed, an unusable range table refused, no volatile function, a perturbed Expected caught and the sheet put back | 19 | 47 |
| `TEST_Dashboard` | The Dashboard after a run: every block against the figures computed from Results, TradeCalc, Checks, NettingSets and the reconciliation sheets, on the demonstration portfolio, on both regimes with netting sets in and out of the money, holding collateral and invalid, and on a netting set with no trade; the reading of the path from notional to EAD; Clear outputs, a failed run and an edited input | 6 | 70 |
| `TEST_Corep` | The COREP C 34 sheets: the figures of the reference portfolios of `tools/test_corep.py` (C 34.02.a on both z-axes, the rows of C 34.03, the ranking and codes of C 34.06, a transaction with legs in two asset classes, the independent portfolio of #903, the detailed OFC sector of C 34.06 by the investment-firm flag of #873, its CCP type by a QCCP flag written as TRUE or 0 (#933), the CMV of credit and equity netted per single-name or multi-name sub-set of #912, a hedging set shared by a single-category and a multi-category trade and the EBA rules of C 34.03 of #922), the targets and the completeness indicator; after a run of the demonstration portfolio, every filled cell at the cell its codes name, C 34.02.a and C 34.03 against Results, every active EBA rule of C 34.03 on the sheet, C 34.06 ranked and covering every linked netting set, the cells waiting for #850 and #851 untouched, the indicator and the status formula; Clear outputs and a failed run | 10 | 30 |
| `TEST_Report` | The formatted run report: the text a PDF writes for amounts, ratios, counts and dates, the examples of `docs/workbook/report.json`, whatever the regional settings; a reconciled figure in the format of its measure; a value in the format of its cell; Checks by code; the refusals of Export evidence, a Dashboard changed after the run and a recalculation that never finishes; an XLSX read back from its file with its sheets in order, values only, no link and no macro, and the figures of the run; a trade reconciliation in the XLSX with the ratio format on the rows of a ratio measure and column A wrapped only on rows with more than one value (#1055); a PDF with the Dashboard's charts; a failure before the save, during the replacement and on a read-only file, each leaving the older report as it was; the results still current afterwards | 6 | 61 |
| `TEST_ReportViews` | The Overview of the Reports sheet (#834): the EAD, RC and PFE of the default regime's TOTAL row of Results, or of the first TOTAL row, equal to the Dashboard's key figures; no change and no trend without an earlier period on RunHistory; the change, as an amount and a share, and the history against one row and against twelve rows among a duplicate date, another regime and rows of the same and of a later date, with the chart reading only the rows filled; Record run and an import refreshing it; Clear outputs, a failed run and an import without results leaving no figure; an edited input showing it out of date; `CORE_Engine.ReportOverview` on a previous total of zero, rows without a valid date and a history too short; no row left on RunHistory or ResultsHistory after the suite. The Counterparty type view (#835): RC, PFE, EAD and share of each counterparty type against the netting sets of Results and the Overview's total, with an intragroup bank, a bank without the flag, three netting sets not classified (no counterparty ID, an unknown ID, no category), an empty category and a second regime; both charts reading the table; the change against ResultsHistory with and without the previous period's netting sets, refreshed by Record run, each netting set in its recorded category; the status out of date; `CORE_Engine.ReportCounterpartyType` and `ReportCounterpartyTypeChange` without a sheet. The Top 10 view (#836): the counterparties ranked by EAD against the netting sets of Results, one with two netting sets, a tie ordered by identifier, a netting set without a counterparty ID and one with an unknown ID, a second regime, fewer than ten counterparties; the shares, the summary against the Overview's EAD, the Overview's table Exposure concentration and the chart; the previous EAD and rank with and without the previous period's netting sets on ResultsHistory, refreshed by Record run; the status out of date; `CORE_Engine.ReportTop10` and `ReportTop10Change` without a sheet. The Limits sheet and view (#837): each status at, just above and just below its level, a limit of zero, no limit, a limit that is not usable, netting sets that are not VALID, the order of the rows, the summary, netting sets with no ID or an unknown one, levels that are not valid, the lines on Checks, the table and cards of the Reports view, and both emptied by Clear outputs. The views as one piece (#839): a sequence of clicks and repeated clicks with every view filled, after each the view's columns, widths, shapes and tab, the bar, the navigation bar, no chart outside its block or over another and no figure changed; the reconciliations of the views with one another, Results and the Limits sheet; the Netting set view of every VALID netting set of the demonstration portfolio against its Results row, in each regime (#838); each view stating what is missing with Counterparties, the limits and both histories empty | 25 | 154 |
| `TEST_Buttons` | The sheet buttons (#928): no Help button on any sheet, the help being on the Ribbon (#988), the command buttons of each sheet with their macros, all bound to this workbook; the pressed look of every button and its release; simulated clicks, in silent mode, of Clear outputs, of the commands that ask first, which refuse and change nothing, of Validate staging, of the navigation-bar triangles, of the tabs of the Reports sheet (#833), of the FormulaTest buttons, and Sheet help of the Ribbon on every sheet, each leaving the Excel settings as they were; a cell changed during a press keeps the workbook marked as changed (#956) | 11 | 32 |
| **Total** | | **703** | **3438** |

The harness counts assertions as its checks. The counts are those of 64-bit
Excel; on 32-bit, `TEST_Formulas` skips two `LongLong` checks (147).

<details>
<summary><b>In the workbook</b>: TestCatalogue and FormulaTest</summary>

<br>

<p align="center">
  <img width="100%"
       alt="TestCatalogue sheet: 28 reference tests with area, source, source status, regime, the output cell read, expected value, tolerance, engine value, difference and PASS; summary 28 passed, 0 failed"
       src="docs/assets/SACCR_TestCatalogue.png">
</p>

<p align="center">
  <img width="100%"
       alt="FormulaTest sheet: unit tests of the SACCR_ worksheet functions, each with its inputs, the value recomputed with Excel's own functions, the function's value, the relative difference, PASS and the CRE52 or CRR rule"
       src="docs/assets/SACCR_FormulaTest.png">
</p>

</details>

`python tools/check.py` runs the [static gates](tools/README.md) locally and
in CI, where Ruff, mypy and actionlint run as well. Static checks never stand
in for Excel evidence; the [Excel evidence record](docs/EXCEL_EVIDENCE.md) defines what a run must show,
suite by suite, and `tools/check_excel_evidence.py` validates a record against
the exact commit it claims.

---

<a id="worksheet-functions"></a>

# 🧩 Worksheet functions

The supported API is the `SACCR_Formulas` module, listed with its signatures
in [`docs/PUBLIC_API.txt`](docs/PUBLIC_API.txt). An invalid input returns an
Excel error (`#NUM!`, `#VALUE!` or `#REF!`) instead of a misleading number.

| Function | Returns | Reference |
| --- | --- | --- |
| `SACCR_SupervisoryDuration(S, E, [FloorYears])` | Supervisory duration | CRE52.34; CRR Art. 279b |
| `SACCR_MaturityFactor(M, [Margined], [MPOR_BD], …)` | Maturity factor | CRE52.48–53; CRR Art. 279c |
| `SACCR_OptionDelta(P, K, T, Vol, IsCall, IsBought, [Lambda])` | Supervisory delta of an option | CRE52.40; CRR Art. 279a |
| `SACCR_LambdaCRR(P, K, IsInterestRate, [Threshold])` | CRR lambda shift | `CRR-RTS` Art. 5 |
| `SACCR_CDODelta(A, D, IsLong)` | Supervisory delta of a CDO tranche | CRE52.41 |
| `SACCR_IREffectiveNotional(D1, D2, D3, [Rho12], [Rho23], [Rho13])` | IR effective notional across buckets | CRE52.57 |
| `SACCR_FactorAggregation(AddOns, Rhos)` | Single-factor aggregation | CRE52.61, .66, .70 |
| `SACCR_Multiplier(VminusC, AddOn, [FloorPct])` | PFE multiplier | CRE52.23; CRR Art. 278(3) |
| `SACCR_ReplacementCost(V, C, [Margined], [TH], [MTA], [NICA])` | Replacement cost | CRE52.10, .18; CRR Art. 275 |
| `SACCR_BusinessDays(StartDate, EndDate, [Holidays], [UseTarget], [WeekendMask])` | Business days between two dates on the EUR TARGET calendar, with an optional table of closing days (the first date excluded, the last included) and an optional weekend mask (#892) | ECB TARGET closing days; `docs/methodology/README.md` |
| `SACCR_WeekendMask([Mask])` | The days of the weekend as a 7-bit number, Monday 1 to Sunday 64 (96 = Saturday and Sunday), from a number or day names such as `FRI,SAT` (#892) | The convention of K-PRICING's `KPR_Cal_IsWeekend` |
| `SACCR_NormCDF(x)` | Standard normal distribution | — |

Everything in `src/core/` is internal and may change without notice.

---

## 📦 Repository structure

```text
src/     engine (core/), worksheet functions (modules/), template and sheet macros (workbook/)
tests/   test modules, fixtures and expected results
docs/    methodology, evidence record, governance, house style, images
tools/   static checks, case generator, VBA synchronizer and exporter
```

The full layout and its rules are in
[`docs/REPOSITORY_STRUCTURE.md`](docs/REPOSITORY_STRUCTURE.md).

---

<a id="requirements"></a>

# 💻 Requirements

Desktop Excel for Windows: the [supported hosts](INSTALLATION.md#supported-hosts)
and the VBA references are listed in `INSTALLATION.md`.

---

<a id="limitations"></a>

## ⚠️ Known limitations

- **Released versions only are stable.** Behaviour on the
  [active release branch](docs/GOVERNANCE.md#branches) can change until the
  next release; use the `v1.3.6` tag or its workbook for stable results.
- **No public release after 1.3.6.** Corrections and the milestones of the
  [roadmap](#roadmap) are developed privately; this repository does not
  receive them.
- **CRR validation covers what two sources exercise.** The only published
  reference values are Basel examples. The CRR calculation is validated by a
  production reconciliation on a real bank portfolio (#667) and by an
  independent implementation, the R package `SACCR` (#100), which adds
  credit, commodity (without the offset of opposite positions) and other
  risks. The CRR rules neither exercises are tested against illustrative
  values only: the cap of margined netting sets, the offset of opposite
  commodity positions, the climatic commodity hedging set, the lambda shift
  of commodity options, CDO, basis, volatility, settled-to-market trades, the
  MPOR for margin disputes, clearing roles and CCP trade exposures.
- **One leg per FX trade.** The notional is the leg the user enters; choosing
  the leg when both are foreign is the user's.
- **FX options use a fixed quote order.** An FX option is rejected unless its
  pair follows the ranking EUR, GBP, AUD, NZD, USD, CAD, CHF, JPY (USD/JPY, not
  JPY/USD), because the two orders give different deltas (CRE52.59 FAQ1). Two
  currencies outside the ranking are ordered alphabetically, which may differ
  from local market practice.
- **Not supported:** digital options (#120), the optional reductions for sold
  options and sold credit protection, several margin agreements in one netting
  set, the 1904 date system, and the simplified SA-CCR and OEM (planned,
  v1.5.0 and v1.7.0). SFTs, CVA risk, risk-weighted assets and default-fund
  contributions to a CCP are outside K-SACCR (see the [roadmap](#roadmap)).
- **CSV import replaces whole sheets.** A commit replaces `NettingSets`,
  `Trades` or both with the staged rows of a `VALID` validation: there is no
  incremental merge or update by key, rows with findings are never committed,
  and nothing is calculated until **Run SA-CCR**. The files must follow the
  [CSV contract](docs/csv/CSV_CONTRACT.md); other dialects, such as Excel's own
  CSV save in a decimal-comma locale, are rejected.
- **Large portfolios.** 500,000 legs calculated in under two minutes on the
  supported host; the whole Run SA-CCR takes 90.6 s at 100,000 legs and the
  `.xlsx` report 47.5 s (#1055). The dropdowns and validation of the input sheets cover rows
  5 to 100,004 on `Trades`, 5 to 10,004 on `NettingSets` and 5 to 204 on
  `Counterparties`, and a used range inflated far below the data slows every
  run ([portfolio size](INSTALLATION.md#portfolio-size), #291).
- **Windows desktop Excel only.**

The full list is in the
[support matrix](docs/methodology/README.md#support-matrix).

---

<a id="roadmap"></a>

## 🗺️ Roadmap

K-SACCR calculates the risk-based SA-CCR exposure value. The CRR uses that
value, or the same method with its own adjustments, well beyond counterparty
credit risk; the diagram shows where, and which part K-SACCR covers. Its
milestones stay with the derivatives exposure value and the workbook that
produces it.

<p align="center">
  <a href="docs/assets/SACCR_uses_in_CRR.svg">
    <img width="100%"
         alt="Where SA-CCR is used in the EU CRR: counterparty credit risk, exposures to CCPs and large exposures take the risk-based exposure value, and so does CVA risk; the leverage ratio and the output floor recalculate SA-CCR with their own adjustments; with the part K-SACCR covers in each"
         src="docs/assets/SACCR_uses_in_CRR.svg">
  </a>
</p>

The plan below shows each released version on its release date and each
planned one up to its
[milestone](https://github.com/danielep71/K-SACCR/milestones)'s due date as
of 2026-12-05, the client readiness plan for a bank demonstration in January
or February 2027. The due dates are planning targets, not release
commitments. After 1.3.6 the milestones are developed privately: the plan
shows them for reference, and none of them will be released in this
repository.

```mermaid
gantt
    title K-SACCR release plan (release dates; planned due dates as of 2026-12-29)
    dateFormat YYYY-MM-DD
    axisFormat %b %Y
    todayMarker on
    section Released
    v1.0.0 First supported release           :done, 2026-10-17, 1d
    v1.0.1 Post-release hardening            :done, 2026-10-18, 1d
    v1.0.2 Clearing coverage and CCPs        :done, 2026-10-23, 1d
    v1.1.0 CSV import, staging, protection   :done, v11, 2026-11-05, 1d
    v1.2.0 Excel Ribbon interface            :done, v12, 2026-11-07, 1d
    v1.3.0 Diagnostics, independent validation :done, v13, 2026-11-28, 1d
    v1.3.5 COREP C 34 sheets, examples       :done, v135, 2026-12-08, 1d
    v1.3.6 Limits, Dashboard, benchmark      :done, v136, 2026-12-29, 1d
    section Planned
    v1.4.0 Engine separation, incremental EAD :v14, 2027-02-01, 2027-03-31
    v1.5.0 Simplified SA-CCR                 :v15, after v14, 2027-04-30
    v1.6.0 Exposure analytics                :v16, after v15, 2027-05-31
    v1.7.0 Original exposure method, products :v17, after v16, 2027-09-30
    v2.0.0 Python desktop application        :v20, 2026-12-14, 2027-06-30
    v2.1.0 Standalone Python engine          :v21, 2027-02-01, 2027-06-30
```

| Milestone | Scope |
| --- | --- |
| v1.0.0 | First supported Excel release: the current engine with its evidence |
| v1.0.1 | Post-release hardening: evidence export that keeps the previous file until the new one is written (#312), export bound to its workbook (#313), Results status `EDITED` (#315), troubleshooting (#317), reconciliation error kept (#318), Other Risks in the benchmark (#309), package checks as standing release steps (#308) |
| v1.0.2 | Clearing coverage and CCP completeness: coverage matrix and regulatory contract (#358), listed futures and options across client-clearing roles (#359), settlement and reset inputs (#360), CCP trade exposures (#112), reconciliation evidence and published perimeter (#361) |
| v1.1.0 | CSV import and staging for Trades and NettingSets (#206–#211, #468, #473), workbook protection against accidental edits (#420–#422), and integration/release evidence (#212) |
| v1.2.0 | Excel Ribbon interface (#213–#218), Home landing page (#330), sheet navigation from the Ribbon (#329) and a Restore regulatory parameters command (#357) |
| v1.3.0 | Diagnostics and independent validation: stable Checks codes (#81), independent cross-check (#100, #352), production reconciliation evidence (#667, #668), randomised FormulaTest inputs (#165), counterparty sector (#674), a Dashboard sheet (#675), formatted run report next to the CSV evidence (#259), one shared harness for the suites (#536), accuracy contracts for derived expected values (#537), each regime's credit scale (#659), the FX notional rule in the CSV checks (#678), a navigation bar on every sheet (#615, #620, #664), new screenshots (#616) and the user manual (#686) |
| v1.3.5 | **COREP C 34 sheets** in the workbook (C 34.03, C 34.02, C 34.06, C 34.10; #666), aligned with the EBA instructions (#903, #912, #873). A run fills C 34.03 SA-CCR, C 34.02.a and C 34.06; the simplified SA-CCR and original-exposure-method cells wait for #850 and #851; C 34.02.b and C 34.10 are carried with the reason K-SACCR cannot fill them. **Inputs:** a counterparty input with identifier, category, intragroup flag, internal EAD limit, LEI and country (#831, #863). **Conventions:** NONE and WEEKENDS calendars, a weekend mask and the ACT/ACT denominator (#884, #885, #892), and a default FX table of the 29 ECB currencies (#887). **Examples:** portfolios built from sanitized real data (#847). **Workbook:** a Help button on every sheet, the COREP section of the Ribbon, and pressed-looking buttons (#905, #926, #928) |
| v1.3.6 | Limits and Dashboard: a history of recorded run totals (#832), a Reports sheet with five views behind a bar of tabs: Overview, Counterparty type, Top 10, Limits and Netting set (#833–#839), the referential rules between the input sheets (#864), the single-trade calculator as a sheet of the workbook (#848), and the certified release: the pseudo-real example portfolio completed (#916) and its run times measured and published (#917) |
| v1.4.0 | After the demonstration: engine separated from Excel I/O first (#220), then the business-day date arithmetic left from #328 (advancing a date, the indicative MPOR end date), the regulatory validation matrix (#1023) and the incremental EAD of a candidate trade (#1024) |
| v1.5.0 | Simplified SA-CCR (#107) and its cells of the COREP C 34 sheets (#850) |
| v1.6.0 | Exposure analytics on the separated engine: the explanation of the EAD difference against a bank's engine, driver by driver (#1025), CSA scenarios (#1027) and the movement analysis of the EAD between two dates (#1026) |
| v1.7.0 | Original exposure method (#111) and its cells of the COREP C 34 sheets (#851), then FX quote import (#157), digital options (#120) and the single-trade calculator on the website (#849) |
| v2.0.0 | Python desktop application on the certified Excel/VBA engine, from December 2026: the architecture and the versioned engine contract (#694), a hidden, dedicated Excel instance that runs the workbook (#696), the shell with the workbook's style (#695), runs with the dashboard and results (#698), input screens (#697), a database (#865) and a Windows package (#699). It calculates nothing itself |
| v2.1.0 | Standalone Python engine, from February 2027: the full SA-CCR without Excel, with its own reference tests and a reconciliation of its intermediates and EAD with the workbook's (#450–#459), and the switch of the desktop application to it (#700) |

The [milestones](https://github.com/danielep71/K-SACCR/milestones)
hold the current scope of each release. Securities financing transactions,
risk-weighted assets and capital, default-fund contributions to CCPs and CVA
risk are outside K-SACCR and on no milestone of its roadmap.

### v1.3.0 — Diagnostics and independent validation

Released on 2026-11-28. Delivered: a stable code and field on every Checks line, reported by the silent
entry points (#81); a navigation bar on every sheet that works without
macros (#615), with a Ribbon toggle that hides it for the session (#620)
and its description on the README sheet (#664); a quick, unattended branch
verification for pull requests (#618); one shared lifecycle for the Excel
suites (#536); the R package `SACCR` registered as an independent
implementation, with eight `independent` CRR cases, two on business days (#352, #100, #721); a CRR
production reconciliation recorded as validation evidence (#667, #668); the
derivation and accuracy-contract gates (#537); each regime's own credit
scale (#659); the FX notional rule in the CSV checks (#678); and repository
checks of VBA identifiers, dependency direction and ASCII source (#538),
issue planning dates (#539), labels and pull-request milestones (#540,
#541, #591), workflow pins and runtimes (#542), local and external
documentation links (#592, #649) and the traffic workflow (#593). Delivered
since: the counterparty sector (#674), randomised FormulaTest inputs (#165),
the measured differences of the accuracy contracts (#537), a Dashboard sheet
(#675), a formatted run report (#259) and the rest of the independent
cross-check (#100); then new screenshots (#616), whose wiki page follows
the integration into `main`, and the user manual (#686). The engine
separation (#220) moved to v1.4.0. One calculation rule changed:
since #659, a single-name credit trade on the other regime's scale is
rejected.

---

## 📚 Documentation

| Document | Covers |
| --- | --- |
| [Wiki](https://github.com/danielep71/K-SACCR/wiki) | SA-CCR overview, regulatory sources, worked examples and workbook guide |
| [`docs/methodology/`](docs/methodology/README.md) | Regulatory basis, source register, support matrix, regime differences, parameters, traceability |
| [`docs/methodology/TEST_CASES.md`](docs/methodology/TEST_CASES.md) | Numerical test-case format and evidence classes |
| [`docs/csv/CSV_CONTRACT.md`](docs/csv/CSV_CONTRACT.md) | The CSV input contract, version 7 (NettingSets version 3, Trades version 1, Counterparties version 2, BankNettingSets, BankTrades, RunHistory and ResultsHistory version 1), its blank templates and the import through the staging sheets (since v1.1.0) |
| [`tests/README.md`](tests/README.md) | Test catalogue and suites |
| [`INSTALLATION.md`](INSTALLATION.md) | Developer setup, checks, Excel import, test suites, automation entry points, upgrade and removal |
| [`docs/workbook/`](docs/workbook/RIBBON.md) | The [Ribbon contract](docs/workbook/RIBBON.md), the K-SACCR tab's controls, states and callbacks, and the [workbook protection](docs/workbook/WORKBOOK_PROTECTION.md) |
| [`docs/user-manual/v1.3.6/`](docs/user-manual/v1.3.6/README.md) | Source of the user manual for 1.3.6; its PDF is attached to the 1.3.6 release: the [manual](docs/user-manual/v1.3.6/K-SACCR_v1.3.6_User_Manual.md) of the Reports sheet and its Overview, the RunHistory and ResultsHistory sheets with Record run and their CSV files, the references between the input sheets and their drop-downs, Sheet help on the Ribbon, the K-SACCR tab in eleven groups, COREP C 34.03 under the EBA validation rules and the CSV contract version 7. The 1.0.0, 1.0.1, 1.0.2, 1.1.0, 1.2.0, 1.3.0 and 1.3.5 manuals stay in [`docs/user-manual/v1.0.0/`](docs/user-manual/v1.0.0/README.md), [`docs/user-manual/v1.0.1/`](docs/user-manual/v1.0.1/README.md), [`docs/user-manual/v1.0.2/`](docs/user-manual/v1.0.2/README.md), [`docs/user-manual/v1.1.0/`](docs/user-manual/v1.1.0/README.md), [`docs/user-manual/v1.2.0/`](docs/user-manual/v1.2.0/README.md), [`docs/user-manual/v1.3.0/`](docs/user-manual/v1.3.0/README.md) and [`docs/user-manual/v1.3.5/`](docs/user-manual/v1.3.5/README.md), whose PDF is attached to the [1.3.5 release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.5) |
| [`CONTRIBUTING.md`](CONTRIBUTING.md) | Workflow, commit messages, evidence and pull requests; the review checklist is in the [pull-request template](.github/PULL_REQUEST_TEMPLATE.md) |
| [`docs/REPOSITORY_STRUCTURE.md`](docs/REPOSITORY_STRUCTURE.md) | Profile decision, source layout, public API boundary |
| [`docs/VBA_HOUSE_STYLE.md`](docs/VBA_HOUSE_STYLE.md) | VBA naming, contracts, errors, Excel-state cleanup, export rules |
| [`docs/EXCEL_EVIDENCE.md`](docs/EXCEL_EVIDENCE.md) | Manual Excel run record for every suite, procedure and validator |
| [`docs/GOVERNANCE.md`](docs/GOVERNANCE.md) | Branch model and integration into `main`, ownership and review, issue metadata, GitHub settings and labels |
| [`tools/README.md`](tools/README.md) | Static checks, CI, evidence validator, VBA synchronizer and traffic export |
| [`RELEASING.md`](RELEASING.md) | Release steps: versioning, release invariants and current status |
| [`SECURITY.md`](SECURITY.md) | Private vulnerability reporting and data handling |
| [`docs/ASSURANCE_CASE.md`](docs/ASSURANCE_CASE.md) | Security assurance case: requirements, threats, trust boundaries, design principles and the weaknesses countered |
| [`CODE_OF_CONDUCT.md`](CODE_OF_CONDUCT.md) | Participant behaviour and conduct reporting |
| [`CHANGELOG.md`](CHANGELOG.md) | Change history |

---

<a id="status"></a>

## 📌 Status

**Version 1.3.6**, released on 2026-12-29 and tagged `v1.3.6`, after 1.3.5
on 2026-12-08, 1.3.0 on 2026-11-28, 1.2.0 on 2026-11-07, 1.1.0 on 2026-11-05,
1.0.2 on 2026-10-23, 1.0.1 on 2026-10-18 and 1.0.0 on 2026-10-17. Its
[GitHub Release](https://github.com/danielep71/K-SACCR/releases/tag/v1.3.6)
carries the production workbook `K-SACCR_1.3.6.xlsm`, the user manual PDF,
their SHA-256 sums and a Sigstore signature of each. The release notes and the tag message record the Excel
certification of the tagged source: compile, the harness and the sixteen suites
each run on its own, the evidence validator and the 14 protection checks.

1.3.6 is the last public release. Development continues privately: this
repository keeps the released versions, their source and their history, and
receives no new version.

The latest Excel run before the release is the full quick check of
`4dd213f`, the last test change of 1.3.6 (#838), a check and not a
certification: compile, `Test_RunAll` 17 of 17 (the harness and sixteen suites,
694 cases and 3346 checks), the sheet review of 36 sheets in two states, the
reports at scale and the 14 protection checks, all passing on 2026-12-29. The
latest quick run kept in `docs/excel-runs/` is the
[quick run of 2026-11-15](docs/excel-runs/2026-11-15-quick-369abf4.md) at
369abf4 (#707), made before release 1.3.0. Four of its pictures, after the run
of the demonstration portfolio:

<table>
  <tr>
    <td align="center" width="50%">
      <a href="docs/excel-runs/2026-11-15-quick-369abf4.md"><img width="420"
         alt="Results after the demonstration run: one row per netting set from regime and margining to EAD and status, two INCOMPLETE rows in light red, and the TOTAL CRR and TOTAL BCBS rows"
         src="docs/assets/screenshots/check-369abf4-Results.png"></a><br>
      <sub>Results</sub>
    </td>
    <td align="center" width="50%">
      <a href="docs/excel-runs/2026-11-15-quick-369abf4.md"><img width="420"
         alt="Checks after the demonstration run: six ERROR lines with sheet, row, reference, message, origin, code and field"
         src="docs/assets/screenshots/check-369abf4-Checks.png"></a><br>
      <sub>Checks</sub>
    </td>
  </tr>
  <tr>
    <td align="center" width="50%">
      <a href="docs/excel-runs/2026-11-15-quick-369abf4.md"><img width="420"
         alt="NettingSets input sheet: one row per demonstration netting set with margining, clearing role, collateral, threshold, MTA and regime override, under navy headers"
         src="docs/assets/screenshots/check-369abf4-NettingSets.png"></a><br>
      <sub>NettingSets (input)</sub>
    </td>
    <td align="center" width="50%">
      <a href="docs/excel-runs/2026-11-15-quick-369abf4.md"><img width="420"
         alt="Params sheet: reporting date, currency and regime in yellow, the grey regulatory parameters, and the supervisory-factor table"
         src="docs/assets/screenshots/check-369abf4-Params.png"></a><br>
      <sub>Params (parameters)</sub>
    </td>
  </tr>
</table>

---

## 🔐 Data and security

No real portfolio data: never commit or attach real trades, netting sets,
counterparty or collateral data, or any client or employer material. VBA runs
with the user's Office permissions: review the source and follow your
organisation's macro policy. The workbook calls one function that is part of
Windows, `RtlMoveMemory`, to keep its Ribbon tab working after a VBA state
reset, and **Download prices** with the ECB source sends one HTTPS request
through `MSXML2.XMLHTTP.6.0`, carrying only currency codes and dates; both are
owner-approved exceptions, and the workbook installs nothing
([details](SECURITY.md#runtime-risk-surface)).
Report suspected vulnerabilities privately as described in
[`SECURITY.md`](SECURITY.md).

---

## 👤 Author

**Daniele Penza** — [@danielep71](https://github.com/danielep71)

## 📄 License

[Mozilla Public License 2.0](LICENSE)
