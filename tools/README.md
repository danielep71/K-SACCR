# K-SACCR tooling

Requirements: Git, Python 3.10+ and Node.js 20+ on PATH. `check.py` needs no
Python packages and no Excel; Node.js runs `.github/scripts/labels-sync.mjs`,
which validates the label catalogue for the `issue-config` gate and its tests.
Run from the repository root before every push:

```sh
python tools/check.py
```

All gates must pass; findings return a nonzero exit code. Reports and logs go to
the ignored `test-results/` directory. `--ci` checks committed whitespace instead
of local edits and requires a clean tree; add `--base <base-sha>` to inspect a
pull request's whole range.

<a id="gates"></a>

| Gate | Checks |
| --- | --- |
| `tool-tests` | Fixtures for the source gate and public-API roles (`test_tooling.py`), regression cases from reviews (`test_review_regressions.py`), synthetic Excel evidence records (`test_excel_evidence.py`), the record written from a certification run's logs (`test_write_excel_evidence.py`), test-case files (`test_test_cases.py`), the case-module generator (`test_generate_case_tests.py`), the export comparison of the source round trip (`test_compare_vba_export.py`), the fixtures of the advisory call checker (`test_vba_calls.py`), the translation and comparison of the R cross-check (`test_rsaccr_crosscheck.py`) and its synthetic portfolio (`test_rsaccr_portfolio.py`), the checks of the ORE probe on ORE's recorded reports (`test_ore_saccr_probe.py`), the Dashboard's specification and the reference of its figures (`test_dashboard.py`) and the Dashboard sheet of the template against it (`test_dashboard_sheet.py`), the Reports sheet of the template, its views and the constants of its navigation routine (`test_reports_sheet.py`), the COREP C 34 layout, its mapping and the reference of the filled cells (`test_corep.py`) and the COREP sheets of the template against them (`test_corep_sheets.py`), the CSV contract and its reference validator (`test_csv_contract.py`), the generated CSV modules, the import specification module included (`test_generate_csv_vba.py`), the import specification page and its examples (`test_import_spec.py`), the editability matrix and protection gate of the workbook template (`test_check_workbook_protection.py`), the Ribbon source and the `M_Ribbon` maps against their contract (`test_ribbon_contract.py`), the Ribbon gate of the template (`test_ribbon_template.py`), the start-up check of the desktop preview, its launcher, its Ribbon command and the absence of any process launch from the workbook's VBA (`test_desktop_preview.py`), the report of a PySide6 import that fails, which the desktop application and the preview's `--check` print and the launcher `desktop/Start-Desktop.cmd` (`test_qt_import.py`), the template's parameters for the Settings pages of the desktop preview (`test_preview_params.py`), the buttons of the sheets, rounded shapes with their macros, the note on the CSV field-name row of the staging sheets, and the Clear outputs button of the Ribbon (`test_template_buttons.py`), the reconciliation sheets of the template and their summary tiles (`test_reconciliation_sheets.py`), the opening state of the template and the limits Excel puts on its validation messages (`test_template_defaults.py`), the FX table convention of the template and the engine (`test_fx_quote.py`), the navigation bar of the template (`test_navigation_bar.py`), the same height of the frozen rows from sheet to sheet (`test_frozen_rows.py`), the sheet style file and the template's tabs (`test_check_sheet_style.py`), the template's XML attribute types and the uniqueness of its button and Ribbon macros (`test_check_template_types.py`), the sheet review's functions that need no Excel (`test_review_sheets_script.py`, skipped without `pwsh`), the automatic quick check's guard against forks, report, artifact and cleanup (`test_quick_check_script.py`, skipped without `pwsh`), the end of every Excel left on the runner after the quick check (`test_close_excel.py`, skipped without `pwsh`), the synchronizer's folder selection and document-module decoding in PowerShell 7 (`test_sync_script.py`, skipped without `pwsh`), the issue triage rules (`test_check_issues.py`), the settings-drift check on recorded API answers (`test_check_settings.py`), the workflow invariants (`test_check_workflows.py`, which needs PyYAML: skipped without it locally, failed without it in GitHub Actions), the local and external link checks (`test_check_links.py`), the diagnostic registry gate (`test_check_diagnostics.py`), the derivation gate (`test_check_derivations.py`), the accuracy contracts (`test_check_accuracy_contracts.py`), the local-path check (`test_check_local_paths.py`), the rows of the input sheets that README and INSTALLATION state (`test_input_ranges.py`), the TestCatalogue sheet against the expected files of `tests/` (`test_test_catalogue_sheet.py`), the measured differences of an Excel run (`test_measured_differences.py`), the business-day calendar and its day-count conventions (`test_business_calendar.py`), the arithmetic of the text hash every fingerprint uses (`test_text_hash.py`), the retry of calls Excel rejects while busy (`test_excel_busy_retry.py`), the engine's list of closing days against the calendar's reference (`test_closing_list.py`), the VBA identifier and dependency gates (`test_vba_static_gates.py`), the press feedback and deferred start of the sheet buttons (`test_button_press.py`), the pseudo-real example portfolio and its limits (`test_example_portfolio.py`), the portfolios of the phase benchmark cut from it (`test_benchmark_portfolio.py`), the notes of the header rows (`test_header_notes.py`), the filter buttons of the output sheets (`test_output_filters.py`), the layout of Params (`test_params_layout.py`), the screenshot reduction (`test_screenshots.py`), the help of each sheet (`test_sheet_help.py`), the Calculator sheet and the mirror of its formulas against the expected results of the fixtures (`test_calculator_sheet.py`) and the traffic workflow's collection and alerts (`test_daily_traffic.py`) |
| `*-fixtures` | The whitespace gate and the jump, conditional and public-API checkers run their own positive and negative self-tests first |
| `check_source` | Every tracked text file is stored with LF in Git (CRLF, mixed or lone-CR blobs declared as text fail); VBA components sit only in the locations defined in `docs/REPOSITORY_STRUCTURE.md`, and modules in `src/core/` declare `Option Private Module`; standard modules (`.bas`) in `src/core/`, `src/modules/` and `tests/` carry the role prefix of their folder, `CORE_`, `SACCR_` and `TEST_`; exported VBA (`.bas`, `.cls`, `.frm`) checks out as CRLF, decodes as cp1252, has `Option Explicit`, a `VB_Name` equal to its filename and unique in the project and no string literal left open on its line (a compile error the VBE reports only on import; quotes after `'`, outside `[...]`, or after `Rem`, also behind a line number, are comment) and no module-level code after the first procedure, where Excel allows only comments (#708); each `.frm` references a tracked `.frx` large enough for its offset; `Sync-SACCR-VBA.ps1` and the template exist, every component lies in an active directory of the synchronizer's `$sourceRoots`, and the document modules match the template's sheets by CodeName; `CHANGELOG.md` starts with `## [Unreleased]`, uses `## [X.Y.Z] - YYYY-MM-DD` release headings with real calendar dates and has a link reference for each; once a release exists, `VERSION` holds the newest one; VBA source outside string literals, comments included, is ASCII |
| `check_committed_whitespace` | `git diff --check` on staged and unstaged changes (local) or on the committed range (`--ci`) |
| `check_vba_jumps` | Every `GoTo`, `GoSub`, `Resume` and `On Error GoTo` target is a label in the same procedure |
| `check_vba_conditionals` | `#If`/`#ElseIf`/`#Else`/`#End If` are balanced and use only `VBA6`, `VBA7`, `Win32`, `Win64`; `Declare` in reachable 64-bit branches is `PtrSafe`; no `#Const` |
| `check_vba_public_api` | Every `Public` declaration in `src/modules/` is listed, with its exact signature, in `docs/PUBLIC_API.txt`, and nothing else is; no implicit public procedures; one identifier per public `Const` or variable; no name collisions |
| `check_test_cases` | Every fixture and expected file under `tests/` follows `docs/methodology/TEST_CASES.md`: envelope, declared fields with their types and units, quantity names and forms, trade references, tolerances, reference classes with their required fields and registered sources, the `illustrative-` naming rule and unique catalogue IDs; settlement, reset and CCP inputs that the engine rejects are declared in every expected file of the fixture (`trade_status` `EXCLUDED` for a trade, a `netting_set_status` starting with `INVALID` for the netting set); a registered EBA Q&A is cited by its source ID (such as `EBA-QA-2023_6962`), not in prose (`EBA Q&A 2023_6962` or `EBA Single Rulebook Q&A 2023_6962`), in the expected files, the VBA source and the methodology; only the source register's row that defines the ID may use the full name. It does not run any case |
| `check_csv_contract` | The CSV input contract `docs/csv/contract.json` has known types, valid row rules, and rules between records (`portfolio_rules`) whose codes are listed and whose columns exist; its sheet headers match `NS_HEADERS` and `TR_HEADERS`, which `generate_csv_vba.py` writes into `CORE_CsvSchema` from the contract (#756), and the template's header rows, compared as the engine compares them; the allowed values of every code and flag column match the template's list validation; the blank templates, the field tables of `docs/csv/CSV_CONTRACT.md` and the import specification `docs/csv/K-SACCR_Import_Specification.html` are what the contract generates (`csv_contract.py --write-templates`, `import_spec.py --write`); the contract's example records, three to five per file, import together: each file is accepted and the Trades example has no finding between records or against the template's Params; every fixture in `tests/csv/` gives exactly the findings recorded in `tests/csv/expected.json`, every portfolio case of `tests/csv/portfolio.json` exactly its findings between records, and every staged case of `tests/csv/staged.json` exactly its findings about a staging sheet's rows |
| `check_workbook_protection` | Every sheet of the template is in the editability matrix `docs/workbook/protection.json` and nothing else is; each cell is locked or unlocked as the matrix says, judged by its own format, else its row's, else its column's, so a cell the template does not store yet counts too; the input columns are unlocked to the last row and no other column is; no row format is unlocked; no locked cell has the yellow input fill; every sheet and the workbook structure are saved protected without a password, each sheet allowing sorting, filtering and inserting rows exactly as the matrix says, filtering only with an AutoFilter; the `PROTECT_` lists of `CORE_Config` name the same sheets; the matrix names a cell by its workbook name wherever the template has one (#756) |
| `check_sheet_style` | `docs/workbook/sheet-style.json` has its keys, gridlines off, one tab color for each role of the editability matrix, the header fill and font size and the header rows of each sheet; every sheet of the template has the tab color of its role and its gridlines turned off; every font is the style's font and every cell format is vertically centered; every text cell of a header row is bold, white, of the header size, on the header fill, and the row is tall enough for its wrapped text, by a line count (`wrapped_lines`) that is the same on every host and never fewer than Excel shows; no shared formula refers to another sheet, which Excel refuses to open (#708). What Excel displays after a run is checked by the sheet review of the quick Excel run; a header row is given by the workbook name of its header cell (#756), and a row may be a pixel shorter than the rule, as Excel rounds it on save |
| `check_template_types` | Every attribute of the template's sheets that the OOXML schema types narrowly fits its type: a boolean (`customHeight`, `hidden`, `showGridLines`, the flags of `sheetProtection` and others) is `0`, `1`, `true` or `false`, a number (`ht`, `width`, `s`, `zoomScale`) is a number, whole where the schema asks for an unsigned integer, a cell reference, a range (`ref`) or a list of ranges (`sqref`) is one, and the type `t` of a cell is one of the schema's codes; a finding names the sheet, the element, the attribute and the value. Each macro run by a sheet button (the `macro` of a shape of the drawings) or by the Ribbon (the callbacks of `customUI14.xml`) is defined by exactly one procedure of the standard modules of `src/` and `tests/modules/`, whatever its visibility: Excel cannot run a macro that no procedure defines, nor tell two apart (#855, #856); other procedures of the same name in different modules are allowed |
| `check_local_paths` | No tracked text file names a workstation folder (a `Users` or `Dev` folder at the root of a drive, with either slash) or a Unix home folder; commands name a generic checkout such as `C:\path\to\K-SACCR`. The few legitimate cases (an example folder in a message of `M_Main`, invented user paths of test fixtures, the comment on the masking of user names in `Run-SACCR-QuickCheck.ps1`) are an allowlist of exact texts per file in the tool (#1015) |
| `check_links` | Every relative link and anchor in tracked Markdown reaches an existing, non-empty file inside the repository and a heading or explicit anchor in it; code blocks, code spans and remote URLs are excluded; `check_external_links.py` checks those weekly, outside the gates |
| `check_vba_identifiers` | Advisory: an inventory of the identifiers each VBA project configuration uses, with the names it cannot resolve; its findings never fail the run, an analysis failure does ([details](#vba-identifiers-dependencies-and-shared-lexer-538)) |
| `check_vba_dependencies` | Every reference between VBA modules follows the layer direction, apart from the reviewed #220 exceptions ([details](#vba-identifiers-dependencies-and-shared-lexer-538)) |
| `check_diagnostics` | The Checks diagnostic registry `docs/diagnostics.json` matches the codes `CORE_Config` declares and the engine emits: every emission site passes a declared, active code, the Checks layout constants fit, and no retired code is reused ([contract](../docs/DIAGNOSTICS.md)) |
| `check_derivations` | Every script in `tests/derivations/` runs, and its `expected()` matches the expected files it produced: values to within four units in the last place, text exactly; every derived output is in its file, every output citing a script is derived by it, and every `illustrative` output names a derivation ([details](../docs/methodology/TEST_CASES.md#consumption)) |
| `check_accuracy_contracts` | The accuracy contracts in `tests/accuracy-contracts.json` agree with the expected files: no output's tolerance is looser than its family's claim or its recorded rounding, every case with an output of the family is either a calibration or a held-out case, and each family has a held-out case at full precision ([contracts](../docs/methodology/TEST_CASES.md#accuracy-contracts)) |
| `excel-evidence-policy` | `.github/excel-evidence-policy.json` matches the test modules: the harness's case and assertion counts, each suite's case and check counts (`EXPECTED_CASES`, `EXPECTED_CHECKS`, `CASES`, `CHECKS` or `BeginSuite`; a check count under `#If Win64` is the 64-bit one and under its `#Else` the 32-bit one; a module without a check count is held by its evidence log only), each module starting one suite under its own name through `TEST_Kit.BeginSuite` or `TEST_CaseRunner.BeginSuite`, so that its `SUITE` line names it, and the suites `TEST_Suite.Test_RunAll` runs, with `SUITE_COUNT`; and the root `README.md` shows the same suites and 64-bit counts in its Excel suites and Regression badges, the Testing capability, the suite table with its total, and the `Test_RunAll` output |
| `readme-counts` | The test counts of the root `README.md` are what `tools/sync_readme_counts.py` writes from `.github/excel-evidence-policy.json` (#1022): the Excel suites and Regression badges, the Testing row with its number of suites, the cases and checks of each suite row and of the total, and those of each line of the sample summary; its timings are not checked. Run the tool without `--check` to write them |
| `generated-case-tests` | `tests/modules/TEST_Cases.bas` is exactly what `tools/generate_case_tests.py` generates from the current fixtures and expected files |
| `settings-manifest` | `docs/setup/repository-settings.json`, the expected rulesets and merge settings, is well formed: exactly the six merge settings as booleans, and each ruleset once with its name, target, enforcement, conditions, rules and bypass actors (`check_settings.py --check-manifest`; the live comparison is the [settings-drift workflow](#settings-drift-workflow)) |
| `issue-config` | The issue forms assign the person `bug.yml` names, set exactly their default priority (`bug.yml` and `feature.yml` `P2`, `documentation.yml` `P3`), use only catalogue labels and have a dependencies field; blank issues are disabled; `blocked` is the catalogue's only dependency status label (`check_issues.py --check-config`) |
| `generated-csv-modules` | `src/core/CORE_CsvSchema.bas` and `src/core/CORE_ImportSpec.bas` are exactly what `tools/generate_csv_vba.py --check` generates from `docs/csv/contract.json`, and `tests/modules/TEST_CsvReader.bas` what it generates from `tests/csv` |
| `ribbon-icons` | Every icon the Ribbon source names with `image="..."` has its PNG in `src/workbook/ribbon-icons/`, and the folder holds no other file (`tools/ribbon_icons.py`; `--write` draws them, with Pillow, #803) |
| `ribbon-template` | The template `src/workbook/SACCR_Template.xlsx` carries the Ribbon source `src/workbook/customUI14.xml` byte for byte as its `customUI/customUI14.xml` part, with exactly one Ribbon relationship; each icon the source names as `customUI/images/NAME.png`, byte for byte as its file, with an image relationship of that Id in `customUI/_rels/customUI14.xml.rels`; and no other customUI part (`tools/ribbon_template.py`; `--write` embeds the source and the icons) |
| `calculator-sheet` | The Calculator sheet of #848 is what `tools/calculator_sheet.py` writes: its inputs, step formulas (Excel functions only, no call to the workbook's VBA), names, validations and the values the example trade gives, with its rows on Home and README; writing it again on the committed template changes nothing (`--write` writes it, then draws the navigation bar) |
| `navigation-bar` | Every sheet of the template carries the navigation bar of #615 in column A: the Go to menu of `src/workbook/customUI14.xml` as linked shapes, Start (Home) and Inputs in the frozen rows, which hold them without a taller row, and the other sections below, each sheet linking every other sheet; the triangles at the far left of B1 that hide and show it (#777), with column A 18 wide, column B 2 wide, columns A and B frozen and the titles in C1 and C2; drawing the bar again on the committed template changes nothing (`tools/navigation_bar.py`; `--write` draws the bar) |
| `preview-params` | `desktop/preview/demo_params.json`, the run settings, regulatory parameters, supervisory-factor table, FX table and closing days that the Settings pages of the desktop preview show (#871), is what the template's Params sheet gives, read through its workbook names (`tools/preview_params.py --check`; without `--check` it writes the file) |

`check_excel_evidence.py` validates a manual Excel evidence bundle against a
candidate commit: the harness and every other suite the policy lists, each with
its own log, and the optional `Test_RunAll` summary. `--inventory` prints the
source digests a record needs, and `--check-policy` is the
`excel-evidence-policy` gate above. Its synthetic tests,
`test_excel_evidence.py`, run in `tool-tests`. See [`docs/EXCEL_EVIDENCE.md`](../docs/EXCEL_EVIDENCE.md).

`measured_differences.py` checks the `MEASURED=` lines the case suite prints
(#537) against the accuracy contracts: `check_excel_evidence.py` calls it for a
passing `TEST_Cases`, and run on a log it prints the largest measured
difference of each family (`--log`). Its tests, `test_measured_differences.py`,
run in `tool-tests`.

`business_calendar.py` is the Python reference of the business-day count (#721):
the EUR TARGET closing days by rule, a table of extra closing days, the count of
business days between two dates and the day count of the workbook: the ACTUAL
days counted on the calendar (`NONE`, `TABLE`, `TARGET`, `TARGET+TABLE`, `WEEKENDS`
or `WEEKENDS+TABLE`, #884), on a weekend mask (#892), over the days of the conventional year. It is not a gate; its tests, `test_business_calendar.py`,
run in `tool-tests`.

`example_portfolio.py` builds the pseudo-real example portfolio of
[`examples/pseudo-real`](../examples/pseudo-real/README.md), with invented identifiers and names and a realistic size and composition (#847):
`build` writes the example files from a seed kept outside the repository, `limits` sets the example
limits from the EAD of a run, and `complete` completes them (#916): the template's
FX table, banks of the reporting group, netting sets for the empty COREP C 34 rows and a history of four quarters. `template_layout.py` finds a header row, a table or a parameter
cell of the template from its workbook name, never from a row number (#756), and `_gatelib.py`
holds primitives the gates share. None of the three is a gate.

`check_package_privacy.py` reads published `.xlsx` or `.xlsm` files and reports a person's name or a
local folder in the package (#1094). It is not a `check.py` gate, since it needs the built workbooks:
[`RELEASING.md`](../RELEASING.md#7-build-artifacts) runs it before the hashes. Its tests,
`test_check_package_privacy.py`, run in `tool-tests`.

`benchmark_portfolio.py` cuts a portfolio of exactly N trade legs, at most 100,000, from the files of
`examples/pseudo-real` for the phase benchmark of `Verify-SACCR-Branch.ps1 -Benchmark` (#917): whole netting
sets spread over the file, whole economic trades of the one that does not fit, copies with `-R2`, `-R3`
identifiers past its 18,181 legs, and the bank figures of what it takes. It is not a gate; its tests,
`test_benchmark_portfolio.py`, run in `tool-tests`.

`Certify-SACCR.ps1` (or `Certify-SACCR.cmd`, double-clicked) runs the Excel
certification of the checked-out commit with one command on the Windows host
(#535). It builds a development workbook in a new bundle folder next to the
checkout, opens it with its macros enabled for that Excel session only
(`AutomationSecurity` Low; the Trust Center is not changed, #869) or, with
`-Attended`, following the Trust Center macro setting and waiting for the
operator to enable content, compiles it and runs
`TEST_Suite.Certify`, which writes the log of the harness, of each suite and of
`Test_RunAll` to its own file, with the commit's SHA as its first line. It
never changes the macro setting or *Trust access to the VBA project object
model*, which the build needs on. `write_excel_evidence.py` then writes
`host.json` from the logs and `session.json` and validates the bundle; its
synthetic tests, `test_write_excel_evidence.py`, run in `tool-tests`. Before
that, `Check-SACCR-Protection.ps1` runs the 14
[manual protection checks](../docs/workbook/WORKBOOK_PROTECTION.md#manual-checks)
on a production workbook built from the same checkout and writes
`protection-checks.txt`; `import_spec.py --examples DIR` writes the example
files it imports. See the
[one-command certification](../docs/EXCEL_EVIDENCE.md#one-command-certification).

`Verify-SACCR-Branch.ps1` (or `Verify-SACCR-Branch.cmd BRANCH`, or
double-clicked, when it asks for the branch) certifies the branch of a pull
request in one step: with a working tree free of changes, it fetches the
branch from origin, checks it out (a local branch is created to track origin,
or fast-forwarded to it; one with commits origin lacks is refused) and runs
`Certify-SACCR.ps1` of that branch in a new bundle folder next to the
checkout, with a date and time added to its name when one exists for the same
commit. It then writes `verify-summary.txt` in the bundle and prints it: the
branch, the commit, the mode, the duration, the `Test_RunAll` summary, the
14 protection checks and the result, ready to report. Its exit code is that
of `Certify-SACCR.ps1`. With `-Quick` (or `quick` as the second argument of
the `.cmd`) it runs the quick check of a pull request instead (#618),
unattended, in `saccr-verify-SHORTSHA`: it builds the development workbook,
opens it with its macros enabled for that Excel session only
(`AutomationSecurity` Low; the Trust Center is not changed), compiles it, runs
`Test_RunAll` once (`TEST_Suite.Verify`, into `summary.log`), reviews every
sheet with `Review-SACCR-Sheets.ps1` (#706), and runs the 14 protection checks
with `Check-SACCR-Protection.ps1 -Unattended`, which opens the production
workbook the same way. The sheet review clears the outputs and pictures every
sheet, runs the demonstration portfolio and pictures every sheet again, into
`sheets/`, and checks both states against `docs/workbook/sheet-style.json`:
font, vertical centering, no `####`, no unformatted date, gridlines off, the
tab color of the sheet's role. It writes `sheet-review.txt`
([details](../docs/EXCEL_EVIDENCE.md#pull-request-check)). No prompt is shown; a step that would
need one, such as a compile the VBE does not confirm on its own, stops the
run, and a compile error, which opens a dialog in the VBE that the compile
command waits on, is cut short by a watchdog that closes that run's Excel
after 60 seconds and fails the run. The suites do not run on their own and
no evidence record is written,
so the folder is not an evidence bundle and `check_excel_evidence.py` cannot
validate it: a quick run is enough for a pull request, never for a release
candidate, which the full run certifies. Its exit code is 0 only when the
project compiled, `Test_RunAll` passed, the sheet review passed and the 14
checks pass. With `-Smoke` it runs the smoke check of a pull request (#801)
instead, in `saccr-smoke-SHORTSHA`: the same build, `Auto_Open` and compile,
then the harness and the calculation suites once (`TEST_Suite.Smoke`, into
`summary.log`), with no sheet review and no protection checks; its exit code
is 0 when the project compiled and those suites passed. `-Screenshots`, which
implies `-Smoke`, then takes the documentation screenshots (#616) with
`Take-SACCR-Screenshots.ps1`: the sheets of `docs/assets` in four states (the
template, the staged example files, a run, bank figures and a run), each cut
to its rows and columns, into `screenshots\` with the list `screenshots.txt`;
its exit code also needs every picture. It then takes two release checks, named
`check-*.png` so that they never reach `docs/assets`: TradeReconciliation with
bank figures per leg, unfiltered and filtered to the Notional measure (#819,
#821), and the Dashboard of the demonstration portfolio with every notional and
MtM times 70, an EAD near a billion (#810). `screenshots.py` then reduces them to
the palette of `docs/assets` and writes them there
([screenshots](../docs/assets/README.md#screenshots)); its `--redact` covers one
rectangle of a picture with a visible grey box and changes no other pixel (#1096). Either way
the script never pushes or discards changes, and checks made by eye, such
as the Ribbon's labels, stay with the operator. With `-Quick -BenchmarkSizes 1000,10000` the
quick run also runs `TEST_Benchmark` in the same Excel session, after the sheet review, into
`benchmark.log` (#771); its timings never change the result of the quick check. The workflow
input `benchmark_sizes` passes them to a full quick check run by hand.

`Build-SACCR-Example.ps1` builds the pseudo-real example workbook of a release (#1093) from a
release workbook, which it copies and never changes: in one Excel session it imports the files of
`examples/pseudo-real` in the order of their README through the workbook's public silent entry points,
commits and clears both staging sheets (`ClearStaging_Silent`), runs, records the run of the reporting
date, checks the figures against the run of the files that README records (`test_build_example_script.py`
keeps the two in step), saves the copy on Cover and, once Excel has closed, removes from the package the
author, the last author, the company, the manager and the saved folder (`absPath`); each step and check
goes to `example-build.txt`. With `-Prepare` it
first makes the release workbook from a fresh production build, as step 7 of `RELEASING.md` does.
`Verify-SACCR-Branch.ps1 -Example` (mode `example` of the workflow) runs it on the production build of
the commit, then the source round trip of the example in production mode and `check_package_privacy.py`
on it; the workflow keeps the example of a run that passed as an artifact of its own.

`Run-SACCR-QuickCheck.ps1` is what the workflow `excel-quick.yml` runs on the
self-hosted runner (#713): it refuses a run that is not a branch of this
repository, runs `Verify-SACCR-Branch.ps1 -Smoke
-Commit SHA` (a pull request, or a run by hand in mode `smoke`), `-Screenshots -Commit SHA`
(mode `screenshots`; #616), `-Example -Commit SHA` (mode `example`; #1093) or `-Quick -Commit SHA`
(a run by hand in mode `full`; #801) on the commit the workflow checked out (that switch fetches and checks
out nothing, and stops when HEAD is another commit) and reports the result as a
comment of the pull request and an artifact of the run. Its functions that need no
Excel are in `QuickCheck-Report.ps1`; `test_quick_check_script.py` tests them and
runs the script end to end against a fake verification; see the
[automatic quick check](../docs/EXCEL_EVIDENCE.md#automatic-quick-check).

`ExcelRunnerLock.ps1` keeps the Excel jobs of the self-hosted runners that share one
machine from driving Excel at once: a check crashed with
RPC 0x800706BE while another runner had Excel open. `excel-quick.yml` runs it with `-Acquire`
right after the checkout and with `-Release` in a last step that always runs. The lock is the
file `C:\ProgramData\excel-runner-lock\excel.lock`, which names the job's `Runner.Worker`; a
job waits up to 90 minutes while another holds it, takes over a lock whose job is gone, then
waits up to 10 minutes for an Excel already open and fails without closing it.
`test_excel_runner_lock.py` tests it. `Certify-SACCR.ps1` takes the same lock for a local
certification, tied to its own PowerShell process (`-OwnerProcessId`), and skips it inside a
workflow job, which already holds it (#869).

`Close-SACCR-Excel.ps1` is the last step but one of `excel-quick.yml` (#999): it runs whenever
the job took the lock (`steps.lock.outcome == 'success'`), also after a failure, right before the
lock is released, and ends every `EXCEL` process on the machine, with a window
or hidden, also one opened by hand, as decided. The run log and the job summary list
each one ended, with its ID, its start time and whether it had a window (never the window's
title, which names the workbook); the step fails when an Excel is still running after it.
`check_workflows.py` requires the step in that place, and `test_close_excel.py` runs the script
against stand-in processes (skipped without `pwsh`).

Every script that starts Excel (`Verify-SACCR-Branch.ps1`, `Check-SACCR-Protection.ps1`,
`Sync-SACCR-VBA.ps1`, `Certify-SACCR.ps1`, `Export-SACCR-VBA.ps1`) first loads
`Excel-BusyRetry.ps1` and registers its OLE message filter (#773). A call Excel rejects
while busy (`RPC_E_CALL_REJECTED`, "retry later") is then retried every 250 ms for up to
two minutes instead of stopping the script; a call refused outright still fails at once.
Each script removes the filter (`Unregister-ExcelBusyRetry`) once its Excel is closed.
The verify log reports how many calls were retried and abandoned; when a call is abandoned,
or the workbook cannot be closed, it also lists the visible windows of that Excel, a dialog
with its text, so that what keeps Excel busy can be named. A picture of each dialog
(`busy-dialog-N.png` in the bundle's `sheets` folder) is taken only with
`Verify-SACCR-Branch.ps1 -DialogPictures`: capturing another program's window is what an
antivirus's behavioural protection may block, and Norton blocked the script as IDP.Generic
while that code was compiled on every run, so it is now compiled only on request.
`test_excel_busy_retry.py` checks that every such script registers the filter before it
creates Excel and removes it after closing Excel, and checks the filter's decision rule in PowerShell 7.

`Export-SACCR-VBA.ps1` and `compare_vba_export.py` are not gates either: they
make up the [source round trip](../docs/EXCEL_EVIDENCE.md#source-round-trip).
The script opens a built workbook read-only in Excel and exports every VBA
component to a new folder, with `export-manifest.json` recording the
workbook's SHA-256 and every exported file's; the comparison checks that
folder against the source of one commit for a production or development
workbook, prints the template and workbook digests, and with `--workbook`
checks the workbook binding against the manifest (`VERIFIED`, `FAIL`, or
`UNVERIFIED` without a manifest). It ignores the letter case of code outside
strings and comments, which the VBE re-cases on import, and the attributes of
document modules, which Excel writes. Its tests run in `tool-tests`, without
Excel.

`rsaccr_crosscheck.py` and `rsaccr_run.R` are not gates: they compare the
expected values in `tests/expected` with an external implementation, the
CRAN package `SACCR` 3.4 with `Trading` 3.2 (#352). The Python script
translates each fixture into the package's trades, CSA and collateral, one
counterparty per netting set, with times in years on the fixture's YearConvention and Calendar;
the R script runs the package, which this repository calls but does not copy
(GPL-3); the comparison prints each value with its difference and the
expected file's tolerance, the package's figures for fixtures with no numeric
expected value, and the fixtures it cannot represent, with the reason:

```bash
python tools/rsaccr_crosscheck.py --rscript Rscript --out <folder>
```

Exit status is 0 for agreement, 1 for numerical differences and 2 for a missing
or invalid mapped package quantity (diagnostic on stderr), in both text and
`--json` modes. Unmapped quantities remain outside comparison. Credit subclasses
are trimmed and uppercased before rating/index mapping and regime filtering.
Incomplete option type/price/strike inputs are rejected before R is called.
Distinct electricity risk factors in one fixture are unsupported: the package
would collapse them into its single Electricity commodity type. Repeated trades
on the same normalized electricity reference remain representable.

The comparison uses `max(absolute, relative * abs(expected))`, matching the
case runner. It includes potential future exposure when an expected file
requests it. Credit and interest-rate trades whose maturity differs from
their end date are unsupported because the package cannot preserve both.
The package follows CRR2, so a BCBS expected file is left out, with the
reason, when its fixture meets a recorded
[regime difference](../docs/methodology/README.md#regime-differences): other
risks, climatic commodities, credit quality steps, an interest-rate or
commodity option priced near or below zero or with an entered lambda, or an
interest-rate trade ending exactly at one year.

It needs R with those packages installed, so `check.py` does not run it; its
translation and comparison tests run in `tool-tests` without R. The package is
registered as the source `IMPL-R-SACCR`; its figures validate a rule once they
are recorded as `independent` cases (`rsaccr_portfolio.py cases`), where the
engine must keep matching them. The package models the margin period of risk as
`10 + remargining period - 1` business days only, has no commodity, credit or
FX options and no maturity apart from the end date; such fixtures are not run.
Its commodity add-on takes the absolute value of the running sum after each
trade of a commodity type, so a long and a short on one commodity do not
offset, the add-ons of the types enter their hedging set without their signs,
and with three or more trades the result can depend on their order. Its
multiplier uses min(V − C, V), so collateral the bank posted does not raise
it, where the engine applies V − C. The workbook comparison of #352 shows all
three (record in [`docs/methodology/README.md`](../docs/methodology/README.md)).

`rsaccr_formulas.R` computes with the package's trade classes the FormulaTest
checks it can compute; `TEST_Formulas` (case `formula-test.independent`)
holds the values it prints (#100):

```bash
Rscript tools/rsaccr_formulas.R
```

`dashboard.py` is the reference of the Dashboard sheet's figures (#675): it
computes every block of [`docs/workbook/dashboard.json`](../docs/workbook/dashboard.json)
from a run's records, as [`docs/workbook/DASHBOARD.md`](../docs/workbook/DASHBOARD.md)
defines them; `--check` checks the specification. Its tests run in `tool-tests`.

`corep.py` is the reference of the COREP C 34 sheets (#666): it checks that
[`docs/corep/c34-mapping.json`](../docs/corep/c34-mapping.json) maps every reportable cell of
[`docs/corep/c34-layout.json`](../docs/corep/c34-layout.json), the facts of the EBA layouts, once, and
computes every FILLED cell from a run's CRR records, as [`docs/corep/C34.md`](../docs/corep/C34.md)
defines them, and the members of the EBA DPM hierarchies that C 34.06 writes for its enumerated
cells; `--check` checks the two files. Its tests run in `tool-tests`, with `test_corep_sheets.py`, which
checks the eight COREP sheets of the template against the two files.

`report.py` is the reference of the formatted run report (#259), which the Export report
command writes as a PDF or an XLSX: [`docs/workbook/report.json`](../docs/workbook/report.json) lists
its sections and columns, and [`docs/workbook/REPORT.md`](../docs/workbook/REPORT.md) is its contract.
The module holds the rules that are computations: the text of an amount, a ratio, a count and a date
that a PDF shows, independent of the machine's regional settings, Checks by code and the rows of a
reconciliation that the PDF keeps; `--check` checks the specification. `test_report.py` pins the rules
with the examples of `report.json`, and `test_report_spec.py` checks the specification against the
template and the evidence export. Their tests run in `tool-tests`.

`ore_saccr_probe.py` records why Open Source Risk Engine 1.8.17 is not
registered as a source (#100). It writes a small unmargined portfolio, runs
ORE's SA-CCR analytic through the PyPI package `open-source-risk-engine` and
reports whether ORE still gives the four results recorded in the
[methodology](../docs/methodology/README.md#implementations-examined-and-not-registered).
It needs the `Examples` folder of the ORE source for the market; its checks are
tested in `tool-tests` on ORE's recorded reports (`test_ore_saccr_probe.py`):

```bash
python tools/ore_saccr_probe.py --examples <ORE>/Examples --out <folder>
```

`rsaccr_portfolio.py` compares a workbook run with the package, netting set by
netting set, on a larger synthetic portfolio (#352). `generate` draws a
deterministic portfolio from a seed, by default 40 netting sets with about 380
trades in every asset class, at the reporting date 2026-09-30, in EUR and
under CRR. It keeps to what the package represents as the engine does: every
netting set passes the translation above; options are interest-rate swaptions
whose expiry is their start and equity options whose expiry is their
maturity; no maturity is under 30 days; no interest-rate trade ends at exactly
one year; at most two trades share one commodity. It writes the portfolio in
the fixture format and the two CSV files of the input contract, checked with
its reference validator. `run` runs the package on the portfolio. After the
workbook has imported the two files and run, with AsOfDate 2026-09-30,
ReportingCcy EUR and the day count of the portfolio (by default YearConvention 365, Calendar TABLE; `generate
--year-convention 250 --calendar TARGET` draws the same portfolio read on business days, #721), `compare` reads the file Export evidence
writes and compares each netting set's regime, status, trades used, RC,
add-on per asset class, aggregate add-on, multiplier, PFE and EAD with the
package, within the full-precision tolerance of
[`TEST_CASES.md`](../docs/methodology/TEST_CASES.md#tolerance). It refuses
evidence of another reporting date or currency, of results out of date, or of
a run on another day count, calendar or table of closing days than the
portfolio's, or one that does not record them (`RUN;year_convention`,
`RUN;calendar`, `RUN;holiday_table`): figures of two day counts are never
compared. It writes `comparison.csv` with a classification column for each
difference:

```bash
python tools/rsaccr_portfolio.py generate --out <folder> [--seed 352] [--netting-sets 40] \
    [--year-convention 365] [--calendar TABLE]
python tools/rsaccr_portfolio.py run --out <folder> --rscript Rscript
python tools/rsaccr_portfolio.py compare --out <folder> --evidence <evidence.csv>
```

`generate` removes the results of an earlier portfolio from the folder, and
`run` records the portfolio's SHA-256 with the package's results, which
`compare` checks. Exit status is 0 when every figure agrees, 1 when one
differs and 2 when the package results or the evidence are not of this
portfolio. `cases` writes netting sets on which the comparison agreed on
every figure, and whose cap does not bind, as test cases of class
`independent` with the package's values (#100):

```bash
python tools/rsaccr_portfolio.py cases --out <folder> --netting-sets RS-004,RS-010 [--unchecked]
```

`--unchecked` writes the cases without a comparison, and their derivation
says that `TEST_Cases` is their first comparison with the workbook: the two
cases on business days were written so. A case of a portfolio on another day
count carries it in its ID (`-y250-target`) and in its fixture's parameters.

Its tests run in `tool-tests` without R or Excel.

The gates are static checks only. None of them compiles VBA, opens Excel, runs a
test harness or validates any SA-CCR number, and a pass is never evidence that
the workbook works in Excel.

## Local VBA synchronization

`Sync-SACCR-VBA.ps1` synchronizes the repository VBA source into an existing
local `.xlsm` workbook without intentionally changing worksheets, cells,
formulas, names, tables or formatting.

For normal use on Windows, close the workbook and drag its `.xlsm` file onto
`tools/Sync-SACCR-VBA.cmd`, or run the launcher with the workbook's full path
as its argument:

```bat
tools\Sync-SACCR-VBA.cmd "C:\path\to\SACCR.xlsm"
```

The launcher runs the PowerShell synchronizer on that workbook, shows the
result and pauses before closing. A dropped workbook is synchronized as it
is; its sheets are never rebuilt. Started without one, for example by
double-clicking it, the launcher builds a fresh development workbook,
`test-results\K-SACCR_Development.xlsm`, from the template of the checkout
and synchronizes it with the sheet code (`-Mode Development -FromTemplate`).
The file is replaced on every such run, so its sheets and its code always
come from the same commit; `test-results/` is ignored by Git.

`-FromTemplate` saves `src/workbook/SACCR_Template.xlsx` as an `.xlsm` at
`-WorkbookPath`, in an Excel instance of its own and replacing a file of
that name, before the synchronization. It always replaces the sheet code,
without asking, since the template's document modules hold none, and makes
no backup. It is refused with `-SourceDir` and with `-SkipSheets`.

PowerShell remains available for direct use from the repository root. Run
the script through `powershell.exe -ExecutionPolicy Bypass -File`, as the
launcher does: where the execution policy disables scripts, as on many
managed Windows machines, `.\tools\Sync-SACCR-VBA.ps1` alone is refused with
"running scripts is disabled on this system". The bypass applies to that one
process and changes no setting.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-SACCR-VBA.ps1 -WorkbookPath "C:\path\to\SACCR.xlsm"
```

A full synchronization first asks which workbook it is building, unless
`-Mode Production` or `-Mode Development` gives the answer:

| Mode | Components | Use |
| --- | --- | --- |
| Production | The `production` configuration of `tools/vba-projects.json` (the fourteen standard modules of `src/`) and its document modules | A workbook that calculates |
| Development | The `development` configuration: the production modules and every test module of `tests/modules/` | A workbook that runs the test suites, which write to the input and output sheets |

Any other answer cancels with exit code 2 and the workbook is not changed.
The manifest is the single list of both sets, shared with
`check_vba_calls.py`: a component in `src/` or `tests/modules/` that it does
not list stops the synchronization before Excel starts. A production
synchronization never removes modules; if the workbook already holds `TEST_`
modules, it says so and leaves them, and a production workbook should then
be built again from the template. `-Mode` cannot be combined with
`-SourceDir`, which imports what the folder holds.

Before it opens the workbook, the script lists the worksheet and
`ThisWorkbook` modules in the source and asks whether to replace their code
as well. Answer N to keep the sheet code of the workbook, for example one
built from a newer template; the standard modules are imported either way.
`-IncludeSheets` or `-SkipSheets` gives the answer in advance. When N leaves
nothing to import, the script exits with code 2 and the workbook is not
changed. The repository's sheet modules hold only `Option Explicit` and
comments, except the two staging sheets'. Their change handler shows
`EDITED` on a staging sheet changed by hand: without it the status cell
stays as the last import left it, while the import still refuses to
replace changed records, because it compares their fingerprint. Their
activation handler refreshes the status.

To test modules received outside the repository, for example downloaded
during a review, without copying them into the working tree, drag the
workbook onto `tools/Sync-SACCR-VBA-Downloads.cmd` (or pass its path as the
argument, as above; unlike `Sync-SACCR-VBA.cmd`, without one it stops and
builds nothing). It asks for the
folder (Enter for `%USERPROFILE%\Downloads`) and runs the synchronizer with
`-SourceDir`:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-SACCR-VBA.ps1 -WorkbookPath "C:\path\to\SACCR.xlsm" -SourceDir "$env:USERPROFILE\Downloads"
```

In that mode only the modules found in the folder are imported; every other
module in the workbook is left as it is. A file is identified only by the
`Attribute VB_Name` it declares, never by its file name: a file with no such
line, a malformed one, several (even identical) ones or a name that is not a
valid VBA name is listed as ignored with the reason. A file is taken when its
`VB_Name` is a component of the repository source, with the same extension. A
standard module (`.bas`) that the checkout does not have yet, such as a test
suite added by the pull request under test, is also taken when its name
starts with `CORE_`, `SACCR_`, `M_` or `TEST_`; it is listed apart as a new
module before the confirmation. Other files in the folder are ignored. When
several files carry the same `VB_Name`, such as `CORE_Engine.bas` and `CORE_Engine (1).bas`, the newest
is taken. The script lists the chosen files with their dates and the ignored
ones with the reason (also when no file is usable, before it stops), and asks
for confirmation (`-Force` skips it; answering no exits with
code 2 and leaves the workbook unchanged). The chosen files are copied to a
temporary folder with CRLF line endings, imported from there, and the copy
is deleted afterwards. The repository files are never changed, so the
working tree stays clean for merging. A later run of `Sync-SACCR-VBA.cmd`
brings the workbook back to the repository source.

The code of a document module is read as cp1252, the code page the VBE
exports in, so characters such as `£` or `é` in comments and strings
survive. `tools/test_sync_script.py` checks the folder selection, this
decoding, the answer to the production/development question and the
component set of each mode in PowerShell 7 (`pwsh`), without Excel; it is
skipped where `pwsh` is not installed.

The script reads the components the manifest lists for the chosen mode. Standard
modules are replaced from source; `ThisWorkbook` and worksheet document modules
keep their workbook objects and only their code text is replaced. It disables
Excel events, macro execution, external-link updates and automatic calculation
while synchronizing, checks that the sheet names/CodeNames are unchanged, and
creates a timestamped safety backup unless `-NoBackup` is supplied. It
deletes this temporary backup after a successful save and
retains it on failure. It is not a persistent rollback archive.

`check_source.py` keeps the synchronizer complete: it fails when the
synchronizer or the template is not tracked or missing, when a VBA component
lies outside the directories in `$sourceRoots`, when one of those directories
is missing, and when a document module in `src/workbook/` and the template's
sheets (by CodeName) do not match one to one. It reads only the active
entries of `$sourceRoots`, one `(Join-Path $repoFullPath "...")` per line:
commented-out entries do not count, and any other entry fails the check.
Comments are found as PowerShell reads them: a `#` or `<#` inside a string,
here-string or backtick escape such as `` `" `` is text. A new source
directory must be added to `$sourceRoots`; a new worksheet needs both its sheet
in the template and its document module.

Because it changes code only, a change to a sheet layout (a sheet, a column,
a header or a workbook name) does not reach an existing workbook; such a
workbook is rebuilt from the current template. The engine finds every input
and output table through the workbook name of its first header cell
(`NettingSets_Header`, `Trades_Header`, `Results_Header` and the other
`*_Header` names), so a workbook built from a template older than those
names cannot run or validate. The engine clears the output tables first, and
a missing output-table name stops it there with `ERR_OUTPUT_LAYOUT`; a
missing input-table name is reported on Checks and also stops the run. Both
messages name the missing workbook name and ask for the workbook to be
rebuilt from the template. Where the names exist, an input header that
differs from the expected one is reported on Checks with the expected text
and stops the run.

The synchronizer rejects known retired repository modules before changing any
VBA component. Rebuild such a workbook from the current template and source;
it does not migrate old module names or delete unrelated user components.

It requires Windows desktop Excel and Excel's **Trust access to the VBA project
object model** setting. The workbook VBA project must not be password-locked.

## VBA checkers

`check_vba_jumps.py` evaluates jumps per reachable compilation environment, and
`check_vba_conditionals.py` checks `PtrSafe` in the declaration modifier
position. `check_vba_public_api.py` takes each component's role from its
folder, as defined in
[`docs/REPOSITORY_STRUCTURE.md`](../docs/REPOSITORY_STRUCTURE.md): `src/modules/`
is public; the other `src/` folders are internal; `tests/` and `examples/` are
test and example. `test_tooling.py` adds fixtures for that role mapping.
`test_review_regressions.py` covers the post-merge findings, including
colon-separated public declarations.

### Project-wide call resolution: advisory

```sh
python tools/check_vba_calls.py --root . --output test-results/check_vba_calls.json \
  --summary test-results/check_vba_calls.md
```

`check_vba_calls.py` was adopted **advisory only** in #60; #504 closed four
false negatives. `check.py` does not run it. The static
workflow runs it in a non-blocking step that adds its summary to the job page.
Its fixtures (`test_vba_calls.py`) do run in `tool-tests`. It is not a VBA
compiler: compiling in Excel stays the authoritative call check.

**What it checks.** For each configuration in `tools/vba-projects.json`, it
checks only calls it can resolve with certainty, and does so in every
conditional-compilation environment of `check_vba_conditionals.py`:
- unqualified and module-qualified calls;
- members of project classes;
- Private members used from another module;
- ambiguous public names;
- argument counts and named arguments, also of a recursive call;
- a class without a default instance (`VB_PredeclaredId = False`) used as an object (`VBA-CALL-005`);
- literal `Application.Run`, `OnTime`, `OnKey`, `OnAction`, `CallByName` and `AddressOf` targets, a target qualified by a standard module of the project whatever its name.

Anything else is reported as *unknown*, never as a defect.

**Configurations.**

| Configuration | Modules |
| --- | --- |
| `production` | The fourteen standard modules of a workbook built from the template |
| `development` | Those plus the nineteen test modules of `tests/modules/`, as in INSTALLATION.md |

The document modules (`ThisWorkbook` and the sheet modules) are listed under
`document_modules` and are not analysed. This key is a K-SACCR addition.

**Limits.**
- **Undeclared names.** An unqualified call to an undeclared name is reported only when the name matches a project prefix (`CORE_`, `SACCR_`, `M_`, `TEST_`), in any case, as VBA names are. The engine's internal procedures have no prefix, so a misspelled call to one is treated as a host or library call; the VBA compiler catches it.
- **Document modules.** Listed as classes, they produce false positives: their Excel members (`ThisWorkbook.Names`, `.Worksheets`, `.Date1904`) are unknown to the checker, which is why they are excluded.
- **Own name of a Function.** Assigning to or reading a Function's bare name is its return value, not a call. A parenthesised use of the name inside a parameterless Function is not checked, because it may index an array result.
- **Not checked:** dynamic and workbook-qualified call targets, `Object` and `Variant` receivers, and argument types.

**Complexity.** Three parser functions exceed the Ruff complexity ceiling of 15.
`pyproject.toml` exempts this one file from C901.

It does not become a blocking gate until its false-positive behaviour has been
validated over further changes.

## GitHub Actions

`.github/workflows/static-checks.yml` runs the same command with `--ci` on
pull requests targeting `main` or `release/**`, pushes to those branches, and
manual dispatch. It is installed on both `main` and the active release branch.
The job is named **Repository integrity**.

Pull requests pass their base SHA through `--base` to check the complete
proposed change. Checkout fetches the full history and verifies the exact
event SHA; for pull requests this is GitHub's test merge commit.
Push and manual runs use the runner's first-parent whitespace scope.

All gates must pass. Reports and logs from `test-results/` are uploaded
even when checks fail and retained for 30 days. The artifact name includes
the candidate SHA, run ID and attempt; `static-checks.json` also records the
candidate SHA. Missing evidence fails the upload step.

The workflow's token has `contents: read` only, checkout does not persist
credentials, and actions are pinned to full commit SHAs. It uses
GitHub-hosted Ubuntu and Python 3.10.
A successful job is static-check evidence only, not Excel validation.

Before `check.py`, the job installs the hash-locked packages of
`tools/requirements-quality-ci.txt`, PyYAML among them, which the workflow
invariants test reads the workflows with.

`.github/workflows/release-signing.yml`, **Sign release assets**, runs when a
release is published, or by hand from the default branch with a tag. It
checks the release's assets against its `SHA256SUMS.txt`, signs each file
with cosign keyless signing, verifies each signature and attaches
`<file>.sigstore.json`. Its one job holds `contents: write`, to attach the
bundles, and `id-token: write`, for the short-lived signing certificate; it
checks out no code and refuses a release that already carries signatures.
[`RELEASING.md`](../RELEASING.md#9-publish-and-verify) gives its place in a
release, [`INSTALLATION.md`](../INSTALLATION.md#released-workbook) the user's
verification.

`.github/workflows/codeql.yml`, **CodeQL**, is the code scanning advanced
setup, laid out as in the template: `actions`, `javascript-typescript` and
`python` with the `security-extended` suite. Pushes to `main`, the weekly run
and manual runs upload to code scanning from a job holding
`security-events: write`; pull requests into `main` or `release/**` run a job
with `contents: read` only, which uploads nothing and keeps the SARIF as a
30-day artifact. It is not a required check. See
[GitHub settings](../docs/GOVERNANCE.md#github-settings) for the switch from
the default setup.

`.github/workflows/scorecard.yml`, **OpenSSF Scorecard**, scores the
repository's supply-chain practices with
[OpenSSF Scorecard](https://github.com/ossf/scorecard) on pushes to `main`,
weekly on Thursday at 04:53 UTC and by hand on `main`, and publishes the result,
which the [public report](https://scorecard.dev/viewer/?uri=github.com/danielep71/K-SACCR)
and the README badge show. Its one job holds `id-token: write`, to sign the
result, and `contents: read`; it changes nothing in the repository and is not a
required check. The Scorecard service refuses a result when the workflow has a
top-level `env` or `defaults`, or the job a `run` step or another action, and
the run then fails (`fail_on_publish_error`). The findings stay in the published
report and in the run's 30-day artifact: they are not uploaded to code scanning.
The checks that count reviewers and contributors cannot score well with one
maintainer.

`.github/workflows/excel-quick.yml`, **Excel quick check**, runs the smoke check of
a pull request, or by hand the full quick check, the smoke check (#801) or the
documentation screenshots (#616), on the
self-hosted runner (label `excel`, declared for actionlint in
`.github/actionlint.yaml`) for a pull request from a branch of this repository, or by
hand. It is the one workflow that may run on a self-hosted runner; its job holds
`contents: read` and `pull-requests: write` and posts the result in the pull
request. See the
[automatic quick check](../docs/EXCEL_EVIDENCE.md#automatic-quick-check).

<a id="workflow-invariants"></a>

`check_workflows.py` holds those invariants; `test_check_workflows.py` runs
them against the repository and against a deliberate violation of each:

| Invariant | Fails when |
| --- | --- |
| Pins | A `uses:` is not pinned to a 40-character commit SHA, or an `actions/checkout` lacks `persist-credentials: false` |
| Limits | A workflow declares no top-level `permissions`, or a job has no `timeout-minutes` |
| Write permissions | A job holds a write permission other than `pull-requests` in `excel-quick.yml`/`quick`, `issues` in `labels-sync.yml`/`reconcile`, `issues` in `external-links.yml`/`audit`, `contents` in `daily-traffic.yml`/`traffic`, `issues` in `daily-traffic.yml`/`alert`, `pull-requests` in `pr-milestones.yml`/`reconcile`, `contents` and `id-token` in `release-signing.yml`/`sign`, `security-events` in `codeql.yml`/`analyze`, or `id-token` in `scorecard.yml`/`analysis`; or a workflow grants one at its top level |
| Code scanning | `codeql.yml` does not analyze `actions`, `javascript-typescript` and `python` with `security-extended` in both its push job and its pull-request job, its pull-request job uploads or holds a write permission, a job runs on the other kind of event, or its branches differ from `main` (push) and `main` plus `release/**` (pull request) |
| Repository integrity | The `static-checks.yml` job has an `if` or a `strategy`, another name, `pull_request` or `push` filters other than branches `main` and `release/**`, a concurrency group that is not one per pull request (cancelling only its superseded run) and one per other run, or `docs/GOVERNANCE.md` no longer names it as the required check |
| Label sync | The `reconcile` job of `labels-sync.yml` is not limited to the default branch |
| Settings drift | `settings-drift.yml` is missing, has events other than the schedule and manual runs, permissions other than `contents: read` at the top or in its `detect` job, a `detect` job not limited to the default branch, or no step that runs `tools/check_settings.py` |
| Scorecard | `scorecard.yml` is missing, has events other than pushes to `main`, the schedule and manual runs, top-level permissions other than `contents: read` or a top-level `env` or `defaults`; or its `analysis` job is not limited to the default branch, has permissions other than `contents: read` and `id-token: write`, an `env`, `defaults`, `container` or `services`, a runner that is not Ubuntu, a step other than checkout, the scan and the artifact upload, or does not publish the result and fail when it is refused |
| No `pull_request_target` | A workflow is triggered by `pull_request_target` |
| Milestones | `pr-milestones.yml` changes its events, its permissions, its concurrency (one group that never cancels a scan), its jobs (`reconcile` and `watch`) or their conditions, a job is not one inline step whose script contains no `${{`, the `milestone-scan` job of `labels-drift.yml` changes or runs another script than `watch`, either watch checks another workflow, or `docs/GOVERNANCE.md` no longer records the schedule-only variant |
| Self-hosted runner | A job other than `excel-quick.yml`/`quick` may run on a self-hosted runner (an expression or a group counts as one), or that job is started by an event other than `pull_request` (with `branches`) and `workflow_dispatch`, loses its condition (this repository's branches, or a run by hand), holds permissions other than `contents: read` and `pull-requests: write`, has no `timeout-minutes` of at most 220, may be cancelled while running, uses a secret, has a `run` step with `${{` or a `run` step whose `shell` lacks `-ExecutionPolicy Bypass`; its workflow has top-level permissions other than `{}` |
| Dependabot | An ecosystem the repository pins (`github-actions`, `pip`) has no block or more than one, or a block sets a milestone, lacks the `bug.yml` assignee, or has a priority other than exactly `P3` |

The traffic tests also enforce step-scoped App credentials, the exact token
action inputs and preflight ordering. Deliberate credential leaks are rejected;
the preflight script is exercised with each missing-credential combination.

The same test runs the milestone workflow's inline scripts against a fake API:
a pull request's milestone is cleared, a scan crosses pages (read from the
`page=` parameter, not `per_page=`), a second scan changes nothing, an issue is
refused, and every HTTP error fails with a one-line annotation naming its kind.
The watch passes a late run or one dropped run, and fails a disabled workflow, a
scheduled run more than 72 hours old, a missing one, or an unsuccessful one.

After `check.py`, the same job runs three quality steps. Each runs even if an
earlier step failed, so one run reports every problem, and each failure fails the
job:

| Step | Checks |
| --- | --- |
| Ruff | `ruff check tools desktop`, all the Python of the repository, with the rules in `pyproject.toml`; a probe proves the complexity ceiling of 15 is active |
| mypy | `mypy --strict` over every module in `tools/`, tests included; a probe proves an unannotated function is rejected |
| actionlint | Every workflow in `.github/workflows/`, including shellcheck on `run:` scripts |

Ruff, mypy and PyYAML install from `tools/requirements-quality-ci.txt` with
`--require-hashes --only-binary=:all:`. The actionlint archive is downloaded at a
pinned version and verified against its SHA-256 before use. Their outputs are in
the uploaded report. To run Ruff and mypy locally, with Python 3.10:

```sh
python -m pip install --require-hashes --only-binary=:all: -r tools/requirements-quality-ci.txt
ruff check tools desktop
mypy
```

The Python packages used outside CI are pinned in `tools/requirements-local.txt`:
PySide6 for the desktop application and preview, pywin32 for the desktop
application's Excel engine (Windows only), Pillow for `ribbon_icons.py --write`
and `screenshots.py`, and the ORE release of `ore_saccr_probe.py`. CI installs
none of them; the tests that need PySide6 or Pillow are skipped without them.
Install what is needed into the checkout's environment, for example
`python -m pip install -r tools/requirements-local.txt`. Between the two files
every external Python package the code imports is listed.

<a id="test-coverage"></a>

### Test coverage

The Python tests cover **88%** of the statements of `tools/` and `desktop/`
with PySide6 and Pillow installed, and **72%** without them, as in CI, where
the tests that need them are skipped. Measured on 2026-12-30 on
`release/1.3.7`, with coverage.py 7.18.1 and Python 3.13, over 21,368
statements:

| Environment | Tests run | Skipped | `tools/` | `desktop/` | Total |
| --- | --- | --- | --- | --- | --- |
| PySide6 6.12.1 and Pillow installed | 1475 | 64 | 88% | 88% | 88% |
| Without them, as in CI | 1475 | 141 | 87% | 44% | 72% |

Not counted: the test modules themselves (`tools/test_*.py`) and files without
a statement. The Python that the tests start in a subprocess is counted too.
Outside the measure: VBA, which no free tool measures (its suites run in
Excel; see [`tests/README.md`](../tests/README.md)), PowerShell and the
JavaScript label scripts; the tests that need PowerShell 7 (`pwsh`) were
skipped in both runs. The settings are under `[tool.coverage]` in
`pyproject.toml`. To measure again, from the repository root:

```sh
python -m pip install coverage
python -m coverage run -m unittest discover -s tools -p 'test_*.py'
python -m coverage combine
python -m coverage report
```

### Label workflows

`.github/workflows/labels-sync.yml` and `labels-drift.yml` keep the issue
labels equal to `.github/labels.json`; [`docs/GOVERNANCE.md`](../docs/GOVERNANCE.md#label-workflows)
describes them. Their token defaults to `contents: read`:

| Workflow | Job | Runs on | Permissions |
| --- | --- | --- | --- |
| Sync issue labels | Validate label manifest | Pull requests to `main` or `release/**` that change the label inputs | `contents: read` |
| Sync issue labels | Reconcile live labels | Pushes to `main` that change the label inputs, manual dispatch on `main` | `contents: read`, `issues: write` |
| Detect issue-label drift | Label drift fixtures | Pull requests to `main` or `release/**` that change the label inputs | `contents: read` |
| Detect issue-label drift | Live label drift | Daily at 05:17 UTC, manual dispatch | `contents: read`, `issues: read` |

Every checkout sets `persist-credentials: false`.

### Milestone workflow

`.github/workflows/pr-milestones.yml` keeps milestones on issues only. Its
single job runs trusted inline Python, with no checkout, and is the only place
the workflow has permissions: `issues: read`, to read the item, and
`pull-requests: write`, so that it can clear a pull request's milestone
through the issues API. It refuses to change an item
that is not a pull request. It runs daily at 03:17 UTC, on manual dispatch and
on a push to `main` that changes the workflow, for every pull request; the job
runs only on the schedule and the default branch. It has no
`pull_request_target` trigger: GitHub refuses that event on public
repositories by default (#967), and the policy is not relaxed, so a milestone
set on a pull request by mistake stays until the next daily run. The inline
script still clears a single pull request when its event names one; the
tests cover that path.

### Settings drift workflow

`.github/workflows/settings-drift.yml`, **Detect settings drift**, compares the
live rulesets and merge settings with `docs/setup/repository-settings.json`
(#978). It runs weekly on Monday at 04:43 UTC and on manual dispatch, only on
the default branch, with `contents: read` and nothing else; it sends GET
requests only and never changes a setting. It fails on drift and writes the
report to the job summary. It is not a required check.

The workflow's token cannot read every value: the merge settings and the
bypass lists of the rulesets are listed as not checked, never as a match. An
administrator's token reads them all, so the same tool is run by hand with one,
for example before an integration, from an up-to-date clone of `main`:

```powershell
cd C:\path\to\K-SACCR
$env:GITHUB_TOKEN = gh auth token
python tools/check_settings.py --repo danielep71/K-SACCR
Remove-Item Env:GITHUB_TOKEN
```

The comparison ignores the order of rules, refs and other arrays and the
response metadata (ids, links, dates); a ruleset that is on the repository but
not in the manifest is drift too. A change to a ruleset or a merge setting
updates the manifest and the [GitHub settings](../docs/GOVERNANCE.md#github-settings)
table in the same pull request; the manifest records K-SACCR's deliberate
differences from the template as they are.

### Issue triage workflow

`.github/workflows/issue-triage.yml` runs `check_issues.py` on every issue
event (opened, edited, reopened, closed, labelled, assigned, milestoned and
their reverses) and on manual dispatch, with `contents`, `issues` and
`pull-requests` read permissions. It applies the rules of
[`docs/GOVERNANCE.md`](../docs/GOVERNANCE.md#triage-check) to every open issue,
writes the findings to the job summary and keeps the JSON report for 30 days.
It never changes an issue. Issue events run it from `main`.

```sh
GITHUB_TOKEN=<token with issues:read and pull-requests:read> python tools/check_issues.py --repository danielep71/K-SACCR
python tools/check_issues.py --input issues.json --repo-name danielep71/K-SACCR   # issues exported as GitHub REST JSON
python tools/check_issues.py --check-config        # forms and label catalogue only
```

Exit code 0 means PASS, 1 a finding and 2 an error.

## Traffic history

`.github/workflows/daily-traffic.yml` runs
daily at 06:00 UTC and on manual dispatch, from the default branch only. It
reads GitHub's traffic API, which keeps just 14 days, and appends the snapshot
to CSV files under `data/` on the orphan `traffic-history` branch: totals,
daily views and clones, referrers and popular paths. The first run creates the
branch. It also opens an alert issue, assigned and labelled **P3**, on a views
spike, a new star or fork, or a new referrer with at least five
views.

The workflow's token defaults to `contents: read`; only the traffic job
receives `contents: write`, to push the CSV history to `traffic-history`,
while a separate alert job receives only `issues: write`. It consumes a CSV
artifact from the successful collection job, with no checkout, analytics
environment or App credentials. The collection checkout keeps no
credentials: the token reaches git only in the push to `traffic-history`, as a
masked authorization header on that one command. The traffic API uses a
short-lived GitHub App installation token scoped to this repository and
`Administration: read`. Only **Create the traffic App token** receives the
private key; only **Fetch GitHub traffic API data** receives the installation
token. The preflight sees only whether the key is set. The token action revokes
the token at job completion; there is no personal-token fallback.

The badge files under `data/badges/` remain shields.io endpoint files. This is
analytics, not CI: it runs inline collection scripts, not repository code.
Clone counts remain in history and badges but never trigger alerts alone.
API calls have five bounded retries, a 300-second retry window and 60-second
request timeout; all responses must succeed and validate before history is pushed.
History pushes have three attempts: a rejection fetches the complete remote branch
and rebuilds CSVs from the frozen snapshot before retrying. A newer remote snapshot
wins. No force push is used. The move to the App, in 1.1.0 (#502), did not
change the CSV layout or the collection semantics.

### App setup

The App and its credentials are in place. These steps set them up again, for a
new App, a new key or a re-installation:

1. In the owning account's **Settings → Developer settings → GitHub Apps**,
   create or use the dedicated traffic App, with its webhook disabled and
   only **Administration: Read-only** (plus GitHub's mandatory Metadata read).
   Install it on **K-SACCR**, selecting only the intended repositories.
2. Generate a dedicated private key. In **Repository Settings → Environments
   → analytics**, retain the deployment restriction to the default branch
   (`main`). Create the environment **variable** `TRAFFIC_APP_CLIENT_ID` with
   the App's Client ID and the environment **secret** `TRAFFIC_APP_PRIVATE_KEY`
   with the complete PEM. Do not use repository secrets; an environment secret
   overrides a repository secret of the same name. Remove the downloaded key
   after securely saving it in the environment; never attach it to a PR or chat.
3. The scheduled workflow runs from `main`: a change to it on the release
   branch is not active until it is integrated.
4. Run **Actions → Daily traffic export → Run workflow** on `main`. Check the
   configuration, token, fetch and push steps, then verify a new commit on
   `traffic-history` with the expected updated `data/` CSVs.
5. Delete any replaced key or personal token, such as an old `TRAFFIC_TOKEN`
   secret in `analytics`. These steps are performed by hand.

Missing credentials fail with an error naming the `analytics` environment.
Token creation failures require checking the Client ID, private key and App
installation. Fetch 403/404 responses require checking the installation and
accepted Administration read permission. Fix configuration and repeat the
manual run; do not restore a PAT fallback. Missed data older than GitHub's
14-day retention window cannot be recovered by a later collection.

### Private-key rotation

Rotate every 90 days, immediately on suspected exposure, or when someone other
than the maintainer changes the workflow. Generate a new App key, replace
`TRAFFIC_APP_PRIVATE_KEY` in **analytics**, and run the workflow on `main`.
Verify successful fetching and the data commit, then delete the old key from
App settings after checking its fingerprint. If a key is compromised, revoke
it immediately rather than waiting for this verification. Installation tokens
expire after one hour and are revoked by the action at job completion; do not
set `skip-token-revoke`.

## Dependency updates

`.github/dependabot.yml` asks Dependabot for weekly version updates every
Monday at 06:00 Europe/Rome:

- GitHub Actions pinned in the workflows.
- Python dependencies in `/tools`: the hash-locked
  `requirements-quality-ci.txt` of CI and `requirements-local.txt`, the
  packages used outside CI (the desktop application among them). Eligible
  Python updates are grouped into one `python-tools` pull request.
- The steps of `github/codeql-action` are grouped into one `codeql-action`
  pull request: CodeQL fails when `init` and `analyze` run different versions.

Both ecosystems wait 14 days after the release of a version before it is
proposed (`cooldown`, checked by `check_workflows.py`).

Both ecosystems target the active release branch (`target-branch`), use
labels `ci` and `P3` and assign `danielep71`. Dependabot reads this
configuration from the default branch, so changes take effect only after
integration into `main`. Update both `target-branch` values whenever a new
release branch is opened.

Review each update pull request like any other:

1. Check release notes and package provenance. GitHub Actions must retain full
   40-character SHA pins and trailing version comments. Python updates must
   retain exact versions and reviewed hashes compatible with the CI platform;
   the hash-checked, binary-only installation must pass.
2. Let **Repository integrity** run, including Ruff, mypy and actionlint, and
   confirm it is green.
3. Squash-merge it yourself. Nothing is merged or approved automatically, and
   Dependabot alerts are never dismissed automatically.

The cooldown applies to version updates, not security updates. Dependabot
security updates are enabled as well. GitHub opens them against the default
branch, `main`, whatever `target-branch` says. Do not merge one there: make the
same dependency change on the active release branch in a reviewed pull request,
then close the Dependabot pull request with a link to it.

The actionlint binary remains outside Dependabot's Python coverage. Update
its version and checksum in the workflow `env` through a reviewed pull request.
Whether GitHub blocks merging on this check depends on the repository's
branch rulesets.

### Workflow guard additions (#542)

The workflow checker requires semantic version comments on SHA pins,
`--require-hashes` on pip install commands, matching declared runtime versions,
and Dependabot targets matching the active release branch in governance.
The `minimum-python` job tests on Python 3.10.19 independently of the primary
runtime policy. `check_links.py` is an offline gate in `check.py`: it checks tracked Markdown
relative targets and fragments, explicit anchors, reference links and duplicate
heading slugs. Code blocks/spans and remote URLs are excluded. Reports name the
source file, line and destination; released manuals currently need no exceptions.

`check_external_links.py` checks remote URLs with three attempts and bounded
concurrency/timeouts. Repeated 404/410 responses are broken; authentication,
rate limiting, server and network failures are inconclusive. A github.com
repository page is verified through the GitHub API first, with the workflow's
token when there is one, because GitHub answers scripted requests to its web
pages with rate limits and, for some pages, 403 or 404 that a browser does not
see (#649): the repository for a listing page with nothing below it, such
as the stargazers, and, for the page of an optional feature (an issues
search, the milestones, the wiki's home, the discussions), only with that
feature on in the repository's record; a commit listing for
`commits/<ref>`; a comparison for `compare/<range>`; an issue, pull request,
milestone or
release by number or tag; a file or folder at a ref for `blob` and `tree`, a
ref with slashes tried at every split; a user or organization page is
verified as the account. A page the API does not confirm is
fetched from the web as any other URL before it is reported. The Monday workflow
maintains one marked issue, reopening/updating it on failures and closing it when
all URLs respond. Its single job, `audit`, checks and reports, and is the only
place the workflow has `issues: write`. A local run without
`--publish` writes a report and never changes GitHub. External checks are not a
blocking PR gate because availability is transient.

### VBA identifiers, dependencies and shared lexer (#538)

`check.py` runs `check_vba_identifiers.py` as an advisory inventory and
`check_vba_dependencies.py` as a gate, for production, development and example
source sets separately and for every supported conditional-compilation environment.
Both emit JSON through `--output` and honor `--root`. Identifier findings do not
fail CI; analysis failures do. Unknown root names are reported with procedure,
line and environment. Locals, parameters, module/project declarations and explicit
VBA/Excel names are recognized; there is no blanket `vb*` or `xl*` exemption.
External member names, late binding and dynamic expressions are outside the
identifier verdict: Excel compilation is still required.

The dependency gate checks resolved static references, including unqualified
project names and declared types (including the build's default `VBAProject`
qualification), against `docs/REPOSITORY_STRUCTURE.md`.
`vba-dependency-exceptions.json` lists the existing #220 source/target exceptions;
new forbidden edges fail. Exceptions are exact pairs, not wildcard or whole-layer
exemptions. They must be removed when their coupling is removed under #220.

`check_source.py` rejects non-ASCII characters outside VBA string literals,
including comments; quotation marks inside comments do not exempt their text.
`vba_lexer.py` shares tokenization, comment/string handling, logical lines and
statement splitting. The jump checker keeps its string-masking profile, while
the call, conditional and public API checkers preserve strings. Existing findings
and fixture outcomes remain unchanged by this extraction.

`test_vba_static_gates.py` supplies valid/defective twins for undeclared names,
layer inversions, host access, exceptions, conditional compilation and ASCII.
These gates change no VBA source, workbook or calculation behavior.

## Stable diagnostic registry

`python tools/check_diagnostics.py --root .` checks the [Checks diagnostic contract](../docs/DIAGNOSTICS.md), all engine emission sites, active/retired codes and unused entries. It runs in `tools/check.py`; mutation tests run with the tooling suite.
