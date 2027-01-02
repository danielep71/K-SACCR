# K-SACCR Security Policy

## Supported versions

| Version | Supported |
| --- | --- |
| 1.3.8 (tag `v1.3.8`) | The last public release: security reports only, accepted and assessed until 2027-12-31 ([security-only window](#security-only-window)) |
| 1.3.7 (tag `v1.3.7`) | No: superseded by 1.3.8, which corrects the input prompt of the FX rates |
| 1.3.6 (tag `v1.3.6`) | No: superseded by 1.3.7 |
| 1.3.5 (tag `v1.3.5`) | No: superseded by 1.3.6 |
| 1.3.0 (tag `v1.3.0`) | No: superseded by 1.3.5 |
| 1.2.0 (tag `v1.2.0`) | No: superseded by 1.3.0 |
| 1.1.0 (tag `v1.1.0`) | No: superseded by 1.2.0 |
| 1.0.2 (tag `v1.0.2`) | No: superseded by 1.1.0 |
| 1.0.1 (tag `v1.0.1`) | No: superseded by 1.0.2 |
| 1.0.0 (tag `v1.0.0`) | No: superseded by 1.0.1, which changes no calculation |
| `main` and `release/1.3.8` after the release | No: they take only documentation changes |

1.3.8 is the last public release of K-SACCR: development continues privately,
and no later version, patch release included, is published in this repository.
The files of a published release are never replaced: the release workflow adds
their Sigstore signatures, and the workbooks of 1.0.0 to 1.3.6 were removed after
1.3.7.
Modified copies and unofficial mirrors are unsupported
unless the problem is reproduced in this repository. Reports must identify a
full commit SHA.

<a id="security-only-window"></a>

### Security-only window

Until **2027-12-31** suspected vulnerabilities of the last public release and
of this repository's workflows are accepted and assessed, as described below.
Nothing else is taken up: no new feature, no calculation change and no other
correction. No date for a fix and no new version is promised: the reporter is
told what the assessment found and what follows from it. Reports received
after 2027-12-31 are not assessed.

The [security assurance case](docs/ASSURANCE_CASE.md) states the security
requirements, threats and trust boundaries, and argues how the design and the
code meet them.

Every file of a release from 1.2.0 on has a Sigstore signature,
`<file>.sigstore.json`, made by the repository's release workflow; releases
1.0.0 to 1.1.0 carry SHA-256 checksums only.
[`INSTALLATION.md`](INSTALLATION.md#released-workbook) shows how to verify them.

## Reporting a vulnerability

Do **not** disclose a suspected vulnerability in an issue, pull request, commit
message, sample workbook or screenshot.

Report it privately through GitHub: the repository's **Security** tab →
**Report a vulnerability**
([form](https://github.com/danielep71/K-SACCR/security/advisories/new)). It is
the only channel: a report needs a GitHub account and reaches the maintainer
alone. If the form does not open, do not write the details anywhere public;
try again later.

Include:

- the full commit SHA and the affected file, procedure or workflow;
- the Excel/Office build, bitness and Windows version, where relevant;
- the impact and minimal reproduction steps, with no real portfolio data; and
- any tested workaround.

## Response targets

K-SACCR is maintained by one person; the targets hold during the
[security-only window](#security-only-window) and are best effort, not a
contractual SLA: acknowledgement within 5 business days, an initial assessment
within 10 business days after sufficient evidence, and an update at least every
14 days while investigating. They cover the answer to a report, not a fix.
Disclosure timing is agreed with the reporter according to severity.

## Scope

**In scope:** the exported VBA and the workbook template in `src/`, the test
modules in `tests/`, the tooling in [`tools/`](tools/README.md), and the GitHub
Actions workflows.

**Out of scope:** vulnerabilities in Excel, Office, Windows, GitHub, Python or
Node.js themselves; organization-controlled macro and deployment policy;
malicious VBA already trusted in the same Excel process; modified copies; and
ordinary defects without concrete security impact, such as an incorrect
exposure figure, which are not taken up after 1.3.8.

## Runtime risk surface

- **Workbook macros** read the input sheets, write the output sheets, show
  message boxes, and switch screen updating, events and calculation mode during
  a run, restoring them afterwards.
- **CSV check** (`M_Main.CheckTradesCsv` and `CheckNettingSetsCsv`) reads the
  file chosen in `Application.GetOpenFilename` up to the contract's 128 MiB
  limit and writes nothing; the size is checked before the file is read.
- **Import CSV** (`M_Main.ImportTradesCsv` and `ImportNettingSetsCsv`) reads
  the file chosen in `Application.GetOpenFilename` with the same reader and
  limit and writes its records as text to the staging sheet `Import_Trades`
  or `Import_NettingSets`; when that sheet has changes since its last load, it
  asks before replacing them. It writes no file.
- **Commit import** (`M_Main.CommitImport`) overwrites the input sheets
  `NettingSets` and `Trades` with the staged rows of a current `VALID`
  validation, only after a confirmation (OK or Cancel, Cancel by default)
  naming each sheet and the rows that replace its rows.
- **Bank and counterparty files** (`M_Main.ImportBankNettingSetsCsv`,
  `ImportBankTradesCsv` and `ImportCounterpartiesCsv`) read the file chosen in
  `Application.GetOpenFilename` with the same reader and limit and, after a
  confirmation when the sheet holds data, replace the rows of `BankNettingSets`,
  `BankTrades` or `Counterparties`. Their template exports
  (`ExportBankNettingSetsCsvTemplate`, `ExportBankTradesCsvTemplate` and
  `ExportCounterpartiesCsvTemplate`) write as Export CSV template does.
- **Export evidence** (`M_Main.ExportEvidence`) and **Export CSV template**
  (`M_Main.ExportTradesCsvTemplate` and `ExportNettingSetsCsvTemplate`) ask for
  a file name with `Application.GetSaveAsFilename` and write the evidence CSV
  or the blank template there. For these two exports an existing file of that
  name, hidden ones included, is deleted and replaced without a further prompt
  from the macro; a read-only file is left unchanged and the export fails.
- **Export report** (`M_Main.ExportReport`, #259) asks for a file name with
  `Application.GetSaveAsFilename` and writes the report there as a PDF or an
  XLSX, chosen by the extension. The report is built in a new workbook that is
  closed without saving; the XLSX holds values only, with no macro and no link
  to the workbook. It is saved beside the target under a new name and then
  renamed, replacing an existing file of that name, hidden ones included,
  without a further prompt; a read-only file is left unchanged and the export
  fails. Each chart of the PDF is pictured through a file in the user's
  temporary folder, deleted at once.
- **Export import specifications** (`M_Main.ExportImportSpecification`) asks
  for a file name with `Application.GetSaveAsFilename`, asks before replacing
  an existing file of that name, and writes the import specification page
  there. When the user agrees, it opens the page with
  `ThisWorkbook.FollowHyperlink`, in the application Windows associates with
  `.html` files.
- **Test suites** and the benchmark `TEST_Benchmark` also write the input and
  output sheets. In `%TEMP%` (or the workbook's folder) `TEST_Reconcile` and
  `TEST_CsvReader` write and delete five CSV files and one,
  `TEST_Import` writes and deletes `K-SACCR_import_test.csv` and
  `K-SACCR_import_spec_test.html`, and `TEST_Benchmark.RunCsvBenchmark` writes
  each of its files as `K-SACCR_csv_benchmark_<n>.csv`, under a number not
  already taken, and deletes it once read. `TEST_MainState` writes and deletes
  two evidence files (`K-SACCR_evidence_test_*.csv`) and `TEST_Report` its PDF
  and XLSX reports. Run them only in a development workbook.
  `src/` and `tests/` start no process: they contain no `Shell` statement,
  no `WScript.Shell` and no other launch of a program, and one `Declare`,
  described below. `CreateObject` appears once, in `M_Main`, never in
  `src/core`: the item that follows.
- **ECB rates.** **Download prices** on Params (`M_Main.DownloadClosingPrices`,
  #745), with the ECB reference rate chosen as the source and after a
  confirmation, asks the ECB data portal for the euro reference rates through
  `CreateObject("MSXML2.XMLHTTP.6.0")` over HTTPS; the request carries the
  currency codes and two dates, nothing else. It is the workbook's only network
  access; the closing-price source uses Excel's own `STOCKHISTORY`.
- **K-SACCR Desktop** (`M_Main.OpenDesktopPreview`, #861, the Ribbon's
  **K-SACCR Desktop**, named Desktop preview until #905) starts nothing: managed endpoints rightly block Office
  macros that start programs. It finds the repository checkout (the
  `KSACCR_HOME` environment variable, a folder stored in the hidden workbook
  name `ksDesktopCheckout` by the user's earlier choice, the workbook's folder
  or one above it, or a folder the user picks) and copies the path of the
  launcher `desktop\preview\Start-Desktop-Preview.cmd` to the clipboard,
  through a cell of the hidden Lists sheet, to paste in File Explorer. Both
  places keep the path when the workbook is saved: to share the workbook, use
  a copy in which the command was never run. The user runs the launcher from File Explorer or a terminal, not
  Office: it runs the checkout's `.venv\Scripts\python.exe` on
  `desktop\preview\ksaccr_desktop_preview.py --check`, then `pythonw.exe` on
  the same script. **Trust boundary:** whoever can write to the checkout, its
  `.venv` included, decides what the launcher runs; treat the checkout as code
  you trust, as you treat the workbook's macros. The preview reads the
  repository's test fixtures only and writes nothing but its log of start-up
  errors, `%TEMP%\K-SACCR_desktop_preview.log`.
- **Hidden Excel of the desktop application** (#696, decision of
  2026-12-07). The Python desktop application, an unfinished preview, runs the engine
  workbook in an Excel process of its own, started with `DispatchEx` through
  `pywin32`: invisible, with alerts off, on a copy of the workbook in a private
  run folder, never on the user's own workbook. This is the application's
  code, not a workbook macro, and it starts nothing else. It changes no
  security setting: the macros run only if the Trust Center allows them
  (the default), or, when the user chooses `SESSION_LOW` in the settings, in
  that one Excel session only; where a policy blocks automation or macros the
  run stops with `ENGINE-UNAVAILABLE` and the adapter tries no other route.
  After every run, successful or not, it closes the copy without saving, quits
  Excel and ends that process if it has not exited; the process ids it started
  are recorded, and an Excel left by a crashed session is ended at the next
  start only if it is still an Excel. See
  [`docs/desktop/ENGINE.md`](docs/desktop/ENGINE.md). **Trust boundary:**
  whoever can write to the engine workbook decides what its macros do; treat
  the workbook as you treat the checkout.
- **Windows API.** `M_Ribbon` declares one function of Windows,
  `RtlMoveMemory` of `kernel32`, with `PtrSafe` and `LongPtr`. It copies the
  Ribbon object's pointer into an object variable to recover the K-SACCR tab
  after a VBA state reset (#216). The pointer is kept in the hidden workbook
  name `ksRibbonPointer` with the window handle of the Excel session, used only
  in that session, and removed before every save, so no file carries it.
  Nothing is installed, registered or loaded beyond `kernel32`, which every
  Windows process has.
- **Approved exceptions.** Workbook macros start no program, create no
  shell object and call no Windows API, with two exceptions approved
  on 2026-12-05: the `RtlMoveMemory` declaration of `M_Ribbon` and the
  `MSXML2.XMLHTTP.6.0` request for the ECB reference rates in `M_Main`, both
  described above. The desktop application's hidden Excel is not a workbook
  macro and is recorded separately above. Any other exception needs a new
  decision recorded here.
- **Local tooling.** `tools/Sync-SACCR-VBA.ps1`, `tools/Export-SACCR-VBA.ps1`
  and the scripts that build workbooks through the first
  (`tools/Certify-SACCR.ps1`, `tools/Check-SACCR-Protection.ps1` and
  `tools/Verify-SACCR-Branch.ps1`) need Excel's **Trust access to the VBA
  project object model** setting, which none of them changes. `Certify-SACCR.ps1` and
  `Check-SACCR-Protection.ps1`, which it runs, open their workbooks following
  the Trust Center macro setting and ask the operator to enable content; the
  protection checks also open the production workbook with its macros
  disabled for this Excel session only. `Verify-SACCR-Branch.ps1 -Quick`, the
  pull-request check, and `Check-SACCR-Protection.ps1 -Unattended`, which it
  runs, instead enable the macros of the workbooks they build for their own
  Excel session only (`AutomationSecurity` Low), without touching the Trust
  Center. The
  `.cmd` launchers run PowerShell with `-ExecutionPolicy Bypass`, and
  `Sync-SACCR-VBA-Downloads.cmd` imports modules from a folder such as
  Downloads: use it only with files obtained from this repository.
- **Automation.** Workflow permissions and credentials are described in
  [`tools/README.md`](tools/README.md#github-actions). The
  [traffic export](tools/README.md#traffic-history) uses a dedicated GitHub App
  with only Administration: Read-only. Its client ID and private key are held
  in the `analytics` environment; only the token step receives the key and
  only the fetch step receives the short-lived installation token. Follow the
  linked setup and rotation procedure. Rotate the private key every 90 days,
  immediately on suspected exposure, and if anyone but the maintainer changes the
  workflow. Never disclose the key in an issue, PR, log or chat.

## Data and secrets

Test fixtures and examples are synthetic. Never commit, attach or send real
trades, portfolios, counterparty or client data, credentials, tokens or
internal paths. Excel files can hold sensitive material outside visible cells.
Revoke or rotate an exposed secret at once, before reporting.

## Safe harbor

The project will not initiate or recommend legal action for good-faith
research that follows this policy, stays within project-owned source, avoids
privacy violations and destructive actions, and is reported privately. This
does not authorize testing third-party systems; no bug bounty is offered.
