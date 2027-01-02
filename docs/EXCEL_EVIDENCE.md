# 🪟 Excel Evidence

[![Execution: manual](https://img.shields.io/badge/execution-manual-1D76DB)](#manual-procedure)
[![Binding: exact SHA](https://img.shields.io/badge/binding-exact%20SHA-217346)](#what-a-record-binds)
[![Validator: offline](https://img.shields.io/badge/validator-offline-6f42c1)](#validating-a-bundle)

This document defines how a run of K-SACCR in Excel is recorded so that it can be
tied to one exact commit and checked. It is authoritative for the **evidence
record, the manual Windows/Excel procedure and the validator**. How to build the
workbook is in [`INSTALLATION.md`](../INSTALLATION.md#importing-vba-into-excel);
when evidence is required is in [`CONTRIBUTING.md`](../CONTRIBUTING.md) and
[`RELEASING.md`](../RELEASING.md).

> [!IMPORTANT]
> The validator, `tools/check_excel_evidence.py`, never runs Excel. It checks
> that a record is complete and consistent and that its sources and logs match
> the candidate commit. It cannot prove what a person did. `NOT_RUN`,
> `UNAVAILABLE`, static checks and synthetic fixtures are never an Excel pass.

Execution is **manual**: an operator runs Excel interactively on the Windows
host, with one command or step by step. The one automated Excel job was the quick
check of a pull request on the self-hosted runner, unregistered on 2026-12-31
([Automatic quick check](#automatic-quick-check)); it was not a certification and
wrote no record. Neither way changes macro security or Trust Center settings.

<a id="what-a-record-binds"></a>

## 🔗 What a record binds

An evidence bundle is a folder outside the checkout containing `host.json` and
the logs it cites. The record binds:

| Item | Bound to |
| --- | --- |
| Candidate | Full 40-character commit SHA; the import log must name it |
| Sources | Every `.bas`, `.cls` and `.frm` under `src/` and `tests/` at that commit, plus each form's `.frx` and the workbook template `src/workbook/SACCR_Template.xlsx`, with the SHA-256 of the exact bytes stored in Git. `examples/` is not imported |
| Policy | `.github/excel-evidence-policy.json` **at that commit**: repository, the harness entry point, ordered cases, assertion count and expected-error cases, the required references, and every other suite with its entry point, case count and check count per bitness |
| Environment | Excel version and build, Office bitness, Windows version and architecture, VBA runtime, references, macro policy and VBA-project access as found, and `trust_changes: false` |
| Logs | Each cited log's SHA-256; a log changed after the record was written fails |
| Harness | For a passing or failed regression: exactly one normal-mode `TEST_Harness.RunTests` report whose `CANDIDATE`, `ENVIRONMENT`, `CASE`, count, `CLEANUP` and `RESULT` lines agree with the record and the policy |
| Suites | Every other suite the policy lists, in its order, each run on its own: one normal-mode report whose `CANDIDATE`, `SUITE`, `MODE`, `CASE` and `RESULT` lines agree with the record and, for a pass, with the policy's counts and `restore=PASS` |
| Summary | Optional: one `TEST_Suite.Test_RunAll` summary whose line for each suite agrees with that suite's own report |

Source digests are of the bytes **stored in Git (LF)**, not of the CRLF files
in a Windows checkout, so do not compute them with `Get-FileHash`. Print them
with the validator:

```sh
python tools/check_excel_evidence.py --candidate-sha FULL_SHA --inventory
```

The policy changes together with the suites: adding a case or a check to a
test module updates `.github/excel-evidence-policy.json`, and the test counts
the root `README.md` shows, in the same pull request. The
`excel-evidence-policy` gate of `python tools/check.py` holds the policy to
the test modules and the README; what it compares is listed in its row of the
[gate table](../tools/README.md#gates). The gate runs
`python tools/check_excel_evidence.py --check-policy`, which checks the
working tree of the repository given by `--root` (default: the current
directory) and needs no candidate or bundle.

<a id="one-command-certification"></a>

## ⚡ One-command certification

`tools/Certify-SACCR.ps1` does the manual procedure below in one run (#535). It
needs Windows desktop Excel with *Trust access to the VBA project object
model* already on, Python 3.10 or later, and a clean checkout of the
candidate:

```powershell
git fetch origin
git switch --detach FULL_SHA
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Certify-SACCR.ps1
```

or double-click `tools\Certify-SACCR.cmd`. The script:

1. takes the candidate SHA from Git and refuses a working tree with changes;
2. creates the bundle folder `saccr-evidence-SHORTSHA` next to the checkout
   (`-BundleDir` names another; a folder that is not empty is refused) and
   starts `session.log`;
3. takes the machine's Excel runner lock (`tools/ExcelRunnerLock.ps1`, the
   same lock as the [automatic quick check](#automatic-quick-check)): it
   waits while a job or another certification holds it, then for any open
   Excel to close, and releases it after the protection checks. Inside a
   workflow job, which holds the lock already, it is not taken again;
4. records Windows, the Excel version and build, Office bitness, the macro
   setting and VBA-project access as found, and stops if VBA-project access
   is off; it never changes either setting;
5. builds a development workbook in the bundle from the template and the
   source (`Sync-SACCR-VBA.ps1 -Mode Development -FromTemplate`);
6. opens it in a visible Excel with its macros enabled for that Excel
   session only, so that nobody clicks **Enable Content** (#869). The Trust
   Center setting is not changed. With `-Attended` it follows the Trust
   Center macro setting instead and, when the macros are disabled, asks the
   operator to click **Enable Content** and waits;
7. compiles the project (**Debug → Compile VBAProject**, with the VBE window
   shown). If the command does not turn grey, the run fails with that
   reason; with `-Attended` the script asks the operator to compile in the
   VBE and say whether it completed with no error, and the compile result
   records that the operator saw it. It then runs
   `TEST_Suite.Certify`. That runs the harness and every suite of the policy
   once each, on its own, each into its own log (`harness.log`,
   `TEST_Formulas.log`, …), then the harness's two
   [negative controls](#negative-controls) into `harness-injected.log` and
   `harness-skipped.log`, then `Test_RunAll` into `summary.log`. Each log
   starts with `CANDIDATE=` and the SHA, written by the workbook, followed by
   every line the run printed, as UTF-8; the Immediate window's 200-line limit
   no longer applies. An existing log is never replaced;
8. closes the workbook without saving and runs
   `tools/Check-SACCR-Protection.ps1 -Unattended` (without `-Unattended`
   when the run is `-Attended`), the
   [manual protection checks](workbook/WORKBOOK_PROTECTION.md#manual-checks)
   on a production workbook built from the same checkout in the bundle's
   `protection` folder. It writes one line per check, and a final `RESULT=`
   line, to `protection-checks.txt`, and the summary to `session.log`;
9. writes `session.json` (the observed environment, the import and compile
   results, whether the workbook closed) and runs
   `tools/write_excel_evidence.py`. That writes `host.json` from the logs, as
   the [record template](#record-template) describes, and validates the
   bundle. The script's exit code is 0 only when the bundle validates as
   `PASS` and the 14 protection checks pass.

`-Operator` sets the record's operator (by default "Operator not named, local
Windows workstation"), and `-Python` the Python command. The run asks
nothing and needs no one at the keyboard. With `-Attended`, the operator
enables content once for the development workbook and, unless Excel trusts
the file from then on, again for the production workbook each time it is
reopened.
Keep a non-passing bundle as it is. When the script
cannot be used, follow the manual procedure.

<a id="pull-request-check"></a>

### Pull-request check

A pull request's branch needs no certification: `tools/Verify-SACCR-Branch.ps1
-Branch NAME -Quick` checks it out and runs the quick check (#618),
unattended, in `saccr-verify-SHORTSHA` next to the checkout. It builds the
development workbook, opens it with its macros enabled for that Excel
session only (the Trust Center is not changed), compiles it, runs
`Test_RunAll` once, into `summary.log` with the `CANDIDATE=` line
(`TEST_Suite.Verify`), reviews every sheet, and runs the 14 protection
checks with `Check-SACCR-Protection.ps1 -Unattended`. Its
`verify-summary.txt` says so in its first line.

A run on a desktop in use is not reliable (#869): leave the machine alone while
it runs. The sheet review's
pictures copy what the screen shows, so a window in front of Excel or a locked
screen can leave one empty; its line in `sheet-review.txt` then says so. Office
add-ins and dialogs of an interactive session can keep an Excel from exiting:
the scripts release every Excel object they hold and wait for each Excel they
close to exit, refuse a workbook that opens read-only, check that every save reached the file,
and leave no Excel they started behind. Repeat a run that failed on a desktop in
use with the machine left alone; do not accept it.

The sheet review (#706), `tools/Review-SACCR-Sheets.ps1`, runs in the same
Excel session after `Test_RunAll`:

1. It runs **Clear outputs** and takes a picture of every sheet,
   `sheets/NN-Sheet-cleared.png`.
2. It runs the demonstration portfolio and takes a second picture,
   `sheets/NN-Sheet-run.png`.

In both states it checks every sheet against
[`docs/workbook/sheet-style.json`](workbook/sheet-style.json):

- every cell of the used range has the style's font and is vertically
  centered;
- no cell displays `####`;
- no cell holds a date unless it has the date format `yyyy-mm-dd`, so a code
  or reference that Excel turned into a date is caught;
- gridlines are off;
- the tab has the color of the sheet's role in
  [`protection.json`](workbook/protection.json).

A picture covers at most the first 60 rows and 40 columns that hold content.
It is pasted into a chart of a separate temporary workbook, the paste is
retried until the chart holds a shape, and a picture of one color only does
not count. `sheet-review.txt` lists each check by sheet and state, and its
last line, `RESULT=PASS` or `RESULT=FAIL`, is part of the run's result. A compile error opens a dialog in the VBE, which the
compile command waits on: a watchdog closes that run's Excel after 60
seconds, and the run fails with that reason; run it without `-Quick` to see
the error. The suites do not run on their own, and no `session.json`
or `host.json` is written: the folder holds no record, so this validator
cannot accept it, and it is never cited as release evidence. A release
candidate takes the full run, `Verify-SACCR-Branch.ps1 -Branch NAME` or
`Certify-SACCR.ps1` on its checkout, as above.

Leave Excel alone until the run ends. Excel started by a script loads no
add-ins and may show the bar *Application add-ins have been disabled*: it
concerns the installed add-ins, not the workbook's macros, which run all the
same. Do not click **Enable Content** there, and do not use the window: an
add-in loaded, or a click in the sheet, during `Test_RunAll` can leave a
recalculation pending or turn screen updating back on, which the suites
report as failures.

<a id="automatic-quick-check"></a>

### Automatic quick check

The workflow [`excel-quick.yml`](../.github/workflows/excel-quick.yml) (#713) runs
an Excel check on the self-hosted Windows runner, so that a pull request
carries its result without anyone running the script by hand. The runner was
unregistered on 2026-12-31, after 1.3.7, so this check no longer runs, and its workflow is
disabled since 2027-01-02; this section stays as the record of how it worked. It started:

- for a pull request into `main` or `release/**` **from a branch of this
  repository** that changes `src/`, `tests/`, `docs/workbook/` or the scripts of
  the quick check itself, with the **smoke check** (#801);
- by hand, from Actions, **Excel quick check**, **Run workflow**, with the branch
  and the mode: `full`, the default, for the **full quick check**, `smoke`,
  `screenshots`, the smoke check followed by the documentation screenshots
  (#616), whose pictures go into the artifact
  ([screenshots](assets/README.md#screenshots)), `benchmark`, the smoke check
  followed by the phase benchmark (#917, [below](#phase-benchmark)), or
  `example`, the pseudo-real example workbook of a release (#1093,
  [below](#example-workbook)).

The two checks differ in what they run:

| Check | Runs | Takes | When |
| --- | --- | --- | --- |
| Smoke (`Verify-SACCR-Branch.ps1 -Smoke`) | The build, `Auto_Open`, the compile, then the harness and the calculation suites `TEST_Formulas`, `TEST_Cases`, `TEST_Aggregation`, `TEST_Invariants` and `TEST_Calculator` (`TEST_Suite.Smoke`, about 20 s of tests), in `saccr-smoke-SHORTSHA` | A few minutes | Every pull request |
| Full quick (`-Quick`) | The build, the compile, `Test_RunAll`, the sheet review and the 14 protection checks, in `saccr-verify-SHORTSHA` | 8 to 16 minutes | By hand, and before a release with the certification |

It was decided on 2026-11-26 that a pull request gets a smoke test and that
the thorough tests belong at the end, before a release: the full quick check by
hand when a change calls for it, and certification on the release candidate.

It never starts for the branch of a fork. The job takes the machine's Excel runner lock right
after its checkout and releases it in a last step that always runs (`tools/ExcelRunnerLock.ps1`,
a machine-wide lock, so that two
jobs never drive Excel at once; it waits up to 90 minutes for another job, then up to 10 for an
Excel already open, which it never closes). `tools/Run-SACCR-QuickCheck.ps1` runs
`Verify-SACCR-Branch.ps1 -Smoke -Commit` or `-Quick -Commit` on the commit the workflow checked out (the
pull request's head, or the branch tip when a run by hand starts), then:

- posts the summary as a comment of the pull request, **one per commit**, updated
  by a re-run of the same commit; the comment says which commit was checked;
- uploads the sheet pictures and the text results as an artifact, kept for 14 days,
  with the machine's paths and user name replaced and without any workbook;
- fails the job when the check fails, so the pull request shows a red check. The
  comment's title says which check ran: **Excel smoke check** or **Excel quick check**.

Before it releases the lock, a step that runs whenever the job took the lock, also after a failure, ends every Excel
left on the machine, with a window or hidden (`tools/Close-SACCR-Excel.ps1`, #999). It ends
every `EXCEL` process, also one opened by hand on the runner machine, as decided on
2026-12-14, so an opened workbook's unsaved work is lost. The run log and the job summary list
each process ended, by ID, start time and whether it had a window, never by the window's title;
the step fails, and names the process, when an Excel is still running after it. A job that
could not take the lock ends nothing: the Excel running is then another job's.

A full run by hand may also give **benchmark sizes**, the legs of each scenario as
`TEST_Benchmark.RunBenchmark` reads them (for example `1000,10000`; #771). The quick
check then runs the benchmark too, in the same Excel session after the sheet review,
into `benchmark.log`, which goes into the artifact; its BENCH lines are added to the
summary. The benchmark measures the machine, so it never changes the result of the
quick check, and neither a pull request nor a smoke check runs it.

<a id="example-workbook"></a>

### Example workbook

The mode `example` (`Verify-SACCR-Branch.ps1 -Example`, #1093) builds the
pseudo-real example workbook that a release attaches beside the certified
workbook ([`RELEASING.md`](../RELEASING.md#example-workbook)). It runs no suite:
in `saccr-example-SHORTSHA` it builds the production workbook of the commit and
makes it the release workbook (compile, a run of the demonstration portfolio,
**Clear outputs**, saved), then `tools/Build-SACCR-Example.ps1 -Prepare` imports
the files of `examples/pseudo-real` into a copy through the workbook's public
silent entry points, commits and clears the staging sheets, runs, records the
run of the reporting date and saves it on Cover with personal information
removed. Its `CHECK` lines, in `example-build.txt`, compare the figures with the
run of the files that the README of `examples/pseudo-real` records. The run then
exports the example's VBA and compares it with the commit's production source
(`round-trip.txt`), and runs `tools/check_package_privacy.py --allow-author
K-SACCR` on it (`package-privacy.txt`). It passes only when all three pass, the
round trip with `binding=VERIFIED`; the example of a run that passed is kept as
the artifact `K-SACCR-pseudo-real-example-RUN-ATTEMPT` for 30 days, apart from
the text results.

### Phase benchmark

The mode `benchmark` (`Verify-SACCR-Branch.ps1 -Benchmark`, #917) answers how long
each step a user takes lasts on a portfolio of a bank's size. After the smoke check
it opens the workbook the smoke check built once per portfolio, each time in an
Excel of its own: the pseudo-real portfolio of `examples/pseudo-real`, then the
size ladder of 1,000, 10,000, 50,000 and 100,000 trade legs, which
`tools/benchmark_portfolio.py` cuts from it (whole netting sets in an order spread
over the file, repeated as copies past its 18,181 legs, with the bank figures of
what it takes; 100,000 is the most a Trades file may hold). `TEST_Suite.Phases`
then times, into `phases-LABEL.log`: the imports of Counterparties, NettingSets,
Trades, the bank files and the histories, **Validate staging**, **Commit import**,
**Validate inputs**, **Run SA-CCR** with its own phases (`prepare`, `calculation`,
`reconciliation`, `dashboard`, `reports`, `limits`, `corep`, `fingerprint`, then
the end of the operation in parts: `finish-filters`, `finish-progress`,
`finish-status` (the status cells), `finish-calculation` (the return of Excel's
settings, automatic calculation included) and `finish`, what is left: the
check that this recalculation moved no input, which recalculates the status
cells if it did (#1054); the
phase clock `M_Main.gPhaseClock` is off outside the benchmark), each view of Reports, **Record run**, the exports of
the evidence CSV, the report workbook (with the phases of `WriteReport` on a
`PHASES=ExportReport` line: the new workbook, each sheet's figures, cells,
ratio formats, widths, wrapped column A and row heights, the save, the close
and the replacement, #1055) and ResultsHistory, and a second run in the
same session. The script reads the working set and the peak memory of each Excel
process from outside the workbook, into `benchmark-phases.txt`; the macros call no
Windows API. Every step must give its expected result and leave Excel's
calculation mode, screen updating and events as they were, and the log of each
portfolio must be written whole (`write_errors=0`), or the run fails; the times
never fail it. They are recorded in [`docs/excel-runs`](excel-runs/README.md)
against the threshold set on 2026-12-23: a run of **Run SA-CCR** under
60 seconds.

A full run also checks the Reports sheet at bank scale (#839), in the same Excel session
after the sheet review and any benchmark: it loads the pseudo-real portfolio of
`examples/pseudo-real`, runs **Validate inputs** and **Run SA-CCR** on it, checks the
reconciliations of the views and times each view switch (`TEST_Suite.ReportsAtScale`, into
`reports-scale.log`, which goes into the artifact with a picture of each view). After
Validate inputs and after the run, a CHECKS line counts the reference lines of `Checks`
(#864) and its lines by severity; the files hold together, so any reference line fails.
A BANK line per reconciliation sheet gives its rows by result, and never fails (#916).
Its STEP, CHECKS, BANK, RECON and SWITCH lines are added to the summary; a failed CHECKS line,
reconciliation or switch, or a log not written whole (`write_errors` above 0), fails the
quick check, the times never do.

The commit is fixed before the wait for Excel: a push that moves the branch while the run
is queued changes nothing, so a result is never attached to a commit whose workbook was
not tested, and a re-run of an older run verifies that older commit. The new push has
its own run.

The comment is a pull-request check, as the quick run always is: it is not release
evidence, `check_excel_evidence.py` does not validate it, and the release
certification stays manual. Whether it counts as the Excel verification
before a VBA or template merge is recorded in the pull request
([`GOVERNANCE.md`](GOVERNANCE.md#ownership-authorization-and-review)). The check is not a
required one: with the machine off the job waits in the queue and the pull request
shows it as pending.

The runner was a Windows 64-bit machine with desktop Excel, Git and Windows
PowerShell 5.1, with trusted access to the VBA project object model in Excel's
Trust Center. It was registered for this repository with the label `excel` and
started with its run command **in a logged-in session, not as a service**: a service
runs outside the session and Excel cannot be driven from it. The workflow runs its step
with the execution policy `Bypass` for that process only, like every script of the
repository, so the machine's policy, which a Windows desktop sets to block scripts by
default, is not changed. Do not use Excel on that
machine while a run is in progress; a script-started Excel is left alone, as
described above.

Write access to this repository is write access to that machine, since a branch
runs its own code there. The workflow therefore starts only for branches of this
repository or by hand, holds `contents: read` and `pull-requests: write` only, uses
no secret, writes no part of the event into a command and cannot be cancelled in
the middle of an Excel run. The invariants of `tools/check_workflows.py` hold it to
that, and Actions requires approval for the workflows of outside collaborators.

<a id="manual-procedure"></a>

## 🧑‍💻 Manual procedure

Use Excel for Windows on a [supported host](../INSTALLATION.md#supported-hosts).
Python 3.10 or later is needed on the same machine, or on any machine with a
clone, to print the inventory and validate the bundle.

1. **Pick the candidate.** Fetch and check out the exact commit, and confirm
   the tree is clean:

   ```sh
   git fetch origin
   git switch --detach FULL_SHA
   git status
   ```

2. **Create the bundle folder** outside the checkout, for example
   `..\saccr-evidence-SHORTSHA\`. Start `session.log` there in Notepad and save
   it as UTF-8. Write the full candidate SHA and the start time with its UTC
   offset.
3. **Record the environment without changing it.** In `session.log`, note:
   - **File → Account → About Excel**: version, build and bitness;
   - **winver** and **Settings → System → About**: Windows edition, version and
     architecture;
   - **File → Options → Trust Center → Trust Center Settings**: the macro
     setting and whether *Trust access to the VBA project object model* is on.
     Do not change either.
4. **Build the workbook** exactly as in
   [Importing VBA into Excel](../INSTALLATION.md#importing-vba-into-excel): the
   template from this checkout saved as `.xlsm` outside the checkout, the four
   default references, every VBA component the `--inventory` output lists (all
   of `src/` and `tests/modules/`: a **development** workbook) imported in
   order from this checkout, with the document modules pasted as
   `INSTALLATION.md` describes, then **Debug → Compile VBAProject**. Write in
   `session.log` the files imported, the references listed in
   **Tools → References** and the compile result.

   The synchronizer can do the import instead, with the workbook closed, but
   it needs *Trust access to the VBA project object model*. Use it only if
   step 3 found that access already on; never turn it on for this procedure:

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-SACCR-VBA.ps1 -WorkbookPath "C:\path\K-SACCR.xlsm" -Mode Development -IncludeSheets
   ```

   Then open the workbook and compile as above.
5. **Run each suite once, on its own.** For the harness and for every suite in
   the policy, in its order: clear the Immediate window (**Ctrl+G**, then
   **Ctrl+A**, **Delete**), run the entry point (`TEST_Harness.RunTests`,
   `TEST_Formulas.RunFormulaTests`, and so on), and copy the whole
   Immediate-window output into its own log, saved as UTF-8: `harness.log`,
   `TEST_Formulas.log`, and so on. Start every log with the line
   `CANDIDATE=FULL_SHA`, typed before the pasted output, so that it cannot be
   cited for another commit. Keep a failing report as it is: never replace it
   with a later passing one. Do not put an injected-failure run in these logs.
   Then run the two [negative controls](#negative-controls) the same way, each
   into its own log after a `CANDIDATE=` line: `harness-injected.log` and
   `harness-skipped.log`. Each must stop with an error; copy the error
   number and description into the log as the last line,
   `ERROR=NUMBER: DESCRIPTION`, as `TEST_Suite.Certify` writes it.
   Optionally, run `TEST_Suite.Test_RunAll` last and keep its output, after a
   `CANDIDATE=` line, as `summary.log`; it must then agree with every suite's
   own log. `TEST_Benchmark` is not a suite of the policy: its output is not
   part of the record.
   For a release candidate, also run the
   [manual protection checks](workbook/WORKBOOK_PROTECTION.md#manual-checks)
   on a production workbook built from the template, and note each outcome
   in `session.log`; they are user actions, not part of any suite log.
6. **Clean up.** Note the harness `CLEANUP=` line, close the test workbook, and
   record in `session.log` that it was closed and the finish time.
7. **Hash the logs**, after their last edit:

   ```sh
   python -c "import glob,hashlib;[print(hashlib.sha256(open(f,'rb').read()).hexdigest(), f) for f in sorted(glob.glob('*.log'))]"
   ```

   Run it in the bundle folder; Python expands `*.log` itself, so the command
   works the same in cmd, PowerShell and a POSIX shell. PowerShell's
   `Get-FileHash -Algorithm SHA256 harness.log` gives the same value; this is
   correct for logs but not for sources.
8. **Write `host.json`** in the bundle from the [record template](#record-template),
   with the inventory from the command above and the observed values.
9. **Validate** as in [Validating a bundle](#validating-a-bundle) and keep the
   bundle with the summary. For setup and pull-request evidence, attach the
   zipped bundle and the summary to the issue or pull request.

If Excel cannot be run, write an `unavailable` record (below) and say so. Do
not fill an environment, stage or harness with values that were not observed.

<a id="source-round-trip"></a>

## 🔁 Source round trip

A workbook built from the template and the source of one commit must hold
exactly that source: the components the mode lists in
`tools/vba-projects.json`, each with the same code and attributes. The round
trip shows it (#34). It needs Windows Excel with *Trust access to the VBA
project object model* enabled, and Python on the same machine.

1. **Clean checkout of the candidate**, as in step 1 of the manual procedure,
   with `git status` clean.
2. **Build** the workbook from the checkout's template, saved as `.xlsm`
   outside the checkout, and synchronize it:

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-SACCR-VBA.ps1 -WorkbookPath "C:\path\K-SACCR.xlsm" -Mode Production -IncludeSheets
   ```

   For a development workbook, use `-Mode Development`. Adding
   `-FromTemplate` does both in one step: the script saves the template as
   the `.xlsm` at `-WorkbookPath`, replacing a file of that name, and then
   synchronizes it.
3. **Compile and run.** Open the workbook, run **Debug → Compile
   VBAProject**, then **Run SA-CCR** on the demonstration portfolio (and, in a
   development workbook, `TEST_Suite.Test_RunAll`). Save and close.
4. **Export** to a new folder; the workbook is opened read-only and not
   changed. Beside the components the script writes `export-manifest.json`:
   the workbook's file name and SHA-256, taken before opening and checked
   again after closing, and the SHA-256 of every exported file:

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Export-SACCR-VBA.ps1 -WorkbookPath "C:\path\K-SACCR.xlsm" -OutDir "C:\path\export"
   ```

5. **Compare** with the source of the candidate:

   ```sh
   python tools/compare_vba_export.py --export C:\path\export --mode production --candidate-sha FULL_SHA --workbook C:\path\K-SACCR.xlsm
   ```

   It prints the candidate, the template and workbook SHA-256 digests, the
   number of re-cased lines, the binding, one `FAIL` line per difference and
   `RESULT=PASS` or `RESULT=FAIL` with `binding=...`. It checks two things:
   - **source parity:** the exported components against the source of the
     candidate;
   - **workbook binding:** the workbook and the exported files against
     `export-manifest.json`. `VERIFIED` means the manifest records this
     workbook and every file in the folder, unchanged (the workbook is
     bound by its bytes: a renamed copy, as a download often is, gets a
     `NOTE`); `FAIL` means they do
     not agree, or `--workbook` is not a macro-enabled workbook, and fails the
     result; `UNVERIFIED` means there is no manifest (an export made before
     it existed) or no `--workbook`, and only source parity was checked.

   A manifest is a record, not a signature: it ties the export to one
   workbook file, but does not attest who made either. Code and the
   `Attribute` lines of standard modules must match. Ignored:
   - line endings, trailing blank lines and the `VERSION`/`BEGIN`/`END` block
     of a class file;
   - letter case in code outside string literals and comments. VBA names are
     case-insensitive and the VBE keeps one spelling per name across the
     project, so it re-cases identifiers on import. The lines that differ only
     that way are counted, not failed;
   - the attributes of the document modules. The synchronizer replaces only
     their code, and Excel writes their attributes.
6. **Retain** the comparison output, the compile and run results and the
   source digests from `check_excel_evidence.py --inventory`, for example in
   the issue or pull request that needs the evidence.

<a id="record-template"></a>

## 🧾 Record template

Replace every value with what was observed. This shape is not evidence.

```json
{
  "schema_version": 3,
  "repository": "danielep71/K-SACCR",
  "candidate_sha": "FULL_40_CHARACTER_SHA",
  "execution": "manual",
  "availability_reason": null,
  "started_at": "2026-10-06T14:00:00+02:00",
  "finished_at": "2026-10-06T14:20:00+02:00",
  "operator": "Name, workstation",
  "environment": {
    "excel_version": "16.0",
    "excel_build": "Version 2608 (Build 16.0.20326.20072)",
    "office_bitness": "64-bit",
    "os": "Windows 11 Pro 24H2 (build 26100.0000)",
    "os_architecture": "x64",
    "runtime": "VBA7+",
    "references": [
      "Visual Basic For Applications",
      "Microsoft Excel 16.0 Object Library",
      "OLE Automation",
      "Microsoft Office 16.0 Object Library"
    ],
    "macro_policy": "As found, for example: Disable VBA macros with notification",
    "vba_project_access": "As found, for example: Off; modules imported by hand",
    "trust_changes": false
  },
  "sources": "PASTE THE --inventory OUTPUT HERE (a JSON array)",
  "stages": {
    "import": {"status": "PASS", "detail": "Imported the inventory into the template saved as .xlsm", "log": {"path": "session.log", "sha256": "SESSION_LOG_DIGEST"}},
    "compile": {"status": "PASS", "detail": "Debug > Compile VBAProject completed with no error", "log": {"path": "session.log", "sha256": "SESSION_LOG_DIGEST"}},
    "regression": {"status": "PASS", "detail": "TEST_Harness.RunTests, complete report", "log": {"path": "harness.log", "sha256": "HARNESS_LOG_DIGEST"}},
    "cleanup": {"status": "PASS", "detail": "Harness cleanup PASS; test workbook closed", "log": {"path": "session.log", "sha256": "SESSION_LOG_DIGEST"}}
  },
  "harness": {
    "entry_point": "TEST_Harness.RunTests",
    "cases": 4,
    "assertions": 6,
    "failures": 0,
    "completeness": "COMPLETE",
    "expected_errors": [
      {"case": "cdo-delta.invalid-tranche", "status": "PASS", "detail": "Implied by the complete passing suite"}
    ]
  },
  "suites": [
    {"entry_point": "TEST_Formulas.RunFormulaTests", "status": "PASS", "cases": 12, "checks": 149, "failures": 0,
     "log": {"path": "TEST_Formulas.log", "sha256": "FORMULAS_LOG_DIGEST"}},
    "... one object for each suite in .github/excel-evidence-policy.json, in its order ..."
  ],
  "negative_runs": [
    {"entry_point": "TEST_Harness.RunTestsWithInjectedFailure", "status": "PASS",
     "log": {"path": "harness-injected.log", "sha256": "INJECTED_LOG_DIGEST"}},
    {"entry_point": "TEST_Harness.RunTestsWithSkippedCase", "status": "PASS",
     "log": {"path": "harness-skipped.log", "sha256": "SKIPPED_LOG_DIGEST"}}
  ],
  "summary": {"path": "summary.log", "sha256": "SUMMARY_LOG_DIGEST"}
}
```

`summary` is `null` when `Test_RunAll` was not run.

Rules the validator applies:

- `excel_version`, `office_bitness` and `runtime` must equal the `version`,
  `office` and `runtime` values on the harness `ENVIRONMENT=` line, and that
  line's `os` must identify Windows.
- `references` must be exactly the policy's required references, in any order.
- A stage that did not run has `"status": "NOT_RUN"` and `"log": null`. Compile
  cannot run after a failed import, nor the regression after a failed compile.
  When the regression did not run or timed out, `harness` is `null`; when it
  did not run, no suite ran either.
- Every log of a test run (harness, suites, summary, and a hung run's log)
  must contain exactly one line that starts with `CANDIDATE=`, and its value
  must be the full candidate SHA; a log naming another commit, none, or more
  than one fails. The validator does not check where the line is; step 5
  puts it first.
- `suites` lists every suite of the policy once, in its order. A suite that
  ran is `PASS` or `FAIL` with the counts its `RESULT` line shows, and as many
  `CASE` lines as cases. A `PASS` needs the policy's case count and its check
  count for the recorded bitness, no failure and `restore=PASS`; counts of an
  older commit fail. A suite that did not run is `NOT_RUN` with `null` counts
  and log; one abandoned as hung is `TIMEOUT` with `null` counts and a log
  without a `RESULT=` line. A failed suite may stop early, but cannot report
  more cases than the policy gives it.
- Every suite starts through the shared lifecycle `TEST_Kit` (#536) and
  prints `SUITE=` with its module name, then `MODE=NORMAL`. A suite log needs
  exactly one `SUITE` line, naming its own suite, and exactly one `MODE=NORMAL`
  line; a log of another suite fails. The policy gate checks that each module
  starts one suite under its own name. A suite refused on a dirty workbook
  prints its `SUITE` and `MODE` lines, the reason as a `FAILURE` line and
  `RESULT=FAIL; cases=0; checks=0; failures=1; restore=NOT_RUN`: it is a
  failed suite.
- The log of a `PASS` of `TEST_Cases` carries the differences it measured
  (#537): one `MEASURED=` line for every output of an accuracy contract
  family, with the case, trade, quantity, expected value, actual value and
  difference. The validator reads the contracts and the expected files of the
  candidate commit and fails a missing or repeated line, an expected value that
  is not the expected file's, a difference that the printed values do not give,
  and a difference beyond the contract's bound
  ([accuracy contracts](methodology/TEST_CASES.md#accuracy-contracts)). A failed
  run makes no such claim.
- Each test run has its own log: the same log cannot be cited for two suites,
  or for a suite and a negative control, even with blank lines or trailing
  spaces added to a copy.
- `negative_runs` lists every [negative control](#negative-controls) of the
  policy once, in its order, each citing the log the policy names. `PASS`
  means that the log shows the control failing as designed, `FAIL` that it
  does not: a test failure. A control that did not run is `NOT_RUN` with a
  `null` log, and one abandoned as hung is `TIMEOUT`, with a log without a
  `RESULT=` line; it is not run when the regression is not.
- The regression stage is `FAIL` when the harness or a suite failed, or a
  negative control did not fail as designed, and `PASS` otherwise; a suite or
  a negative control that did not finish makes the record `INCOMPLETE` or
  `EXECUTION_TIMEOUT`, not `TEST_FAILED`.
- A summary needs every suite's own report; its line for each suite must show
  the same verdict and `RESULT` fields, and its `RESULT` line the right
  counts.
- A failed regression keeps the observed counts, with `completeness` set to
  `INCOMPLETE` when the harness stopped early but still printed its report. Its
  log must be one normal-mode report whose `CASE` lines follow the policy order
  and whose counts, `CLEANUP` and `RESULT=FAIL` lines match the record; a `FAIL`
  record cannot cite a passing report.
- A regression abandoned as hung is `TIMEOUT`: keep whatever it printed as its
  log, set `harness` to `null`, and claim no counts. The log is hashed but not
  parsed, and it must have no `RESULT=` line: a run that printed one finished
  and is recorded as `PASS` or `FAIL`.
- The expected-error result is inferred from the complete passing suite, which
  includes the assertion that an invalid CDO tranche returns `#NUM!`; it is not
  a separate observation.
- If the harness reports `cleanup=FAIL`, the cleanup stage must be `FAIL`.
- `environment.os` must start with Windows, and `office_bitness` must be
  exactly `32-bit` or `64-bit`.
- Every other environment string must be nonempty.
- `started_at` and `finished_at` must carry a UTC offset, and the finish may
  not precede the start.
- Log paths must be relative, stay inside the bundle and not pass through a
  symbolic link.

When Excel was not run, use the same identity and time fields with
`"execution": "unavailable"`, a nonempty `availability_reason`, `operator`,
`environment`, `harness` and `summary` set to `null`, `"sources": []`,
`"stages": {}`, `"suites": []` and `"negative_runs": []`.

<a id="negative-controls"></a>

### Negative controls

A passing harness shows that its cases pass; it does not show that a failure
would be reported. The policy's `negative_runs` are runs of the harness that
must fail, and the record binds each to its own log (the `INJECTED_FAILURE`
and `SKIPPED_CASE` modes):

| Entry point | Log | Its log must show |
| --- | --- | --- |
| `TEST_Harness.RunTestsWithInjectedFailure` | `harness-injected.log` | `MODE=INJECTED_FAILURE`, `RESULT=FAIL; completeness=COMPLETE; cases=4; assertions=6; failures=1; cleanup=PASS`, the one failure on `SACCR_ReplacementCost(100, 30)` |
| `TEST_Harness.RunTestsWithSkippedCase` | `harness-skipped.log` | `MODE=SKIPPED_CASE`, `RESULT=FAIL; completeness=INCOMPLETE; cases=3; assertions=5; failures=1; cleanup=PASS`, the one failure `suite.completeness` |

Each log must also end in exactly one `ERROR=` line with the harness's suite
failure error (`-2147219443`, `vbObjectError + 2061`) and its description:
the failure reached the caller, so that a failed run is never silent. The
injected run changes one expectation and the skipped run leaves out the last
case, `option-delta.repeatability`; both put the harness back in its normal
mode, whether they return or raise. `check_excel_evidence.py --check-policy`
checks that the policy's entry points are public procedures of the harness
that print their modes, that their counts and error follow from the
harness's, and that `TEST_Suite.Certify` runs them in the policy's order
(`NegativeEntries`) into the logs the policy names.

<a id="validating-a-bundle"></a>

## 🚦 Validating a bundle

From the checkout:

```sh
python tools/check_excel_evidence.py --candidate-sha FULL_SHA \
  --evidence ../saccr-evidence-SHORTSHA/host.json \
  --output test-results/excel-evidence.json --summary test-results/excel-evidence.md
```

The candidate commit must be present in the clone; the checkout does not need
to be on it. Reports must be written outside the bundle. Exit code 0 means the
record is a consistent pass, 1 a non-passing or invalid record, and 2 a command
or output error.

| Outcome | Meaning |
| --- | --- |
| `PASS` | Complete, consistent record; every stage and the expected-error result passed |
| `IMPORT_FAILED` | Import failed |
| `COMPILE_FAILED` | Compilation failed |
| `TEST_FAILED` | The harness or a suite reported a failure |
| `CLEANUP_FAILED` | Harness or operator cleanup failed |
| `EXECUTION_TIMEOUT` | A stage was abandoned as hung |
| `INCOMPLETE` | At least one stage did not run |
| `UNAVAILABLE` | No Excel run was attempted |
| `EVIDENCE_INVALID` | Missing, malformed, contradictory or stale-source record or logs |

A record can carry several outcomes, for example `COMPILE_FAILED, INCOMPLETE`.
Keep non-passing bundles too until the finding is resolved.

## 🧱 Limits

- Source and log digests are identity controls. They do not prove what a
  workbook contained or authenticate the operator.
- A pass covers the suites on the recorded host only. It validates SA-CCR
  numbers only as far as the cases do (published and independent values;
  illustrative ones validate nothing), and no other Excel version or bitness.
- The `CANDIDATE=` line is typed by the operator in the manual procedure, and
  written by `TEST_Suite.Certify` from the SHA Git reports in the one-command
  certification: either way it stops a log of one commit from being cited, by
  mistake, for another, not a deliberate forgery.
- The summary of `TEST_Suite.Test_RunAll` is an index, not a report: it is
  checked against the suites' own logs and never replaces them.
- In the manual procedure, logs are copied from the VBE Immediate window,
  which keeps only about the last 200 lines; the suites print there and,
  except under `TEST_Suite.Certify`, nowhere else. A run that prints
  more loses its first lines, starting with the header and the first `CASE`
  lines, and its log fails validation (`EVIDENCE_INVALID`).
  `TEST_InputValidation` prints more than 220 lines on a pass (`SUITE`, `MODE`,
  221 `CASE` lines and its result lines), more than the window keeps: its log
  cannot be copied whole by hand, so run it through the one-command
  certification, whose `TEST_Suite.Certify` writes each log to a file; other
  suites can overflow too when many checks fail.
  `TEST_MainState` and `TEST_Reconcile` run the workbook macros, whose run
  messages would overflow the window on their own; both suites set
  `M_Main.gQuietLog` for their run, as `Test_RunAll` does, so their report
  holds only its own lines.
  Before copying, check that the first line in the window is the suite's
  header. If it is not, the output cannot be recovered and the run cannot be
  repeated in its place (step 5): keep the partial copy as the suite's log,
  note the truncation in `session.log`, and expect the record to be
  `EVIDENCE_INVALID`, never a pass.
- Keep logs free of credentials, client data and unredacted screenshots; see
  [`SECURITY.md`](../SECURITY.md#data-and-secrets).

## 🧪 Validator tests

`tools/test_excel_evidence.py` runs inside `python tools/check.py`
(`tool-tests`), with synthetic records and a temporary Git repository. Those
tests are not Excel evidence. They cover:

- a valid record, wrong source identity and a different candidate;
- logs without a `CANDIDATE=` line or with another one;
- tampered, missing, escaping, symlinked, injected-failure or repeated logs;
- a missing or reordered suite, stale suite counts, and suite records that
  contradict their logs;
- injected-mode or repeated suite runs, and a suite that did not restore its
  state;
- failed, not-run and hung suites, and summaries that contradict the suites'
  reports;
- incomplete and interrupted execution, failed cleanup, and import, compile
  and test failures;
- failure records that contradict their logs, and timeouts that claim
  results or cite a finished log;
- environment and reference mismatches, and a non-Windows host;
- unavailable records;
- the policy check against the test modules;
- the command-line exit codes.

The validator supports manual execution only. It derives the source inventory
from the repository layout, requires the default references and binds the
harness `ENVIRONMENT` line, including a Windows host.
