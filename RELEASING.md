# 🚀 K-SACCR Release Guide

This is the runbook for **releasing a version**. The branch model
and the integration of the release branch into `main` are in
[`docs/GOVERNANCE.md`](docs/GOVERNANCE.md#branches); day-to-day contribution is
in [`CONTRIBUTING.md`](CONTRIBUTING.md); version and changelog format are in
[`CHANGELOG.md`](CHANGELOG.md#date-and-version-rules).

> [!NOTE]
> 1.3.8 is the last public release. This guide records how the releases of this
> repository were made; what was done for the last one is in
> [The last public release](#last-public-release).

> [!IMPORTANT]
> Nothing is released, versioned or tagged without an explicit
> request. Closing a milestone does not authorize a release, and unreleased
> work stays under `## [Unreleased]` in the changelog.

<a id="current-status"></a>

## 🧭 Current status

| Property | State |
| --- | --- |
| Released versions | 1.3.8 (2027-01-03), tag `v1.3.8`; 1.3.7 (2026-12-31), tag `v1.3.7`; 1.3.6 (2026-12-29), tag `v1.3.6`; 1.3.5 (2026-12-08), tag `v1.3.5`; 1.3.0 (2026-11-28), tag `v1.3.0`; 1.2.0 (2026-11-07), tag `v1.2.0`; 1.1.0 (2026-11-05), tag `v1.1.0`; 1.0.2 (2026-10-23), tag `v1.0.2`; 1.0.1 (2026-10-18), tag `v1.0.1`; 1.0.0 (2026-10-17), tag `v1.0.0` |
| Active branch | See [`docs/GOVERNANCE.md`](docs/GOVERNANCE.md#branches) |
| Version file | `VERSION`, holding `1.3.8` ([versioning](#versioning)) |
| Release evidence tooling | Static checks (`tools/check.py`) and the Excel evidence validator (`tools/check_excel_evidence.py`) |
| Excel certification | The harness and every suite listed in `.github/excel-evidence-policy.json`, recorded and validated as described in [`docs/EXCEL_EVIDENCE.md`](docs/EXCEL_EVIDENCE.md) |


<a id="versioning"></a>

## 🏷️ Versioning

| Item | Convention |
| --- | --- |
| Version | Semantic Versioning `MAJOR.MINOR.PATCH`; rules in [`CHANGELOG.md`](CHANGELOG.md#date-and-version-rules) |
| Release branch | `release/X.Y.Z`, without `v`, opened only by an explicit decision |
| Milestone | `vX.Y.Z - <title>`, matching the release branch |
| `VERSION` | Root file holding one `X.Y.Z` line. Created in the release-preparation PR, never before; afterwards it always names the newest released version |
| Changelog | Work stays under `## [Unreleased]` until release preparation is approved; the release PR moves it to `## [X.Y.Z] - YYYY-MM-DD` |
| Tag | Annotated `vX.Y.Z` on the certified commit on `main`; protected by the `v*` tag ruleset |
| GitHub Release | Created from the tag, with certified artifacts only |

`python tools/check.py` enforces the link between `VERSION` and the changelog:
once the changelog has a dated release, `VERSION` must exist and equal the
newest one; a `VERSION` without a dated release fails.

<a id="release-invariants"></a>

## 🔒 Release invariants

A release is valid only when:

1. one exact candidate SHA is frozen and reviewable;
2. the changelog entry for the version is dated and matches the scope;
3. `python tools/check.py --ci` passes on that candidate, and the hosted
   **Repository integrity** check is green;
4. VBA compiles and the harness and every suite listed in
   `.github/excel-evidence-policy.json` pass in Excel on that candidate,
   recorded and validated as described in
   [`docs/EXCEL_EVIDENCE.md`](docs/EXCEL_EVIDENCE.md);
5. any distributed artifact is built from and tested against that candidate;
6. an annotated `v*` tag targets the certified commit on `main`; and
7. post-publication checks pass.

If source changes after certification, the evidence is stale and must be
rerun. Never compensate by editing an already-tested artifact.

## 📦 Releasing a version

Performed only on an explicit request.

The candidate is the merge commit that brings the release branch into `main`:
it is certified, the artifacts are built from it, and the tag is put on it, so
all three name one SHA.

### 1. Run the maintenance audit

Before the scope is fixed, check that GitHub tells the truth about the
work. The audit corrects issues, comments and other repository text; it
changes no code, merges no PR, changes no setting, deletes no branch and
publishes nothing. Read [`docs/GOVERNANCE.md`](docs/GOVERNANCE.md) and
[`CONTRIBUTING.md`](CONTRIBUTING.md) first, and go through every page of each
list, not only the first.

Judge each item by its evidence: the current code, the merged PRs, the CI and
Excel results, the linked discussions and the dependencies. A title, a label,
a ticked checkbox, a merged PR or a green check is not proof on its own that
every acceptance criterion is met.

1. **Closed issues in the release milestone and any other open milestone.**
   Check that each one's scope and acceptance criteria are really met: title,
   description, labels (priority, `blocked`), assignee, milestone, checkboxes,
   comments, linked PRs, dependencies and follow-ups. Correct stale metadata
   and text. Reopen an issue closed too early and say exactly what remains.
   Tell completed work apart from duplicates, rejected proposals and work
   deferred or abandoned on purpose, and close each with the matching reason.
   Never tick a criterion that has not been verified. An actionable issue is
   assigned to the maintainer, the GitHub account of the connected session.
2. **Open issues.** Check that each one is still outstanding work, with the
   same fields. Bring stale descriptions and progress up to date and fix
   broken or obsolete links. Keep `blocked` only while a named prerequisite is
   still open or an external condition still holds, and remove it once the
   dependency is resolved. Close an issue only with the evidence that it is
   done; for a duplicate, name the canonical issue and carry over any
   requirement only the duplicate had.
3. **PR comments and review threads**, on open and closed PRs. Look for wrong
   claims, stale instructions, unresolved findings and misleading statements
   about the implementation, the tests or the review. Check review evidence
   against the commit it names, and tell a self-review, an automated review,
   CI and a manual test apart. Correct an editable comment where needed. A
   statement that was true when written stays; a later change is noted next
   to it. Never edit another contributor's words, or a bot's status summary,
   so that it implies an approval or a completion. Resolve a thread only when
   its concern is addressed or explicitly accepted, with the evidence; a
   finding that needs a code change is reported, not resolved.
4. **Notifications** of this repository, with their discussions and review
   threads. Handle what the audit covers. Mark a notification done only when
   nothing remains to do; leave an actionable or blocked one pending, saying
   what remains. Notifications of other repositories are not touched.
5. **Repository scope and wording.** Look through the documentation,
   configuration, templates, issues, PR descriptions and comments for text
   copied from another repository. Remove or correct references that do not
   apply, do not fit or are wrong. Keep real dependencies, source
   attribution, provenance, licence notices, comparisons and deliberate links
   to other repositories. In editable text, say what is done without naming who
   does it, instead of referring to the person who maintains the repository in
   the third person. Keep the records of authorship,
   responsibility and approval that are needed. Never invent a statement or
   an approval, and never change a quotation or another contributor's words.

Apply routine corrections that the evidence supports directly. Leave an item
unchanged when it is ambiguous, lacks evidence or needs a decision, and report
it. Avoid speculative changes and duplicate comments.

End with a report:

- what was audited and how much: issues, PRs and comments, and notifications
  examined;
- the changes, by category, with links and a short reason each;
- the issues reopened or closed, the dependencies corrected and the review
  threads resolved;
- the notifications marked done, and those left pending with what remains;
- the findings still open and the next actions recommended;
- what could not be examined, and why.

Keep verified facts apart from assumptions. If pagination, permissions or
missing evidence left something unexamined, the report says so and does not
claim a complete audit. The report is recorded in
[`docs/release-audits/`](docs/release-audits/README.md), one dated file per
audit, through a documentation PR into the release branch. A finding that needs code is fixed through a task PR
before step 2; an issue reopened for this release stays in its scope or is
moved out of the milestone by decision, never left behind silently.

### 2. Finalize the changelog

Move the `[Unreleased]` entries into `## [X.Y.Z] - YYYY-MM-DD`, add the link
reference for the new version, keep an empty `[Unreleased]` section, and create
or update `VERSION` to `X.Y.Z` in the same PR. In the same PR, write the
user manual of the version, `docs/user-manual/vX.Y.Z/`, from the changelog
entries and the issues they link: feature pull requests do not touch it.
`tools/check_source.py` enforces the heading format, real calendar dates, link
references, newest-first order and the `VERSION` match. Merge this through a
task PR into the release branch.

### 3. Check the social preview

Check that the figures in the social preview image still match its source
notes in [`docs/assets/README.md`](docs/assets/README.md#social-preview), and
update the release it names as those notes describe.

### 4. Integrate into main and freeze the candidate

Follow [integrating the release branch into main](docs/GOVERNANCE.md#integrating-the-release-branch-into-main),
which leaves the release branch level with `main`. The merge commit on `main`
is the candidate: record its full SHA, the previous tag (if any) and the
intended version, and verify that the rulesets are still active in
Settings → Rules. Until the tag exists, the release branch takes only fixes
for a gate that failed on the candidate (steps 5 to 7). Such a fix records its
change in the dated `## [X.Y.Z]` section being released, not under
`[Unreleased]`; each is integrated again and the new merge commit becomes the
candidate.

### 5. Run the static gates

```sh
python tools/check.py --ci
```

Confirm the hosted **Repository integrity** check is green on the same SHA.

### 6. Certify in Excel

On a clean checkout of the candidate, run the one-command certification:

```powershell
git switch --detach FULL_SHA
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Certify-SACCR.ps1
```

It builds a development workbook from the candidate, compiles it, runs the
harness and every suite listed in `.github/excel-evidence-policy.json`,
each on its own, and `Test_RunAll`, writing every log into a new bundle next
to the checkout. It then runs the
[manual protection checks](docs/workbook/WORKBOOK_PROTECTION.md#manual-checks)
on a production workbook built from the candidate, writes each outcome to
`protection-checks.txt` in the bundle, and finally writes `host.json` and
validates the bundle
([one-command certification](docs/EXCEL_EVIDENCE.md#one-command-certification);
the [manual procedure](docs/EXCEL_EVIDENCE.md#manual-procedure) remains the
fallback). Its exit code is 0 only when the bundle validates and the 14 checks
pass. To validate the bundle again later:

```sh
python tools/check_excel_evidence.py --candidate-sha FULL_SHA --evidence ../saccr-evidence-SHORTSHA/host.json
```

Only exit code 0 (`PASS`) certifies the candidate. If it fails, fix through a
task PR into the release branch, integrate again and certify the new merge
commit. The quick run of `tools/Verify-SACCR-Branch.ps1 -Quick` and the smoke
check of a pull request (`-Smoke`, #801) are pull-request checks and write no
record: they never certify a candidate. Pull requests get only the smoke check,
so run the full quick check by hand on the release branch before you certify
(Actions, **Excel quick check**, **Run workflow**, mode `full`): it finds what the
smoke check leaves out, the sheet review and the protection checks among it,
before a certification run is spent on it.

<a id="ribbon-walk-through"></a>

**Then walk through the Ribbon by hand.** Certification cannot press the
controls of the K-SACCR tab or read its labels, so on the development
workbook of the bundle, opened in a visible Excel with macros enabled, check
the following and record each result with the release evidence
([Ribbon contract](docs/workbook/RIBBON.md)):

1. **Packaging.** The workbook opens on Cover with no repair prompt and no
   prompt beyond Excel's own macro notification. The K-SACCR tab (**Alt, K,
   S**) shows its eleven groups: Calculation, CSV import, Reconciliation,
   Evidence, History, Parameters, Status, Navigate, COREP, Help and Python
   app.
2. **Commands.** Each command runs its macro: Run, and Run SA-CCR and Validate
   inputs in its menu; Clear outputs; Import CSV > NettingSets file...,
   Trades file..., Clear Import_NettingSets..., Clear Import_Trades... (#1091),
   Counterparties file... and Clear Counterparties...;
   Validate staging; Commit import; Templates > NettingSets, Trades,
   Counterparties, BankNettingSets and BankTrades templates and Import
   specification...; Reconciliation > Import bank figures, Clear bank figures
   and Open; Export evidence and Export report; Restore parameters;
   Dashboard; the COREP menu; Sheet help, README and Checks of the Help
   group, Sheet help on several sheets (#988); K-SACCR Desktop. A completed run opens Results,
   Validate inputs opens Checks, Clear outputs keeps the sheet.
3. **Go to.** The primary click opens Home, and every menu entry opens its
   sheet, in seven sections in tab order, README last.
4. **Navigation bar.** The toggle hides column A and the bar on every sheet,
   and shows them again, without marking the workbook changed; a save while
   the bar is hidden still saves it shown.
5. **Enabled states and labels.** With both staging sheets `EMPTY`, Validate
   staging and Commit import are disabled; after an import Validate staging
   is enabled; Commit import only once a staging sheet reads `VALID`. Export
   evidence is disabled before a run and while Results reads `OUT OF DATE`,
   and enabled again when an input edit is undone. The three Status labels
   follow a load, an edit of a staged cell, a validation, a commit, a run, a
   clear and Restore parameters, also when started from the staging buttons.
6. **After a VBA reset.** Reset the project in the Visual Basic editor
   (Run > Reset), then run an operation: the labels and states still follow.
7. **Restore parameters.** After a maintenance unlock change `Alpha` and one
   factor: the confirmation lists both, Cancel changes nothing, OK restores
   them and Results reads `OUT OF DATE`; the next run is `REGULATORY`; a
   second restore says nothing changed.
8. **CSV workflow from the Ribbon.** Import both example files of the import
   specification, correct a staged value, validate until both sheets read
   `VALID`, commit and run: the run uses all 5 legs of the 3 netting sets.
   Commit import refuses after a staged edit, from the tab and from the
   staging button.
9. **Buttons.** Every sheet has its navigation triangle and no Help button,
   Sheet help on the Ribbon gives the help of the active sheet (#988), and
   each command button on a sheet, the ones `TEST_Buttons` lists, runs its
   macro after a short pressed look.
10. **Saving.** Open the workbook and close it without changes: Excel asks
    nothing, apart from the prompt outside K-SACCR that the CHANGELOG records
    under #620. Save it and close it: the saved file holds no name
    `ksRibbonPointer`. In PowerShell this prints `False`:

    ```powershell
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead((Resolve-Path .\K-SACCR_Certification.xlsm))
    (New-Object IO.StreamReader($zip.GetEntry("xl/workbook.xml").Open())).ReadToEnd() -match "ksRibbonPointer"
    $zip.Dispose()
    ```

The protection, the evidence export, the Home links with macros disabled and
every automation entry point are covered by the certification above and its
protection checks; repeat them by hand only when a check fails.

### 7. Build artifacts

From a clean checkout of the candidate, build:

- `K-SACCR_X.Y.Z.xlsm`: a **production** workbook, built as in
  [`INSTALLATION.md`](INSTALLATION.md#building-a-workbook-from-source),
  compiled, run once on the demonstration portfolio, cleared with
  **Clear outputs** and saved. Check it with the
  [source round trip](docs/EXCEL_EVIDENCE.md#source-round-trip) in production
  mode against the candidate SHA; only `RESULT=PASS` with
  `binding=VERIFIED` qualifies it;
- `K-SACCR_User_Manual_X.Y.Z.pdf`: built from `docs/user-manual/vX.Y.Z/` at
  the candidate, with the command in that folder's README;
- `K-SACCR_X.Y.Z_pseudo-real_example.xlsm`: the
  [example workbook](#example-workbook) built on the runner from the
  candidate;
- `SHA256SUMS.txt`: the SHA-256 of the three files, in `sha256sum` format,
  written only after the package check below passes.

<a id="example-workbook"></a>

**The example workbook** (#1093) is the release workbook with the files of
[`examples/pseudo-real`](examples/pseudo-real/README.md) imported in the order
of their README, run, the run of the reporting date recorded on `RunHistory`
and `ResultsHistory`, both staging sheets cleared and saved on Cover. It is
built on the self-hosted runner, never by hand:

1. With `main` at the candidate, start **Actions → Excel quick check → Run
   workflow** with branch `main` and mode `example`. The run builds the
   production workbook of the commit and makes it the release workbook as
   above (compile, a run of the demonstration portfolio, **Clear outputs**,
   saved), then `tools/Build-SACCR-Example.ps1 -Prepare` builds the example
   from it with the workbook's silent entry points, the staging sheets
   cleared with `ClearStaging_Silent`, and saves it on Cover. Once Excel has
   closed, it removes from the package the author, the last author, the
   company, the manager and the folder Excel records on saving (`absPath`).
   Excel's own setting, **Remove personal information from file properties
   on save**, is not used there: on a workbook with macros it holds the save
   on a privacy warning.
2. Check the run's summary: `Commit` is the candidate SHA, and `Result` is
   `PASS`, which needs all three of:
   - `Example build: RESULT=PASS`: every `CHECK` line of `example-build.txt`
     agrees with the run of the files that the full Excel check records, the
     table *A run of the files* of the
     [pseudo-real README](examples/pseudo-real/README.md#-a-run-of-the-files):
     the rows of each import, 18,181 legs and 9,611 economic trades used,
     737 CRR and 1 BCBS netting sets, the total EAD of both regimes, 0
     errors, 15 warnings and 33 INFO lines on Checks; five CRR periods on
     `RunHistory`; both staging sheets `EMPTY` with no file; Results
     `CURRENT`;
   - `Round trip: RESULT=PASS ... binding=VERIFIED`: the
     [source round trip](docs/EXCEL_EVIDENCE.md#source-round-trip) of the
     example in production mode against the candidate, so its VBA project
     is the release workbook's and holds no test module;
   - `Package privacy: PASS`: `tools/check_package_privacy.py --allow-author
     K-SACCR` finds no person and no local folder in it.
3. Download the artifact `K-SACCR-pseudo-real-example-RUN-ATTEMPT` (kept 30
   days), run the package check below on the downloaded file, and attach it
   with the other assets, under its own name.

On a failure, fix through a task PR and integrate again; never edit the
example by hand. `Build-SACCR-Example.ps1` without `-Prepare` builds the
same example from a release workbook given to it, on any Windows Excel with
`powershell.exe -NoProfile -ExecutionPolicy Bypass -File
.\tools\Build-SACCR-Example.ps1 -WorkbookPath K-SACCR_X.Y.Z.xlsm -OutputPath
OUT\K-SACCR_X.Y.Z_pseudo-real_example.xlsm`, followed by the round trip and
the package check; the runner's build is the one released.

Before writing `SHA256SUMS.txt`, check that no workbook to be published names
a person or a local folder (#1094). Give it the release workbook and, when the
release has one, the example workbook:

```sh
python tools/check_package_privacy.py --allow-author K-SACCR K-SACCR_X.Y.Z.xlsm [EXAMPLE.xlsm]
```

To make a workbook pass, before its last save turn on **Remove personal
information from file properties on save** (in the Immediate window:
`ActiveWorkbook.RemovePersonalInformation = True`), save it from a neutral
folder that names no user, and leave no cell, such as a staging sheet's source
file, holding a local path. The effect of the setting has not been verified in
Excel for this project: the check decides, not the setting. If the setting
replaces the author of the notes with a generic word, allow that word with a
second `--allow-author`. After any later save, run the check again, then the
round trip and the hashes.

Check the **development** workbook certified in step 6 the same way: export
it and run the source round trip in development mode against the candidate
SHA. It is not published, but its round trip shows that the suites ran on
exactly the candidate's code, test modules included, among them
`TEST_Benchmark`, which the evidence policy does not run. The comparison
takes the expected components from `tools/vba-projects.json` at the
candidate. Only `RESULT=PASS` with `binding=VERIFIED` qualifies it.

Once attached to a published release, an asset is never replaced.

### 8. Create the annotated tag

Tag only the certified candidate, from the command line so the tag is
annotated:

```sh
git fetch origin
git tag -a vX.Y.Z FULL_SHA -F ../tag-message-vX.Y.Z.txt
git cat-file -t vX.Y.Z        # must print: tag
git push origin vX.Y.Z
```

The tag message is the release's permanent record:

```text
vX.Y.Z - <short release title>

Certified at <full 40-character SHA>.
Excel: compile <result>; suites <passed>/<suites>, failed=0; evidence validator PASS.
Fixes #<n>, #<n>.
Deviations: none.
```

`Deviations:` is mandatory: write `none`, or list each gate that was not run.
Copy totals verbatim from the run; never round or reuse earlier figures. Never
delete and recreate a published tag.

### 9. Publish and verify

Create the GitHub Release from the tag as a **draft**, attach the certified
artifacts, the example workbook and `SHA256SUMS.txt`, and only then publish
it. The release notes say what the example workbook holds (the pseudo-real
portfolio of `examples/pseudo-real` imported and run on the reporting date,
with the four recorded quarters of its history, for the views, the history,
the limits and the reconciliation at a bank's scale) and that it is an
example, not the certified workbook: the certified workbook is
`K-SACCR_X.Y.Z.xlsm`, and the example's bank figures and errors are invented. Publishing starts
**Sign release assets** (`.github/workflows/release-signing.yml`). It
downloads the assets and refuses them unless `SHA256SUMS.txt` lists exactly
the other assets, every hash matches and no signature is attached yet. It
then signs each file with Sigstore keyless signing under the workflow's
GitHub identity, verifies each signature and attaches `<file>.sigstore.json`
for each: four bundles, with the example workbook. Check that the run passed and that the release lists
the bundles. If it failed because an asset was attached after publication,
run the workflow by hand: **Actions → Sign release assets → Run workflow**,
from `main`, with the tag. Do not turn on GitHub's immutable releases: an
immutable release accepts no file after publication, so the signatures could
not be attached.

Verify that a fresh clone of the tag passes the static checks and imports
cleanly.

Then use the **published workbook as a user would**, on a copy downloaded
from the release page:

1. Check it against `SHA256SUMS.txt` and its signature, and unblock it, as
   [`INSTALLATION.md`](INSTALLATION.md#released-workbook) describes.
2. Open it and enable macros: it opens on Cover and the K-SACCR tab is on
   the Ribbon. **Data → Edit Links** lists no external links, and
   **Formulas → Name Manager** shows no name with a `#REF!` reference.
3. **Validate inputs**, **Run SA-CCR** and **Clear outputs** from the K-SACCR
   Ribbon tab, then **Run SA-CCR** again. Save, close and reopen it: Results C5
   reads current.
4. **Export evidence**: the file is written. Unprotect Results (**Review →
   Unprotect Sheet**, a deliberate maintenance unlock on this copy), change an
   EAD cell and export again: the export is refused as `EDITED`. **Run
   SA-CCR**: Results is rebuilt and protected again.
5. **Export import specifications** on `Import_Trades`, save the page and open
   it. Copy its two examples into UTF-8 `.csv` files, **Import CSV** each on
   its staging sheet, **Validate staging** (both sheets read `VALID`),
   **Commit import** and **Run SA-CCR**: the run uses all 5 legs of the 3
   netting sets, with no error.
6. Close without saving, and record what was done and seen with the release
   evidence.

Once the release assets exist, update the website as
[`docs/WEBSITE.md`](docs/WEBSITE.md#maintenance-and-checks) describes: the
release named on the page, the download buttons and the `SHA256SUMS.txt` link.
The change goes through a task PR into the active release branch and then an
authorized integration into `main`, from which Pages deploys `/docs`.
The website counts as updated only when that deployment has succeeded and the
public page names the new release and starts its downloads.

<a id="wiki"></a>

Then bring the [Wiki](https://github.com/danielep71/K-SACCR/wiki) to the
published version. It is edited directly in its own repository, outside this
repository's checks ([`docs/GOVERNANCE.md`](docs/GOVERNANCE.md)), so nothing
fails when it lags behind; this step is what keeps it current:

1. Every page that states the current version, or quotes a message "as the
   code at `vX.Y.Z` writes it", names the new release.
2. The pages of what the release added or changed agree with its versioned
   documents and its changelog entry; where they differ, the versioned
   documents govern and the wiki is corrected.
3. Screenshots of a changed screen or sheet are replaced.
4. Links to files and images of this repository point to `main` only, and no
   page carries private names or data.

Record the wiki commit with the release evidence. The wiki counts as updated
when no page states an older version as the current one.

<a id="last-public-release"></a>

## 🧊 The last public release

1.3.8 is the last version of this repository. 1.3.7 was made as the last one
(#1095), with the whole-repository audit below (#1096); 1.3.8 corrects one
instruction of it that could give a wrong EAD (#1129), and its audit looks at
what changed since. After it the repository is left as it is, with its releases,
source and history, and receives no new version, so what it says then stays
said. For this release the steps above are done with the additions below.

**With step 1.** The maintenance audit covers the whole repository, its
history and its GitHub settings (#1096), not only the release milestone, and
it also checks that:

1. **Issues, pull requests and notifications are settled.** Every issue is
   closed as completed or not planned, with its reason, or left open with the
   reason recorded in the audit; every milestone with no open issue is
   closed, and one that still has open issues stays open with them; no pull
   request is open; every review thread is resolved or answered; no notification of
   the repository is left unread; no tool footer is left in an issue, a pull
   request, a comment or a review.
2. **The repository stands on its own.** No file, issue, pull request,
   release note or wiki page names or links another repository of the
   project, the changelog included: a historical entry is reworded without
   the name, not deleted. What stays is what the code needs (the pinned
   GitHub Actions and the Python packages) and the regulatory and reference
   sources the documents cite.
3. **The wording is impersonal.** No file and no open issue refers to the
   person who maintains the repository in the third person; it says what is
   done, without naming who does it. Closed issues and pull requests stay as
   they were written.
   "Maintainer" stays only where a role is needed, such as the recipient of a
   security report in [`SECURITY.md`](SECURITY.md).
4. **The text describes a finished repository.** No document promises later
   work here: no roadmap of later versions, "next release", "planned" or open
   follow-up. The README, the website and [`CONTRIBUTING.md`](CONTRIBUTING.md)
   say that 1.3.8 is the last version and that no contribution is taken.
5. **Every file has been read.** Every Markdown file against the code and the
   released workbook, and every other file (workflows, tools and their tests,
   templates and generated files, examples, the website, the wiki, the
   `.github` configuration), with privacy checked over the whole history.
6. **The OpenSSF entries are current.** The Best Practices entry is at Silver,
   each criterion answered with the evidence in the repository, or the
   criteria still missing are listed with what each needs; the Scorecard
   score is recorded per check, with what was raised.

**After step 9.** Once the website and the wiki name the release (done for 1.3.7
on 2026-12-31, as #1096 records; for 1.3.8, points 4, 5 and 7 are done again):

1. **Remove the version updates in the last integration into `main`**, the one
   that carries the website change: `.github/dependabot.yml`, the checks of
   `tools/check_workflows.py` that read it, with their tests, and the texts
   that describe it or the workflows stopped in point 2. Alerts and security
   updates are repository settings, not this file, and stay on.
2. **Disable four scheduled workflows** once that integration is on `main`:
   Actions → the workflow → **⋯** → **Disable workflow**. Their files stay, as
   the record of how the repository was run and because
   `tools/check_workflows.py` reads them, so nothing else has to change:

   | Workflow | Order and effect |
   | --- | --- |
   | **Detect issue-label drift** (`labels-drift.yml`) | First: its daily job `milestone-scan` fails when `pr-milestones.yml` is not active |
   | **Keep milestones issue-only** (`pr-milestones.yml`) | On the same day, after `labels-drift.yml` |
   | **External documentation links** (`external-links.yml`) | Any time; close its open report issue, if there is one |
   | **Detect settings drift** (`settings-drift.yml`) | Any time; `tools/check_settings.py` can still be run by hand |

3. **Keep three scheduled workflows running:** CodeQL (`codeql.yml`),
   Scorecard (`scorecard.yml`) and the daily traffic export
   (`daily-traffic.yml`), whose App key keeps its
   [rotation](tools/README.md#private-key-rotation). GitHub disables the
   schedules of a public repository after 60 days without activity: look at
   the three in Actions from time to time. The workflows without a schedule
   run only on an event or by hand, and stay enabled, but **Excel quick check**.
4. **Unregister the Excel runner** when no Excel run is needed any more:
   Settings → Actions → Runners → the runner → **Remove**, then its removal
   command on the machine. **Excel quick check** (`excel-quick.yml`) can no longer
   run after it, and a pull request that started it would leave a job waiting for a
   runner, so the workflow was disabled too, on 2027-01-02.
5. Bring the repository description, topics and website to the final state.
6. Do not archive the repository during the
   [security-only window](SECURITY.md#security-only-window), until
   2027-12-31: an archived repository is read-only. Archiving is a separate
   decision after that date.
7. Record the date of each step above on the closing issue of the milestone.

## 🧾 Evidence record

Retain at least: candidate SHA, previous tag, static-check result, Excel
version and bitness, the compile result and the validated evidence bundle for
every suite, the production and development round trips, the check of the
published workbook, artifact names, sizes and SHA-256 hashes, the signing run,
the integration PR, the wiki commit,
validation timestamps and any deviations. A release note summarizes evidence;
it does not replace it.

## 🧯 Recovery

- **Before tagging:** fix through a task PR, update the evidence and rerun the
  affected gates.
- **After tagging, before publishing:** pause and document the correction;
  prefer a new patch version if the tag may have propagated.
- **After publishing:** do not replace assets or move the tag; the only
  files added are the signatures. Publish a
  corrected patch, record the problem in the changelog, and use
  [`SECURITY.md`](SECURITY.md) for vulnerabilities.

## ☑️ Release checklist

| # | Gate | Done |
| ---: | --- | :---: |
| 1 | Release explicitly requested | ☐ |
| 1a | Maintenance audit done and its report recorded; every finding fixed, moved out of the release or accepted | ☐ |
| 2 | Changelog, `VERSION` and the user manual of the version finalized | ☐ |
| 3 | Social preview checked | ☐ |
| 4 | Release branch merged into `main` with a merge commit, and level with `main` again | ☐ |
| 5 | Candidate frozen: the merge commit's SHA, diff reviewed | ☐ |
| 6 | Static checks pass locally and in CI on the candidate | ☐ |
| 7 | Excel certification passes for the harness and every policy suite on the candidate, and the manual protection checks pass | ☐ |
| 7a | [Ribbon walk-through](#ribbon-walk-through) done on the certified development workbook and recorded | ☐ |
| 8 | Artifacts built from the candidate, tested and hashed; production and development round trips `PASS` with `binding=VERIFIED`; the [example workbook](#example-workbook) built on the runner from the candidate, its run `PASS` | ☐ |
| 9 | Annotated tag targets the candidate | ☐ |
| 10 | GitHub Release published, its assets signed by the signing workflow and verified, and its workbook used as a user would | ☐ |
| 11 | Website change integrated into `main`, Pages deployed, and the public page names and downloads the published release | ☐ |
| 12 | [Wiki](#wiki) brought to the published version, its commit recorded | ☐ |
| 13 | For the [last public release](#last-public-release): the additions to the audit done, and after publication `dependabot.yml` removed, the four scheduled workflows disabled, the Excel runner unregistered and the repository settings brought to the final state | ☐ |
