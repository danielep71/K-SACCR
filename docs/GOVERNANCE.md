# Repository governance

Maintainer: **@danielep71**. This document is the single home for
the branch model, issue metadata and triage, the GitHub settings and the issue
labels. Contribution steps are in [`CONTRIBUTING.md`](../CONTRIBUTING.md); the
release runbook is in [`RELEASING.md`](../RELEASING.md).

<a id="branches"></a>

## Branches

The active release branch is `release/1.3.8`, for one corrective release after
1.3.7 (#1129): the input prompt of the FX rates, which 1.3.7 gives in the wrong
direction, and two statements of the import specification. No other version is
developed in this repository.

| Branch | Purpose and allowed work |
| --- | --- |
| `release/1.3.8` | Active: the corrective release 1.3.8 (#1129). Created on 2027-01-02 from `main` at `eaf3164`. It takes the corrections of that issue and what the release needs, nothing else. |
| `release/1.3.7` | Completed: release 1.3.7 was published on 2026-12-31 from `main` at `03d59a0` (tag `v1.3.7`). Created on 2026-12-30 from `release/1.3.6` at `c8a688d`. Retained, as the branch-deletion ruleset requires; it takes no further changes. |
| `release/1.3.6` | Completed: release 1.3.6, dated 2026-12-29 in the changelog, was published on 2026-12-30 from `main` at `4df5c68` (tag `v1.3.6`). Created on 2026-12-08 from `release/1.3.5` at `8504ae4`; its website update (#1090) followed the release. Deleted after authorized cleanup on 2026-12-31. Published history remains available through tag `v1.3.6` and its release page; all former branch commits are retained in `main`. |
| `release/1.3.5` | Completed: release 1.3.5 was published on 2026-12-08 from `main` at `3abd5d5` (tag `v1.3.5`). Deleted after authorized cleanup on 2026-12-31. Published history remains available through tag `v1.3.5` and its release page; all former branch commits are retained in `main`. |
| `release/1.3.0` | Completed: release 1.3.0 was published on 2026-11-28 from `main` at `ad5d5f5` (tag `v1.3.0`). Deleted after authorized cleanup on 2026-11-30. Published history remains available through tag `v1.3.0` and its release page; all former branch commits are retained in `main`. |
| `release/1.2.0` | Deleted after authorized cleanup on 2026-11-07. Published history remains available through tag `v1.2.0` and its release page; all former branch content is retained in `main`. |
| `release/1.1.0` | Deleted after authorized cleanup on 2026-11-07. Published history remains available through tag `v1.1.0` and its release page; all former branch content is retained in `main`. |
| `release/1.0.2` | Deleted after authorized cleanup. Published history remains available through tag `v1.0.2` and its release page; all former branch commits are retained in `main`. |
| `release/1.0.1` | Deleted after authorized cleanup. Published history remains available through tag `v1.0.1` and its release page; all former branch commits are retained in `main`. |
| `release/1.0.0` | Deleted after release. Published history remains available through tag `v1.0.0` and its release page. |
| `main` | Default branch. Receives the active release branch only through a requested PR merged with a merge commit. Nothing is committed to main directly. |
| Short-lived task branches | Every change: branch from the active release branch, open the PR against it and squash-merge it. Use a descriptive name such as `feat/<issue>-<slug>` for new behavior, `fix/<issue>-<slug>`, `docs/<slug>` or `chore/<slug>`. |
| `traffic-history` | Retained for the traffic-export automation; not a release branch or cleanup target. |

The default branch remains `main`; this does not make it the active development
branch. Check the PR base explicitly. Nothing is committed directly to the
release branch or to main, and nothing is integrated, versioned, tagged or
released without explicit authorization. Closing a milestone does
not publish a tag, release or workbook, or authorize a merge into main. Never
force-push or reset shared branches.

No release branch follows `release/1.3.8`, and no other version number is a
development target.

After 1.3.7, four scheduled workflows are disabled in
Actions: **Detect issue-label drift** (`labels-drift.yml`), **Keep milestones
issue-only** (`pr-milestones.yml`), **External documentation links**
(`external-links.yml`) and **Detect settings drift** (`settings-drift.yml`).
**Excel quick check** (`excel-quick.yml`) is disabled since 2027-01-02, its runner
being unregistered.
Their files stay, and the sections of this document describe them as they
ran. CodeQL, Scorecard and the daily traffic export keep running; see
[`RELEASING.md`](../RELEASING.md#last-public-release).

<a id="integrating-the-release-branch-into-main"></a>

### Integrating the release branch into main

Done only on request. This is an integration, not a release, and it is
not opened just to record progress.

1. Confirm the release branch is green and has no open review findings.
2. Open a PR from the release branch into `main`.
3. Merge it with a **merge commit**, not a squash, once the hosted checks are
   green, so provenance remains visible.
4. Keep the release branch and bring it up to date with `main` through a
   second PR, from `main` into the release branch, merged with a **merge
   commit** once **Repository integrity** is green. **Protect release
   branches** has no bypass, so the branch cannot be moved by a direct push;
   the PR carries only the integration merge commit, never new development.
   Do not delete/recreate the branch or weaken the separate
   **Prevent release branch deletion** ruleset for this operation. The
   completed branch is retained; no next `release/X.Y.Z` is created
   (see [Branches](#branches)).

   The sync PR needs no new automated review when all of these hold:
   - its head is the integration merge commit;
   - its diff against the release branch is empty;
   - the integration PR's review of its final head covered the same tree.

   Its description then names that review. **Repository integrity** still
   runs and must be green. If the automated review runs anyway and comments,
   its conversations are resolved as on any PR. A sync that changes any file
   is reviewed as usual.
5. Verify that the release branch contains the integration merge commit and
   that CI passed on both branches.

<a id="ownership-authorization-and-review"></a>

## Ownership, authorization and review

Scope, priorities, exceptions and release decisions are set by the
maintainer. Contributors
work within the authorized issue. Every change reaches the active release
branch through a PR. Inspect the diff and run the applicable checks before
pushing. An author's self-check is not an independent review.

No change to visibility, paid subscriptions, security-sensitive access or
main-branch scope is implied by an ordinary development task. Raise a concrete
exception when needed rather than bypassing a requirement. Keep unresolved
review findings and failed checks visible; do not call unavailable validation
successful.

The review checklist is in the
[pull request template](../.github/PULL_REQUEST_TEMPLATE.md); it is the only
one. Local validation (`python tools/check.py`) precedes every push; run
`python tools/check.py --ci` on the clean committed candidate, with
`--base <base-sha>` for a PR. Hosted checks must be green before a PR is
merged. Report static checks and real Excel runs separately. If a hosted run
fails after a merge, record the failure and fix or revert it through a new PR
before closing the issue. Never rewrite shared history to conceal the failed
candidate.

The Excel check of a pull request, a smoke check (#801; the full quick check by
hand), also runs on the self-hosted Windows runner and reports in the pull request
([`excel-quick.yml`](../.github/workflows/excel-quick.yml); see
[Automatic quick check](EXCEL_EVIDENCE.md#automatic-quick-check)). It is a
pull-request check, never release evidence, and not a required check. It counts
as the Excel verification that a VBA or template change needs before its merge
only when the pull request records that it does; the release certification stays
manual. Write access to the repository is write access to a registered machine, so
the workflow starts only for branches of this repository, and Actions requires
approval for outside collaborators. The runner was unregistered on 2026-12-31, after
1.3.7: the check no longer runs, and the Excel verification is done by hand.

<a id="continuity"></a>

### Continuity

K-SACCR has one maintainer. So that the project can continue without the
maintainer:

- A second person has had write access to the repository since 2026-12-31, through
  an account they can sign in to without the maintainer, and has agreed to take over
  if the maintainer dies, is incapacitated or can no longer act. Within a week of
  that, they can create and close issues, merge pull requests and publish a
  release. The settings and the secrets of the repository stay with the
  maintainer's account.
- A successor is designated in the maintainer's GitHub account (**Settings →
  Account → Successor settings**) and has accepted. The
  designation itself gives no access while the maintainer can act. GitHub's
  process covers the maintainer's death: the successor contacts GitHub Support with a death certificate and, after
  seven days (21 with an obituary), can transfer this public repository to
  their own account or to an organization, or archive it. The successor
  cannot sign in to the maintainer's account; once the repository is transferred,
  they keep it available there, with its releases, source and history, and
  until 2027-12-31, the end of the
  [security-only window](../SECURITY.md#security-only-window), accept and
  assess security reports as [`SECURITY.md`](../SECURITY.md) describes. They
  add no feature and no new version is expected of them: 1.3.7 is the last.
  GitHub redirects the old repository address to the new one.
- A lasting incapacity of the maintainer is not covered by GitHub's process, and
  no one else holds the maintainer's credentials. In that case the person with
  write access continues the project in this repository.
- The successor can also edit the project's
  [OpenSSF Best Practices](https://www.bestpractices.dev/projects/16605)
  entry.
- Nothing else has to be handed over. Releases are signed by the release
  workflow with Sigstore keyless signing, so there is no signing key; after a
  transfer, its signatures name the new repository, and the verification
  command in [`INSTALLATION.md`](../INSTALLATION.md#released-workbook) must
  name it too. The website is GitHub Pages, with no custom domain, and moves
  with the repository. The one repository secret serves only the
  [traffic history](../tools/README.md#traffic-history), never CI; a
  successor replaces it with an App of their own.

<a id="issue-metadata-and-completion"></a>

## Issue metadata and completion

Every issue has assignee **danielep71**, exactly one priority label
(**P1**, **P2** or **P3**; see [Labels](#labels)) and the milestone of the
release branch it targets. Milestones are for issues only: a pull request
links its issue and never carries a milestone. The **Keep milestones
issue-only** workflow
([`.github/workflows/pr-milestones.yml`](../.github/workflows/pr-milestones.yml))
clears any left on open or closed pull requests every day at 03:17 UTC; it
has no `pull_request_target` trigger, which GitHub refuses on public
repositories by default (#967), and no pull request trigger at all (see
[Keep milestones issue-only](#keep-milestones-issue-only)). Include objective, acceptance checklist, a
**Dependencies and blocking status** section and required evidence. The
section names each prerequisite as an issue link (`#12`) or on a line
starting `External condition:`, or says `None`; it may also name related
issues. `blocked` is set only while a named prerequisite is open or an
external condition holds.

Exception: traffic alert issues opened by the daily traffic export get the
assignee and **P3** automatically and no milestone; they are operational
analytics, not development work, and are closed once reviewed.

| Field | How it is set |
| --- | --- |
| Assignee `danielep71` | Set by every issue form |
| Type label (`bug`, `enhancement`, `documentation`) | Set by the form |
| Priority | Each form sets a default (`P2`, or `P3` for documentation); triage confirms or changes it |
| Milestone | **Manual.** GitHub issue forms cannot set a milestone |

Forms apply to web issues created through a form. `blank_issues_enabled: false`
hides ordinary blank issues, but users with Write, Maintain or Admin access
can still use the **Maintainers only** blank-issue option. Those issues, and
issues created through the API, CLI or another tool, bypass the forms and get
no metadata automatically. Nothing blocks an issue that lacks metadata: this is
a **manual rule backed by the triage check** below, not enforcement. The issue forms
and the pull-request template are read by GitHub from the default branch, so a
change to them takes effect after the next integration into `main`.

### Keep milestones issue-only

`pr-milestones.yml` is **schedule-only, with no pull request event** (#1033).
A milestone set on a pull request by mistake stays until the next daily scan,
or a manual run of the workflow on `main`. No faster path is kept because no
need for one has been shown: since the pull request trigger was removed
(#967), the scan has removed one milestone (#981), a milestone on a pull
request harms nothing for a day, and without a pull request event no run
started by a pull request holds `pull-requests: write`. GitHub's default
Actions policy is not relaxed for it.

| Area | Behaviour |
| --- | --- |
| Events | `push` of the file to `main`, schedule `17 3 * * *`, manual run; no pull request event |
| When a milestone is removed | At the next scan or manual run |
| Concurrency | One group, `pr-milestones`, that never cancels a scan |
| Refusal the job accepts | None: every HTTP error fails the job |
| Watch of the scheduled scan | Job `watch`, on pushes to `main` and manual runs on `main`; job `milestone-scan` of `labels-drift.yml`, daily at 05:17 UTC and on manual runs |
| Workflow the watch reads | From the step variable `WATCHED_WORKFLOW`, because `labels-drift.yml` runs the same check |

The scan is inline Python with no checkout, no
dependency and no secret; `permissions: {}` at the top, `issues: read` and
`pull-requests: write` for the scan, `actions: read` for the watch; every page
of `state=all`, so closed and merged pull requests are scanned; a pull request
is read before the change and again after it; an issue is never changed; a
second scan changes nothing. An HTTP error prints an annotation
`Milestone change failed (<kind>)`, where the kind is `rate limit`,
`authorization failure` or `request failure`, with the status, the address and
at most 300 characters of the answer on one line; the log ends with the number
of milestones removed.

**Missing or failed scans.** A schedule that stops leaves no run to fail, so the
watch reads the scheduled runs of `pr-milestones.yml`. It fails when the
workflow is not active, when no scheduled run exists and the workflow is more
than 72 hours old, when the latest scheduled run started more than 72 hours
ago, or when the latest finished one did not succeed. 72 hours tolerate a run
that GitHub starts many hours late and one dropped run. The daily
`milestone-scan` job makes a stopped schedule show up as a failed run of
**Detect issue-label drift**, which GitHub reports like any failed scheduled
run.

**Frequency.** A scan every 6 hours was evaluated and not adopted: with one
removal so far, four runs a day would only shorten a harmless delay. Revisit
it if removals exceed about one a week.

**Branches.** The schedule runs the copy on `main`; a change reaches it when
the release branch is integrated into `main`, and `main` and the release branch
carry the same file.

After a change reaches `main`, check a manual run on `main` (both jobs
succeed), the next scheduled run, and the next `milestone-scan` job.

**Changing the variant.** A pull request event, a second schedule or an
exception to the Actions policy needs a demonstrated need, an approved issue,
and an update of this section. `tools/check_workflows.py` fails when the
events, conditions, permissions or concurrency change, when the two watch
scripts differ, or when this section stops naming the variant.

### Triage check

The read-only **Issue triage** workflow
([`.github/workflows/issue-triage.yml`](../.github/workflows/issue-triage.yml))
runs `tools/check_issues.py` on every issue event and on manual dispatch. It
audits every open issue:

- assigned to the person `bug.yml` assigns;
- exactly one of `P1`, `P2` and `P3`, and `P1` only together with `bug`;
- a milestone;
- only labels of `.github/labels.json`;
- a start date and a target date;
- a dependency section that is not empty, whose issue references exist;
- `blocked` only with an open prerequisite or an external condition, and
  always with an external condition;
- no cycle among blocked issues: issues that wait for one another can never
  be unblocked by finishing work.

The audit reports open issues in closed milestones and target dates after the
milestone deadline (equality is allowed); a target whose milestone has no
deadline is a finding too, as it cannot be checked. The **Start date** form
field is required: a real `YYYY-MM-DD` date (Europe/Rome), not after the target
date; existing **Planned start date** entries under **Planning dates** are
also recognized. The **Target date** form field is required too: a real
`YYYY-MM-DD` date (Europe/Rome), no later than the milestone deadline;
existing **Target completion date** / **Target date** entries under
**Planning dates** are also recognized. Invalid or conflicting start or target
dates are findings, and so is an absent one. The one exception is a traffic
alert, which the automation opens without a milestone or planning dates.
Dates elsewhere in the body are not
interpreted as planning fields. A dependency section may name related issues,
so only a `blocked` issue is taken to wait for the open issues its section names. Triage and repository integrity explicitly install
Python 3.10.19 and Node 22.21.1, with setup actions pinned by commit SHA.

Traffic alerts need no milestone or dependency section. The workflow never
changes an issue: a failed run lists the findings, and each is resolved by hand.
Issue events run it from `main`, so a change to it takes effect after the next
integration. To audit locally, with an export of the issues as GitHub REST
JSON:

```sh
python tools/check_issues.py --input issues.json --repo-name danielep71/K-SACCR
```

The searches below also cover closed issues. Run these searches at issue triage and before milestone closeout. Each must
return no results. Closed issues are included because the metadata rule applies
to every issue. Keep the missing-milestone search repository-wide: filtering by
milestone would hide orphans.

- [Issues without a milestone](https://github.com/danielep71/K-SACCR/issues?q=is%3Aissue%20no%3Amilestone%20-author%3Aapp%2Fgithub-actions), excluding traffic alerts, which the workflow opens as `github-actions`
- [Issues without an assignee](https://github.com/danielep71/K-SACCR/issues?q=is%3Aissue%20no%3Aassignee)
- [Issues without a priority label](https://github.com/danielep71/K-SACCR/issues?q=is%3Aissue%20-label%3AP1%20-label%3AP2%20-label%3AP3)
- Issues with more than one priority label: [P1 and P2](https://github.com/danielep71/K-SACCR/issues?q=is%3Aissue%20label%3AP1%20label%3AP2), [P1 and P3](https://github.com/danielep71/K-SACCR/issues?q=is%3Aissue%20label%3AP1%20label%3AP3), [P2 and P3](https://github.com/danielep71/K-SACCR/issues?q=is%3Aissue%20label%3AP2%20label%3AP3)

### Closing an issue

Close an issue only when every acceptance criterion has linked evidence: the
merged PR, the green check run and, for VBA, the Excel result. Record that
evidence in a closing comment. A blocked Excel run keeps the issue open. Each
milestone closes through its own closeout issue.

<a id="github-settings"></a>

## GitHub settings

Settings is authoritative; recheck it before relying on a row or changing a
configuration.

| Control | State and working response |
| --- | --- |
| Repository visibility | Public. |
| Pull request settings | Updating a pull request branch from its base is offered. Auto-merge is off by decision: every pull request merges only after the explicit approval of that pull request, so there is no merge to schedule in advance. Projects and the legacy downloads feature are off. |
| Branch rulesets | **Protect main** (the default branch): pull request required with no approvals, conversations resolved, merge commits only, **Repository integrity** required, up to date and enforced on branch creation, no force pushes or deletion, no bypass. **Protect release branches** (`release/**`): the same, except that squash and merge commits are allowed and the check is not enforced when a branch is created; task PRs are squash-merged and the PR that brings the branch up to date with `main` is merged with a merge commit. **Protect traffic history** (`traffic-history`): no force pushes or deletion, no bypass. The separate **Prevent release branch deletion** ruleset blocks deletion of matching release branches with no bypass. Keep following the review checklist for what rulesets cannot check. |
| Release deletion coverage | **Prevent release branch deletion** is active for `release/**`, with no branch exclusions and no bypass actors. It protects `release/1.3.7`, the one release branch left, and future matching branches. The release branches from `release/1.0.0` to `release/1.3.6` have been deleted; their published tags and release pages remain, without the workbooks, which were removed after 1.3.7. Any later historical-branch deletion requires separate explicit authorization, commit-reachability and link checks, and immediate removal of temporary ruleset exceptions. |
| Tag ruleset | `v*` tags: updates, deletions and force pushes blocked, so a published tag cannot move. |
| Automatic head-branch deletion | Enabled for eligible merged PR branches. It does not remove release branches covered by **Prevent release branch deletion**; retain the active release branch after integration and bring it up to date with `main` through a pull request. |
| Wiki | Editable by collaborators only. Maintained directly in the Wiki repository, outside this repository's source and checks (by decision); it links to files and images of this repository only on `main`. Brought to each published version by a step of the release ([`RELEASING.md`](../RELEASING.md#wiki), #1006). Authoritative documentation stays in versioned `docs/`. |
| Private vulnerability reporting | Enabled; the reporting channel of [`SECURITY.md`](../SECURITY.md). It stays enabled at least until the end of the [security-only window](../SECURITY.md#security-only-window), 2027-12-31, so the repository is not archived before then. |
| Code scanning | CodeQL advanced setup, versioned in `.github/workflows/codeql.yml`: `actions`, `javascript-typescript` and `python` with the `security-extended` query suite. It uploads results for pushes to `main`, the weekly run and manual runs; pull requests into `main` or `release/**` are analyzed without upload, and their SARIF is kept as an artifact. It covers the workflows, the label scripts and the Python tools; VBA is not a CodeQL language. The default setup is off: GitHub refuses uploads from a workflow while it is on. It is not a required check in the rulesets; review its alerts under Security → Code scanning. |
| OpenSSF Scorecard | `.github/workflows/scorecard.yml` publishes the score from `main` on pushes, weekly and by hand (#1096); the README badge and the [public report](https://scorecard.dev/viewer/?uri=github.com/danielep71/K-SACCR) show it. It is not a required check. Review a drop in a check; Code-Review and Contributors need more than one person and stay low. See [GitHub Actions](../tools/README.md#github-actions). |
| Secret scanning and push protection | Enabled. Push protection blocks a push that contains a detected secret; never bypass it for a real credential, remove the secret and rotate it instead. Non-provider patterns and validity checks are off. |
| Dependency graph, Dependabot alerts and security updates | Enabled. The dependency graph reads the actions of the workflows and both requirements files of `tools/`, `requirements-quality-ci.txt` (CI) and `requirements-local.txt` (the packages used outside CI, the desktop application's among them), so the alerts monitor every external dependency. Review alerts rather than assuming a clean dependency graph proves application security. Security update pull requests target `main`; see [Dependency updates](../tools/README.md#dependency-updates). |
| Low-impact development-dependency alert auto-dismissal | Disabled by explicit decision. Keep those alerts visible. |
| Automatic Dependabot updates | Version updates are off: `.github/dependabot.yml` was removed after 1.3.7, the last public release. Alerts and security updates are separate features and stay on; see [Dependency updates](../tools/README.md#dependency-updates). |
| Automated review | The automated code review reviews every pull request; its review conversations must be resolved before merge (ruleset), like any other finding. It does not replace the maintainer's review. |
| Repository integrity CI | See [GitHub Actions](../tools/README.md#github-actions). Static checks only; no Excel execution. |
| Self-hosted runner | None: unregistered on 2026-12-31, after 1.3.7. Until then, a Windows machine with desktop Excel, registered for this repository with the label `excel`, started with its run command in a logged-in session, and used only by `excel-quick.yml` (see [Automatic quick check](EXCEL_EVIDENCE.md#automatic-quick-check)). The workflow is disabled since 2027-01-02, as a pull request that started it would only leave a job waiting. Keep Actions, General, Fork pull request workflows set to require approval for all outside collaborators. |
| Settings drift | `docs/setup/repository-settings.json` records the rulesets and the merge settings above, including auto-merge off, the **Copilot review for default branch** ruleset, and **Protect main** naming `refs/heads/main` rather than the default-branch placeholder. **Detect settings drift** (`settings-drift.yml`, disabled after 1.3.7) compares them with the live repository every week, read-only, and lists what its token cannot read (the merge settings and the bypass lists) as not checked. Before an integration, `tools/check_settings.py` is run with an administrator's token, which reads every value; see [Settings drift workflow](../tools/README.md#settings-drift-workflow). A settings change updates the manifest and this table in the same pull request. |
| Labels | See [Labels](#labels). |
| Pull-request milestones | Removed by the **Keep milestones issue-only** workflow, disabled after 1.3.7; see [Issue metadata and completion](#issue-metadata-and-completion). |
| Traffic history | See [Traffic history](../tools/README.md#traffic-history). Analytics only, never CI. |

<a id="labels"></a>

## Labels

K-SACCR uses a catalogue of 18 labels. Names, colours and descriptions are
defined in `.github/labels.json`, schema version 2: its root holds only
`schema_version`, `prune` and the `labels` list, with no profiles or
overlays. Its `prune: true` policy removes labels outside the catalogue during
reconciliation.

### When to use each label

Every issue carries exactly one priority label. `P1` is reserved for a
confirmed calculation bug and is used only together with `bug`; any other
defect, however urgent, is `P2`. The rule applies to closed issues too.

| Label | Use when |
| --- | --- |
| `P1` | Confirmed calculation bug: wrong results for valid inputs (reserved for this case) |
| `P2` | Material correctness, robustness, or maintainability defect |
| `P3` | Non-blocking quality, testing, documentation, setup or technical-debt work |

The forms default to `P2` (bug, feature) and `P3` (documentation); Dependabot
update PRs and traffic alerts get `P3`. Triage confirms or changes it.

Type labels say what kind of work an issue or PR is. The forms set `bug`,
`enhancement` or `documentation`; add others where they apply.

| Label | Use for |
| --- | --- |
| `bug` | Confirmed defect in behavior, correctness, error handling, or a documented contract |
| `enhancement` | New capability or meaningful improvement to supported behavior |
| `documentation` | Documentation for users or for repository maintenance |
| `tests` | Regression coverage, test harnesses, fixtures, or manual validation |
| `refactor` | Internal restructuring intended to preserve supported behavior |
| `behavior-change` | Intentional externally observable behavior change |
| `ci` | Automated quality checks, workflow maintenance, or dependency updates |
| `repository` | Repository structure, governance, metadata, tooling, or maintenance |
| `release` | Release preparation, certification, evidence, packaging, or publication |
| `security` | Security boundary, vulnerability handling, supply chain, or hardening; never for undisclosed vulnerabilities, which follow `SECURITY.md` |

Status and triage labels:

| Label | Use when |
| --- | --- |
| `blocked` | Cannot proceed until a named dependency is complete |
| `question` | Further information or a decision is needed |
| `duplicate` | An existing issue or pull request already covers this work |
| `invalid` | Report is incomplete, unsupported, or not actionable as submitted |
| `wontfix` | Decided not to implement or continue this work |

Labels do not assign priorities or milestones automatically.

### Label workflows

Both reconciliation scripts are generic, schema-2 scripts: they read
`.github/labels.json` and take no repository policy, so
the live catalogue is exactly the manifest's 18 labels. Every checkout in the
two workflows sets `persist-credentials: false`, so code under review never
receives Git credentials. The workflows are K-SACCR's own in two respects:
their pull-request checks run only for pull requests into `main` or `release/**`
(Repository integrity runs for every pull request, whatever its base).
The reconciliation job runs only on the default branch, for a push to `main`
or a manual run on `main`; a manual run on any other branch skips it.

- **Sync issue labels** (`labels-sync.yml`) validates pull requests into `main`
  or `release/**` without write permission. Pushes to main affecting its inputs,
  and manual runs on main, reconcile live labels and verify an exact match. Only the
  reconciliation job receives `issues: write`. Before any mutation, a paginated
  `state=all` scan checks deletion candidates against open/closed issues and PRs.
  If any candidate is in use, the entire apply is refused with the number of issues and the
  number of pull requests that carry each label, and the lowest ten of their numbers;
  unreadable, malformed or incomplete usage scans also fail before mutation.
  Dry-run and drift summaries report the same refusal. Offline fixtures can
  include an `issues` array alongside `labels`; without it, usage is explicitly
  reported as not checked. An unused label may still be deleted. This preflight
  is not an atomic lock against concurrent label assignments on GitHub.
- **Detect issue-label drift** (`labels-drift.yml`) checks deterministic
  fixtures on pull requests and compares live labels daily at 05:17 UTC or on
  manual request. It is read-only and uploads JSON/Markdown evidence for 30
  days. Drift causes failure; detection does not silently repair it. Its
  `milestone-scan` job, with `actions: read` only, checks the scheduled scan
  of `pr-milestones.yml` (see [Keep milestones issue-only](#keep-milestones-issue-only)).
- Both workflows use full-SHA-pinned actions.

Changes merged into the release branch alone do not change the live labels:
they take effect when the release branch is integrated into `main`. Develop a
label-catalogue change on the release branch, validate it locally and through
the pull-request checks, and review removals and their issue associations
before integration. Do not modify main solely to trigger sync.

To update the catalogue, edit the manifest through a pull request. Review
removals carefully: deleting a label also removes its issue/PR associations.
`python tools/check.py` needs Node.js 20 or later: its `issue-config` gate
validates the manifest with `labels-sync.mjs --mode validate`. The self-tests
are further local checks:

```sh
node .github/scripts/labels-sync.mjs --self-test
node .github/scripts/labels-sync.mjs --mode validate
node .github/scripts/labels-drift.mjs --self-test
```
