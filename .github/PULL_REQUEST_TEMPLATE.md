<!--
  1.3.8 is the last public release: pull requests opened here are not taken up
  (see CONTRIBUTING.md). What follows is for the repository's own changes.
  Target: the active release branch (see docs/GOVERNANCE.md#branches). Never
  main, except for a requested integration.
  Write NOT RUN or NOT APPLICABLE with a reason; never manufacture PASS
  evidence. Static checks are never Excel evidence. No real portfolio data.
  Report vulnerabilities privately through SECURITY.md.
-->

## Summary

<!-- The observable outcome and why it is needed, in two or three sentences. -->

Closes #

**Type of change:** <!-- bug fix / feature / calculation change / tests / refactor / documentation / tooling or CI / release -->

## Calculation impact

<!-- "None" if no computed figure can change. Otherwise: -->

- Regime(s): <!-- CRR / BCBS / both -->
- Cited source: <!-- e.g. CRR Article 275(1), CRE99 Example 1 -->
- Class of expected values: <!-- published / independent / illustrative, per docs/methodology/TEST_CASES.md -->

## Validation

- `python tools/check.py`: <!-- PASS / FAIL -->
- Excel `TEST_Suite.Test_RunAll`: <!-- the RESULT= line verbatim and the full commit SHA it ran on, or NOT RUN and the reason; the smoke check run by hand (tools/Verify-SACCR-Branch.ps1 -Smoke, #801) is enough for a pull request -->
- Evidence record (`tools/check_excel_evidence.py`): <!-- PASS / FAIL with the record's candidate SHA, or N/A -->

## Documentation

- [ ] Affected reference documentation is updated. The user manual is not: it is written once per release.
- [ ] `CHANGELOG.md` has an entry of at most three lines under `[Unreleased]`, or the change is not user-facing.

## Risks and what remains unverified

<!-- Principal failure modes, environments not tested (32-bit/64-bit, locale),
checks skipped and why. -->

## Review checklist

- [ ] The PR targets the active release branch and links its issue (the issue triage checks the issue's assignee, priority and milestone).
- [ ] Scope is focused; the diff contains no unrelated formatting, local artifacts or generated output.
- [ ] Calculation, public API and compatibility impact are stated; a calculation change cites its source.
- [ ] VBA changes were compiled and tested in Excel on the head SHA, or on an earlier head when later updates changed nothing in `src/`, `tests/modules/` or the template (CONTRIBUTING step 7); otherwise they are stated as not yet verified, and the PR is not merged until they are.
- [ ] Expected values that count as validation are `published` or `independent`, never produced by running this code.
- [ ] Changed or added suites update `.github/excel-evidence-policy.json`, and `python tools/sync_readme_counts.py` has written the README counts.
- [ ] Excel state changed by a procedure is restored on success and failure.
- [ ] No credentials, real portfolio or client data, or vulnerability detail.
