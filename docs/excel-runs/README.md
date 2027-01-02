# 🧾 Excel runs

Dated records of Excel runs that are not release certifications: the full
quick run of `tools/Verify-SACCR-Branch.ps1 -Quick`, run by hand on a branch or
on the release branch before an integration, when its result is worth
keeping, and the times of the phase benchmark (`-Benchmark`, #917). A pull request got the automatic smoke check instead,
until the Excel runner was unregistered on 2026-12-31
([evidence](../EXCEL_EVIDENCE.md)). A record
names the exact commit, the command, the host, each step's result and what
its pictures showed when looked at, and links the pictures kept in
[`docs/assets/screenshots/`](../assets/screenshots/). It is not validated by
`tools/check_excel_evidence.py` and is never release evidence: a release is
certified as [`RELEASING.md`](../../RELEASING.md) describes.

A record is written once, after the run; a later run gets its own record. Only
its wording may be corrected afterwards, with a dated note in the record: never
a figure, a result, a date or a finding. The name is `YYYY-MM-DD-quick-SHORTSHA.md`, or
`YYYY-MM-DD-benchmark-SHORTSHA.md` for the phase benchmark.

| Date | Commit | Pull request | Result | Record |
| --- | --- | --- | --- | --- |
| 2026-11-15 | `369abf4` | #707 (#706, #708) | PASS, with the sheet review | [2026-11-15-quick-369abf4.md](2026-11-15-quick-369abf4.md) |
| 2026-12-23 | `6c87a54` | #917 | PASS; Run SA-CCR from 5.0 s (1,000 legs) to 160.3 s (100,000 legs), threshold 60 s | [2026-12-23-benchmark-6c87a54.md](2026-12-23-benchmark-6c87a54.md) |
| 2026-12-24 | `46a301a` | #1054 | PASS; Run SA-CCR from 3.1 s (1,000 legs) to 90.6 s (100,000 legs), its end from 80.7 s to 9.4 s, threshold 60 s | [2026-12-24-benchmark-46a301a.md](2026-12-24-benchmark-46a301a.md) |
| 2026-12-25 | `d6f5e99` | #1055 | PASS; Export report (.xlsx) from 2.4 s (1,000 legs) to 47.5 s (100,000 legs), down from 328.8 s, threshold 60 s | [2026-12-25-benchmark-d6f5e99.md](2026-12-25-benchmark-d6f5e99.md) |
