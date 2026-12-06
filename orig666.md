### 🎯 Problem and user

A bank reports its counterparty credit risk in the COREP C 34 templates. K-SACCR computes full SA-CCR per netting set: replacement cost, PFE, add-ons by asset class and EAD, under BCBS and CRR. It gives no view of those results in the shape of the C 34 templates, so a user who reports them has to map and retype every figure by hand, outside the evidence that K-SACCR records.

### 🧩 Requested behavior

- **Templates and sheets.** The first set of templates, chosen by the owner on 2026-11-28, each a sheet of the workbook:

  | Template | Content | Sheets in the workbook |
  |---|---|---|
  | **C 34.03** | Detail of the SA-CCR and simplified SA-CCR exposures | `C_34.03(0001)` and `C_34.03(0002)` |
  | **C 34.02** | Summary of the CCR exposures by method | `C_34.02.a(0001)`, `C_34.02.a(0002)`, `C_34.02.b(0001)`, `C_34.02.b(0002)` |
  | **C 34.06** | Top 20 counterparties | `C_34.06` |
  | **C 34.10** | Exposures to central counterparties (CCPs) | `C_34.10` |

- **Version.** Use the templates of the EBA reporting framework in force when the work starts (the CCR templates of the COREP annexes of Implementing Regulation (EU) 2021/451, as amended). Record the version and the source, and what each sheet suffix (0001, 0002) stands for.
- **Mapping.** Map each cell K-SACCR can fill from full SA-CCR to its outputs (Results, HedgingSets, Buckets, TradeCalc), with the regime, the netting-set and asset-class aggregation, the sign and the unit it needs. C 34.06 takes the counterparty identifier, name, LEI, sector and country from the counterparty input (#831, moved into this milestone for it).
- **Simplified SA-CCR and the original exposure method.** Their cells are prepared and left empty, marked as not yet filled: they are filled after #107 (v1.5.0) and #111 (v1.6.0), in their own issues.
- **Gaps.** List the cells K-SACCR cannot fill and why. Examples: RWEA and risk weights, CVA, IMM, collateral not modelled, and counterparty attributes K-SACCR does not hold.
- **Filled from a run.** The sheets are filled from the last run, read-only, and cleared with the other outputs; a value is never typed.

### 🏁 Acceptance criteria

- [ ] The eight sheets of C 34.03, C 34.02, C 34.06 and C 34.10 are in the template, with the reporting framework version and its source.
- [ ] Every cell is classified as filled from K-SACCR, with its mapping, or not filled, with the reason.
- [ ] The full SA-CCR cells are filled from a run of the demonstration portfolio; the simplified SA-CCR and original-exposure-method cells are marked as not yet filled.
- [ ] The mapping is documented, including what the sheets do not cover; owner Excel run on Windows 64-bit: compile and `Test_RunAll` PASS.
- [ ] `python tools/check.py` passes.
- [ ] CHANGELOG entry under `[Unreleased]`.

### 🔗 Dependencies

Needs the counterparty input #831 for C 34.06 (same milestone). The typed results of #220 (v1.4.0) would make filling the sheets simpler, but they are not a prerequisite. The simplified SA-CCR and original-exposure-method cells follow #107 and #111.

### 📐 Scope and non-goals

The eight sheets above, filled from full SA-CCR. No regulatory submission format (XBRL or another), no RWEA, CVA or IMM, no claim of regulatory acceptance, and no change to any calculation.

## 📅 Planning dates

- **Planned start date:** 2026-11-30
- **Target completion date:** 2026-12-11
- **Milestone deadline:** 2026-12-13

Replanned by the owner on 2026-11-28: v1.3.0 was released on 28 November 2026, about three months ahead of plan, so v1.3.5, v1.3.6 and v1.4.0 are each released by 31 December 2026 and v1.5.0, v1.6.0 and v2.0.0 by 31 March 2027. Dates use Europe/Rome and are planning targets, not actual start or completion dates. Replan explicitly if verification slips.

Planning targets added on 2026-11-10, within the milestone's window of 8–21 March 2027, after v1.3.0. They are not actual start or completion dates or an effort estimate. Replan explicitly if v1.3.0 slips.


Milestone renamed from v1.7.0 to v2.0.0 by the owner on 2026-11-30.