### 🎯 Problem and user

The owner's certification of 833d219 on 2026-12-06 ended `EVIDENCE_INVALID`, and the evidence checker named the cause: "summary line of TEST_Report contradicts its own report".

`TEST_Report` runs twice in a certification:
- **On its own:** it failed 6 illustrative checks. The PDF export was refused with `RESULT=REFUSED; reason=Excel has not finished recalculating; press F9, then Run SA-CCR if the results are out of date`. The PDF and chart checks failed. The three `report-failures` checks read `error 0`, because the export returned that refusal instead of raising.
- **Inside `Test_RunAll`:** the same suite passed.

The cause is in `M_Main.EvidenceProblem`, which Export evidence and Export report both use. It refuses as soon as `Application.CalculationState` is not `xlDone`. A run instead recalculates first and tries up to `RECALC_ATTEMPTS` times (`InputsRecalculated`, #195, #519), because Excel can report the calculation unfinished just after `Calculate` returns, with nothing left to do. So a user, or a test, who exports right after a run can be refused for no reason.

### 🧩 Requested behavior

- Before it judges the results, `EvidenceProblem` brings every dirty cell up to date, as a run does (`InputsRecalculated`). It refuses with the same message only when Excel never reports the recalculation done.
- A test seam (`gTestFault = "evidence-recalc"`) takes the refusal path, and `TEST_Report` checks that path.

### 🏁 Acceptance criteria

- [ ] `TEST_Report` checks the refusal through the seam.
- [ ] `python tools/check.py` passes.
- [ ] The full Excel quick check passes.

### 📐 Scope and non-goals

The `EvidenceProblem` recalculation check, its test, and the suite counts. No change to what the evidence report or the report contains.

### 🔗 Dependencies and blocking status

None. It blocks a valid certification of v1.3.5.

### 💥 Compatibility impact

None. An export that was refused only because the recalculation was reported unfinished now runs. A real pending recalculation is still refused.

## 📅 Planning dates

- **Planned start date:** 2026-12-06
- **Target completion date:** 2026-12-08
- **Milestone deadline:** 2026-12-13

Added on 2026-12-06. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.