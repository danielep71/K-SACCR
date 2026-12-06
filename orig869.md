### 🎯 Problem and user

Protection check 13 of `tools/Check-SACCR-Protection.ps1` fails every time the owner runs the quick check by hand on his own Windows desktop, and passes every time on the self-hosted runner, for the same commits:

| Commit | Owner's desktop | Runner |
| --- | --- | --- |
| f3de3c8 (#847) | 13 FAIL | PASS |
| 38a3cc4 (#861) | 13 FAIL | PASS |
| 0f008d3 (#861) | 13 FAIL; sheet review 41 of 44 pictures | PASS |

Each time the result is the same: `after an edit, save and reopen: VALID, commit: RESULT=COMMITTED` where `EDITED` and `RESULT=REFUSED` are expected, so the edit made before the save is not in the reopened workbook. During the run the owner saw two macro prompts and a prompt to overwrite a file, and four Excel windows stayed open afterwards (two empty, two `K-SACCR_Production.xlsm`), shown as not responding. The last run took 43 minutes instead of about 15.

The likely cause: an Excel instance closed by `Close-Workbook` has not exited when `Open-WithMacros` starts the next one, so the workbook reopens read-only (or a dialog blocks the save), the save does not reach the file, and the instances held by a dialog are left behind. The runner has no Office add-ins or interactive session; the owner's desktop does.

### 🧩 Requested behavior

- `Close-Workbook` waits until the Excel process it closed has exited (its process ID, with a time limit), releasing every COM reference, before the next `Open-WithMacros`.
- `Open-WithMacros` refuses a workbook that opens read-only, and every save is checked (`Saved`, the file's time stamp), so a check stops with a clear message instead of passing a stale file on.
- Every Excel instance the script starts is quit, or ended by its process ID, when the script ends, on success and on failure; none is left behind.
- The sheet review notes when a picture fails because the screen is in use, and the quick check's documentation says that a run on a desktop in use is not reliable and the runner is the reference.

### 🏁 Acceptance criteria

- [ ] Check 13 passes on the owner's desktop, three runs in a row, and still on the runner.
- [ ] No Excel instance is left after a run, successful or not.
- [ ] A read-only reopen or a save that did not reach the file stops the check with a message naming it.
- [ ] `test_quick_check_script.py` / `test_excel_busy_retry.py` cover what can be tested without Excel; `python tools/check.py` passes.

### 📐 Scope and non-goals

The PowerShell check scripts only. No workbook, VBA or calculation change.

### 🔗 Dependencies and blocking status

None.

### 💥 Compatibility impact

None.

## 📅 Planning dates

- **Planned start date:** 2026-12-07
- **Target completion date:** 2026-12-09
- **Milestone deadline:** 2026-12-13

Replanned by the owner on 2026-12-05: 2026-12-07 to 2026-12-09, before the v1.3.5 deadline of 13 December 2026. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.

Added on 2026-11-30. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.