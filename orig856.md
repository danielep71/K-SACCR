### 🎯 Problem and user

On #855, a template edit wrote README row 8's height, 76.5, into its `customHeight` attribute, which the OOXML schema defines as a boolean. Excel opened the workbook without a repair prompt. Every static check passed, and so did the smoke check. Only the full Excel quick check failed, with a misleading error: TEST_Report's PDF case stopped with error 1004 "Cannot run Visual Basic macro because of a syntax error". Finding the cause took several runner runs and a bisect (fixed in f8e14b1). The template is edited by rewriting its XML, so a value of the wrong type can slip in again unseen.

### 🧩 Requested behavior

- A static check in `python tools/check.py` that reads `src/workbook/SACCR_Template.xlsx` and refuses any attribute the schema types as a boolean whose value is not `0`, `1`, `true` or `false`. The attributes to cover:
  - on rows: `customHeight`, `hidden`, `customFormat`;
  - on columns: `customWidth`, `hidden`, `bestFit`;
  - on sheet views and protection: their boolean flags;
  - on cells: the attributes typed as booleans.
- The same check for other attributes with a narrow type that hand edits are likely to touch: a numeric attribute such as `ht`, `width` or `s` that is not a number, and a `ref` that is not a valid range.
- A clear finding names the sheet, the element, the attribute and the value.
- **Duplicate procedure names** (added by the owner on 2026-11-28, after #855): the check refuses two VBA procedures with the same name in different modules of `src/` and `tests/modules/`, and above all a test procedure that reuses the name of a macro run by a sheet button (`OnAction`) or the Ribbon (`customUI14.xml`). On #855 a private test helper named `ClearCounterparties`, like the macro of the Counterparties button, made Excel fail the next recalculation with error 1004 "Cannot run Visual Basic macro because of a syntax error"; it took ten runner runs to find.

### 🏁 Acceptance criteria

- [ ] The check runs in `python tools/check.py` and passes on the current template.
- [ ] An offline test feeds it a copy of the template with `customHeight="76.5"` on a row, and the check refuses it, naming the sheet, row and attribute. Another wrong-typed attribute is tested the same way.
- [ ] The duplicate-name check passes on the current source and refuses a test module with a procedure named like a button or Ribbon macro (offline test).
- [ ] `tools/README.md` describes the check; CHANGELOG entry.

### 📐 Scope and non-goals

A static check of the template's XML attribute types. No full schema validation of the workbook, and no change to the template.

### 🔗 Dependencies and blocking status

None blocking. Found on #855 (#831 part B).

### 💥 Compatibility impact

None: a new gate.

## 📅 Planning dates

- **Planned start date:** 2026-12-09
- **Target completion date:** 2026-12-11
- **Milestone deadline:** 2026-12-13

Added on 2026-11-28. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.