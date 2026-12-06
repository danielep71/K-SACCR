### 🎯 Problem and user

The owner reviewed the Counterparties sheet of #831 (2026-11-30). It sits after NettingSets, its frozen rows are taller than those of Params, NettingSets and Trades because of three lines of explanation, and its LEI and Country columns accept any text until a run checks them. Every sheet carries its explanations as text above its table, which takes room on the screen.

### 🧩 Requested behavior

1. **Order.** Counterparties comes right after Params: in the vertical navigation bar, in the sheet tabs (Params, Counterparties, NettingSets, Trades), on Home and in **Go to**.
2. **Frozen rows of Counterparties.** The same height as Params, NettingSets and Trades: row 3 keeps its one-line description, and the explanations of rows 4 to 6 move to the Help message.
3. **A Help button on every sheet**, a rounded shape next to the other buttons of the sheet, that opens a message box with what the sheet is for, how to fill or read it and its rules (the text of the explanation rows and of the README sheet's description of the sheet). A message box holds about 1,000 characters: each text fits in one.
4. **LEI column.** A data validation that accepts a blank cell or 20 upper-case letters and digits; the check digits (MOD 97-10) stay with the run's `CP-LEI` check, which a validation formula cannot do.
5. **Country column.** A drop-down of the ISO 3166-1 alpha-2 codes, read from a hidden sheet `Lists` that holds, for every officially assigned code, the alpha-2 code, the alpha-3 code and the English short name; a workbook name over the alpha-2 column feeds the validation. `CP-COUNTRY` in a run, and the CSV contract's `country` type, accept only a code of that list (owner, 2026-11-30); the list is one file in `docs/csv`, which the gate keeps equal to the sheet and to the generated VBA.

### 🏁 Acceptance criteria

- [ ] The order of the bar, the tabs, Home and Go to puts Counterparties after Params; the navigation-bar and sheet-style gates follow.
- [ ] Counterparties' frozen rows have the height of Params, NettingSets and Trades (`test_frozen_rows.py`).
- [ ] Every sheet has a Help button whose message is the sheet's text, under the message box's length limit; a test checks the shape, its macro and the length.
- [ ] The LEI validation accepts a valid LEI and a blank cell and refuses 19 or 21 characters and lower case; the Country drop-down offers the alpha-2 codes of `Lists`.
- [ ] A code outside the list is a `CP-COUNTRY` ERROR in a run and a finding of the CSV reader and of the Python reference; fixtures and VBA tests cover it.
- [ ] `Lists` is hidden and protected in the protection matrix; a quick check passes; the owner checks the pictures and the Help messages.
- [ ] `python tools/check.py` passes; CHANGELOG entry; the user manual of the release describes Help and the lists.

### 📐 Scope and non-goals

Template layout, validations, Help messages and the country check. No calculation change. Two pull requests: (A) Counterparties (order, frozen rows, Help, LEI, country list and check); (B) Help on every other sheet.

### 🔗 Dependencies and blocking status

Builds on #831 (done). None blocking.

### 💥 Compatibility impact

A Counterparties file or sheet with a well-formed country code that ISO 3166-1 does not assign (for example `XX`) is rejected after this change. The input fingerprint does not change, since the sheet contents do not.

## 📅 Planning dates

- **Planned start date:** 2026-11-30
- **Target completion date:** 2026-12-09
- **Milestone deadline:** 2026-12-13

Added on 2026-11-30. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.