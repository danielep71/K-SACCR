### 🎯 Problem and user

COREP C 34.06 column 0040 reports the sector of each top-20 counterparty as a member of the DPM hierarchy `qES:new_ES0`. For financial corporations other than credit institutions the hierarchy has the aggregate `eba_qSR:qx2042` and two detailed members: `eba_qTE:qx2024` Investment firms and `eba_qES:qx2009` Financial corporations other than credit institutions and investment firms. K-SACCR knows only the FINREP sector OFC, so #666 writes the aggregate `qx2042`. The owner decided (2026-11-30) to report the detailed member, which needs to know whether a counterparty is an investment firm. The source of the codes, the EBA DPM 4.2 glossary, is confirmed.

### 🧩 Requested behavior

- **Counterparties input.** A new optional column `investment_firm` (flag `Y`/`N`, blank = not provided) on the Counterparties sheet and in its CSV file, Counterparties version 2 of the CSV contract (version 1 files still read); a run checks it like `intragroup` (`CP-INVESTMENT-FIRM`, ERROR for a value other than Y, N or blank).
- **C 34.06 sector.** For a counterparty whose netting sets give the sector OFC: `eba_qTE:qx2024` with `investment_firm` = Y, `eba_qES:qx2009` with N; with a blank flag the sector cell stays empty and a WARNING on Checks names the counterparty, since the detailed member cannot be chosen. The other sectors are unchanged. `docs/corep/c34-mapping.json` (enumerations of `C_34.06/0040`), `docs/corep/C34.md` and `tools/corep.py` follow.
- **Examples.** The example Counterparties files (import specification, `examples/pseudo-real`) give the flag for their NBFI counterparties.

### 🏁 Acceptance criteria

- [ ] Contract, Python reference, generated VBA, templates and fixtures with the new column; version 1 files still read.
- [ ] Run checks and VBA tests for the flag; the C 34.06 reference and its tests for Y, N and blank.
- [ ] `python tools/check.py` passes; full quick check; CHANGELOG entry.

### 📐 Scope and non-goals

The flag and its use in C 34.06 only. No SA-CCR rule reads it.

### 🔗 Dependencies and blocking status

Builds on #831 (counterparty input) and #666 (C 34 sheets, PR #870). The writer of #666 part C uses this rule.

### 💥 Compatibility impact

Counterparties CSV version 2 with one new column; version 1 files are still read, with the flag blank.

## 📅 Planning dates

- **Planned start date:** 2026-12-01
- **Target completion date:** 2026-12-05
- **Milestone deadline:** 2026-12-13

Added on 2026-11-30. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.