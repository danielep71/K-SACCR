### 🎯 Problem and user

The C 34 mapping of #666 (`docs/corep/C34.md`, `c34-mapping.json`, `tools/corep.py`, parts A and B, merged and integrated by #879) defines how a run fills 212 cells. The VBA writer (part C) follows that specification exactly. An independent methodological review on 2026-12-03 compared it with the EBA instructions for the CCR templates: Annex II, Part II, counterparty credit risk, the EBA's clean text published in 2025-09.

The review found definitions that differ from those instructions. Four of them follow owner decisions of 2026-11-28 (decisions 2, 3, 4 and 6 of `C34.md`). They should be settled before the writer turns them into figures a bank would report.

Conformities confirmed by the review, which stay as they are:
- one transaction per economic trade (C 34.02 column 0020);
- notionals not adjusted by Article 279b (EBA Q&A 2022_6603);
- CMV split by netting set in C 34.02 and C 34.06;
- VM and NICA split into received and posted;
- FX pairs in alphabetical order (#880);
- the commodity hedging sets and the multi-category and exclusive rows of C 34.03;
- the C 34.06 ranking by exposure value, intragroup counterparties included;
- the z-axis 0002 excluding the netting sets with role CCP.

### 🧩 Requested behavior

Each point names the EBA rule, the current definition and the change proposed.

1. **C 34.02.a column 0150, exposure value pre-CRM.**
   - **EBA:** computed taking into account netting but disregarding any other CRM such as margin collateral; collateralised business is handled as uncollateralised, with no margining effects.
   - **Now:** equal to the EAD (decision 6).
   - **Proposed:** a measure `ead_pre_crm` per netting set: α × (RC + PFE), with C = 0 (no VM, no NICA), the unmargined maturity factors and the multiplier at C = 0. The engine already computes an unmargined cap basis, with C = NICA. This needs the same calculation at C = 0, added to Results (or to the run's records) and to the reference.

2. **C 34.03 columns 0050 and 0060, CMV.**
   - **EBA:** the sum of the CMV of the hedging sets with positive (negative) CMV in the risk category, netting positive and negative market values within each hedging set, gross of collateral.
   - **Now:** the positive and negative MtM of the legs (decision 3). Since one leg carries the whole MtM of an economic trade, the split is further distorted.
   - **Proposed:** net the legs' MtM per (netting set, hedging set) and sum the positive and the negative hedging sets per row. The total row 0010 is computed the same way over all hedging sets.

3. **C 34.03 rows 0070–0110 and 0140–0180, largest currencies and pairs.**
   - **EBA:** ranked on the CMV of the SA-CCR portfolio, summing the absolute CMV of the positions.
   - **Now:** ranked by add-on, then notional, then code (decision 4).
   - **Proposed:** rank by the sum of |MtM| of the positions in each currency or pair, with ties broken by code.

4. **Notional of multi-leg transactions** (C 34.02 column 0030, C 34.06 column 0080, C 34.03 column 0040).
   - **EBA:** a derivative split into legs for modelling is one transaction, and the notional is that of the derivative, before netting and without Article 279b adjustments.
   - **Now:** the sum of the absolute notionals of all the legs (decision 2). A cross-currency swap modelled as an IR leg in each currency and an FX leg counts its notional about three times.
   - **Proposed:** count each economic trade's notional once. The owner chooses which leg defines it: the MtM leg, or the largest leg in reporting currency. The owner also decides whether an FX swap's two exchanges stay two notionals.
   - **C 34.03:** per risk category, the notional of the trade's legs in that category, counted once per trade.

5. **C 34.02.a column 0170 against 0160, incurred CVA loss.**
   - **EBA:** column 0170 deducts the incurred CVA loss (Article 273(6)), allocated across netting sets in proportion to the exposure value post-CRM.
   - **Now:** 0170 = 0160 = EAD, an implicit assumption of zero loss.
   - **Proposed:** state the assumption in `C34.md` and in the sheets' notes. Whether an optional input per counterparty is added is the owner's decision.

6. **C 34.06 column 0020, code.**
   - **EBA:** the code shall always have a value, and for institutions and insurance undertakings it is the LEI.
   - **Now:** empty when the counterparty has neither an LEI nor a national code; a BANK without an LEI is accepted.
   - **Proposed:** a run finding when a top-20 counterparty has no code, and one for a counterparty of category BANK without an LEI (owner: WARNING or ERROR).

7. **C 34.06 column 0035, national code.**
   - **EBA:** reported additionally when column 0020 holds the LEI.
   - **Now:** repeated when 0020 already holds the national code.
   - **Proposed:** fill 0035 only when 0020 is the LEI.

8. **C 34.06 column 0040, sector.**
   - **EBA:** one sector for every counterparty, among central banks, general governments, credit institutions, investment firms, other financial corporations (excluding investment firms) and non-financial corporations.
   - **Now:** households (HH) map to `eba_qSR:qx2043`, which is not among the six. The cell is empty when the counterparty's netting sets disagree.
   - **Proposed:** check that `qx2043` is a member of `qES:new_ES0` in the DPM 4.2 glossary, and refuse or flag HH otherwise. Flag a top-20 counterparty without a single sector.
   - The investment-firm split is #873 and is not repeated here.

9. **C 34.06 perimeter.**
   - **EBA:** the ranking uses the exposure values of all netting sets with each counterparty.
   - **Now:** netting sets without a Counterparty ID are left out silently (decision 7).
   - **Proposed:** a WARNING naming the exposure value that is not ranked.

10. **z-axis 0002 and C 34.10, clearing role CLIENT (to verify).**
    - **EBA:** z-axis 0002 excludes "exposures to CCPs as defined for C 34.10". C 34.10 covers Section 9 exposures. A client's exposure to its clearing member that meets Article 305(2) is a trade exposure under Article 306, so it is in Section 9.
    - **Now:** only role CCP is excluded.
    - **Proposed:** the owner decides between documenting the assumption and adding an input for the Article 305(2) conditions. This is not #858.

11. **Minor points.**
    - **Residency.** It admits Eurostat pseudo-ISO codes for international organisations, which the country list of #863 refuses: document it, or accept them.
    - **Sign of C 34.03 column 0060.** The layout's DPM constraint is negative, the instruction text says absolute value. Decide on the EBA validation rules 4.2 before the writer.
    - **CDO tranches.** Confirm that they map to multi-name rows 0220 and 0260 whatever their sub-class.
    - **Withheld netting sets.** INCOMPLETE or INVALID netting sets drop out of every template: show a completeness indicator on the sheets.

12. **Documentation of the cap.** With the unmargined cap, RC and PFE are the margined ones while the exposure value is the capped one, so α × (RC + PFE) ≠ EV. This is consistent with Articles 274(2), 275 and 278, but it should be stated in `C34.md`.

13. **Version of the source.** The EBA text used codes the C 34.06 "Name" column 0011, the 4.2 annotated layout of the repository 0010. Confirm the instruction text of framework 4.2 (Implementing Regulation (EU) 2024/3117, Annex II, as amended) for the rules above; the cell codes stay those of the layout.

### 🧪 Independent numerical tests

**Portfolio:**
- **NS-A** (CP1, CRR, VALID, unmargined, NICA received 100, V = 10, aggregate add-on 200):
  - economic trade CCS1: IR EUR leg, notional 100, MtM +30 (the MtM leg); IR USD leg, notional 110, MtM 0; FX EUR/USD leg, notional 100, MtM 0;
  - IR EUR swap S2, notional 200, MtM −20.
- **NS-B** (CP2, national code only): IR USD swap S3, notional 50, MtM −90.

| Test | Expected (EBA) | `tools/corep.py` today |
| --- | --- | --- |
| C 34.02 0020, transactions | 3 | 3 ✓ |
| C 34.02 0030, notional | 350 or 360 (CCS1 once) | 560 |
| C 34.02 0150, pre-CRM of NS-A | 1.4 × (10 + 200) = 294.00 | 223.90 (the EAD, multiplier 0.79966) |
| C 34.03 0050 columns 0050/0060, IR CMV | 10 / 90 (hedging sets EUR +10, USD NS-B −90) | 30 / −110 |
| C 34.03 rows 0070/0080, ranking | USD (Σ\|CMV\| 90), EUR (50) | EUR, USD |
| C 34.06, CP1 without a code | a finding | code empty |
| C 34.06 0035, CP2 | empty | `IT-123` |

**Cross-template identities to add:**
- The sum of the transactions of the class rows = total + n₂ + 2·n₃ + Σ(k − 1)·nₖ. In the example: 3 + 1 = 4 = IR 3 + FX 1.
- C 34.03 row 0010, column 0070 = the sum of column 0070 over the class rows.
- C 34.02.a(0001) − C 34.02.a(0002), column 0170 = the exposure value of the netting sets with role CCP.
- The sum of C 34.06 column 0120 ≤ C 34.02.a(0001) column 0170, with equality when every netting set is linked and there are no more than 20 counterparties.
- For a netting set without the cap, exposure value = α × (RC + PFE).

### 🏁 Acceptance criteria

- [ ] **Owner decisions.** Each point 1–13 has the owner's decision, recorded in `C34.md` under Decisions; decisions 2, 3, 4 and 6 are revised or confirmed with their reason.
- [ ] **Specification.** `C34.md`, `c34-mapping.json` and `tools/corep.py` implement the decisions.
- [ ] **Tests.** The tests above are in `tools/test_corep.py` with these expected values.
- [ ] **Engine.** Where point 1 is adopted, the pre-CRM exposure value is computed by the engine, recorded per netting set, and checked by a VBA test against hand-computed figures.
- [ ] **New checks.** The run checks of points 6, 8 and 9 are in `docs/diagnostics.json` and `DIAGNOSTICS.md`, with VBA tests.
- [ ] **Sequencing.** The VBA writer of #666 part C is written after this issue.
- [ ] **Validation.** `python tools/check.py` passes; owner Excel run on Windows 64-bit: compile and `Test_RunAll` PASS; CHANGELOG entry.

### 📐 Scope and non-goals

- **In scope.** The definitions of the cells #666 fills, their reference and tests, and the inputs or checks the decisions require.
- **Not in scope:**
  - the simplified SA-CCR and original-exposure-method cells (#850, #851);
  - the exchange-traded flag and the CCR-scope declaration (#858);
  - the investment-firm sector (#873);
  - risk-weighted amounts.
- **Not a regulatory submission.** There is no XBRL.

## 🔗 Dependencies and blocking status

Follows #666 parts A and B (merged). Blocks #666 part C, the VBA writer, which should implement the corrected definitions. Related, without overlap: #850, #851, #858, #873.

## 📅 Planning dates

- **Planned start date:** 2026-12-04
- **Target completion date:** 2026-12-09
- **Milestone deadline:** 2026-12-13

Added on 2026-12-03. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.