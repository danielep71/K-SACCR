### 🎯 Problem and user

The owner reviewed the template after #902 on 2026-12-03 and asked for three changes.

1. **Buttons in the frozen rows.** The button group of the title row (row 2 of every sheet) sits a few pixels low. Raise it.
2. **Section name.** The section of the eight C 34 sheets is called **Reporting** in the navigation bar and in **Go to**. It should be called **COREP**.
3. **A COREP menu on the Ribbon.** A menu that opens the eight COREP sheets, without going through Go to.
4. **Navigation bar on sheets with more frozen rows** (owner, 2026-12-03, screenshot of Import_NettingSets).
   - **What happens.** The bar's frozen block holds only Start and Inputs. On a sheet that freezes more rows (the staging sheets freeze nine), the rest of the frozen area is empty black, and every other section starts below the freeze line. When the rows scroll, Staging and Outputs leave the view, so the bar looks cut.
5. **Rows of unequal height after Commit import** (owner, 2026-12-03, screenshot of NettingSets).
   - **What happens.** After a CSV import, NS-00005, NS-00008, NS-00014 and NS-00017 are taller than the other rows.
   - **Cause.** In the template, rows 9, 12, 18 and 21 of NettingSets have a custom height of 28.5 pt, against 20.1 pt for the other data rows. The height let the long descriptions of the sample netting sets wrap onto two lines, for example "CRE99 / BCBS 279 Annex 4 - example 5 (IR + commodity, weekly margin)". Commit import replaces the values but keeps the heights, so whatever lands on those rows is taller.

6. **The Ribbon** (owner, 2026-12-03, screenshot of the K-SACCR tab).
   - There is no button for the Dashboard.
   - The reconciliation with the bank's figures (BankNettingSets, BankTrades) has no place of its own: its imports and clears sit at the bottom of the Import CSV menu, and its sheets open only from Go to.
   - The first button is called "Run" and should read "Run SA-CCR".
   - The Desktop group and its button get clearer names: the owner chose "Python app" and "K-SACCR Desktop" on 2026-12-03.

### 🧩 Requested behavior

1. **Raise the title-row buttons by 3 px.**
   - **Which shapes.** Every button group anchored in row 2: `btn_Group`, and on Params the standalone `btn_Help`.
   - **How.** The `rowOff` of each anchor goes from 38100 EMU (4 px) to 9525 EMU (1 px), and the group's recorded position moves with it.
   - **Unchanged.** Download prices, beside the FX table of Params, is not in the frozen rows and does not move. The navigation bar does not move either.
2. **Rename the section.**
   - The Go to separator `ksGoSepReporting` takes the title **COREP**. Its id may stay, since only the title is shown.
   - The navigation bar is regenerated from `customUI14.xml` (`tools/navigation_bar.py --write`), so its section label reads **COREP** on every sheet.
   - The README and Home texts that name the Reporting section follow.
3. **A COREP menu on the K-SACCR tab.**
   - **Where.** A new group **COREP**, after Navigate.
   - **What.** One large menu button, **COREP**, with a report icon and its own keytip. It lists the eight sheets in the order of Go to: `C_34.02.a(0001)`, `C_34.02.a(0002)`, `C_34.02.b(0001)`, `C_34.02.b(0002)`, `C_34.03(0001)`, `C_34.03(0002)`, `C_34.06`, `C_34.10`.
   - **Buttons.** They have the same labels and supertips as in Go to, and new ids (`ksCorep…`), since a Ribbon id must be unique. Each runs `RibbonGoTo`.
   - **Code.** `M_Ribbon` maps each new id to its sheet, as it maps the Go to buttons.
4. **Fill the frozen rows with the bar.**
   - **Frozen block.** `tools/navigation_bar.py` puts in the frozen block as many whole sections as fit in the frozen height of each sheet, in the order of Go to. Start and Inputs are always first, and a section is never split across the freeze line, where Excel would cut it.
   - **Scrolling block.** The remaining sections form the second block, which scrolls, from the first row below the frozen rows as today.
   - **Effect.** On a sheet that freezes four rows nothing changes. On the staging sheets, and on any sheet with taller frozen rows, more sections stay in view.
   - **Unchanged.** The group names the VBA uses (`ToggleNavigationBar`) stay as they are.
5. **One height for every data row.**
   - **Commit import.** It sets every row it writes, on every input sheet it replaces, to the standard height of the sheet's data rows (20.1 pt). It does so in the formatting step that already copies the first row's format down (`FormatInputRows` in `M_Main`).
   - **Clear.** The Clear commands of the input sheets do the same, so an emptied table has no leftover heights.
   - **Template.** The sample rows keep their heights, so their long descriptions stay readable. Every imported or cleared table then has rows of one height.

6. **The K-SACCR tab, reorganised.** From left to right:

   | Group | Controls |
   | --- | --- |
   | Calculation | **Run SA-CCR** (the large split button; its menu keeps Run SA-CCR and Validate inputs), Clear outputs |
   | CSV import | Import CSV with NettingSets, Trades and Counterparties (and Clear Counterparties); Validate staging, Commit import, Templates. The bank items leave this menu. |
   | **Reconciliation** (new) | **Import bank figures**: a menu with BankNettingSets file... and BankTrades file... **Clear bank figures**: a menu with Clear BankNettingSets... and Clear BankTrades... **Open**: a menu with BankNettingSets, Reconciliation, BankTrades, TradeReconciliation and ReconSummary. |
   | Evidence | Export evidence, Export report |
   | Parameters | Restore parameters |
   | Status | unchanged |
   | Navigate | **Dashboard** (new large button, opens the Dashboard), Go to, Navigation bar |
   | **COREP** (point 3) | the COREP menu of the eight C 34 sheets |
   | **Python app** (renamed from Desktop) | **K-SACCR Desktop** (renamed from Desktop preview, the title of the preview's window); its supertip says that it copies the command that starts the app, for a terminal or the Run box |

   - **Same macros.** The bank imports and clears run the same macros as today. Only their place on the Ribbon changes, and the bank templates stay in Templates.
   - **New ids.** The new buttons that open a sheet run `RibbonGoTo`, with new ids (`ksRecon…`, `ksDashboard`). `M_Ribbon` maps them, and every keytip stays unique within its menu.
   - **Docs.** The README sheet, the Help text of Home (#863) and `docs/workbook/RIBBON.md` describe the new groups.

7. **A tab color for the COREP sheets** (owner, 2026-12-03). The eight C 34 sheets get a tab color of their own, different from the output sheets: teal `008080`, through a new role **Regulatory report** in `docs/workbook/protection.json` and `sheet-style.json`, protected as an output sheet.

### 🏁 Acceptance criteria

- [ ] Every title-row group starts 1 px below the top of row 2. `test_template_buttons` checks the offset, and `check_template_types` passes.
- [ ] The section reads COREP in Go to and in the navigation bar of every sheet. The `navigation-bar` and `ribbon-template` gates pass.
- [ ] On every sheet the frozen block holds the sections that fit, none crossing the freeze line, and the scrolling block holds the rest. `navigation_bar.py` reports the split per sheet, and its tests check it on a sheet with four frozen rows and on a staging sheet with nine.
- [ ] After Commit import of a NettingSets file of 30 netting sets, every data row of NettingSets is 20.1 pt high. A VBA test checks rows 9, 12, 18 and 21, and the same holds for Trades and Counterparties.
- [ ] The tab has the groups and controls of point 6. Run SA-CCR is the label of the first button, Dashboard opens the Dashboard, and the Reconciliation group imports, clears and opens the bank sheets. `test_ribbon_contract` and `test_ribbon_template` cover every new id and its macro or target.
- [ ] The COREP group and menu are in `customUI14.xml` and embedded in the template. Each button opens its sheet. The Ribbon contract and `M_Ribbon` map tests cover the new ids.
- [ ] The eight C 34 sheets have the teal tab; `check_sheet_style` and `test_corep_sheets` check it.
- [ ] Full Excel quick check PASS. The owner checks the Ribbon and the pictures of the sheet review.
- [ ] `python tools/check.py` passes. A CHANGELOG entry is added.

### 📐 Scope and non-goals

Layout and navigation only: no calculation, no new sheet, no change to the COREP mapping (#666, #903).

## 🔗 Dependencies and blocking status

Follows #902 (Help buttons) and #666 part B (the COREP sheets). Not blocked.

## 📅 Planning dates

- **Planned start date:** 2026-12-04
- **Target completion date:** 2026-12-05
- **Milestone deadline:** 2026-12-13

Added on 2026-12-03. Dates use Europe/Rome and are planning targets, not actual execution dates or completion evidence. Replan explicitly if verification slips.