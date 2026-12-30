Attribute VB_Name = "TEST_Reconcile"
'==============================================================================
' MODULE: TEST_Reconcile
'------------------------------------------------------------------------------
' PURPOSE
'   Check the reconciliation of a bank's figures with the calculator's
'   (#45), per netting set against Results and per trade leg against
'   TradeCalc: figures within either tolerance MATCH and others are a
'   DIFFERENCE; bank amounts are scaled and the multiplier is not; IDs
'   missing on either side, listed twice, of another regime, withheld on
'   Results or unusable are each reported and never compared; TOTAL rows
'   are not netting sets; trade-leg ratios are not scaled, a figure the
'   calculator does not have is NOT APPLICABLE and an excluded leg is
'   EXCLUDED; and, in the workbook, a run writes the Reconciliation and
'   TradeReconciliation sheets, an edited bank figure makes them OUT OF
'   DATE, and validation withdraws them. The evidence report (CORE_Export,
'   M_Main.ExportEvidence_Silent) writes invariant CSV fields and UTF-8,
'   is the same for two exports of one run, is refused when the inputs,
'   the bank figures or an output cell changed after the run or a
'   recalculation is pending, and leaves an older report as it was when
'   writing or replacing it fails (#312). A failed reconciliation keeps
'   its cause in the run message and the summary (#318). The blank CSV
'   templates (M_Main.ExportCsvTemplate_Silent) are the header line and a
'   line feed, byte for byte, and are written through the same
'   replacement (#206). Record run (#832) writes one RunHistory row per
'   TOTAL row of current results, with its totals and the run's input
'   fingerprint, refuses results that are not current and replaces a row
'   of the same reference date and regime only on request; the RunHistory
'   file is exported under the CSV contract and imported back unchanged.
'   Record run also writes the netting sets of the run on ResultsHistory
'   (#1011), which add up to the RunHistory totals; both sheets change
'   together or not at all; the ResultsHistory file is exported and
'   imported back, and an import without its RunHistory rows, or that does
'   not add up to them, is refused. In manual calculation, the summary
'   tiles of both reconciliation sheets and ReconSummary follow a run and
'   Clear outputs without F9 (#1096).
'
' PUBLIC SURFACE
'   RunReconcileTests is the entry point. Option Private Module keeps it out
'   of the external workbook automation API.
'
' DEPENDENCIES
'   CORE_Reconcile for the comparison cases and CORE_Export for
'   export.fields, which use synthetic arrays and values and no sheet;
'   M_Main, with its test seams gTestFault and gLastMessage, for the
'   workbook and export cases, which need a workbook built from the
'   template with the full source and its demonstration inputs; CORE_Util
'   and CORE_Config for sheet access, the column layout and the CSV
'   template header lines; TEST_Kit for the suite lifecycle and the log
'   lines (#536). Every figure
'   is synthetic.
'
' WORKSHEET SAFETY
'   The workbook cases write bank figures on BankNettingSets and
'   BankTrades, run the macros, which rewrite every output sheet, and put
'   the bank tables and settings back, also after an unexpected error. The
'   export cases write files to the TEMP folder
'   (K-SACCR_evidence_test_a.csv, _b.csv and _c.csv, and
'   K-SACCR_template_test_NettingSets.csv and _Trades.csv, and
'   K-SACCR_bank_import_test_RunHistory.csv and _ResultsHistory.csv) and
'   delete them;
'   export.workbook also edits an input, a bank cell and an output cell and
'   adds a currency below the FX table, and puts them back. The history
'   cases empty RunHistory and ResultsHistory before and after. They leave the outputs of a
'   normal run. Use a development workbook.
'
' STATE OWNERSHIP
'   Restores the caller's calculation mode, M_Main.gSilent and
'   M_Main.gQuietLog. gQuietLog is set for the run: the macros' run messages
'   would push the report out of the Immediate window, which keeps about
'   200 lines. The cases that set M_Main.gTestFault set it back to "",
'   also after an unexpected error.
'
' ERROR POLICY
'   An unexpected error is recorded against its case and the remaining
'   cases still run.
'
' USAGE
'   Import with the production modules, compile, then run
'   TEST_Reconcile.RunReconcileTests from the Immediate window. It ends
'   with RESULT=PASS; cases=...; checks=...; failures=0; restore=PASS.
'
' UPDATED
'   2026-12-30
'
' AUTHOR
'   Daniele Penza
'==============================================================================

'------------------------------------------------------------------------------
' MODULE SETTINGS
'------------------------------------------------------------------------------
    'Require explicit declarations; keep the tests out of the external API.
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' MODULE CONSTANTS
'------------------------------------------------------------------------------
        Private Const EXPECTED_CASES    As Long = 30              'Cases in a complete run
        Private Const EXPECTED_CHECKS   As Long = 390              'Checks in a complete run
        Private Const TOL               As Double = 0.000001      'Tolerance of numeric checks

'------------------------------------------------------------------------------
' MODULE STATE
'------------------------------------------------------------------------------
        Private mCounts()       As Long      'Counts of the last comparison


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub RunReconcileTests()
'
'==============================================================================
'                              RunReconcileTests
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case and print one CASE line per case, each failed check,
'   and a final RESULT line.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CallerCalculation   As XlCalculation    'Caller's calculation mode
    Dim CallerSilent        As Boolean          'Caller's M_Main.gSilent
    Dim CallerQuiet         As Boolean          'Caller's M_Main.gQuietLog

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
        If Not TEST_Kit.BeginSuite("TEST_Reconcile", EXPECTED_CASES, EXPECTED_CHECKS) Then Exit Sub
        CallerCalculation = Application.Calculation
        CallerSilent = M_Main.gSilent
        CallerQuiet = M_Main.gQuietLog
        M_Main.gQuietLog = True

        CaseTolerances
        CaseScale
        CaseMultiplier
        CaseZeroBankFigure
        CaseMissingAndNotInBank
        CaseDuplicate
        CaseRegimeAndWithheld
        CaseInvalidInput
        CaseIdsAndTotals
        CaseSettingsAndHeaders
        CaseSummary
        CaseWorkbook
        CaseTilesManualCalculation
        CaseTradeFigures
        CaseTradePopulations
        CaseTradeCalcDuplicates
        CaseTradeSummary
        CaseTradeWorkbook
        CaseExportFields
        CaseExportWorkbook
        CaseExportReplaceFailure
        CaseExportCsvTemplates
        CaseBankImport
        CaseBankTradesImport
        CaseBankClear
        CaseRunHistoryRecord
        CaseRunHistoryFile
        CaseResultsHistoryRecord
        CaseResultsHistoryCheck
        CaseResultsHistoryFile

        Application.Calculation = CallerCalculation
        M_Main.gSilent = CallerSilent
        M_Main.gQuietLog = CallerQuiet
        TEST_Kit.EndSuite

End Sub


'
'------------------------------------------------------------------------------
'
'                              COMPARISON CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseTolerances()
'
'==============================================================================
' PURPOSE
'   A figure matches within the absolute or within the relative tolerance,
'   and is a DIFFERENCE outside both; the difference is the absolute value of
'   calculator - bank and the relative difference, which keeps the sign, is
'   taken on the bank figure.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'Results rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "compare.tolerances"
        BankRows = NewBlock(1, BN_NCOLS)
        SetBankRow BankRows, 1, "NS1", "CRR", 1000, 1000000, 500
        CalcRows = NewBlock(1, RS_NCOLS)
        SetCalcRow CalcRows, 1, "NS1", "CRR", "VALID", 1000.5, 1000050, 600, 0.5
        ComparedRows = Compare(BankRows, CalcRows, 1#, 1#, 0.0001)
        CheckText "EAD within the absolute tolerance", ResultOf(ComparedRows, "NS1", "EAD"), RES_MATCH
        CheckText "RC within the relative tolerance", ResultOf(ComparedRows, "NS1", "RC"), RES_MATCH
        CheckText "PFE outside both", ResultOf(ComparedRows, "NS1", "PFE"), RES_DIFF
        CheckNear "PFE difference", CellOf(ComparedRows, "NS1", "PFE", RC_DIFF), 100#
        CheckNear "PFE relative difference", CellOf(ComparedRows, "NS1", "PFE", RC_REL), 0.2
        TEST_Kit.Check mCounts(RCN_COMPARED) = 3 And mCounts(RCN_MATCH) = 2 And mCounts(RCN_DIFF) = 1, _
                       "counts compared/match/difference: " & mCounts(RCN_COMPARED) & "/" & mCounts(RCN_MATCH) & "/" & _
                       mCounts(RCN_DIFF)
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseScale()
'
'==============================================================================
' PURPOSE
'   Bank amounts in thousands are compared in units, and the absolute
'   tolerance is in units too.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'Results rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "compare.scale"
        BankRows = NewBlock(1, BN_NCOLS)
        SetBankRow BankRows, 1, "NS1", "BCBS", 48.6, 12.002
        CalcRows = NewBlock(1, RS_NCOLS)
        SetCalcRow CalcRows, 1, "NS1", "BCBS", "VALID", 48600, 12000, 0, 0
        ComparedRows = Compare(BankRows, CalcRows, 1000#, 1#, 0#)
        CheckNear "EAD bank figure in units", CellOf(ComparedRows, "NS1", "EAD", RC_BANK), 48600#
        CheckText "EAD in thousands", ResultOf(ComparedRows, "NS1", "EAD"), RES_MATCH
        CheckNear "RC difference in units", CellOf(ComparedRows, "NS1", "RC", RC_DIFF), 2#
        CheckText "RC two units apart", ResultOf(ComparedRows, "NS1", "RC"), RES_DIFF
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseMultiplier()
'
'==============================================================================
' PURPOSE
'   The multiplier is not scaled and the absolute tolerance does not apply
'   to it: only an equal value or the relative tolerance matches.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'Results rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "compare.multiplier"
        BankRows = NewBlock(2, BN_NCOLS)
        SetBankRow BankRows, 1, "NS1", "CRR"
        BankRows(1, BN_MULT) = 0.5
        SetBankRow BankRows, 2, "NS2", "CRR"
        BankRows(2, BN_MULT) = 0.9
        CalcRows = NewBlock(2, RS_NCOLS)
        SetCalcRow CalcRows, 1, "NS1", "CRR", "VALID", 1, 1, 1, 0.5
        SetCalcRow CalcRows, 2, "NS2", "CRR", "VALID", 1, 1, 1, 0.8
        ComparedRows = Compare(BankRows, CalcRows, 1000#, 1#, 0.0001)
        CheckNear "multiplier not scaled", CellOf(ComparedRows, "NS1", "Multiplier", RC_BANK), 0.5
        CheckText "equal multiplier", ResultOf(ComparedRows, "NS1", "Multiplier"), RES_MATCH
        CheckText "absolute tolerance not applied", ResultOf(ComparedRows, "NS2", "Multiplier"), RES_DIFF
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseZeroBankFigure()
'
'==============================================================================
' PURPOSE
'   A bank figure of zero has no relative difference: only the absolute
'   tolerance decides.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'Results rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "compare.zero-bank-figure"
        BankRows = NewBlock(1, BN_NCOLS)
        SetBankRow BankRows, 1, "NS1", "CRR", Empty, 0, 0
        CalcRows = NewBlock(1, RS_NCOLS)
        SetCalcRow CalcRows, 1, "NS1", "CRR", "VALID", 10, 0.5, 5, 0.5
        ComparedRows = Compare(BankRows, CalcRows, 1#, 1#, 0.5)
        CheckText "zero within the absolute tolerance", ResultOf(ComparedRows, "NS1", "RC"), RES_MATCH
        CheckText "zero outside it", ResultOf(ComparedRows, "NS1", "PFE"), RES_DIFF
        TEST_Kit.Check IsEmpty(CellOf(ComparedRows, "NS1", "PFE", RC_REL)), "relative difference of a zero bank figure is not empty"
        TEST_Kit.Check RowOf(ComparedRows, "NS1", "EAD") = 0, "a blank bank figure is compared"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseMissingAndNotInBank()
'
'==============================================================================
' PURPOSE
'   A bank ID absent from Results is MISSING IN CALCULATOR, with its bank
'   EAD; a Results netting set absent from the bank file is NOT IN BANK
'   FILE, with its EAD and status.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'Results rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "compare.missing-and-not-in-bank"
        BankRows = NewBlock(2, BN_NCOLS)
        SetBankRow BankRows, 1, "NS1", "CRR", 100
        SetBankRow BankRows, 2, "NS9", "CRR", 900
        CalcRows = NewBlock(2, RS_NCOLS)
        SetCalcRow CalcRows, 1, "NS1", "CRR", "VALID", 100, 0, 0, 0
        SetCalcRow CalcRows, 2, "NS2", "BCBS", "VALID", 250, 0, 0, 0
        ComparedRows = Compare(BankRows, CalcRows, 1#, 0#, 0#)
        CheckText "bank ID not on Results", ResultOf(ComparedRows, "NS9", "EAD"), RES_MISSING
        CheckNear "its bank EAD", CellOf(ComparedRows, "NS9", "EAD", RC_BANK), 900#
        CheckText "Results netting set not in the bank file", ResultOf(ComparedRows, "NS2", "EAD"), RES_NOTINBANK
        CheckNear "its Results EAD", CellOf(ComparedRows, "NS2", "EAD", RC_CALC), 250#
        TEST_Kit.Check IsEmpty(CellOf(ComparedRows, "NS2", "EAD", RC_BANKROW)), "a netting set not in the bank file has a bank row"
        TEST_Kit.Check mCounts(RCN_MISSING) = 1 And mCounts(RCN_NOTINBANK) = 1, _
                       "counts missing/not in bank: " & mCounts(RCN_MISSING) & "/" & mCounts(RCN_NOTINBANK)
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseDuplicate()
'
'==============================================================================
' PURPOSE
'   An ID listed twice in the bank file is reported on each of its rows
'   and none of its figures is compared; its Results netting set is not
'   reported as NOT IN BANK FILE.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'Results rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "compare.duplicate"
        BankRows = NewBlock(2, BN_NCOLS)
        SetBankRow BankRows, 1, "NS1", "CRR", 100
        SetBankRow BankRows, 2, "ns1", "CRR", 100
        CalcRows = NewBlock(1, RS_NCOLS)
        SetCalcRow CalcRows, 1, "NS1", "CRR", "VALID", 100, 0, 0, 0
        ComparedRows = Compare(BankRows, CalcRows, 1#, 0#, 0#)
        TEST_Kit.Check RowCount(ComparedRows) = 2, "rows: " & RowCount(ComparedRows)
        CheckText "first row", CStr(ComparedRows(1, RC_RESULT)), RES_DUPLICATE
        CheckText "second row", CStr(ComparedRows(2, RC_RESULT)), RES_DUPLICATE
        TEST_Kit.Check mCounts(RCN_COMPARED) = 0 And mCounts(RCN_NOTINBANK) = 0 And mCounts(RCN_DUPLICATE) = 2, _
                       "counts compared/not in bank/duplicate: " & mCounts(RCN_COMPARED) & "/" & mCounts(RCN_NOTINBANK) & _
                       "/" & mCounts(RCN_DUPLICATE)
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseRegimeAndWithheld()
'
'==============================================================================
' PURPOSE
'   Figures of another regime than Results, or of a netting set that has
'   no EAD on Results, are not compared: one row says why.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'Results rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "compare.regime-and-withheld"
        BankRows = NewBlock(2, BN_NCOLS)
        SetBankRow BankRows, 1, "NS1", "BCBS", 100, 10
        SetBankRow BankRows, 2, "NS2", "CRR", 200, 20
        CalcRows = NewBlock(2, RS_NCOLS)
        SetCalcRow CalcRows, 1, "NS1", "CRR", "VALID", 100, 10, 0, 0
        SetCalcRow CalcRows, 2, "NS2", "CRR", "INCOMPLETE: 1 of 3 trade(s) rejected", Empty, Empty, Empty, Empty
        ComparedRows = Compare(BankRows, CalcRows, 1#, 0#, 0#)
        TEST_Kit.Check RowCount(ComparedRows) = 2, "rows: " & RowCount(ComparedRows)
        CheckText "other regime", ResultOf(ComparedRows, "NS1", ""), RES_REGIME
        CheckText "withheld netting set", ResultOf(ComparedRows, "NS2", ""), RES_WITHHELD
        CheckText "its Results status", CStr(CellOf(ComparedRows, "NS2", "", RC_CALCSTATUS)), _
                  "INCOMPLETE: 1 of 3 trade(s) rejected"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseInvalidInput()
'
'==============================================================================
' PURPOSE
'   An unusable bank row or figure is INVALID INPUT: no ID, no valid
'   regime, no figure, a number entered as text, an error value or a
'   logical value. The usable figures of the same row are still compared.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'Results rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "compare.invalid-input"
        BankRows = NewBlock(5, BN_NCOLS)
        SetBankRow BankRows, 1, "", "CRR", 100
        SetBankRow BankRows, 2, "NS2", "", 100
        SetBankRow BankRows, 3, "NS3", "CRR"
        BankRows(3, BN_COMMENT) = "comment only, no figure"
        SetBankRow BankRows, 4, "NS4", "CRR", "1,000", CVErr(xlErrNA), True, 50
        BankRows(5, BN_COMMENT) = "a comment alone is not a row"
        CalcRows = NewBlock(3, RS_NCOLS)
        SetCalcRow CalcRows, 1, "NS2", "CRR", "VALID", 100, 0, 0, 0
        SetCalcRow CalcRows, 2, "NS3", "CRR", "VALID", 100, 0, 0, 0
        SetCalcRow CalcRows, 3, "NS4", "CRR", "VALID", 1000, 0, 50, 50
        ComparedRows = Compare(BankRows, CalcRows, 1#, 0#, 0#)
        CheckText "row without ID", ResultOf(ComparedRows, "", ""), RES_INVALID
        CheckText "row without regime", ResultOf(ComparedRows, "NS2", ""), RES_INVALID
        CheckText "row without figures", ResultOf(ComparedRows, "NS3", ""), RES_INVALID
        CheckText "number as text", ResultOf(ComparedRows, "NS4", "EAD"), RES_INVALID
        CheckText "error value", ResultOf(ComparedRows, "NS4", "RC"), RES_INVALID
        CheckText "logical value", ResultOf(ComparedRows, "NS4", "PFE"), RES_INVALID
        CheckText "usable figure on the same row", ResultOf(ComparedRows, "NS4", "AddOn aggregate"), RES_MATCH
        TEST_Kit.Check mCounts(RCN_INVALID) = 6 And RowCount(ComparedRows) = 7, _
                       "invalid count " & mCounts(RCN_INVALID) & ", rows " & RowCount(ComparedRows)
        TEST_Kit.Check CLng(CellOf(ComparedRows, "NS4", "EAD", RC_BANKROW)) = 4, "bank row of NS4: " & CellOf(ComparedRows, "NS4", "EAD", RC_BANKROW)
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseIdsAndTotals()
'
'==============================================================================
' PURPOSE
'   IDs match regardless of case and surrounding spaces; the TOTAL rows of
'   Results are not netting sets, but a netting set whose ID only starts
'   with TOTAL is; an empty bank file has no rows.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'Results rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "compare.ids-and-totals"
        BankRows = NewBlock(2, BN_NCOLS)
        SetBankRow BankRows, 1, " ns1 ", "crr", 100
        SetBankRow BankRows, 2, "TOTAL DESK", "CRR", 50
        CalcRows = NewBlock(4, RS_NCOLS)
        SetCalcRow CalcRows, 1, "NS1", "CRR", "VALID", 100, 0, 0, 0
        SetCalcRow CalcRows, 2, "TOTAL DESK", "CRR", "VALID", 50, 0, 0, 0
        SetCalcRow CalcRows, 3, "TOTAL CRR", "CRR", "2 of 2 netting set(s) VALID", 150, 0, 0, Empty
        SetCalcRow CalcRows, 4, "TOTAL BCBS", "BCBS", "0 of 0", 0, 0, 0, Empty
        ComparedRows = Compare(BankRows, CalcRows, 1#, 0#, 0#)
        CheckText "ID and regime in another case", ResultOf(ComparedRows, "NS1", "EAD"), RES_MATCH
        CheckText "netting set named TOTAL DESK", ResultOf(ComparedRows, "TOTAL DESK", "EAD"), RES_MATCH
        TEST_Kit.Check RowCount(ComparedRows) = 2, "TOTAL rows reported: " & RowCount(ComparedRows)
        BankRows = NewBlock(2, BN_NCOLS)
        BankRows(2, BN_COMMENT) = "comment"
        TEST_Kit.Check Not CORE_Reconcile.HasBankRows(BankRows), "a table with a comment only has bank rows"
        TEST_Kit.Check Not CORE_Reconcile.HasBankRows(Empty), "no table has bank rows"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseSettingsAndHeaders()
'
'==============================================================================
' PURPOSE
'   The scale must be a number above zero and the tolerances numbers of
'   zero or more; a moved bank column is found by its header.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Headers           As Variant    'Header row, (1, column)
    Dim ExpectedHeaders   As Variant    'Expected headers
    Dim c                 As Long       'Column

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "settings-and-headers"
        TEST_Kit.Check CORE_Reconcile.SettingsProblem(1000#, 1#, 0.0001) = "", "valid settings rejected"
        TEST_Kit.Check InStr(CORE_Reconcile.SettingsProblem(0#, 1#, 0#), NM_BN_SCALE) > 0, "zero scale accepted"
        TEST_Kit.Check InStr(CORE_Reconcile.SettingsProblem("1000", 1#, 0#), NM_BN_SCALE) > 0, "scale as text accepted"
        TEST_Kit.Check InStr(CORE_Reconcile.SettingsProblem(1#, -1#, 0#), NM_BN_ABSTOL) > 0, "negative tolerance accepted"
        TEST_Kit.Check InStr(CORE_Reconcile.SettingsProblem(1#, 0#, Empty), NM_BN_RELTOL) > 0, "blank tolerance accepted"
        ExpectedHeaders = Split(BN_HEADERS, "|")
        Headers = NewBlock(1, BN_NCOLS)
        For c = 0 To UBound(ExpectedHeaders)
            Headers(1, c + 1) = UCase$(Replace(ExpectedHeaders(c), " ", "  "))
        Next c
        TEST_Kit.Check CORE_Reconcile.HeadersProblem(Headers, BN_HEADERS) = "", "headers in another case rejected"
        Headers(1, 4) = ExpectedHeaders(4)
        Headers(1, 5) = ExpectedHeaders(3)
        TEST_Kit.Check InStr(CORE_Reconcile.HeadersProblem(Headers, BN_HEADERS), "column 4") > 0, "swapped columns accepted"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseSummary()
'
'==============================================================================
' PURPOSE
'   The summary line names every count, the scale and the tolerances.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Counts()   As Long      'Counts
    Dim Summary    As String    'Summary line
    Dim i          As Long      'Count

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "summary"
        ReDim Counts(1 To RCN_COUNT)
        For i = 1 To RCN_COUNT
            Counts(i) = 10 + i
        Next i
        Summary = CORE_Reconcile.SummaryText(Counts, 1000#, 1#, 0.0001)
        TEST_Kit.Check InStr(Summary, "bank netting sets 11") > 0 And InStr(Summary, "figures compared 12") > 0 And _
                       InStr(Summary, "MATCH 13") > 0 And InStr(Summary, "DIFFERENCE 14") > 0, "compared counts: " & Summary
        TEST_Kit.Check InStr(Summary, "missing in calculator 15") > 0 And InStr(Summary, "not in bank file 16") > 0 And _
                       InStr(Summary, "duplicate rows 17") > 0 And InStr(Summary, "regime mismatch 18") > 0 And _
                       InStr(Summary, "withheld 19") > 0 And InStr(Summary, "invalid input 20") > 0, "other counts: " & Summary
        TEST_Kit.Check InStr(Summary, "scale 1000") > 0 And InStr(Summary, "tolerance 1 or ") > 0, "settings: " & Summary
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


'
'------------------------------------------------------------------------------
'
'                                WORKBOOK CASE
'
'------------------------------------------------------------------------------
'

Private Sub CaseWorkbook()
'
'==============================================================================
' PURPOSE
'   In the workbook: a run with no bank figures makes no reconciliation; a
'   run with figures taken from Results writes MATCH, DIFFERENCE, MISSING
'   IN CALCULATOR and NOT IN BANK FILE rows, its summary and a current
'   status; a failed reconciliation keeps its cause in the run message
'   and the summary (#318); an edited bank figure makes the status OUT OF
'   DATE; a run whose recalculation does not finish and validation each
'   withdraw the reconciliation. The bank table and settings are put back.
'
' UPDATED
'   2026-10-21
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankSheet       As Worksheet    'BankNettingSets
    Dim ReconSheet      As Worksheet    'Reconciliation
    Dim ResultsSheet    As Worksheet    'Results
    Dim FirstRow        As Long         'First bank row
    Dim SavedTable      As Variant      'Bank table formulas, first 50 rows
    Dim SavedSettings   As Variant      'Settings formulas, (scale, abs, rel)
    Dim ResultLine      As String       'Result line of a run
    Dim ValidRow        As Long         'Results row of the first VALID netting set
    Dim ValidSetId      As String       'Its ID
    Dim LastRow         As Long         'Last Results row
    Dim ReconRows       As Variant      'Reconciliation rows
    Dim i               As Long         'Row

'------------------------------------------------------------------------------
' SAVE THE BANK TABLE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "workbook.run-edit-validate"
        Application.Calculation = xlCalculationAutomatic
        M_Main.gSilent = True
        Set BankSheet = GetSheet(SH_BANK_NS)
        Set ReconSheet = GetSheet(SH_RECON)
        Set ResultsSheet = GetSheet(SH_RESULTS)
        FirstRow = NamedRow(NM_BN_HEADER) + 1
        SavedTable = TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BN_NCOLS).Formula
        SavedSettings = Array(NamedCell(NM_BN_SCALE).Formula, NamedCell(NM_BN_ABSTOL).Formula, _
                         NamedCell(NM_BN_RELTOL).Formula)

'------------------------------------------------------------------------------
' NO BANK FIGURES
'------------------------------------------------------------------------------
        TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BN_NCOLS).ClearContents
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=NONE;") > 0, "run without bank figures: " & ResultLine
        TEST_Kit.Check InStr(SafeStr(ReconSheet.Range(RECON_INFO_CELL).Value), "No bank figures") = 1, _
                       "summary without bank figures: " & SafeStr(ReconSheet.Range(RECON_INFO_CELL).Value)

'------------------------------------------------------------------------------
' FIGURES TAKEN FROM RESULTS
'------------------------------------------------------------------------------
    'The first VALID netting set: its EAD as on Results (MATCH) and its RC
    'ten percent higher plus 100, so that it differs even when RC is 0
    '(DIFFERENCE); and an ID that Results does not have.
        LastRow = LastDataRow(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_ID)
        For i = LastRow To OutputFirstRow(SH_RESULTS) Step -1
            If SafeStr(TableCell(ResultsSheet, i, RS_STATUS_COL).Value) = "VALID" Then
                ValidRow = i
            End If
        Next i
        TEST_Kit.Check ValidRow > 0, "no VALID netting set on Results: build the workbook from the template"
        ValidSetId = SafeStr(TableCell(ResultsSheet, ValidRow, RS_ID).Value)
        NamedCell(NM_BN_SCALE).Value = 1
        NamedCell(NM_BN_ABSTOL).Value = 1
        NamedCell(NM_BN_RELTOL).Value = 0.0001
        TableCell(BankSheet, FirstRow, BN_ID).Value = ValidSetId
        TableCell(BankSheet, FirstRow, BN_REGIME).Value = TableCell(ResultsSheet, ValidRow, RS_REGIME).Value
        TableCell(BankSheet, FirstRow, BN_EAD).Value = TableCell(ResultsSheet, ValidRow, RS_EAD).Value2
        TableCell(BankSheet, FirstRow, BN_EAD + 1).Value = TableCell(ResultsSheet, ValidRow, RS_RC).Value2 * 1.1 + 100
        TableCell(BankSheet, FirstRow + 1, BN_ID).Value = "NOT-ON-RESULTS"
        TableCell(BankSheet, FirstRow + 1, BN_REGIME).Value = TableCell(ResultsSheet, ValidRow, RS_REGIME).Value
        TableCell(BankSheet, FirstRow + 1, BN_EAD).Value = 1000
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=DONE;") > 0, "run with bank figures: " & ResultLine
        ReconRows = ReconciliationRows(ReconSheet)
        CheckText "EAD as on Results", ResultOf(ReconRows, ValidSetId, "EAD"), RES_MATCH
        CheckText "RC ten percent higher", ResultOf(ReconRows, ValidSetId, "RC"), RES_DIFF
        CheckText "ID not on Results", ResultOf(ReconRows, "NOT-ON-RESULTS", "EAD"), RES_MISSING
    'Every other netting set on Results is not in the bank file: all the
    'rows from the first data row but the TOTAL rows and the one compared.
        TEST_Kit.Check CountResult(ReconRows, RES_NOTINBANK) = LastDataRow(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_ID) - OutputFirstRow(SH_RESULTS) - _
                       CountTotals(ResultsSheet), "NOT IN BANK FILE rows: " & CountResult(ReconRows, RES_NOTINBANK)
        TEST_Kit.Check InStr(SafeStr(ReconSheet.Range(RECON_INFO_CELL).Value), "Last reconciliation") = 1, _
                       "summary: " & SafeStr(ReconSheet.Range(RECON_INFO_CELL).Value)
        CheckStatus ReconSheet, "Reconciliation current", "after the run"

'------------------------------------------------------------------------------
' FAILED RECONCILIATION
'------------------------------------------------------------------------------
    'Cleaning up a failed reconciliation clears Err: its cause must reach
    'both the summary and the run message (#318). A normal run follows.
        M_Main.gTestFault = "reconcile"
        M_Main.gLastMessage = ""
        ResultLine = M_Main.RunSACCR_Silent()
        M_Main.gTestFault = ""
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=FAILED;") > 0, "run with a failed reconciliation: " & ResultLine
        TEST_Kit.Check InStr(M_Main.gLastMessage, "Reconciliation failed: Injected reconciliation failure.") > 0, _
                       "run message after a failed reconciliation: " & M_Main.gLastMessage
        TEST_Kit.Check InStr(SafeStr(ReconSheet.Range(RECON_INFO_CELL).Value), "Injected reconciliation failure.") > 0, _
                       "summary after a failed reconciliation: " & SafeStr(ReconSheet.Range(RECON_INFO_CELL).Value)
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=DONE;") > 0, "run after the failed reconciliation: " & ResultLine

    'A reconciliation that needs more rows than its sheet holds is not made, and
    'its summary says so (#718). A normal run follows.
        M_Main.gTestFault = "reconcile-rows"
        ResultLine = M_Main.RunSACCR_Silent()
        M_Main.gTestFault = ""
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=FAILED;") > 0, "run with a reconciliation too long for its sheet: " & ResultLine
        TEST_Kit.Check InStr(SafeStr(ReconSheet.Range(RECON_INFO_CELL).Value), "holds " & ReconSheet.Rows.Count) > 0, _
                       "summary of a reconciliation too long for its sheet: " & SafeStr(ReconSheet.Range(RECON_INFO_CELL).Value)
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=DONE;") > 0, "run after the reconciliation too long: " & ResultLine

'------------------------------------------------------------------------------
' EDITED BANK FIGURE, STOPPED RUN, THEN VALIDATION
'------------------------------------------------------------------------------
    'A run that stops in its recalculation raises in silent mode; the
    'reconciliation must be gone all the same.
        TableCell(BankSheet, FirstRow + 1, BN_EAD).Value = 2000
        CheckStatus ReconSheet, "OUT OF DATE", "after a bank figure was edited"
        M_Main.gTestFault = "recalc"
        On Error Resume Next
        ResultLine = M_Main.RunSACCR_Silent()
        Err.Clear
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check RowCount(ReconciliationRows(ReconSheet)) = 0, "rows left after a run whose recalculation did not finish"
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check RowCount(ReconciliationRows(ReconSheet)) > 0, "no rows after a new run: " & ResultLine
        M_Main.ValidateInputs
        TEST_Kit.Check RowCount(ReconciliationRows(ReconSheet)) = 0, "rows left after validation"
        CheckStatus ReconSheet, "No reconciliation", "after validation"

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
        RestoreBankTable BankSheet, FirstRow, BN_NCOLS, SavedTable, SavedSettings, NM_BN_SCALE, NM_BN_ABSTOL, NM_BN_RELTOL
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "closing run: " & ResultLine
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        M_Main.gTestFault = ""
        RestoreBankTable BankSheet, FirstRow, BN_NCOLS, SavedTable, SavedSettings, NM_BN_SCALE, NM_BN_ABSTOL, NM_BN_RELTOL

End Sub


Private Sub CaseTilesManualCalculation()
'
'==============================================================================
'                         CaseTilesManualCalculation
'------------------------------------------------------------------------------
' PURPOSE
'   In manual calculation, the summary tiles above both reconciliation
'   tables show the reconciliation a run has just written, and the cleared
'   state after Clear outputs, without F9 (#1096; review of #733). Bank
'   figures with a known difference: the EAD of the first VALID netting
'   set as on Results (MATCH), that of the second ten percent higher plus
'   100 (DIFFERENCE) and an ID that Results does not have; on BankTrades a
'   leg that TradeCalc does not have. Each tile is read in the helper cell
'   its shape links to (tools/test_reconciliation_sheets.py pins the
'   links). ReconSummary shows the same counts and sums on its EAD and
'   Notional rows, and none after Clear outputs. The bank tables, their
'   settings and the calculation mode are put back, and a closing run
'   leaves the outputs of a normal run.
'
' UPDATED
'   2026-12-30
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SavedCalc       As XlCalculation    'Calculation mode before the case
    Dim NsSheet         As Worksheet        'BankNettingSets
    Dim TrSheet         As Worksheet        'BankTrades
    Dim ReconSheet      As Worksheet        'Reconciliation
    Dim TradeSheet      As Worksheet        'TradeReconciliation
    Dim ResultsSheet    As Worksheet        'Results
    Dim NsFirst         As Long             'First bank row of BankNettingSets
    Dim TrFirst         As Long             'First bank row of BankTrades
    Dim NsTable         As Variant          'BankNettingSets table formulas, first 50 rows
    Dim TrTable         As Variant          'BankTrades table formulas, first 50 rows
    Dim NsSettings      As Variant          'Its settings formulas, (scale, abs, rel)
    Dim TrSettings      As Variant          'Its settings formulas, (scale, abs, rel)
    Dim ResultLine      As String           'Result line of a macro
    Dim MatchRow        As Long             'Results row of the first VALID netting set
    Dim DiffRow         As Long             'Results row of the second
    Dim ReconRows       As Variant          'Reconciliation rows, then TradeReconciliation rows
    Dim SumBank         As Double           'Bank figures of the rows compared
    Dim SumCalc         As Double           'Calculator figures of the rows compared
    Dim SumAbsDiff      As Double           'Absolute differences of the rows compared
    Dim MaxAbsDiff      As Double           'Largest absolute difference of the EAD rows
    Dim Summary         As String           'Summary line in RECON_INFO_CELL
    Dim LargestRow      As Long             'Sheet row of the first compared row with the largest difference
    Dim SummarySheet    As Worksheet        'ReconSummary
    Dim NsRow           As Long             'Its row of the EAD of Reconciliation
    Dim TrRow           As Long             'Its row of the Notional of TradeReconciliation
    Dim NotionalRows    As Long             'TradeReconciliation rows of the Notional
    Dim i               As Long             'Results row, then Reconciliation row

'------------------------------------------------------------------------------
' SAVE THE BANK TABLES
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "workbook.tiles-manual"
        SavedCalc = Application.Calculation
        Application.Calculation = xlCalculationAutomatic
        M_Main.gSilent = True
        Set NsSheet = GetSheet(SH_BANK_NS)
        Set TrSheet = GetSheet(SH_BANK_TR)
        Set ReconSheet = GetSheet(SH_RECON)
        Set TradeSheet = GetSheet(SH_TRADE_RECON)
        Set ResultsSheet = GetSheet(SH_RESULTS)
        Set SummarySheet = GetSheet(SH_RECON_SUMMARY)
        NsFirst = NamedRow(NM_BN_HEADER) + 1
        TrFirst = NamedRow(NM_BT_HEADER) + 1
        NsTable = TableRange(NsSheet, NsFirst, 1, NsFirst + 49, BN_NCOLS).Formula
        TrTable = TableRange(TrSheet, TrFirst, 1, TrFirst + 49, BT_NCOLS).Formula
        NsSettings = Array(NamedCell(NM_BN_SCALE).Formula, NamedCell(NM_BN_ABSTOL).Formula, _
                           NamedCell(NM_BN_RELTOL).Formula)
        TrSettings = Array(NamedCell(NM_BT_SCALE).Formula, NamedCell(NM_BT_ABSTOL).Formula, _
                           NamedCell(NM_BT_RELTOL).Formula)

'------------------------------------------------------------------------------
' BANK FIGURES WITH A KNOWN DIFFERENCE
'------------------------------------------------------------------------------
    'The first two VALID netting sets of the last run, and EAD figures only,
    'so that every row is of one measure and the sum tiles show figures
        ResultLine = M_Main.RunSACCR_Silent()
        For i = OutputFirstRow(SH_RESULTS) To LastDataRow(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_ID)
            If SafeStr(TableCell(ResultsSheet, i, RS_STATUS_COL).Value) = "VALID" Then
                If MatchRow = 0 Then
                    MatchRow = i
                ElseIf DiffRow = 0 Then
                    DiffRow = i
                End If
            End If
        Next i
        If DiffRow = 0 Then
            Err.Raise vbObjectError + 1096, , "fewer than two VALID netting sets on Results: " & _
                                             "build the workbook from the template"
        End If
        TableRange(NsSheet, NsFirst, 1, NsFirst + 49, BN_NCOLS).ClearContents
        TableRange(TrSheet, TrFirst, 1, TrFirst + 49, BT_NCOLS).ClearContents
        NamedCell(NM_BN_SCALE).Value = 1
        NamedCell(NM_BN_ABSTOL).Value = 1
        NamedCell(NM_BN_RELTOL).Value = 0.0001
        NamedCell(NM_BT_SCALE).Value = 1
        TableCell(NsSheet, NsFirst, BN_ID).Value = TableCell(ResultsSheet, MatchRow, RS_ID).Value
        TableCell(NsSheet, NsFirst, BN_REGIME).Value = TableCell(ResultsSheet, MatchRow, RS_REGIME).Value
        TableCell(NsSheet, NsFirst, BN_EAD).Value = TableCell(ResultsSheet, MatchRow, RS_EAD).Value2
        TableCell(NsSheet, NsFirst + 1, BN_ID).Value = TableCell(ResultsSheet, DiffRow, RS_ID).Value
        TableCell(NsSheet, NsFirst + 1, BN_REGIME).Value = TableCell(ResultsSheet, DiffRow, RS_REGIME).Value
        TableCell(NsSheet, NsFirst + 1, BN_EAD).Value = TableCell(ResultsSheet, DiffRow, RS_EAD).Value2 * 1.1 + 100
        TableCell(NsSheet, NsFirst + 2, BN_ID).Value = "TILES-NOT-ON-RESULTS"
        TableCell(NsSheet, NsFirst + 2, BN_REGIME).Value = TableCell(ResultsSheet, MatchRow, RS_REGIME).Value
        TableCell(NsSheet, NsFirst + 2, BN_EAD).Value = 1000
        TableCell(TrSheet, TrFirst, BT_ID).Value = "TILES-NOT-ON-TRADECALC"
        TableCell(TrSheet, TrFirst, BT_NOTIONAL).Value = 1000
    'No filter left on the tables: Rows shown must equal the rows written
        If ReconSheet.FilterMode Then
            ReconSheet.ShowAllData
        End If
        If TradeSheet.FilterMode Then
            TradeSheet.ShowAllData
        End If

'------------------------------------------------------------------------------
' RUN IN MANUAL CALCULATION
'------------------------------------------------------------------------------
        Application.Calculation = xlCalculationManual
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=DONE;") > 0, "run in manual calculation: " & ResultLine
        TEST_Kit.Check Application.Calculation = xlCalculationManual, "calculation mode after the run"
    'The table itself, which the macros write: one MATCH and one DIFFERENCE
        ReconRows = ReconciliationRows(ReconSheet)
        TEST_Kit.Check CountResult(ReconRows, RES_MATCH) = 1 And CountResult(ReconRows, RES_DIFF) = 1, _
                       "MATCH and DIFFERENCE rows: " & CountResult(ReconRows, RES_MATCH) & ", " & _
                       CountResult(ReconRows, RES_DIFF)
    'The figures of the rows compared and the largest absolute difference,
    'in the order of the table, as the helper cells add them
        For i = 1 To RowCount(ReconRows)
            If SafeStr(ReconRows(i, RC_RESULT)) = RES_MATCH Or SafeStr(ReconRows(i, RC_RESULT)) = RES_DIFF Then
                SumBank = SumBank + ReconRows(i, RC_BANK)
                SumCalc = SumCalc + ReconRows(i, RC_CALC)
                SumAbsDiff = SumAbsDiff + ReconRows(i, RC_DIFF)
            End If
            If SafeStr(ReconRows(i, RC_MEASURE)) = "EAD" And Not IsEmpty(ReconRows(i, RC_DIFF)) Then
                If ReconRows(i, RC_DIFF) > MaxAbsDiff Then
                    MaxAbsDiff = ReconRows(i, RC_DIFF)
                    LargestRow = OutputFirstRow(SH_RECON) + i - 1
                End If
            End If
        Next i
    'The tiles, without F9
        Summary = SafeStr(ReconSheet.Range(RECON_INFO_CELL).Value)
        TEST_Kit.Check Left$(Summary, 20) = "Last reconciliation ", "summary after the run: " & Summary
        CheckHeld ReconSheet, "R3", Mid$(Summary, 21, 16), "Last reconciliation after the run"
        CheckHeld ReconSheet, "R1", RowCount(ReconRows), "rows after the run"
        CheckHeld ReconSheet, "R2", RowCount(ReconRows), "Rows shown after the run"
        CheckHeld ReconSheet, "R4", CountResult(ReconRows, RES_MATCH), "Match after the run"
        CheckHeld ReconSheet, "R5", CountResult(ReconRows, RES_DIFF), "Difference after the run"
        CheckHeld ReconSheet, "T1", CountResult(ReconRows, RES_MATCH) + CountResult(ReconRows, RES_DIFF), _
                  "Figures compared after the run"
        CheckHeld ReconSheet, "T2", CountResult(ReconRows, RES_NOTINBANK), "Not in bank file after the run"
        CheckHeld ReconSheet, "T3", CountResult(ReconRows, RES_MISSING), "Missing in calculator after the run"
        CheckHeld ReconSheet, "T4", 0, "Duplicate rows after the run"
        CheckHeld ReconSheet, "T5", "None", "Other results after the run"
        CheckHeld ReconSheet, "X4", "EAD", "Measure shown after the run"
        CheckTileAmount ReconSheet, "X5", SumBank, "Sum of bank figures after the run"
        CheckTileAmount ReconSheet, "Z1", SumCalc, "Sum of calc. figures after the run"
        CheckTileAmount ReconSheet, "Z2", SumAbsDiff, "Sum of abs. diff. after the run"
        CheckTileAmount ReconSheet, "Z3", MaxAbsDiff, "Largest abs. diff. after the run"
    'The trade tiles: the leg TradeCalc does not have, and every leg it has
        ReconRows = ReconciliationRows(TradeSheet)
        CheckHeld TradeSheet, "R1", RowCount(ReconRows), "trade rows after the run"
        CheckHeld TradeSheet, "T2", CountResult(ReconRows, RES_NOTINBANK), "trade Not in bank file after the run"
        CheckHeld TradeSheet, "T3", 1, "trade Missing in calculator after the run"
    'ReconSummary: the EAD row of the netting sets, the Notional row of the
    'trade legs, found by their measure in column C
        For i = 40 To 1 Step -1
            If SafeStr(SummarySheet.Cells(i, 3).Value2) = "EAD" Then
                NsRow = i
            ElseIf SafeStr(SummarySheet.Cells(i, 3).Value2) = "Notional" Then
                TrRow = i
            End If
        Next i
        TEST_Kit.Check NsRow > 0 And TrRow > 0, "ReconSummary rows of EAD and Notional: " & NsRow & ", " & TrRow
        For i = 1 To RowCount(ReconRows)
            If SafeStr(ReconRows(i, RC_MEASURE)) = "Notional" Then
                NotionalRows = NotionalRows + 1
            End If
        Next i
        ReconRows = ReconciliationRows(ReconSheet)
        CheckHeld SummarySheet, "D" & NsRow, RowCount(ReconRows), "EAD rows shown after the run"
        CheckHeld SummarySheet, "E" & NsRow, CountResult(ReconRows, RES_MATCH), "EAD Match after the run"
        CheckHeld SummarySheet, "F" & NsRow, CountResult(ReconRows, RES_DIFF), "EAD Difference after the run"
        CheckHeld SummarySheet, "G" & NsRow, RowCount(ReconRows) - CountResult(ReconRows, RES_MATCH) - _
                  CountResult(ReconRows, RES_DIFF), "EAD Other results after the run"
        CheckNear "ReconSummary EAD sum of bank figures after the run", SummarySheet.Range("H" & NsRow).Value2, SumBank
        CheckNear "ReconSummary EAD sum of calculator figures after the run", SummarySheet.Range("I" & NsRow).Value2, SumCalc
        CheckNear "ReconSummary EAD sum of absolute differences after the run", SummarySheet.Range("J" & NsRow).Value2, _
                  SumAbsDiff
        CheckNear "ReconSummary EAD largest absolute difference after the run", SummarySheet.Range("K" & NsRow).Value2, _
                  MaxAbsDiff
        CheckHeld SummarySheet, "L" & NsRow, LargestRow, "EAD row of the largest after the run"
        CheckHeld SummarySheet, "D" & TrRow, NotionalRows, "Notional rows shown after the run"
        CheckHeld SummarySheet, "E" & TrRow, 0, "Notional Match after the run"
        CheckHeld SummarySheet, "F" & TrRow, 0, "Notional Difference after the run"

'------------------------------------------------------------------------------
' CLEAR OUTPUTS IN MANUAL CALCULATION
'------------------------------------------------------------------------------
        ResultLine = M_Main.ClearOutputs_Silent()
        TEST_Kit.Check Application.Calculation = xlCalculationManual, "calculation mode after Clear outputs"
        TEST_Kit.Check RowCount(ReconciliationRows(ReconSheet)) = 0, "rows left after Clear outputs: " & ResultLine
        CheckHeld ReconSheet, "R1", 0, "rows after Clear outputs"
        CheckHeld ReconSheet, "R3", "None", "Last reconciliation after Clear outputs"
        CheckHeld ReconSheet, "R4", 0, "Match after Clear outputs"
        CheckHeld ReconSheet, "R5", 0, "Difference after Clear outputs"
        CheckHeld ReconSheet, "T1", 0, "Figures compared after Clear outputs"
        CheckHeld ReconSheet, "T2", 0, "Not in bank file after Clear outputs"
        CheckHeld ReconSheet, "T3", 0, "Missing in calculator after Clear outputs"
        CheckHeld ReconSheet, "X4", "None", "Measure shown after Clear outputs"
        CheckHeld ReconSheet, "X5", "None", "Sum of bank figures after Clear outputs"
        CheckHeld ReconSheet, "Z3", "None", "Largest abs. diff. after Clear outputs"
        CheckHeld TradeSheet, "R1", 0, "trade rows after Clear outputs"
        CheckHeld TradeSheet, "T3", 0, "trade Missing in calculator after Clear outputs"
        CheckHeld SummarySheet, "D" & NsRow, 0, "EAD rows shown after Clear outputs"
        CheckHeld SummarySheet, "E" & NsRow, 0, "EAD Match after Clear outputs"
        CheckHeld SummarySheet, "F" & NsRow, 0, "EAD Difference after Clear outputs"
        CheckHeld SummarySheet, "H" & NsRow, "", "EAD sum of bank figures after Clear outputs"
        CheckHeld SummarySheet, "D" & TrRow, 0, "Notional rows shown after Clear outputs"

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
        Application.Calculation = SavedCalc
        RestoreBankTable NsSheet, NsFirst, BN_NCOLS, NsTable, NsSettings, NM_BN_SCALE, NM_BN_ABSTOL, NM_BN_RELTOL
        RestoreBankTable TrSheet, TrFirst, BT_NCOLS, TrTable, TrSettings, NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "closing run: " & ResultLine
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        Application.Calculation = SavedCalc
        RestoreBankTable NsSheet, NsFirst, BN_NCOLS, NsTable, NsSettings, NM_BN_SCALE, NM_BN_ABSTOL, NM_BN_RELTOL
        RestoreBankTable TrSheet, TrFirst, BT_NCOLS, TrTable, TrSettings, NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL

End Sub


Private Sub CheckHeld( _
    ByVal ReconSheet As Worksheet, _
    ByVal Address As String, _
    ByVal Expected As Variant, _
    ByVal Moment As String)
'
'==============================================================================
' PURPOSE
'   Check a cell of Reconciliation, TradeReconciliation or ReconSummary,
'   the helper cell of a tile or a figure of the summary, as Excel holds
'   it: no recalculation first, so that a value left stale by manual
'   calculation is caught (#1096).
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Shown   As String    'The cell's value as text; "" for an error value

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        Shown = SafeStr(ReconSheet.Range(Address).Value2)
        TEST_Kit.Check Shown = CStr(Expected), ReconSheet.Name & "!" & Address & " " & Moment & ": expected """ & _
                       CStr(Expected) & """, found """ & Shown & """"

End Sub


Private Sub CheckTileAmount( _
    ByVal ReconSheet As Worksheet, _
    ByVal Address As String, _
    ByVal Expected As Double, _
    ByVal Moment As String)
'
'==============================================================================
' PURPOSE
'   Check the helper cell of a sum tile, which FIXED writes as text with two
'   decimals in the separators of the regional settings: its digits must be
'   those of the expected amount rounded to two decimals, whatever the
'   separators, and a separator must stand before the last two (#1096).
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Shown      As String     'The helper cell's value as text; "" for an error value
    Dim Wanted     As String     'The expected amount with two decimals
    Dim Passed     As Boolean    'True when the digits and the decimal separator are right

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        Shown = SafeStr(ReconSheet.Range(Address).Value2)
        Wanted = Format$(Expected, "0.00")
    'VBA evaluates every operand of And: the length is tested first
        If Len(Shown) > 3 Then
            Passed = (DigitsOf(Shown) = DigitsOf(Wanted)) And Not (Mid$(Shown, Len(Shown) - 2, 1) Like "#")
        End If
        TEST_Kit.Check Passed, ReconSheet.Name & "!" & Address & " " & Moment & ": expected """ & Wanted & _
                               """ in the regional format, found """ & Shown & """"

End Sub


Private Function DigitsOf( _
    ByVal Text As String) _
    As String
'
'==============================================================================
' PURPOSE
'   Return the digits and minus signs of a text, in order: an amount without
'   its decimal and thousands separators.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position   As Long    'Character of Text

'------------------------------------------------------------------------------
' KEEP THE DIGITS
'------------------------------------------------------------------------------
        For Position = 1 To Len(Text)
            If Mid$(Text, Position, 1) Like "[0-9-]" Then
                DigitsOf = DigitsOf & Mid$(Text, Position, 1)
            End If
        Next Position

End Function


Private Sub CaseBankClear()
'
'==============================================================================
'                               CaseBankClear
'------------------------------------------------------------------------------
' PURPOSE
'   Clear bank figures (#815): ClearBank_Silent empties the figures and
'   comments of BankNettingSets and of BankTrades, says how many rows held
'   an entry, leaves the amount scale and the tolerances, clears an empty
'   table without complaint, counts a comment alone as an entry, refuses
'   while an operation runs without changing the sheet, and raises for a
'   kind that is not a bank file. In manual calculation, a reconciliation
'   kept after the clear shows OUT OF DATE at once (Codex on #841). A
'   cleared row raised before the clear gets the template's height back
'   (#905). The suite then puts both tables back and the calculation mode.
'
' UPDATED
'   2026-12-03
'==============================================================================
'

    Dim NsSheet         As Worksheet    'BankNettingSets
    Dim TrSheet         As Worksheet    'BankTrades
    Dim NsFirst         As Long         'First bank row of BankNettingSets
    Dim TrFirst         As Long         'First bank row of BankTrades
    Dim NsTable         As Variant      'BankNettingSets table formulas, first 50 rows
    Dim TrTable         As Variant      'BankTrades table formulas, first 50 rows
    Dim NsSettings      As Variant      'Its settings formulas, (scale, abs, rel)
    Dim TrSettings      As Variant      'Its settings formulas, (scale, abs, rel)
    Dim ResultLine      As String       'What a call returned
    Dim ErrorNumber     As Long         'Error raised for an unknown kind
    Dim SavedCalc       As XlCalculation 'Calculation mode before the case
    Dim ResultsSheet    As Worksheet    'Results
    Dim Shown           As String       'Reconciliation status after the clear

        On Error GoTo Unexpected
        TEST_Kit.BeginCase "bank.clear"
        SavedCalc = Application.Calculation
        M_Main.gSilent = True
        Set NsSheet = GetSheet(SH_BANK_NS)
        Set TrSheet = GetSheet(SH_BANK_TR)
        NsFirst = NamedRow(NM_BN_HEADER) + 1
        TrFirst = NamedRow(NM_BT_HEADER) + 1
        NsTable = TableRange(NsSheet, NsFirst, 1, NsFirst + 49, BN_NCOLS).Formula
        TrTable = TableRange(TrSheet, TrFirst, 1, TrFirst + 49, BT_NCOLS).Formula
        NsSettings = Array(NamedCell(NM_BN_SCALE).Formula, NamedCell(NM_BN_ABSTOL).Formula, _
                           NamedCell(NM_BN_RELTOL).Formula)
        TrSettings = Array(NamedCell(NM_BT_SCALE).Formula, NamedCell(NM_BT_ABSTOL).Formula, _
                           NamedCell(NM_BT_RELTOL).Formula)

    'Two netting-set rows, one of them a comment only, and a scale of 1000
        TableRange(NsSheet, NsFirst, 1, NsFirst + 49, BN_NCOLS).ClearContents
        TableCell(NsSheet, NsFirst, BN_ID).Value = "CLEAR-ME"
        TableCell(NsSheet, NsFirst, BN_EAD).Value = 100
        TableCell(NsSheet, NsFirst + 1, BN_NCOLS).Value = "a comment"
        NamedCell(NM_BN_SCALE).Value = 1000
        NsSheet.Rows(NsFirst + 1).RowHeight = 40
        ResultLine = M_Main.ClearBank_Silent("BankNettingSets")
        TEST_Kit.Check ResultLine = "RESULT=CLEARED; sheet=BankNettingSets; rows=2", "clear BankNettingSets: " & ResultLine
        TEST_Kit.Check Abs(NsSheet.Rows(NsFirst + 1).RowHeight - INPUT_ROW_HEIGHT) < 0.5, _
                       "height of a cleared row: " & NsSheet.Rows(NsFirst + 1).RowHeight
        TEST_Kit.Check Application.WorksheetFunction.CountA(TableRange(NsSheet, NsFirst, 1, NsFirst + 49, BN_NCOLS)) = 0, _
                       "BankNettingSets still holds entries"
        TEST_Kit.Check NamedCell(NM_BN_SCALE).Value2 = 1000, "the amount scale changed: " & CStr(NamedCell(NM_BN_SCALE).Value2)
        ResultLine = M_Main.ClearBank_Silent("BankNettingSets")
        TEST_Kit.Check ResultLine = "RESULT=CLEARED; sheet=BankNettingSets; rows=0", "clear an empty table: " & ResultLine

    'A comment alone is an entry to clear (Codex on #817)
        TableCell(NsSheet, NsFirst + 3, BN_NCOLS).Value = "a comment alone"
        ResultLine = M_Main.ClearBank_Silent("BankNettingSets")
        TEST_Kit.Check ResultLine = "RESULT=CLEARED; sheet=BankNettingSets; rows=1", "clear a comment alone: " & ResultLine

    'One trade row
        TableRange(TrSheet, TrFirst, 1, TrFirst + 49, BT_NCOLS).ClearContents
        TableCell(TrSheet, TrFirst, 1).Value = "CLEAR-T1"
        TableCell(TrSheet, TrFirst, 2).Value = 1000
        ResultLine = M_Main.ClearBank_Silent("BankTrades")
        TEST_Kit.Check ResultLine = "RESULT=CLEARED; sheet=BankTrades; rows=1", "clear BankTrades: " & ResultLine
        TEST_Kit.Check Application.WorksheetFunction.CountA(TableRange(TrSheet, TrFirst, 1, TrFirst + 49, BT_NCOLS)) = 0, _
                       "BankTrades still holds entries"

    'Refused while an operation runs, before the sheet changes (#815)
        TableCell(NsSheet, NsFirst, BN_ID).Value = "KEEP-ME"
        M_Main.gTestFault = "running"
        On Error Resume Next
        ResultLine = M_Main.ClearBank_Silent("BankNettingSets")
        ErrorNumber = Err.Number
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check ErrorNumber = ERR_RUN_ACTIVE, "clear while an operation runs: error " & ErrorNumber
        TEST_Kit.Check TableCell(NsSheet, NsFirst, BN_ID).Value2 = "KEEP-ME", "a refused clear changed the sheet"

    'A kind that is not a bank file
        On Error Resume Next
        ResultLine = M_Main.ClearBank_Silent("Trades")
        ErrorNumber = Err.Number
        On Error GoTo Unexpected
        TEST_Kit.Check ErrorNumber = ERR_CSV_READ, "clear of another kind: error " & ErrorNumber

    'In manual calculation a reconciliation kept after the clear shows OUT
    'OF DATE at once, without F9 (Codex on #841)
        TableRange(NsSheet, NsFirst, 1, NsFirst + 49, BN_NCOLS).ClearContents
        ResultLine = M_Main.RunSACCR_Silent()
        Set ResultsSheet = GetSheet(SH_RESULTS)
        TableCell(NsSheet, NsFirst, BN_ID).Value = "CLEAR-RECON"
        TableCell(NsSheet, NsFirst, BN_REGIME).Value = TableCell(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_REGIME).Value
        TableCell(NsSheet, NsFirst, BN_EAD).Value = 1000
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=DONE;") > 0, "run before the clear: " & ResultLine
        CheckStatus GetSheet(SH_RECON), "Reconciliation current", "before the clear"
        Application.Calculation = xlCalculationManual
        ResultLine = M_Main.ClearBank_Silent("BankNettingSets")
        Shown = SafeStr(GetSheet(SH_RECON).Range(RECON_STATUS_CELL).Value)
        Application.Calculation = SavedCalc
        TEST_Kit.Check Left$(Shown, 11) = "OUT OF DATE", "status after a clear in manual calculation: " & Shown

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
        RestoreBankTable NsSheet, NsFirst, BN_NCOLS, NsTable, NsSettings, NM_BN_SCALE, NM_BN_ABSTOL, NM_BN_RELTOL
        RestoreBankTable TrSheet, TrFirst, BT_NCOLS, TrTable, TrSettings, NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        M_Main.gTestFault = ""
        Application.Calculation = SavedCalc
        RestoreBankTable NsSheet, NsFirst, BN_NCOLS, NsTable, NsSettings, NM_BN_SCALE, NM_BN_ABSTOL, NM_BN_RELTOL
        RestoreBankTable TrSheet, TrFirst, BT_NCOLS, TrTable, TrSettings, NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL

End Sub


Private Sub RestoreBankTable( _
    ByVal BankSheet As Worksheet, _
    ByVal FirstRow As Long, _
    ByVal ColumnCount As Long, _
    ByVal SavedTable As Variant, _
    ByVal SavedSettings As Variant, _
    ByVal ScaleName As String, _
    ByVal AbsToleranceName As String, _
    ByVal RelToleranceName As String)
'
'==============================================================================
' PURPOSE
'   Put a bank table and its settings back as a workbook case found them.
'
' ERROR POLICY
'   Contained: a failure is reported as a failure of the case.
'==============================================================================
'
        On Error GoTo Failed
        If BankSheet Is Nothing Or Not IsArray(SavedTable) Or Not IsArray(SavedSettings) Then
            Exit Sub
        End If
        TableRange(BankSheet, FirstRow, 1, FirstRow + 49, ColumnCount).Formula = SavedTable
        NamedCell(ScaleName).Formula = SavedSettings(0)
        NamedCell(AbsToleranceName).Formula = SavedSettings(1)
        NamedCell(RelToleranceName).Formula = SavedSettings(2)
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "could not restore " & BankSheet.Name & ": " & Err.Description

End Sub


'
'------------------------------------------------------------------------------
'
'                                 TRADE CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseTradeFigures()
'
'==============================================================================
' PURPOSE
'   Trade-leg amounts are scaled and the delta and maturity factors are
'   not, with only the relative tolerance; a figure the calculator does
'   not have for the trade is NOT APPLICABLE; the trade's netting set and
'   asset class are shown.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'TradeCalc rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "trade.figures"
        BankRows = NewBlock(1, BT_NCOLS)
        BankRows(1, BT_ID) = "T1"
        BankRows(1, BT_NOTIONAL) = 10
        BankRows(1, BT_NOTIONAL + 5) = 0.5
        BankRows(1, BT_NOTIONAL + 6) = 1
        BankRows(1, BT_NOTIONAL + 7) = 0.3
        CalcRows = NewBlock(1, TC_NCOLS)
        SetTradeCalcRow CalcRows, 1, "T1", "NS1", "IR", "OK", 10000.4, 0.6, 1, Empty, ""
        ComparedRows = CompareT(BankRows, CalcRows, 1000#, 1#, 0.0001)
        CheckText "notional in thousands", ResultOf(ComparedRows, "T1", "Notional"), RES_MATCH
        CheckText "delta outside the relative tolerance", ResultOf(ComparedRows, "T1", "Supervisory delta"), RES_DIFF
        CheckNear "delta not scaled", CellOf(ComparedRows, "T1", "Supervisory delta", RC_BANK), 0.5
        CheckText "equal maturity factor", ResultOf(ComparedRows, "T1", "MF unmargined"), RES_MATCH
        CheckText "no margined maturity factor", ResultOf(ComparedRows, "T1", "MF margined"), RES_NA
        CheckText "netting set shown", CStr(CellOf(ComparedRows, "T1", "Notional", TRC_NS)), "NS1"
        TEST_Kit.Check mCounts(RCN_NA) = 1 And mCounts(RCN_COMPARED) = 3, _
                       "counts not applicable/compared: " & mCounts(RCN_NA) & "/" & mCounts(RCN_COMPARED)
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseTradePopulations()
'
'==============================================================================
' PURPOSE
'   A bank leg absent from TradeCalc is MISSING IN CALCULATOR; a TradeCalc
'   leg absent from the bank file is NOT IN BANK FILE with its notional; an
'   excluded leg is EXCLUDED with the calculator's reasons; a leg listed
'   twice is DUPLICATE on each row; a row without TradeID is INVALID INPUT.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'TradeCalc rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "trade.populations"
        BankRows = NewBlock(5, BT_NCOLS)
        BankRows(1, BT_ID) = "T2"
        BankRows(1, BT_NOTIONAL) = 100
        BankRows(2, BT_ID) = "T4"
        BankRows(2, BT_NOTIONAL) = 100
        BankRows(3, BT_ID) = "T5"
        BankRows(3, BT_NOTIONAL) = 100
        BankRows(4, BT_ID) = "T5"
        BankRows(4, BT_NOTIONAL) = 100
        BankRows(5, BT_NOTIONAL) = 100
        CalcRows = NewBlock(3, TC_NCOLS)
        SetTradeCalcRow CalcRows, 1, "T3", "NS1", "FX", "OK", 300, 1, 1, Empty, ""
        SetTradeCalcRow CalcRows, 2, "T4", "NS1", "IR", "EXCLUDED", Empty, Empty, Empty, Empty, "Maturity date missing"
        SetTradeCalcRow CalcRows, 3, "T5", "NS1", "IR", "OK", 100, 1, 1, Empty, ""
        ComparedRows = CompareT(BankRows, CalcRows, 1#, 0#, 0#)
        CheckText "bank leg not on TradeCalc", ResultOf(ComparedRows, "T2", "Notional"), RES_MISSING
        CheckText "TradeCalc leg not in the bank file", ResultOf(ComparedRows, "T3", "Notional"), RES_NOTINBANK
        CheckNear "its notional", CellOf(ComparedRows, "T3", "Notional", RC_CALC), 300#
        CheckText "excluded leg", ResultOf(ComparedRows, "T4", ""), RES_EXCLUDED
        TEST_Kit.Check InStr(SafeStr(CellOf(ComparedRows, "T4", "", RC_NOTE)), "Maturity date missing") > 0, _
                       "reasons of the excluded leg: " & SafeStr(CellOf(ComparedRows, "T4", "", RC_NOTE))
        CheckText "leg listed twice", ResultOf(ComparedRows, "T5", ""), RES_DUPLICATE
        CheckText "row without TradeID", ResultOf(ComparedRows, "", ""), RES_INVALID
        TEST_Kit.Check mCounts(RCN_DUPLICATE) = 2 And mCounts(RCN_EXCLUDED) = 1 And RowCount(ComparedRows) = 6, _
                       "duplicate/excluded/rows: " & mCounts(RCN_DUPLICATE) & "/" & mCounts(RCN_EXCLUDED) & "/" & RowCount(ComparedRows)
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseTradeCalcDuplicates()
'
'==============================================================================
' PURPOSE
'   A Trade ID listed twice on TradeCalc (repeated on Trades, the later row
'   EXCLUDED by the engine) is DUPLICATE and not compared, with or without
'   a bank row; it is not NOT IN BANK FILE.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankRows       As Variant    'Bank rows
    Dim CalcRows       As Variant    'TradeCalc rows
    Dim ComparedRows   As Variant    'Reconciliation rows

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "trade.calc-duplicates"
        BankRows = NewBlock(1, BT_NCOLS)
        BankRows(1, BT_ID) = "T7"
        BankRows(1, BT_NOTIONAL) = 100
        CalcRows = NewBlock(4, TC_NCOLS)
        SetTradeCalcRow CalcRows, 1, "T7", "NS1", "IR", "OK", 100, 1, 1, Empty, ""
        SetTradeCalcRow CalcRows, 2, "T7", "NS1", "IR", "EXCLUDED", Empty, Empty, Empty, Empty, "duplicate Trade ID"
        SetTradeCalcRow CalcRows, 3, "T8", "NS1", "FX", "OK", 50, 1, 1, Empty, ""
        SetTradeCalcRow CalcRows, 4, "T8", "NS1", "FX", "EXCLUDED", Empty, Empty, Empty, Empty, "duplicate Trade ID"
        ComparedRows = CompareT(BankRows, CalcRows, 1#, 0#, 0#)
        CheckText "bank leg listed twice on TradeCalc", ResultOf(ComparedRows, "T7", ""), RES_DUPLICATE
        CheckText "leg listed twice on TradeCalc, not in the bank file", ResultOf(ComparedRows, "T8", ""), RES_DUPLICATE
        TEST_Kit.Check mCounts(RCN_DUPLICATE) = 2 And mCounts(RCN_NOTINBANK) = 0 And mCounts(RCN_COMPARED) = 0 And _
                       RowCount(ComparedRows) = 2, "duplicate/not in bank/compared/rows: " & mCounts(RCN_DUPLICATE) & "/" & _
                       mCounts(RCN_NOTINBANK) & "/" & mCounts(RCN_COMPARED) & "/" & RowCount(ComparedRows)
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseTradeSummary()
'
'==============================================================================
' PURPOSE
'   The trade summary names its counts, and a setting problem names the
'   BankTrades cell.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Counts()   As Long      'Counts
    Dim Summary    As String    'Summary line
    Dim i          As Long      'Count

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "trade.summary"
        ReDim Counts(1 To RCN_COUNT)
        For i = 1 To RCN_COUNT
            Counts(i) = 10 + i
        Next i
        Summary = CORE_Reconcile.TradeSummaryText(Counts, 1#, 1#, 0#)
        TEST_Kit.Check InStr(Summary, "bank trade legs 11") > 0 And InStr(Summary, "excluded 21") > 0 And _
                       InStr(Summary, "not applicable 22") > 0 And InStr(Summary, "not in bank file 16") > 0, "summary: " & Summary
        TEST_Kit.Check InStr(CORE_Reconcile.SettingsProblem(0#, 1#, 0#, NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL), _
                             NM_BT_SCALE) > 0, "zero BankTrades scale accepted"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseTradeWorkbook()
'
'==============================================================================
' PURPOSE
'   In the workbook: figures taken from the first OK leg on TradeCalc give
'   a MATCH and a DIFFERENCE, an unknown leg is MISSING IN CALCULATOR, the
'   run reports trade_reconciliation=DONE, the TradeReconciliation status
'   is current and an edited bank figure makes it OUT OF DATE; an Economic
'   trade ID set on Trades for the leg is shown on its rows. The BankTrades
'   table and settings, and the Trades cells, are put back.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BankSheet         As Worksheet    'BankTrades
    Dim ReconSheet        As Worksheet    'TradeReconciliation
    Dim CalcSheet         As Worksheet    'TradeCalc
    Dim FirstRow          As Long         'First bank row
    Dim SavedTable        As Variant      'Bank table formulas, first 50 rows
    Dim SavedSettings     As Variant      'Settings formulas, (scale, abs, rel)
    Dim ResultLine        As String       'Result line of a run
    Dim OkRow             As Long         'TradeCalc row of the first OK leg
    Dim i                 As Long         'TradeCalc row, then Trades row
    Dim LegId             As String       'Its TradeID
    Dim ReconRows         As Variant      'TradeReconciliation rows
    Dim TradesSheet       As Worksheet    'Trades
    Dim TradeRow          As Long         'Trades row of the leg
    Dim EconomicIdCell    As Range        'Its Economic trade ID, set and restored
    Dim MtmLegCell        As Range        'Its MtM leg flag, set and restored
    Dim SavedEconomicId   As Variant      'Formula of EconomicIdCell
    Dim SavedMtmLeg       As Variant      'Formula of MtmLegCell

'------------------------------------------------------------------------------
' SAVE THE BANK TABLE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "trade.workbook-run-edit"
        Application.Calculation = xlCalculationAutomatic
        M_Main.gSilent = True
        Set BankSheet = GetSheet(SH_BANK_TR)
        Set ReconSheet = GetSheet(SH_TRADE_RECON)
        Set CalcSheet = GetSheet(SH_TRADECALC)
        FirstRow = NamedRow(NM_BT_HEADER) + 1
        SavedTable = TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BT_NCOLS).Formula
        SavedSettings = Array(NamedCell(NM_BT_SCALE).Formula, NamedCell(NM_BT_ABSTOL).Formula, _
                         NamedCell(NM_BT_RELTOL).Formula)

'------------------------------------------------------------------------------
' FIGURES TAKEN FROM TRADECALC
'------------------------------------------------------------------------------
        TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BT_NCOLS).ClearContents
        ResultLine = M_Main.RunSACCR_Silent()
        For i = LastDataRow(CalcSheet, OutputFirstRow(SH_TRADECALC), TC_ID) To OutputFirstRow(SH_TRADECALC) Step -1
            If SafeStr(TableCell(CalcSheet, i, TC_STATUS).Value) = "OK" Then
                OkRow = i
            End If
        Next i
        TEST_Kit.Check OkRow > 0, "no OK leg on TradeCalc: build the workbook from the template"
        LegId = SafeStr(TableCell(CalcSheet, OkRow, TC_ID).Value)
        NamedCell(NM_BT_SCALE).Value = 1
        NamedCell(NM_BT_ABSTOL).Value = 1
        NamedCell(NM_BT_RELTOL).Value = 0.0001
        TableCell(BankSheet, FirstRow, BT_ID).Value = LegId
        TableCell(BankSheet, FirstRow, BT_NOTIONAL).Value = TableCell(CalcSheet, OkRow, TC_NOTIONAL).Value2
        TableCell(BankSheet, FirstRow, BT_NOTIONAL + 5).Value = TableCell(CalcSheet, OkRow, TC_DELTA).Value2 + 0.1
        TableCell(BankSheet, FirstRow + 1, BT_ID).Value = "NO-SUCH-LEG"
        TableCell(BankSheet, FirstRow + 1, BT_NOTIONAL).Value = 1000
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(ResultLine, "; trade_reconciliation=DONE;") > 0, "run with bank trade figures: " & ResultLine
        ReconRows = ReconciliationRows(ReconSheet)
        CheckText "notional as on TradeCalc", ResultOf(ReconRows, LegId, "Notional"), RES_MATCH
        CheckText "delta 0.1 higher", ResultOf(ReconRows, LegId, "Supervisory delta"), RES_DIFF
        CheckText "leg not on TradeCalc", ResultOf(ReconRows, "NO-SUCH-LEG", "Notional"), RES_MISSING
        CheckStatus ReconSheet, "Reconciliation current", "after the run"
        TableCell(BankSheet, FirstRow + 1, BT_NOTIONAL).Value = 2000
        CheckStatus ReconSheet, "OUT OF DATE", "after a bank figure was edited"

'------------------------------------------------------------------------------
' ECONOMIC TRADE ID
'------------------------------------------------------------------------------
    'The leg made an economic trade of one leg, which must then be its MtM
    'leg; its rows show the ID, a leg not on Trades shows none.
        Set TradesSheet = GetSheet(SH_TRADES)
        For i = TableFirstRow(SH_TRADES) To LastDataRow(TradesSheet, TableFirstRow(SH_TRADES), TR_ID)
            If UTxt(TableCell(TradesSheet, i, TR_ID).Value) = UTxt(LegId) Then
                TradeRow = i
            End If
        Next i
        TEST_Kit.Check TradeRow > 0, "leg " & LegId & " not found on Trades"
        If TradeRow > 0 Then
            Set EconomicIdCell = TableCell(TradesSheet, TradeRow, TR_ECON)
            Set MtmLegCell = TableCell(TradesSheet, TradeRow, TR_MTMLEG)
            SavedEconomicId = EconomicIdCell.Formula
            SavedMtmLeg = MtmLegCell.Formula
            EconomicIdCell.Value = "ECON-T1"
            MtmLegCell.Value = "Y"
            ResultLine = M_Main.RunSACCR_Silent()
            ReconRows = ReconciliationRows(ReconSheet)
            CheckText "Economic trade ID of the leg", SafeStr(CellOf(ReconRows, LegId, "Notional", TRC_ECON)), "ECON-T1"
            CheckText "Economic trade ID of a leg not on Trades", _
                      SafeStr(CellOf(ReconRows, "NO-SUCH-LEG", "Notional", TRC_ECON)), ""
            EconomicIdCell.Formula = SavedEconomicId
            MtmLegCell.Formula = SavedMtmLeg
            TEST_Kit.Check UBound(ColumnValues(TradesSheet, TradeRow, TradeRow, TR_ID), 1) = 1, _
                           "a one-row Trades column is not read as an array"
        End If

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
        RestoreBankTable BankSheet, FirstRow, BT_NCOLS, SavedTable, SavedSettings, NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "closing run: " & ResultLine
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        RestoreCell EconomicIdCell, SavedEconomicId
        RestoreCell MtmLegCell, SavedMtmLeg
        RestoreBankTable BankSheet, FirstRow, BT_NCOLS, SavedTable, SavedSettings, NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL

End Sub


'
'------------------------------------------------------------------------------
'
'                                EXPORT CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseExportFields()
'
'==============================================================================
' PURPOSE
'   The evidence CSV writes numbers with a decimal point and no thousands
'   separator in every locale, quotes only text that needs it, writes text
'   Excel would read as a formula with a leading apostrophe, names error
'   values as Excel does, ends lines with CR LF and encodes UTF-8 without a
'   byte-order mark, including characters outside the BMP.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Bytes()   As Byte    'UTF-8 bytes

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "export.fields"
        CheckText "number", CORE_Export.NumberText(48595558.5), "48595558.5"
        CheckText "number below one", CORE_Export.NumberText(0.0001), "0.0001"
        CheckText "negative number below one", CORE_Export.NumberText(-0.5), "-0.5"
        CheckText "text with a separator", CORE_Export.CsvField("a;b"), """a;b"""
        CheckText "text with a quote", CORE_Export.CsvField("say ""x"""), """say """"x"""""""
        CheckText "plain text", CORE_Export.CsvField("NS-ALPHA"), "NS-ALPHA"
        CheckText "text read as a formula", CORE_Export.CsvField("=1+1"), "'=1+1"
        CheckText "text starting with a minus", CORE_Export.CsvField("-x;y"), """'-x;y"""
        CheckText "logical value", CORE_Export.CsvField(True), "TRUE"
        CheckText "error value", CORE_Export.CsvField(CVErr(xlErrNA)), "#N/A"
        CheckText "newer error value", CORE_Export.CsvField(CVErr(2045)), "#SPILL!"
        CheckText "empty cell", CORE_Export.CsvField(Empty), ""
        CheckText "line", CORE_Export.CsvLine("RUN", Array("alpha", 1.4)), "RUN;alpha;1.4" & vbCrLf
        Bytes = CORE_Export.Utf8Bytes("A" & ChrW(&HE9) & ChrW(&H20AC))
        TEST_Kit.Check UBound(Bytes) = 5 And Bytes(0) = &H41 And Bytes(1) = &HC3 And Bytes(2) = &HA9 And Bytes(3) = &HE2 And Bytes(4) = &H82 And _
                       Bytes(5) = &HAC, "UTF-8 of A, e acute and the euro sign"
        Bytes = CORE_Export.Utf8Bytes(ChrW(&HD83D) & ChrW(&HDE00))
        TEST_Kit.Check UBound(Bytes) = 3 And Bytes(0) = &HF0 And Bytes(1) = &H9F And Bytes(2) = &H98 And Bytes(3) = &H80, _
                       "UTF-8 of a character outside the BMP"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseExportWorkbook()
'
'==============================================================================
' PURPOSE
'   In the workbook: after a run the evidence report is written with its
'   sections, and a second export of the same run is identical byte for
'   byte, also over a longer hidden file of that name; an edited input,
'   bank figures entered after the run, bank figures removed after a
'   reconciliation and an edited output cell each make the export refuse;
'   undoing them, or a new run, allows it again. A recalculation pending
'   in manual calculation is brought up to date by the export (#930). A currency added below the FX table's
'   named range is in the report. The day count, the calendar, the table
'   of closing days and the source of the FX rates are in the run's result
'   line, its summary on Results and the report (#721, #745). The edited
'   cells and the files are put back or removed. The case starts without
'   the sample bank figures of the template, which it puts back at the end.
'
' UPDATED
'   2026-12-06
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TempFolder    As String       'Folder for the test files
    Dim FirstFile     As String       'First export
    Dim SecondFile    As String       'Second export
    Dim ResultLine    As String       'Result line
    Dim FirstText     As String       'First export as text
    Dim MtmCell       As Range        'An input edited and restored
    Dim SavedMtm      As Variant      'Its formula
    Dim BankCell      As Range        'A bank figure entered and removed
    Dim SavedBank     As Variant      'Its formula
    Dim OutputCell    As Range        'An output edited and restored
    Dim SavedOutput   As Variant      'Its value
    Dim ParamsSheet   As Worksheet    'Params
    Dim FxColumn      As Long         'Key column of the FX table
    Dim FxRow         As Long         'First blank row below it
    Dim FxCells       As Range        'A currency added and removed
    Dim SavedFx       As Variant      'Their formulas
    Dim HolidayCells  As Range        'A closing day added and removed
    Dim SavedHoliday  As Variant      'Its formulas
    Dim FileNumber    As Integer      'File number of a file written by the case
    Dim BankSets      As Range        'The first rows of BankNettingSets, emptied for the case
    Dim BankLegs      As Range        'The first rows of BankTrades, emptied for the case
    Dim SavedSets     As Variant      'Their formulas
    Dim SavedLegs     As Variant      'Their formulas
    Dim Basis         As String       'The day count, calendar, weekend, closing days and FX source
    Dim RunResult     As String       'The result line of the first run

'------------------------------------------------------------------------------
' EXPORT TWICE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "export.workbook"
        Application.Calculation = xlCalculationAutomatic
        M_Main.gSilent = True
        TempFolder = Environ$("TEMP")
        If Len(TempFolder) = 0 Then
            TempFolder = ThisWorkbook.Path
        End If
        FirstFile = TempFolder & Application.PathSeparator & "K-SACCR_evidence_test_a.csv"
        SecondFile = TempFolder & Application.PathSeparator & "K-SACCR_evidence_test_b.csv"
    'The template carries sample bank figures: the case starts without them
        Set BankSets = TableRange(GetSheet(SH_BANK_NS), NamedRow(NM_BN_HEADER) + 1, 1, NamedRow(NM_BN_HEADER) + 50, BN_NCOLS)
        Set BankLegs = TableRange(GetSheet(SH_BANK_TR), NamedRow(NM_BT_HEADER) + 1, 1, NamedRow(NM_BT_HEADER) + 50, BT_NCOLS)
        SavedSets = BankSets.Formula
        SavedLegs = BankLegs.Formula
        BankSets.ClearContents
        BankLegs.ClearContents
        ResultLine = M_Main.RunSACCR_Silent()
        RunResult = ResultLine
        ResultLine = M_Main.ExportEvidence_Silent(FirstFile)
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "first export: " & ResultLine
        FirstText = FileText(FirstFile)
        TEST_Kit.Check Left$(FirstText, 31) = "RUN;format;K-SACCR evidence 1" & vbCrLf, "first line: " & Left$(FirstText, 40)
        TEST_Kit.Check InStr(FirstText, vbCrLf & "RUN;results_status;CURRENT" & vbCrLf) > 0, "results status line missing"
        TEST_Kit.Check InStr(FirstText, vbCrLf & "RUN;reference_parameter_set;") > 0 And InStr(FirstText, "RUN;workbook;") = 0, _
                       "run identity lines"
        Basis = "; year_convention=" & CORE_Engine.YearConventionText() & "; calendar=" & CORE_Engine.CalendarText() & _
                "; weekend_mask=" & CORE_Engine.WeekendMaskText() & _
                "; holiday_table=" & CORE_Engine.HolidayTableText() & "; fx_source=" & CORE_Engine.FxSourceText() & "; codes="
        TEST_Kit.Check InStr(RunResult, Basis) > 0 And _
                       InStr(SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value2), " | year " & CORE_Engine.YearConventionText() & _
                             " days, calendar " & CORE_Engine.CalendarText()) > 0 And _
                       InStr(SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value2), " | FX " & CORE_Engine.FxSourceText() & " | ") > 0, _
                       "the day count and the FX source in the result line and on Results: " & RunResult
        TEST_Kit.Check InStr(FirstText, vbCrLf & "RUN;year_convention;" & CORE_Engine.YearConventionText() & vbCrLf & _
                             "RUN;calendar;" & CORE_Engine.CalendarText() & vbCrLf & _
                             "RUN;weekend_mask;" & CORE_Engine.WeekendMaskText() & vbCrLf & _
                             "RUN;holiday_table;" & CORE_Engine.HolidayTableText() & vbCrLf & _
                             "RUN;fx_source;" & CORE_Engine.FxSourceText() & vbCrLf) > 0, _
                       "the day count, the calendar, the weekend, the closing days and the FX source in the report"
        TEST_Kit.Check InStr(FirstText, vbCrLf & "RUN;reconciliation;NOT MADE" & vbCrLf) > 0 And _
                       InStr(FirstText, vbCrLf & "RUN;reconciliation_scale;") = 0, "settings of a reconciliation that was not made"
        TEST_Kit.Check Not (SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value2) Like "*#,# s*"), _
                       "run time with a decimal comma: " & SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value2)
        TEST_Kit.Check InStr(FirstText, vbCrLf & "PARAMS;Alpha;1.4" & vbCrLf) > 0, "Alpha line missing or not invariant"
        TEST_Kit.Check InStr(FirstText, vbCrLf & "TRADE_RECONCILIATION;TradeID;") > 0 And _
                       InStr(FirstText, ";Note;Economic trade ID" & vbCrLf) > 0, "trade reconciliation header line"
        TEST_Kit.Check InStr(FirstText, vbCrLf & "RESULTS;NettingSetID;") > 0 And InStr(FirstText, vbCrLf & "CHECKS;Severity;Sheet;Row;Reference;Message;Origin;Code;Field" & vbCrLf) > 0 And _
                       InStr(FirstText, vbCrLf & "LIMITATIONS;1;") > 0, "a section is missing"
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check FileText(SecondFile) = FirstText, "a second export of the same run differs"
        FileNumber = FreeFile
        Open SecondFile For Output As #FileNumber
        Print #FileNumber, String$(Len(FirstText) + 100, "x")
        Close #FileNumber
        SetAttr SecondFile, vbHidden
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK" And FileText(SecondFile) = FirstText, _
                       "a longer hidden file is not replaced whole: " & ResultLine

'------------------------------------------------------------------------------
' REFUSE WHEN NOT CURRENT
'------------------------------------------------------------------------------
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        SavedMtm = MtmCell.Formula
        MtmCell.Value = ToDbl(MtmCell.Value, 0#) + 1#
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED", "export after an input edit: " & ResultLine
        MtmCell.Formula = SavedMtm
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "export after undoing the edit: " & ResultLine
    'In manual calculation the same value written again leaves the status
    'formulas to recalculate: the export brings them up to date itself, as a
    'run does, and writes the report (#930)
        Application.Calculation = xlCalculationManual
        MtmCell.Formula = SavedMtm
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", _
                       "export with a recalculation pending: " & ResultLine
        Application.Calculate
        Application.Calculation = xlCalculationAutomatic
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "export after the recalculation: " & ResultLine
        Set BankCell = TableCell(GetSheet(SH_BANK_NS), NamedRow(NM_BN_HEADER) + 1, BN_ID)
        SavedBank = BankCell.Formula
        BankCell.Value = "NEW-AFTER-RUN"
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED" And InStr(ResultLine, SH_BANK_NS) > 0, _
                       "export with bank figures entered after the run: " & ResultLine
        ResultLine = M_Main.RunSACCR_Silent()
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "export with a reconciliation: " & ResultLine
        TEST_Kit.Check InStr(FileText(SecondFile), vbCrLf & "RUN;reconciliation_scale;") > 0, "settings of the reconciliation missing"
        BankCell.Formula = SavedBank
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED" And InStr(ResultLine, SH_BANK_NS) > 0, _
                       "export after every bank figure was removed: " & ResultLine

'------------------------------------------------------------------------------
' REFUSE AN EDITED OUTPUT
'------------------------------------------------------------------------------
        ResultLine = M_Main.RunSACCR_Silent()
        Set OutputCell = TableCell(GetSheet(SH_RESULTS), OutputFirstRow(SH_RESULTS), RS_EAD)
        SavedOutput = OutputCell.Value2
        OutputCell.Value2 = ToDbl(SavedOutput, 0#) + 1#
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED" And InStr(ResultLine, "output cell") > 0, _
                       "export after an output cell was edited: " & ResultLine
        OutputCell.Value2 = SavedOutput
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "export after restoring the output cell: " & ResultLine

'------------------------------------------------------------------------------
' EXPORT A CURRENCY ADDED BELOW THE FX TABLE
'------------------------------------------------------------------------------
    'The template asks for new currencies directly below the last row,
    'outside the range of the name FX_Table; the run reads them, so the
    'report must list them.
        Set ParamsSheet = GetSheet(SH_PARAMS)
        FxColumn = NamedTableCol(NM_FX_TABLE)
        FxRow = NamedRow(NM_FX_TABLE) + 1
        Do While Not IsBlankCell(TableCell(ParamsSheet, FxRow, FxColumn).Value)
            FxRow = FxRow + 1
        Loop
        Set FxCells = TableRange(ParamsSheet, FxRow, FxColumn, FxRow, FxColumn + 2)
        SavedFx = FxCells.Formula
        FxCells.Value = Array("ZZX", "Test currency", 2)
        ResultLine = M_Main.RunSACCR_Silent()
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check InStr(FileText(SecondFile), vbCrLf & "FX_TABLE;ZZX;Test currency;2" & vbCrLf) > 0, _
                       "a currency added below the FX table is missing from the report: " & ResultLine
        FxCells.Formula = SavedFx
        ResultLine = M_Main.RunSACCR_Silent()

'------------------------------------------------------------------------------
' EXPORT A CLOSING DAY BELOW A BLANK ROW OF THE HOLIDAY TABLE
'------------------------------------------------------------------------------
    'The engine reads all the rows of the table, also after a blank one
    '(#721), so the report lists the header and every closing day.
        Set HolidayCells = TableRange(ParamsSheet, NamedRow(NM_HOLIDAY_TABLE) + 3, NamedTableCol(NM_HOLIDAY_TABLE), _
                                      NamedRow(NM_HOLIDAY_TABLE) + 3, NamedTableCol(NM_HOLIDAY_TABLE) + 1)
        SavedHoliday = HolidayCells.Formula
        HolidayCells.Value = Array(46364#, "Test closing day")
        ResultLine = M_Main.RunSACCR_Silent()
        ResultLine = M_Main.ExportEvidence_Silent(SecondFile)
        TEST_Kit.Check InStr(FileText(SecondFile), vbCrLf & "HOLIDAY_TABLE;Bank Holiday;Description" & vbCrLf) > 0, _
                       "the header of the holiday table is missing from the report: " & ResultLine
        TEST_Kit.Check InStr(FileText(SecondFile), vbCrLf & "HOLIDAY_TABLE;46364;Test closing day" & vbCrLf) > 0, _
                       "a closing day below a blank row is missing from the report: " & ResultLine
        HolidayCells.Formula = SavedHoliday
        ResultLine = M_Main.RunSACCR_Silent()

'------------------------------------------------------------------------------
' CLEAN UP
'------------------------------------------------------------------------------
        BankSets.Formula = SavedSets
        BankLegs.Formula = SavedLegs
        RemoveFile FirstFile
        RemoveFile SecondFile
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        Application.Calculation = xlCalculationAutomatic
        RestoreCell MtmCell, SavedMtm
        RestoreCell BankCell, SavedBank
        If Not OutputCell Is Nothing Then
            OutputCell.Value2 = SavedOutput
        End If
        If Not FxCells Is Nothing Then
            FxCells.Formula = SavedFx
        End If
        If Not HolidayCells Is Nothing Then
            HolidayCells.Formula = SavedHoliday
        End If
        If Not BankSets Is Nothing Then
            BankSets.Formula = SavedSets
        End If
        If Not BankLegs Is Nothing Then
            BankLegs.Formula = SavedLegs
        End If
        RemoveFile FirstFile
        RemoveFile SecondFile

End Sub


Private Sub CaseExportReplaceFailure()
'
'==============================================================================
' PURPOSE
'   A report that cannot be written or cannot replace the older one leaves
'   the older file as it was, byte for byte and still hidden, and no file
'   beside it: with a failure injected before the new file is opened,
'   while it is written and while the older file is replaced, and with a
'   read-only older file (#312). Without a failure the report replaces
'   the older file.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TempFolder    As String     'Folder for the test file
    Dim TargetFile    As String     'The report's file
    Dim OlderText     As String     'Content of the older file
    Dim ResultLine    As String     'Result line
    Dim Faults        As Variant    'Injected failures
    Dim Fault         As Variant    'One of them
    Dim ErrorNumber   As Long       'Error raised by the export
    Dim FileNumber    As Integer    'File number of the older file

'------------------------------------------------------------------------------
' WRITE AN OLDER FILE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "export.replace-failure"
        M_Main.gSilent = True
        TempFolder = Environ$("TEMP")
        If Len(TempFolder) = 0 Then
            TempFolder = ThisWorkbook.Path
        End If
        TargetFile = TempFolder & Application.PathSeparator & "K-SACCR_evidence_test_c.csv"
        RemoveFile TargetFile
        OlderText = "An older report" & vbCrLf
        FileNumber = FreeFile
        Open TargetFile For Output As #FileNumber
        Print #FileNumber, "An older report"
        Close #FileNumber
        SetAttr TargetFile, vbHidden
        ResultLine = M_Main.RunSACCR_Silent()

'------------------------------------------------------------------------------
' FAIL AND KEEP THE OLDER FILE
'------------------------------------------------------------------------------
        Faults = Array("evidence-open", "evidence-write", "evidence-replace")
        For Each Fault In Faults
            M_Main.gTestFault = CStr(Fault)
            ErrorNumber = 0
            On Error Resume Next
            ResultLine = M_Main.ExportEvidence_Silent(TargetFile)
            ErrorNumber = Err.Number
            On Error GoTo Unexpected
            M_Main.gTestFault = ""
            TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT, Fault & ": error " & ErrorNumber
            TEST_Kit.Check FileText(TargetFile) = OlderText, Fault & ": the older file changed"
            TEST_Kit.Check (GetAttr(TargetFile) And vbHidden) <> 0, Fault & ": the older file is no longer hidden"
            TEST_Kit.Check Len(Dir$(TargetFile & ".saccr-*", vbHidden Or vbSystem)) = 0, Fault & ": a file was left beside it"
        Next Fault
        SetAttr TargetFile, vbReadOnly
        ErrorNumber = 0
        On Error Resume Next
        ResultLine = M_Main.ExportEvidence_Silent(TargetFile)
        ErrorNumber = Err.Number
        On Error GoTo Unexpected
        SetAttr TargetFile, vbNormal
        TEST_Kit.Check ErrorNumber = ERR_EXPORT_WRITE, "read-only file: error " & ErrorNumber
        TEST_Kit.Check FileText(TargetFile) = OlderText, "read-only file: it changed"
        TEST_Kit.Check Len(Dir$(TargetFile & ".saccr-*", vbHidden Or vbSystem)) = 0, "read-only file: a file was left beside it"

'------------------------------------------------------------------------------
' REPLACE IT WITHOUT A FAILURE
'------------------------------------------------------------------------------
        ResultLine = M_Main.ExportEvidence_Silent(TargetFile)
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "export without a failure: " & ResultLine
        TEST_Kit.Check Left$(FileText(TargetFile), 29) = "RUN;format;K-SACCR evidence 1", "the report did not replace the older file"
        TEST_Kit.Check Len(Dir$(TargetFile & ".saccr-*", vbHidden Or vbSystem)) = 0, "a file was left beside the report"

'------------------------------------------------------------------------------
' CLEAN UP
'------------------------------------------------------------------------------
        RemoveFile TargetFile
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        M_Main.gTestFault = ""
        On Error Resume Next
        SetAttr TargetFile, vbNormal
        RemoveFile TargetFile

End Sub


Private Sub CaseExportCsvTemplates()
'
'==============================================================================
' PURPOSE
'   The blank CSV templates of the input contract (#206): each export
'   writes the header line and a line feed, byte for byte, replaces an
'   older file, and leaves the older file as it was, with no file beside
'   it, when the write fails. An unknown kind is refused and writes
'   nothing.
'
' UPDATED
'   2026-10-23
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TempFolder    As String     'Folder for the test files
    Dim TargetFile    As String     'The template's file
    Dim OlderText     As String     'Content of the older file
    Dim Expected      As String     'The template's bytes, one character each
    Dim ResultLine    As String     'Result line
    Dim Kinds         As Variant    'Template kinds
    Dim Kind          As Variant    'One of them
    Dim ErrorNumber   As Long       'Error raised by the export
    Dim FileNumber    As Integer    'File number of the older file

'------------------------------------------------------------------------------
' EXPORT EACH TEMPLATE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "export.csv-templates"
        M_Main.gSilent = True
        TempFolder = Environ$("TEMP")
        If Len(TempFolder) = 0 Then
            TempFolder = ThisWorkbook.Path
        End If
        Kinds = Array("NettingSets", "Trades", "BankNettingSets", "BankTrades", "RunHistory", _
            "ResultsHistory")
        For Each Kind In Kinds
            TargetFile = TempFolder & Application.PathSeparator & "K-SACCR_template_test_" & Kind & ".csv"
            Select Case Kind
                Case "NettingSets"
                    Expected = CSV_NS_HEADER & vbLf
                Case "Trades"
                    Expected = CSV_TR_HEADER & vbLf
                Case "BankNettingSets"
                    Expected = CSV_BN_HEADER & vbLf
                Case "RunHistory"
                    Expected = CSV_RH_HEADER & vbLf
                Case "ResultsHistory"
                    Expected = CSV_HD_HEADER & vbLf
                Case Else
                    Expected = CSV_BT_HEADER & vbLf
            End Select
            RemoveFile TargetFile
            OlderText = "An older file" & vbCrLf
            FileNumber = FreeFile
            Open TargetFile For Output As #FileNumber
            Print #FileNumber, "An older file"
            Close #FileNumber

            M_Main.gTestFault = "evidence-write"
            ErrorNumber = 0
            On Error Resume Next
            ResultLine = M_Main.ExportCsvTemplate_Silent(CStr(Kind), TargetFile)
            ErrorNumber = Err.Number
            On Error GoTo Unexpected
            M_Main.gTestFault = ""
            TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT, Kind & " with a failure: error " & ErrorNumber
            TEST_Kit.Check FileText(TargetFile) = OlderText, Kind & " with a failure: the older file changed"
            TEST_Kit.Check Len(Dir$(TargetFile & ".saccr-*", vbHidden Or vbSystem)) = 0, Kind & " with a failure: a file was left beside it"

            ResultLine = M_Main.ExportCsvTemplate_Silent(CStr(Kind), TargetFile)
            TEST_Kit.Check ResultLine = "RESULT=OK; file=" & TargetFile, Kind & ": " & ResultLine
            TEST_Kit.Check FileText(TargetFile) = Expected, Kind & ": the file is not the header line and a line feed"
            ResultLine = M_Main.ExportCsvTemplate_Silent(CStr(Kind), TargetFile)
            TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", Kind & " exported again: " & ResultLine
            TEST_Kit.Check FileText(TargetFile) = Expected, Kind & " exported again: the file changed"
            TEST_Kit.Check Len(Dir$(TargetFile & ".saccr-*", vbHidden Or vbSystem)) = 0, Kind & ": a file was left beside the template"
            RemoveFile TargetFile
        Next Kind

'------------------------------------------------------------------------------
' REFUSE AN UNKNOWN KIND
'------------------------------------------------------------------------------
        TargetFile = TempFolder & Application.PathSeparator & "K-SACCR_template_test_Other.csv"
        RemoveFile TargetFile
        ResultLine = M_Main.ExportCsvTemplate_Silent("Other", TargetFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED", "unknown kind: " & ResultLine
        TEST_Kit.Check Len(Dir$(TargetFile, vbHidden Or vbSystem)) = 0, "unknown kind: a file was written"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        M_Main.gTestFault = ""
        On Error Resume Next
        RemoveFile TargetFile

End Sub


'------------------------------------------------------------------------------
'                              BANK IMPORT CASES
'------------------------------------------------------------------------------

Private Sub CaseBankImport()
'
'==============================================================================
'                               CaseBankImport
'------------------------------------------------------------------------------
' PURPOSE
'   The CSV import of BankNettingSets (#718): the figures of a file that
'   follows the contract give the same Reconciliation rows as the same
'   figures typed, an identifier keeps its leading zeros, a file that does
'   not follow the contract, has too many records or has none changes
'   nothing, a failure while writing puts the sheet back, and a sheet with
'   figures is replaced only on request.
'
' UPDATED
'   2026-11-20
'==============================================================================
'

    Dim BankSheet       As Worksheet    'BankNettingSets
    Dim ReconSheet      As Worksheet    'Reconciliation
    Dim ResultsSheet    As Worksheet    'Results
    Dim FirstRow        As Long         'First bank row
    Dim SavedTable      As Variant      'Bank table formulas, first 50 rows
    Dim SavedSettings   As Variant      'Settings formulas, (scale, abs, rel)
    Dim ResultLine      As String       'Result line of a run or an import
    Dim ValidRow        As Long         'Results row of the first VALID netting set
    Dim ValidSetId      As String       'Its ID
    Dim RegimeCode      As String       'Its regime
    Dim EadText         As String       'Its EAD, as a file writes it
    Dim RcText          As String       'The bank's RC, as a file writes it
    Dim TypedRows       As Variant      'Reconciliation rows of the typed figures
    Dim Before          As Variant      'The bank table before an import that must change nothing
    Dim CsvFile         As String       'The file
    Dim Lines()         As String       'Its lines
    Dim ErrorNumber     As Long         'Error raised by an import
    Dim i               As Long         'Row

        On Error GoTo Unexpected
        TEST_Kit.BeginCase "import.bank-netting-sets-csv"
        Application.Calculation = xlCalculationAutomatic
        M_Main.gSilent = True
        Set BankSheet = GetSheet(SH_BANK_NS)
        Set ReconSheet = GetSheet(SH_RECON)
        Set ResultsSheet = GetSheet(SH_RESULTS)
        FirstRow = NamedRow(NM_BN_HEADER) + 1
        SavedTable = TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BN_NCOLS).Formula
        SavedSettings = Array(NamedCell(NM_BN_SCALE).Formula, NamedCell(NM_BN_ABSTOL).Formula, _
                         NamedCell(NM_BN_RELTOL).Formula)
        CsvFile = BankTestFile("NettingSets")

    'The figures typed: the first VALID netting set with its EAD as on Results
    '(MATCH) and an RC ten percent higher plus 100 (DIFFERENCE), and an ID
    'that Results does not have.
        TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BN_NCOLS).ClearContents
        ResultLine = M_Main.RunSACCR_Silent()
        For i = LastDataRow(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_ID) To OutputFirstRow(SH_RESULTS) Step -1
            If SafeStr(TableCell(ResultsSheet, i, RS_STATUS_COL).Value) = "VALID" Then
                ValidRow = i
            End If
        Next i
        TEST_Kit.Check ValidRow > 0, "no VALID netting set on Results: build the workbook from the template"
        ValidSetId = SafeStr(TableCell(ResultsSheet, ValidRow, RS_ID).Value)
        RegimeCode = SafeStr(TableCell(ResultsSheet, ValidRow, RS_REGIME).Value)
        EadText = Trim$(Str$(TableCell(ResultsSheet, ValidRow, RS_EAD).Value2))
        RcText = Trim$(Str$(TableCell(ResultsSheet, ValidRow, RS_RC).Value2 * 1.1 + 100))
        NamedCell(NM_BN_SCALE).Value = 1
        NamedCell(NM_BN_ABSTOL).Value = 1
        NamedCell(NM_BN_RELTOL).Value = 0.0001
        TableCell(BankSheet, FirstRow, BN_ID).Value = ValidSetId
        TableCell(BankSheet, FirstRow, BN_REGIME).Value = RegimeCode
        TableCell(BankSheet, FirstRow, BN_EAD).Value = Val(EadText)
        TableCell(BankSheet, FirstRow, BN_EAD + 1).Value = Val(RcText)
        TableCell(BankSheet, FirstRow + 1, BN_ID).Value = "NOT-ON-RESULTS"
        TableCell(BankSheet, FirstRow + 1, BN_REGIME).Value = RegimeCode
        TableCell(BankSheet, FirstRow + 1, BN_EAD).Value = 1000
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=DONE;") > 0, "run with typed figures: " & ResultLine
        TypedRows = ReconciliationRows(ReconSheet)

    'The same figures in a file replace the typed ones only on request.
        ReDim Lines(1 To 3)
        Lines(1) = CSV_BN_HEADER
        Lines(2) = BankNsLine(ValidSetId, RegimeCode, EadText, RcText, "", "from a file")
        Lines(3) = BankNsLine("NOT-ON-RESULTS", RegimeCode, "1000", "", "", "")
        WriteBankTestFile CsvFile, Lines
        Before = TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BN_NCOLS).Formula
        ResultLine = M_Main.ImportBankCsv_Silent("BankNettingSets", CsvFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED", "import onto a sheet with figures: " & ResultLine
        TEST_Kit.Check SameBlock(Before, TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BN_NCOLS).Formula), _
                       "a refused import changed the sheet"
        ResultLine = M_Main.ImportBankCsv_Silent("BankNettingSets", CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 27) = "RESULT=LOADED; records=2; f", "import with replacement: " & ResultLine
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(ResultLine, "; reconciliation=DONE;") > 0, "run with imported figures: " & ResultLine
        TEST_Kit.Check SameReconciliation(TypedRows, ReconciliationRows(ReconSheet)), _
                       "imported figures give other Reconciliation rows than the same figures typed"
        TEST_Kit.Check RowCount(ReconciliationRows(ReconSheet)) = RowCount(TypedRows), "number of Reconciliation rows"

    'An identifier keeps its leading zeros, a figure is a number, and a blank
    'figure is an empty cell.
        ReDim Lines(1 To 2)
        Lines(1) = CSV_BN_HEADER
        Lines(2) = BankNsLine("00731", "CRR", "1250000.5", "", "0.5", "Leading zeros; ""quoted""")
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportBankCsv_Silent("BankNettingSets", CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 27) = "RESULT=LOADED; records=1; f", "import of one record: " & ResultLine
        TEST_Kit.Check SafeStr(TableCell(BankSheet, FirstRow, BN_ID).Value2) = "00731", "ID: " & SafeStr(TableCell(BankSheet, FirstRow, BN_ID).Value2)
        TEST_Kit.Check VarType(TableCell(BankSheet, FirstRow, BN_ID).Value2) = vbString, "the ID is not text"
        TEST_Kit.Check VarType(TableCell(BankSheet, FirstRow, BN_EAD).Value2) = vbDouble, "the EAD is not a number"
        TEST_Kit.Check Abs(TableCell(BankSheet, FirstRow, BN_EAD).Value2 - 1250000.5) < TOL, "EAD: " & SafeStr(TableCell(BankSheet, FirstRow, BN_EAD).Value2)
        TEST_Kit.Check IsEmpty(TableCell(BankSheet, FirstRow, BN_EAD + 1).Value2), "a blank figure is not an empty cell"
        TEST_Kit.Check Abs(TableCell(BankSheet, FirstRow, BN_MULT).Value2 - 0.5) < TOL, "multiplier"
        TEST_Kit.Check IsEmpty(TableCell(BankSheet, FirstRow + 1, BN_ID).Value2), "the second row of the first load was not cleared"

    'A file longer than the rows the template formats (200 here) is written
    'whole (#718): the last record is there, and a figure column has the
    'format of the first row.
        ReDim Lines(1 To 251)
        Lines(1) = CSV_BN_HEADER
        For i = 1 To 250
            Lines(i + 1) = BankNsLine("L" & Format$(i, "00000"), "CRR", CStr(i), "", "", "")
        Next i
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportBankCsv_Silent("BankNettingSets", CsvFile, True)
        TEST_Kit.Check InStr(ResultLine, "RESULT=LOADED; records=250;") = 1, "import of 250 records: " & ResultLine
        TEST_Kit.Check SafeStr(TableCell(BankSheet, FirstRow + 249, BN_ID).Value2) = "L00250" And _
                       TableCell(BankSheet, FirstRow + 249, BN_EAD).NumberFormat = TableCell(BankSheet, FirstRow, BN_EAD).NumberFormat, _
                       "the last of 250 records: " & SafeStr(TableCell(BankSheet, FirstRow + 249, BN_ID).Value2)
        TableRange(BankSheet, FirstRow, 1, FirstRow + 249, BN_NCOLS).ClearContents

    'A file that does not follow the contract, one with more records than the
    'contract allows and one without a record change nothing.
        Before = TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BN_NCOLS).Formula
        ReDim Lines(1 To 2)
        Lines(1) = CSV_BN_HEADER
        Lines(2) = BankNsLine("NS-9", "EUR", "5", "", "", "")
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportBankCsv_Silent("BankNettingSets", CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 15) = "RESULT=REJECTED" And InStr(ResultLine, "CSV-ALLOWED") > 0, "regime EUR: " & ResultLine
        ReDim Lines(1 To 10002)
        Lines(1) = CSV_BN_HEADER
        For i = 1 To 10001
            Lines(i + 1) = BankNsLine("NS-" & i, "CRR", "1", "", "", "")
        Next i
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportBankCsv_Silent("BankNettingSets", CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 15) = "RESULT=REJECTED" And InStr(ResultLine, "CSV-TOO-MANY-RECORDS") > 0, _
                       "10001 records: " & ResultLine
        ReDim Lines(1 To 1)
        Lines(1) = CSV_BN_HEADER
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportBankCsv_Silent("BankNettingSets", CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED" And InStr(ResultLine, "no record") > 0, "header only: " & ResultLine
        TEST_Kit.Check SameBlock(Before, TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BN_NCOLS).Formula), _
                       "a rejected or refused import changed the sheet"

    'A failure while the sheet is written puts it back, with the settings.
        ReDim Lines(1 To 2)
        Lines(1) = CSV_BN_HEADER
        Lines(2) = BankNsLine("NS-1", "CRR", "7", "", "", "")
        WriteBankTestFile CsvFile, Lines
        M_Main.gTestFault = "bank-write"
        ErrorNumber = 0
        On Error Resume Next
        ResultLine = M_Main.ImportBankCsv_Silent("BankNettingSets", CsvFile, True)
        ErrorNumber = Err.Number
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT, "import with a write failure: error " & ErrorNumber
        TEST_Kit.Check SameBlock(Before, TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BN_NCOLS).Formula), _
                       "the sheet was not put back after a write failure"
        TEST_Kit.Check Application.EnableEvents, "events are off after a write failure"

    'A kind that is not a bank file is an error.
        ErrorNumber = 0
        On Error Resume Next
        ResultLine = M_Main.ImportBankCsv_Silent("Trades", CsvFile, True)
        ErrorNumber = Err.Number
        On Error GoTo Unexpected
        TEST_Kit.Check ErrorNumber = ERR_CSV_READ, "kind Trades: error " & ErrorNumber

        RemoveFile CsvFile
        RestoreBankTable BankSheet, FirstRow, BN_NCOLS, SavedTable, SavedSettings, NM_BN_SCALE, NM_BN_ABSTOL, NM_BN_RELTOL
        ResultLine = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(ResultLine, 9) = "RESULT=OK", "closing run: " & ResultLine
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        M_Main.gTestFault = ""
        On Error Resume Next
        RemoveFile CsvFile
        RestoreBankTable BankSheet, FirstRow, BN_NCOLS, SavedTable, SavedSettings, NM_BN_SCALE, NM_BN_ABSTOL, NM_BN_RELTOL

End Sub


Private Sub CaseBankTradesImport()
'
'==============================================================================
'                            CaseBankTradesImport
'------------------------------------------------------------------------------
' PURPOSE
'   The CSV import of BankTrades (#718): a trade ID keeps its leading zeros,
'   the figures are numbers and a blank one is an empty cell, and a file
'   that does not follow the contract or has more than 50,000 records changes
'   nothing.
'
' UPDATED
'   2026-11-20
'==============================================================================
'

    Dim BankSheet       As Worksheet    'BankTrades
    Dim FirstRow        As Long         'First bank row
    Dim SavedTable      As Variant      'Bank table formulas, first 50 rows
    Dim SavedSettings   As Variant      'Settings formulas, (scale, abs, rel)
    Dim ResultLine      As String       'Result line of an import
    Dim Before          As Variant      'The bank table before an import that must change nothing
    Dim CsvFile         As String       'The file
    Dim Lines()         As String       'Its lines
    Dim i               As Long         'Row

        On Error GoTo Unexpected
        TEST_Kit.BeginCase "import.bank-trades-csv"
        M_Main.gSilent = True
        Set BankSheet = GetSheet(SH_BANK_TR)
        FirstRow = NamedRow(NM_BT_HEADER) + 1
        SavedTable = TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BT_NCOLS).Formula
        SavedSettings = Array(NamedCell(NM_BT_SCALE).Formula, NamedCell(NM_BT_ABSTOL).Formula, _
                         NamedCell(NM_BT_RELTOL).Formula)
        CsvFile = BankTestFile("Trades")

        ReDim Lines(1 To 3)
        Lines(1) = CSV_BT_HEADER
        Lines(2) = BankTrLine("000245", "5000000", "", "3", "Leading zeros")
        Lines(3) = BankTrLine("TRD-101-IR", "1000000.25", "-1200000", "", "")
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportBankCsv_Silent("BankTrades", CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 27) = "RESULT=LOADED; records=2; f", "import: " & ResultLine
        TEST_Kit.Check SafeStr(TableCell(BankSheet, FirstRow, BT_ID).Value2) = "000245", "ID: " & SafeStr(TableCell(BankSheet, FirstRow, BT_ID).Value2)
        TEST_Kit.Check VarType(TableCell(BankSheet, FirstRow, BT_ID).Value2) = vbString, "the trade ID is not text"
        TEST_Kit.Check Abs(TableCell(BankSheet, FirstRow, BT_NOTIONAL).Value2 - 5000000) < TOL, "notional"
        TEST_Kit.Check IsEmpty(TableCell(BankSheet, FirstRow, BT_NOTIONAL + 1).Value2), "a blank MtM is not an empty cell"
        TEST_Kit.Check Abs(TableCell(BankSheet, FirstRow + 1, BT_NOTIONAL + 1).Value2 + 1200000) < TOL, "MtM"

        Before = TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BT_NCOLS).Formula
        ReDim Lines(1 To 2)
        Lines(1) = CSV_BT_HEADER
        Lines(2) = BankTrLine("T-1", "1.000.000", "", "", "")
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportBankCsv_Silent("BankTrades", CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 15) = "RESULT=REJECTED" And InStr(ResultLine, "CSV-TYPE") > 0, "notional 1.000.000: " & ResultLine
        ReDim Lines(1 To 50002)
        Lines(1) = CSV_BT_HEADER
        For i = 1 To 50001
            Lines(i + 1) = BankTrLine("T-" & i, "1", "", "", "")
        Next i
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportBankCsv_Silent("BankTrades", CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 15) = "RESULT=REJECTED" And InStr(ResultLine, "CSV-TOO-MANY-RECORDS") > 0, _
                       "50001 records: " & ResultLine
        TEST_Kit.Check SameBlock(Before, TableRange(BankSheet, FirstRow, 1, FirstRow + 49, BT_NCOLS).Formula), _
                       "a rejected import changed the sheet"

        RemoveFile CsvFile
        RestoreBankTable BankSheet, FirstRow, BT_NCOLS, SavedTable, SavedSettings, NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        RemoveFile CsvFile
        RestoreBankTable BankSheet, FirstRow, BT_NCOLS, SavedTable, SavedSettings, NM_BT_SCALE, NM_BT_ABSTOL, NM_BT_RELTOL

End Sub


Private Sub CaseRunHistoryRecord()
'
'==============================================================================
'                            CaseRunHistoryRecord
'------------------------------------------------------------------------------
' PURPOSE
'   Record run (#832): refused without current results; a current run
'   gives one RunHistory row per TOTAL row of Results, equal to its EAD,
'   RC and PFE, with the reporting date, the VALID netting sets, the legs
'   calculated in them and the run's input fingerprint; a row of the same
'   reporting date and regime is replaced only on request; a failure while
'   writing puts RunHistory back; results out of date are refused.
'
' UPDATED
'   2026-12-11
'==============================================================================
'

    Dim HistorySheet    As Worksheet    'RunHistory
    Dim ResultsSheet    As Worksheet    'Results
    Dim FirstRow        As Long         'First row of RunHistory
    Dim TotalRow        As Long         'First TOTAL row of Results
    Dim TotalCount      As Long         'TOTAL rows of Results
    Dim RegimeCode      As String       'Regime of the first TOTAL row
    Dim ResultLine      As String       'Result line of a run or a record
    Dim Before          As Variant      'RunHistory before a record that must change nothing
    Dim MtmCell         As Range        'MtM of the first trade, edited and restored
    Dim SavedFormula    As Variant      'Its formula
    Dim ErrorNumber     As Long         'Error raised by a record
    Dim RowIndex        As Long         'Row of Results

        On Error GoTo Unexpected
        TEST_Kit.BeginCase "history.record-run"
        Application.Calculation = xlCalculationAutomatic
        M_Main.gSilent = True
        M_Main.ProtectWorkbook
        Set HistorySheet = GetSheet(SH_RUN_HISTORY)
        Set ResultsSheet = GetSheet(SH_RESULTS)
        FirstRow = OutputFirstRow(SH_RUN_HISTORY)
        ClearHistory

    'Without results nothing is recorded.
        ResultLine = M_Main.ClearOutputs_Silent()
        ResultLine = M_Main.RecordRun_Silent()
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED", "record without results: " & ResultLine
        TEST_Kit.Check HistoryRowCount() = 0, "a refused record wrote " & HistoryRowCount() & " rows"

    'A current run gives one row per TOTAL row, in their order.
        ResultLine = M_Main.RunSACCR_Silent()
        TotalCount = CountTotals(ResultsSheet)
        For RowIndex = LastDataRow(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_ID) To OutputFirstRow(SH_RESULTS) Step -1
            If Left$(UTxt(TableCell(ResultsSheet, RowIndex, RS_ID).Value2), 6) = "TOTAL " Then
                TotalRow = RowIndex
            End If
        Next RowIndex
        RegimeCode = UTxt(TableCell(ResultsSheet, TotalRow, RS_REGIME).Value2)
        ResultLine = M_Main.RecordRun_Silent()
        TEST_Kit.Check Left$(ResultLine, 16) = "RESULT=RECORDED;", "record of a current run: " & ResultLine
        TEST_Kit.Check TotalCount > 0 And HistoryRowCount() = TotalCount, _
                       "rows recorded: " & HistoryRowCount() & ", TOTAL rows: " & TotalCount

    'The first row is the first TOTAL row of Results.
        TEST_Kit.Check TableCell(HistorySheet, FirstRow, RH_DATE).Value2 = ToSerial(NamedCell(PRM_ASOF).Value2), _
                       "reference date: " & TableCell(HistorySheet, FirstRow, RH_DATE).Value2
        TEST_Kit.Check SafeStr(TableCell(HistorySheet, FirstRow, RH_REGIME).Value2) = RegimeCode, _
                       "regime: " & SafeStr(TableCell(HistorySheet, FirstRow, RH_REGIME).Value2) & ", expected " & RegimeCode
        TEST_Kit.Check TableCell(HistorySheet, FirstRow, RH_EAD).Value2 = TableCell(ResultsSheet, TotalRow, RS_EAD).Value2, _
                       "EAD: " & TableCell(HistorySheet, FirstRow, RH_EAD).Value2
        TEST_Kit.Check TableCell(HistorySheet, FirstRow, RH_RC).Value2 = TableCell(ResultsSheet, TotalRow, RS_RC).Value2, _
                       "RC: " & TableCell(HistorySheet, FirstRow, RH_RC).Value2
        TEST_Kit.Check TableCell(HistorySheet, FirstRow, RH_PFE).Value2 = TableCell(ResultsSheet, TotalRow, RS_PFE).Value2, _
                       "PFE: " & TableCell(HistorySheet, FirstRow, RH_PFE).Value2
        TEST_Kit.Check TableCell(HistorySheet, FirstRow, RH_SETS).Value2 = ValidSetCount(RegimeCode), _
                       "netting sets: " & TableCell(HistorySheet, FirstRow, RH_SETS).Value2 & ", expected " & ValidSetCount(RegimeCode)
        TEST_Kit.Check TableCell(HistorySheet, FirstRow, RH_LEGS).Value2 = CalculatedLegCount(RegimeCode), _
                       "trade legs: " & TableCell(HistorySheet, FirstRow, RH_LEGS).Value2 & ", expected " & CalculatedLegCount(RegimeCode)
        TEST_Kit.Check SafeStr(TableCell(HistorySheet, FirstRow, RH_FINGERPRINT).Value2) = CORE_Engine.LastRunInputs() And _
                       CORE_Engine.LastRunInputs() = CORE_Engine.InputFingerprint(), _
                       "fingerprint: " & SafeStr(TableCell(HistorySheet, FirstRow, RH_FINGERPRINT).Value2)
        TEST_Kit.Check SafeStr(TableCell(HistorySheet, FirstRow, RH_SOURCE).Value2) = RH_RECORDED_SOURCE And _
                       Len(SafeStr(TableCell(HistorySheet, FirstRow, RH_SOURCE_FILE).Value2)) = 0, _
                       "source: " & SafeStr(TableCell(HistorySheet, FirstRow, RH_SOURCE).Value2)

    'The same reference date and regime are replaced only on request.
        Before = HistoryBlock()
        ResultLine = M_Main.RecordRun_Silent()
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED", "record of the same key: " & ResultLine
        TEST_Kit.Check SameBlock(Before, HistoryBlock()), "a refused record changed RunHistory"
        ResultLine = M_Main.RecordRun_Silent(True)
        TEST_Kit.Check InStr(ResultLine, "; replaced=" & TotalCount & ";") > 0, "record replacing the same key: " & ResultLine
        TEST_Kit.Check HistoryRowCount() = TotalCount, "rows after the replacement: " & HistoryRowCount()

    'A failure while writing puts RunHistory back.
        Before = HistoryBlock()
        M_Main.gTestFault = "history-write"
        ErrorNumber = 0
        On Error Resume Next
        ResultLine = M_Main.RecordRun_Silent(True)
        ErrorNumber = Err.Number
        On Error GoTo Unexpected
        M_Main.gTestFault = vbNullString
        TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT, "record with a failure: error " & ErrorNumber
        TEST_Kit.Check SameBlock(Before, HistoryBlock()), "a failed record did not put RunHistory back"

    'Results out of date are not recorded.
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        SavedFormula = MtmCell.Formula
        MtmCell.Value = ToDbl(MtmCell.Value, 0#) + 1#
        ResultLine = M_Main.RecordRun_Silent(True)
        MtmCell.Formula = SavedFormula
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED", "record of results out of date: " & ResultLine
        ClearHistory
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        M_Main.gTestFault = vbNullString
        On Error Resume Next
        If Not MtmCell Is Nothing Then MtmCell.Formula = SavedFormula
        ClearHistory

End Sub


Private Sub CaseRunHistoryFile()
'
'==============================================================================
'                             CaseRunHistoryFile
'------------------------------------------------------------------------------
' PURPOSE
'   The RunHistory file (#832): the export follows the CSV contract and is
'   read back as it was recorded, an import replaces the rows only on
'   request and marks them IMPORTED with the file's name, a file that does
'   not follow the contract changes nothing, counts beyond the range of a
'   Long are exported as they were imported, and a RunHistory without rows
'   is not exported.
'
' UPDATED
'   2026-12-11
'==============================================================================
'

    Dim TotalCount      As Long         'TOTAL rows of Results
    Dim ResultLine      As String       'Result line
    Dim Recorded        As Variant      'RunHistory as recorded
    Dim Imported        As Variant      'RunHistory as imported
    Dim Before          As Variant      'RunHistory before an import that must change nothing
    Dim CsvFile         As String       'The file
    Dim FileName        As String       'Its name
    Dim FileLines       As Variant      'Its lines
    Dim Fields          As Variant      'Fields of its first record
    Dim Lines()         As String       'Lines of a file that does not follow the contract
    Dim SameValues      As Boolean      'Imported rows equal the recorded ones
    Dim RowIndex        As Long         'Row
    Dim ColumnIndex     As Long         'Column

        On Error GoTo Unexpected
        TEST_Kit.BeginCase "history.export-import"
        Application.Calculation = xlCalculationAutomatic
        M_Main.gSilent = True
        M_Main.ProtectWorkbook
        CsvFile = BankTestFile("RunHistory")
        FileName = Mid$(CsvFile, InStrRev(CsvFile, Application.PathSeparator) + 1)
        RemoveFile CsvFile
        ClearHistory
        ResultLine = M_Main.RunSACCR_Silent()
        TotalCount = CountTotals(GetSheet(SH_RESULTS))
        ResultLine = M_Main.RecordRun_Silent()
        Recorded = HistoryBlock()

    'The export: the header line of the contract, then one line per row.
        ResultLine = M_Main.ExportRunHistory_Silent(CsvFile)
        TEST_Kit.Check ResultLine = "RESULT=OK; records=" & TotalCount & "; file=" & CsvFile, "export: " & ResultLine
        FileLines = Split(FileText(CsvFile), vbLf)
        TEST_Kit.Check FileLines(0) = CSV_RH_HEADER, "header line: " & FileLines(0)
        TEST_Kit.Check UBound(FileLines) = TotalCount + 1 And Len(FileLines(UBound(FileLines))) = 0, _
                       "lines after the header, each ended by a line feed: " & UBound(FileLines)
        Fields = Split(FileLines(1), CSV_DELIMITER)
        TEST_Kit.Check Fields(0) = CORE_Export.ReportDateText(Recorded(1, RH_DATE)) And _
                       Fields(RH_FINGERPRINT - 1) = CORE_Engine.LastRunInputs(), "first record: " & FileLines(1)
        ResultLine = M_Main.ReadCsv_Silent("RunHistory", CsvFile)
        TEST_Kit.Check Left$(ResultLine, Len("RESULT=ACCEPTED; records=" & TotalCount & ";")) = _
                       "RESULT=ACCEPTED; records=" & TotalCount & ";", "the exported file read back: " & ResultLine

    'The import replaces the rows only on request, with the values recorded.
        ResultLine = M_Main.ImportRunHistory_Silent(CsvFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED", "import onto a sheet with rows: " & ResultLine
        ResultLine = M_Main.ImportRunHistory_Silent(CsvFile, True)
        TEST_Kit.Check ResultLine = "RESULT=LOADED; records=" & TotalCount & "; file=" & CsvFile, "import: " & ResultLine
        Imported = HistoryBlock()
        SameValues = True
        For RowIndex = 1 To TotalCount
            For ColumnIndex = 1 To RH_NCOLS
                Select Case ColumnIndex
                    Case RH_REGIME, RH_FINGERPRINT
                        If SafeStr(Imported(RowIndex, ColumnIndex)) <> SafeStr(Recorded(RowIndex, ColumnIndex)) Then
                            SameValues = False
                        End If
                    Case Else
                        If Abs(ToDbl(Imported(RowIndex, ColumnIndex), -1#) - ToDbl(Recorded(RowIndex, ColumnIndex), -2#)) > _
                           TOL * (1# + Abs(ToDbl(Recorded(RowIndex, ColumnIndex), 0#))) Then
                            SameValues = False
                        End If
                End Select
            Next ColumnIndex
        Next RowIndex
        TEST_Kit.Check SameValues, "the imported rows are not the recorded ones"
        TEST_Kit.Check SafeStr(Imported(1, RH_SOURCE)) = RH_IMPORTED_SOURCE And _
                       SafeStr(Imported(1, RH_SOURCE_FILE)) = FileName, _
                       "source: " & SafeStr(Imported(1, RH_SOURCE)) & " " & SafeStr(Imported(1, RH_SOURCE_FILE))

    'Counts beyond the range of a Long are exported as they were imported.
        ReDim Lines(1 To 2)
        Lines(1) = CSV_RH_HEADER
        Lines(2) = "2026-12-31;BCBS;1;1;1;2147483648;999999999999999;0A1B2C3D;2027-01-04 17:40:12"
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportRunHistory_Silent(CsvFile, True)
        RemoveFile CsvFile
        ResultLine = M_Main.ExportRunHistory_Silent(CsvFile)
        TEST_Kit.Check ResultLine = "RESULT=OK; records=1; file=" & CsvFile And _
                       Split(FileText(CsvFile), vbLf)(1) = Lines(2), "counts beyond a Long: " & ResultLine

    'A file that does not follow the contract changes nothing.
        ReDim Lines(1 To 2)
        Lines(1) = CSV_RH_HEADER
        Lines(2) = "2026-12-31;EU;1;1;1;1;1;0A1B2C3D;2027-01-04 17:40:12"
        WriteBankTestFile CsvFile, Lines
        Before = HistoryBlock()
        ResultLine = M_Main.ImportRunHistory_Silent(CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 15) = "RESULT=REJECTED", "import of a regime EU: " & ResultLine
        TEST_Kit.Check SameBlock(Before, HistoryBlock()), "a rejected import changed RunHistory"

    'A RunHistory without rows is not exported.
        ClearHistory
        RemoveFile CsvFile
        ResultLine = M_Main.ExportRunHistory_Silent(CsvFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED" And Len(Dir$(CsvFile, vbHidden)) = 0, _
                       "export without rows: " & ResultLine
        RemoveFile CsvFile
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        RemoveFile CsvFile
        ClearHistory

End Sub


Private Sub CaseResultsHistoryRecord()
'
'==============================================================================
'                          CaseResultsHistoryRecord
'------------------------------------------------------------------------------
' PURPOSE
'   Record run writes ResultsHistory with RunHistory (#1011): one row per
'   VALID netting set and regime, whose EAD, RC and PFE add up to its
'   RunHistory row and whose number is that row's count of netting sets,
'   with the figures of Results and the category of the counterparty on
'   Counterparties; a record of the same reference date and regime is
'   refused without a request to replace, also when only ResultsHistory
'   holds it, and replaces both sheets on request; a failure while writing
'   and results out of date leave both sheets unchanged.
'
' UPDATED
'   2026-12-16
'==============================================================================
'

    Dim HistorySheet    As Worksheet    'RunHistory
    Dim DetailSheet     As Worksheet    'ResultsHistory
    Dim ResultsSheet    As Worksheet    'Results
    Dim FirstRow        As Long         'First row of ResultsHistory
    Dim TotalCount      As Long         'TOTAL rows of Results
    Dim DetailCount     As Long         'VALID netting sets of both regimes
    Dim ResultLine      As String       'Result line of a run or a record
    Dim Before          As Variant      'RunHistory before a record that must change nothing
    Dim DetailBefore    As Variant      'ResultsHistory before it
    Dim Totals          As Variant      'The rows of RunHistory
    Dim Detail          As Variant      'The rows of ResultsHistory
    Dim ResultRow       As Long         'Row of Results of the first netting set
    Dim MtmCell         As Range        'MtM of the first trade, edited and restored
    Dim SavedFormula    As Variant      'Its formula
    Dim ErrorNumber     As Long         'Error raised by a record
    Dim RowIndex        As Long         'Row

        On Error GoTo Unexpected
        TEST_Kit.BeginCase "history.results-record"
        Application.Calculation = xlCalculationAutomatic
        M_Main.gSilent = True
        M_Main.ProtectWorkbook
        Set HistorySheet = GetSheet(SH_RUN_HISTORY)
        Set DetailSheet = GetSheet(SH_RESULTS_HISTORY)
        Set ResultsSheet = GetSheet(SH_RESULTS)
        FirstRow = OutputFirstRow(SH_RESULTS_HISTORY)
        ClearHistory

    'A first record writes one row per VALID netting set and regime.
        ResultLine = M_Main.RunSACCR_Silent()
        TotalCount = CountTotals(ResultsSheet)
        DetailCount = ValidSetCount(RG_CRR) + ValidSetCount(RG_BCBS)
        ResultLine = M_Main.RecordRun_Silent()
        TEST_Kit.Check InStr(ResultLine, "RESULT=RECORDED; rows=" & TotalCount & "; detail=" & DetailCount & ";") = 1, _
                       "first record: " & ResultLine & ", expected " & DetailCount & " netting sets"
        TEST_Kit.Check DetailCount > 0 And DetailRowCount() = DetailCount, _
                       "ResultsHistory rows: " & DetailRowCount() & ", expected " & DetailCount

    'They add up to RunHistory, and the check of CORE_Reports says so.
        Totals = TableRange(HistorySheet, OutputFirstRow(SH_RUN_HISTORY), 1, _
                            OutputFirstRow(SH_RUN_HISTORY) + TotalCount - 1, RH_SHEET_COLS).Value2
        Detail = TableRange(DetailSheet, FirstRow, 1, FirstRow + DetailCount - 1, HD_SHEET_COLS).Value2
        ResultLine = CORE_Engine.ResultsHistoryCheck(Totals, TotalCount, Detail, DetailCount, True)
        TEST_Kit.Check Len(ResultLine) = 0, "the recorded rows do not add up to RunHistory: " & ResultLine

    'The first row is its netting set's row of Results, with its counterparty's category.
        For RowIndex = LastDataRow(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_ID) To OutputFirstRow(SH_RESULTS) Step -1
            If UTxt(TableCell(ResultsSheet, RowIndex, RS_ID).Value2) = UTxt(Detail(1, HD_SET)) And _
               UTxt(TableCell(ResultsSheet, RowIndex, RS_REGIME).Value2) = UTxt(Detail(1, HD_REGIME)) Then
                ResultRow = RowIndex
            End If
        Next RowIndex
        TEST_Kit.Check ResultRow > 0 And UTxt(TableCell(ResultsSheet, ResultRow, RS_STATUS_COL).Value2) = "VALID", _
                       "netting set of the first row: " & SafeStr(Detail(1, HD_SET))
        TEST_Kit.Check Detail(1, HD_DATE) = ToSerial(NamedCell(PRM_ASOF).Value2) And _
                       Abs(ToDbl(Detail(1, HD_EAD), -1#) - ToDbl(TableCell(ResultsSheet, ResultRow, RS_EAD).Value2, -2#)) <= TOL And _
                       Abs(ToDbl(Detail(1, HD_RC), -1#) - ToDbl(TableCell(ResultsSheet, ResultRow, RS_RC).Value2, -2#)) <= TOL And _
                       Abs(ToDbl(Detail(1, HD_ADDON_IR), -1#) - ToDbl(TableCell(ResultsSheet, ResultRow, RS_ADDON_IR).Value2, 0#)) <= TOL, _
                       "figures of the first row: EAD " & SafeStr(Detail(1, HD_EAD)) & ", RC " & SafeStr(Detail(1, HD_RC))
        TEST_Kit.Check SafeStr(Detail(1, HD_CATEGORY)) = ExpectedCategory(SafeStr(Detail(1, HD_SET))) And _
                       SafeStr(Detail(1, HD_MARGINED)) = UTxt(TableCell(ResultsSheet, ResultRow, RS_MARGINED).Value2), _
                       "category of the first row: " & SafeStr(Detail(1, HD_CATEGORY)) & ", expected " & _
                       ExpectedCategory(SafeStr(Detail(1, HD_SET)))
        TEST_Kit.Check SafeStr(Detail(1, HD_FINGERPRINT)) = CORE_Engine.LastRunInputs() And _
                       SafeStr(Detail(1, HD_SOURCE)) = RH_RECORDED_SOURCE And Len(SafeStr(Detail(1, HD_SOURCE_FILE))) = 0, _
                       "fingerprint and source: " & SafeStr(Detail(1, HD_FINGERPRINT)) & " " & SafeStr(Detail(1, HD_SOURCE))

    'The same reference date and regime are replaced only on request, on both sheets.
        Before = HistoryBlock()
        DetailBefore = DetailBlock()
        ResultLine = M_Main.RecordRun_Silent()
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED" And SameBlock(Before, HistoryBlock()) And _
                       SameBlock(DetailBefore, DetailBlock()), "a refused record changed a sheet: " & ResultLine
        ResultLine = M_Main.RecordRun_Silent(True)
        TEST_Kit.Check InStr(ResultLine, "; detail=" & DetailCount & "; replaced=" & TotalCount & ";") > 0 And _
                       DetailRowCount() = DetailCount, "record replacing the same key: " & ResultLine & ", rows " & DetailRowCount()

    'A key held only by ResultsHistory is not replaced without a request either.
        ClearRunHistoryOnly
        DetailBefore = DetailBlock()
        ResultLine = M_Main.RecordRun_Silent()
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED" And HistoryRowCount() = 0 And _
                       SameBlock(DetailBefore, DetailBlock()), "a key only on ResultsHistory: " & ResultLine
        ResultLine = M_Main.RecordRun_Silent(True)

    'A failure while writing puts both sheets back.
        Before = HistoryBlock()
        DetailBefore = DetailBlock()
        M_Main.gTestFault = "history-write"
        ErrorNumber = 0
        On Error Resume Next
        ResultLine = M_Main.RecordRun_Silent(True)
        ErrorNumber = Err.Number
        On Error GoTo Unexpected
        M_Main.gTestFault = vbNullString
        TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT And SameBlock(Before, HistoryBlock()) And _
                       SameBlock(DetailBefore, DetailBlock()), "a failed record did not put both sheets back: error " & ErrorNumber

    'Results out of date change neither sheet.
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        SavedFormula = MtmCell.Formula
        MtmCell.Value = ToDbl(MtmCell.Value, 0#) + 1#
        ResultLine = M_Main.RecordRun_Silent(True)
        MtmCell.Formula = SavedFormula
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED" And SameBlock(Before, HistoryBlock()) And _
                       SameBlock(DetailBefore, DetailBlock()), "record of results out of date: " & ResultLine
        ClearHistory
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        M_Main.gTestFault = vbNullString
        On Error Resume Next
        If Not MtmCell Is Nothing Then MtmCell.Formula = SavedFormula
        ClearHistory

End Sub


Private Sub CaseResultsHistoryCheck()
'
'==============================================================================
'                           CaseResultsHistoryCheck
'------------------------------------------------------------------------------
' PURPOSE
'   The check of ResultsHistory against RunHistory (#1011,
'   CORE_Engine.ResultsHistoryCheck) on synthetic rows: rows that add up
'   agree, within 0.01 or 1E-9 of a large total; an EAD, a PFE or a count
'   that does not, and a row without a RunHistory row, are named; a
'   RunHistory row without detail is required only by Record run.
'
' UPDATED
'   2026-12-16
'==============================================================================
'

    Dim Totals          As Variant      'Two RunHistory rows
    Dim Detail          As Variant      'Three ResultsHistory rows
    Dim Problem         As String       'Result of the check

        On Error GoTo Unexpected
        TEST_Kit.BeginCase "history.results-check"
        ReDim Totals(1 To 2, 1 To RH_SHEET_COLS)
        ReDim Detail(1 To 3, 1 To HD_SHEET_COLS)
        Totals(1, RH_DATE) = 46387#
        Totals(1, RH_REGIME) = RG_CRR
        Totals(1, RH_EAD) = 300#
        Totals(1, RH_RC) = 100#
        Totals(1, RH_PFE) = 200#
        Totals(1, RH_SETS) = 2#
        Totals(2, RH_DATE) = 46387#
        Totals(2, RH_REGIME) = RG_BCBS
        Totals(2, RH_EAD) = 5#
        Totals(2, RH_RC) = 0#
        Totals(2, RH_PFE) = 5#
        Totals(2, RH_SETS) = 1#
        SetDetailRow Detail, 1, 46387#, "crr", 100#, 60#, 40#
        SetDetailRow Detail, 2, 46387#, RG_CRR, 200#, 40#, 160#
        SetDetailRow Detail, 3, 46387#, RG_BCBS, 5#, 0#, 5#

    'Rows that add up agree, a regime in any case.
        Problem = CORE_Engine.ResultsHistoryCheck(Totals, 2, Detail, 3, True)
        TEST_Kit.Check Len(Problem) = 0, "rows that add up: " & Problem

    'Record run requires every RunHistory row; an import only those it holds.
        Problem = CORE_Engine.ResultsHistoryCheck(Totals, 2, Detail, 2, True)
        TEST_Kit.Check InStr(Problem, "2026-12-31 BCBS") > 0 And InStr(Problem, "0 rows against 1") > 0, _
                       "a RunHistory row without detail on Record run: " & Problem
        Problem = CORE_Engine.ResultsHistoryCheck(Totals, 2, Detail, 2, False)
        TEST_Kit.Check Len(Problem) = 0, "a RunHistory row without detail on an import: " & Problem

    'An EAD or a PFE that does not add up is named, beyond 0.01.
        Detail(2, HD_EAD) = 200.02
        Problem = CORE_Engine.ResultsHistoryCheck(Totals, 2, Detail, 3, True)
        TEST_Kit.Check InStr(Problem, "2026-12-31 CRR do not add up to RunHistory: EAD 300.02 against 300") > 0, _
                       "an EAD that does not add up: " & Problem
        Detail(2, HD_EAD) = 200.005
        Detail(2, HD_PFE) = 161#
        Problem = CORE_Engine.ResultsHistoryCheck(Totals, 2, Detail, 3, True)
        TEST_Kit.Check InStr(Problem, ": PFE 201 against 200") > 0, "a PFE that does not add up: " & Problem

    'A large total allows 1E-9 of itself.
        Detail(2, HD_PFE) = 160#
        Totals(1, RH_EAD) = 10000000000#
        Detail(2, HD_EAD) = 10000000000# - 100# + 5#
        Problem = CORE_Engine.ResultsHistoryCheck(Totals, 2, Detail, 3, True)
        TEST_Kit.Check Len(Problem) = 0, "a large total within 1E-9: " & Problem
        Detail(2, HD_EAD) = 10000000000# - 100# + 11#
        Problem = CORE_Engine.ResultsHistoryCheck(Totals, 2, Detail, 3, True)
        TEST_Kit.Check InStr(Problem, ": EAD") > 0, "a large total beyond 1E-9: " & Problem

    'A row of another reference date has no RunHistory row.
        Detail(2, HD_EAD) = 10000000000# - 100#
        Detail(3, HD_DATE) = 46022#
        Problem = CORE_Engine.ResultsHistoryCheck(Totals, 2, Detail, 3, False)
        TEST_Kit.Check Problem = "no RunHistory row for 2025-12-31 BCBS", "a row without RunHistory: " & Problem
        Problem = CORE_Engine.ResultsHistoryCheck(Empty, 0, Detail, 3, False)
        TEST_Kit.Check Left$(Problem, 21) = "no RunHistory row for", "rows and an empty RunHistory: " & Problem
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseResultsHistoryFile()
'
'==============================================================================
'                           CaseResultsHistoryFile
'------------------------------------------------------------------------------
' PURPOSE
'   The ResultsHistory file (#1011): the export follows the CSV contract
'   and is read back as it was recorded; an import replaces the rows only
'   on request and marks them IMPORTED with the file's name; an import is
'   refused without the RunHistory rows of its records, and when its
'   records do not add up to them; a file that does not follow the
'   contract changes nothing; a ResultsHistory without rows is not
'   exported.
'
' UPDATED
'   2026-12-16
'==============================================================================
'

    Dim DetailCount     As Long         'Rows recorded on ResultsHistory
    Dim ResultLine      As String       'Result line
    Dim Recorded        As Variant      'ResultsHistory as recorded
    Dim Imported        As Variant      'ResultsHistory as imported
    Dim Before          As Variant      'ResultsHistory before an import that must change nothing
    Dim CsvFile         As String       'The file
    Dim RunFile         As String       'A RunHistory file
    Dim FileName        As String       'The file's name
    Dim FileLines       As Variant      'Its lines
    Dim Lines()         As String       'Lines of a file written by the case
    Dim SameValues      As Boolean      'Imported rows equal the recorded ones
    Dim RowIndex        As Long         'Row
    Dim ColumnIndex     As Long         'Column

        On Error GoTo Unexpected
        TEST_Kit.BeginCase "history.results-export-import"
        Application.Calculation = xlCalculationAutomatic
        M_Main.gSilent = True
        M_Main.ProtectWorkbook
        CsvFile = BankTestFile("ResultsHistory")
        RunFile = BankTestFile("RunHistory")
        FileName = Mid$(CsvFile, InStrRev(CsvFile, Application.PathSeparator) + 1)
        RemoveFile CsvFile
        ClearHistory
        ResultLine = M_Main.RunSACCR_Silent()
        ResultLine = M_Main.RecordRun_Silent()
        DetailCount = DetailRowCount()
        Recorded = TableRange(GetSheet(SH_RESULTS_HISTORY), OutputFirstRow(SH_RESULTS_HISTORY), 1, _
                              OutputFirstRow(SH_RESULTS_HISTORY) + DetailCount - 1, HD_SHEET_COLS).Value2

    'The export: the header line of the contract, then one line per row.
        ResultLine = M_Main.ExportResultsHistory_Silent(CsvFile)
        TEST_Kit.Check ResultLine = "RESULT=OK; records=" & DetailCount & "; file=" & CsvFile, "export: " & ResultLine
        FileLines = Split(FileText(CsvFile), vbLf)
        TEST_Kit.Check FileLines(0) = CSV_HD_HEADER And UBound(FileLines) = DetailCount + 1 And _
                       Len(FileLines(UBound(FileLines))) = 0, "header line and records: " & FileLines(0)
        ResultLine = M_Main.ReadCsv_Silent("ResultsHistory", CsvFile)
        TEST_Kit.Check Left$(ResultLine, Len("RESULT=ACCEPTED; records=" & DetailCount & ";")) = _
                       "RESULT=ACCEPTED; records=" & DetailCount & ";", "the exported file read back: " & ResultLine

    'The import replaces the rows only on request, with the values recorded.
        ResultLine = M_Main.ImportResultsHistory_Silent(CsvFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED", "import onto a sheet with rows: " & ResultLine
        ResultLine = M_Main.ImportResultsHistory_Silent(CsvFile, True)
        TEST_Kit.Check ResultLine = "RESULT=LOADED; records=" & DetailCount & "; file=" & CsvFile, "import: " & ResultLine
        Imported = TableRange(GetSheet(SH_RESULTS_HISTORY), OutputFirstRow(SH_RESULTS_HISTORY), 1, _
                              OutputFirstRow(SH_RESULTS_HISTORY) + DetailCount - 1, HD_SHEET_COLS).Value2
        SameValues = True
        For RowIndex = 1 To DetailCount
            For ColumnIndex = 1 To HD_NCOLS
                If ColumnIndex = HD_DATE Or (ColumnIndex >= HD_RC And ColumnIndex < HD_FINGERPRINT) Then
                    If Abs(ToDbl(Imported(RowIndex, ColumnIndex), -1#) - ToDbl(Recorded(RowIndex, ColumnIndex), -2#)) > _
                       TOL * (1# + Abs(ToDbl(Recorded(RowIndex, ColumnIndex), 0#))) Then
                        SameValues = False
                    End If
                ElseIf SafeStr(Imported(RowIndex, ColumnIndex)) <> SafeStr(Recorded(RowIndex, ColumnIndex)) Then
                    SameValues = False
                End If
            Next ColumnIndex
        Next RowIndex
        TEST_Kit.Check SameValues, "the imported rows are not the recorded ones"
        TEST_Kit.Check SafeStr(Imported(1, HD_SOURCE)) = RH_IMPORTED_SOURCE And _
                       SafeStr(Imported(1, HD_SOURCE_FILE)) = FileName, _
                       "source: " & SafeStr(Imported(1, HD_SOURCE)) & " " & SafeStr(Imported(1, HD_SOURCE_FILE))

    'Without the RunHistory rows of its records an import changes nothing.
        ClearRunHistoryOnly
        Before = DetailBlock()
        ResultLine = M_Main.ImportResultsHistory_Silent(CsvFile, True)
        TEST_Kit.Check InStr(ResultLine, "RESULT=REFUSED; reason=no RunHistory row for ") = 1 And _
                       SameBlock(Before, DetailBlock()), "import without RunHistory rows: " & ResultLine

    'Records that do not add up to their RunHistory row change nothing; records that do are loaded.
        ReDim Lines(1 To 2)
        Lines(1) = CSV_RH_HEADER
        Lines(2) = "2026-12-31;CRR;100;40;60;1;3;0A1B2C3D;2027-01-04 17:40:12"
        WriteBankTestFile RunFile, Lines
        ResultLine = M_Main.ImportRunHistory_Silent(RunFile, True)
        ReDim Lines(1 To 2)
        Lines(1) = CSV_HD_HEADER
        Lines(2) = "2026-12-31;CRR;NS-1;Counterparty A;BANK;N;Y;40;60;101;60;0;0;0;0;0;0A1B2C3D"
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportResultsHistory_Silent(CsvFile, True)
        TEST_Kit.Check InStr(ResultLine, "do not add up to RunHistory: EAD 101 against 100") > 0 And _
                       SameBlock(Before, DetailBlock()), "import that does not add up: " & ResultLine
        Lines(2) = "2026-12-31;CRR;NS-1;Counterparty A;BANK;N;Y;40;60;100;60;0;0;0;0;0;0A1B2C3D"
        WriteBankTestFile CsvFile, Lines
        ResultLine = M_Main.ImportResultsHistory_Silent(CsvFile, True)
        TEST_Kit.Check ResultLine = "RESULT=LOADED; records=1; file=" & CsvFile And DetailRowCount() = 1 And _
                       SafeStr(TableCell(GetSheet(SH_RESULTS_HISTORY), OutputFirstRow(SH_RESULTS_HISTORY), HD_CATEGORY).Value2) = "BANK", _
                       "import that adds up: " & ResultLine

    'A file that does not follow the contract changes nothing.
        Lines(2) = "2026-12-31;EU;NS-1;Counterparty A;BANK;N;Y;40;60;100;60;0;0;0;0;0;0A1B2C3D"
        WriteBankTestFile CsvFile, Lines
        Before = DetailBlock()
        ResultLine = M_Main.ImportResultsHistory_Silent(CsvFile, True)
        TEST_Kit.Check Left$(ResultLine, 15) = "RESULT=REJECTED" And SameBlock(Before, DetailBlock()), _
                       "import of a regime EU: " & ResultLine

    'A ResultsHistory without rows is not exported.
        ClearHistory
        RemoveFile CsvFile
        ResultLine = M_Main.ExportResultsHistory_Silent(CsvFile)
        TEST_Kit.Check Left$(ResultLine, 14) = "RESULT=REFUSED" And Len(Dir$(CsvFile, vbHidden)) = 0, _
                       "export without rows: " & ResultLine
        RemoveFile CsvFile
        RemoveFile RunFile
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        RemoveFile CsvFile
        RemoveFile RunFile
        ClearHistory

End Sub


Private Sub ClearHistory()
'
'==============================================================================
' PURPOSE
'   Empty RunHistory and ResultsHistory, which the macros protect for the
'   user interface only (#832, #1011), so that a case starts from no row
'   and leaves none.
'==============================================================================
'
    Dim HistorySheet   As Worksheet    'RunHistory, then ResultsHistory
    Dim FirstRow       As Long         'Its first data row
    Dim LastRow        As Long         'Its last used row

        Set HistorySheet = GetSheet(SH_RUN_HISTORY)
        FirstRow = OutputFirstRow(SH_RUN_HISTORY)
        LastRow = UsedLastRow(HistorySheet)
        If LastRow >= FirstRow Then
            TableRange(HistorySheet, FirstRow, 1, LastRow, RH_SHEET_COLS).ClearContents
        End If
        Set HistorySheet = GetSheet(SH_RESULTS_HISTORY)
        FirstRow = OutputFirstRow(SH_RESULTS_HISTORY)
        LastRow = UsedLastRow(HistorySheet)
        If LastRow >= FirstRow Then
            TableRange(HistorySheet, FirstRow, 1, LastRow, HD_SHEET_COLS).ClearContents
        End If

End Sub


Private Sub ClearRunHistoryOnly()
'
'==============================================================================
' PURPOSE
'   Empty RunHistory and leave ResultsHistory as it is (#1011), for the
'   cases of a ResultsHistory row without its RunHistory row.
'==============================================================================
'
    Dim HistorySheet   As Worksheet    'RunHistory
    Dim FirstRow       As Long         'Its first data row
    Dim LastRow        As Long         'Its last used row

        Set HistorySheet = GetSheet(SH_RUN_HISTORY)
        FirstRow = OutputFirstRow(SH_RUN_HISTORY)
        LastRow = UsedLastRow(HistorySheet)
        If LastRow >= FirstRow Then
            TableRange(HistorySheet, FirstRow, 1, LastRow, RH_SHEET_COLS).ClearContents
        End If

End Sub


Private Function DetailBlock() As Variant
'
'==============================================================================
' PURPOSE
'   The first thirty rows of ResultsHistory, all its columns, as Value2
'   (#1011).
'==============================================================================
'
        DetailBlock = TableRange(GetSheet(SH_RESULTS_HISTORY), OutputFirstRow(SH_RESULTS_HISTORY), 1, _
                                 OutputFirstRow(SH_RESULTS_HISTORY) + 29, HD_SHEET_COLS).Value2

End Function


Private Function DetailRowCount() As Long
'
'==============================================================================
' PURPOSE
'   The rows of ResultsHistory with a reference date (#1011).
'==============================================================================
'
        DetailRowCount = LastDataRow(GetSheet(SH_RESULTS_HISTORY), OutputFirstRow(SH_RESULTS_HISTORY), HD_DATE) - _
                         OutputFirstRow(SH_RESULTS_HISTORY) + 1

End Function


Private Function ExpectedCategory( _
    ByVal NettingSetId As String) _
    As String
'
'==============================================================================
' PURPOSE
'   The report category ResultsHistory should hold for a netting set
'   (#1011): that of the counterparty NettingSets names for it, as
'   Counterparties gives it; "" when it names none.
'==============================================================================
'
    Dim SetSheet     As Worksheet    'NettingSets
    Dim CptySheet    As Worksheet    'Counterparties
    Dim CptyId       As String       'Counterparty of the netting set
    Dim RowIndex     As Long         'Row of an input sheet

        Set SetSheet = GetSheet(SH_NS)
        For RowIndex = TableFirstRow(SH_NS) To LastDataRow(SetSheet, TableFirstRow(SH_NS), NS_ID)
            If UTxt(TableCell(SetSheet, RowIndex, NS_ID).Value2) = UTxt(NettingSetId) Then
                CptyId = UTxt(TableCell(SetSheet, RowIndex, NS_CPTY_ID).Value2)
                Exit For
            End If
        Next RowIndex
        If Len(CptyId) = 0 Then Exit Function
        Set CptySheet = GetSheet(SH_CPTY)
        For RowIndex = TableFirstRow(SH_CPTY) To LastDataRow(CptySheet, TableFirstRow(SH_CPTY), CP_ID)
            If UTxt(TableCell(CptySheet, RowIndex, CP_ID).Value2) = CptyId Then
                ExpectedCategory = UTxt(TableCell(CptySheet, RowIndex, CP_CATEGORY).Value2)
                Exit For
            End If
        Next RowIndex

End Function


Private Sub SetDetailRow( _
    ByRef Detail As Variant, _
    ByVal RowIndex As Long, _
    ByVal ReferenceDate As Double, _
    ByVal Regime As String, _
    ByVal Ead As Double, _
    ByVal Rc As Double, _
    ByVal Pfe As Double)
'
'==============================================================================
' PURPOSE
'   Fill the key and the EAD, RC and PFE of a synthetic ResultsHistory row
'   (#1011).
'==============================================================================
'
        Detail(RowIndex, HD_DATE) = ReferenceDate
        Detail(RowIndex, HD_REGIME) = Regime
        Detail(RowIndex, HD_EAD) = Ead
        Detail(RowIndex, HD_RC) = Rc
        Detail(RowIndex, HD_PFE) = Pfe

End Sub


Private Function HistoryBlock() As Variant
'
'==============================================================================
' PURPOSE
'   The first ten rows of RunHistory, all its columns, as Value2 (#832).
'==============================================================================
'
        HistoryBlock = TableRange(GetSheet(SH_RUN_HISTORY), OutputFirstRow(SH_RUN_HISTORY), 1, _
                                  OutputFirstRow(SH_RUN_HISTORY) + 9, RH_SHEET_COLS).Value2

End Function


Private Function HistoryRowCount() As Long
'
'==============================================================================
' PURPOSE
'   The rows of RunHistory with a reference date (#832).
'==============================================================================
'
        HistoryRowCount = LastDataRow(GetSheet(SH_RUN_HISTORY), OutputFirstRow(SH_RUN_HISTORY), RH_DATE) - _
                          OutputFirstRow(SH_RUN_HISTORY) + 1

End Function


Private Function ValidSetCount( _
    ByVal RegimeCode As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   The VALID netting sets of a regime on Results, the ones its TOTAL row
'   sums (#832).
'==============================================================================
'
    Dim ResultsSheet   As Worksheet    'Results
    Dim RowIndex       As Long         'Row of Results

        Set ResultsSheet = GetSheet(SH_RESULTS)
        For RowIndex = OutputFirstRow(SH_RESULTS) To LastDataRow(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_ID)
            If UTxt(TableCell(ResultsSheet, RowIndex, RS_REGIME).Value2) = RegimeCode And _
               UTxt(TableCell(ResultsSheet, RowIndex, RS_STATUS_COL).Value2) = "VALID" Then
                ValidSetCount = ValidSetCount + 1
            End If
        Next RowIndex

End Function


Private Function CalculatedLegCount( _
    ByVal RegimeCode As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   The legs of TradeCalc with status OK in the VALID netting sets of a
'   regime on Results (#832), counted one leg at a time.
'==============================================================================
'
    Dim ResultsSheet   As Worksheet    'Results
    Dim CalcSheet      As Worksheet    'TradeCalc
    Dim SetRows        As Variant      'The rows of Results
    Dim LegRows        As Variant      'The rows of TradeCalc
    Dim LegRow         As Long         'Row of TradeCalc
    Dim SetRow         As Long         'Row of Results

        Set ResultsSheet = GetSheet(SH_RESULTS)
        Set CalcSheet = GetSheet(SH_TRADECALC)
        SetRows = TableRange(ResultsSheet, OutputFirstRow(SH_RESULTS), 1, _
                             LastDataRow(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_ID), RS_NCOLS).Value2
        LegRows = TableRange(CalcSheet, OutputFirstRow(SH_TRADECALC), 1, _
                             LastDataRow(CalcSheet, OutputFirstRow(SH_TRADECALC), 1), TC_REGIME).Value2
        For LegRow = 1 To UBound(LegRows, 1)
            If UTxt(LegRows(LegRow, TC_STATUS)) = "OK" And UTxt(LegRows(LegRow, TC_REGIME)) = RegimeCode Then
                For SetRow = 1 To UBound(SetRows, 1)
                    If UTxt(SetRows(SetRow, RS_ID)) = UTxt(LegRows(LegRow, TC_NS)) And _
                       UTxt(SetRows(SetRow, RS_REGIME)) = RegimeCode And _
                       UTxt(SetRows(SetRow, RS_STATUS_COL)) = "VALID" Then
                        CalculatedLegCount = CalculatedLegCount + 1
                        Exit For
                    End If
                Next SetRow
            End If
        Next LegRow

End Function


Private Function BankTestFile( _
    ByVal Kind As String) _
    As String

    Dim Folder   As String    'Folder of the test files

        Folder = Environ$("TEMP")
        If Len(Folder) = 0 Then
            Folder = ThisWorkbook.Path
        End If
        BankTestFile = Folder & Application.PathSeparator & "K-SACCR_bank_import_test_" & Kind & ".csv"

End Function


Private Sub WriteBankTestFile( _
    ByVal FilePath As String, _
    ByRef Lines() As String)

    Dim FileNumber   As Integer    'File number
    Dim i            As Long       'Line

        RemoveFile FilePath
        FileNumber = FreeFile
        Open FilePath For Output As #FileNumber
        For i = LBound(Lines) To UBound(Lines)
            Print #FileNumber, Lines(i)
        Next i
        Close #FileNumber

End Sub


Private Function BankNsLine( _
    ByVal Id As String, _
    ByVal RegimeCode As String, _
    ByVal EadText As String, _
    ByVal RcText As String, _
    ByVal MultiplierText As String, _
    ByVal NoteText As String) _
    As String

    Dim Fields(1 To 14)   As String    'The fields of a record

        Fields(1) = Id
        Fields(2) = RegimeCode
        Fields(3) = EadText
        Fields(4) = RcText
        Fields(13) = MultiplierText
        Fields(14) = IIf(InStr(NoteText, """") > 0, """" & Replace(NoteText, """", """""") & """", NoteText)
        BankNsLine = Join(Fields, ";")

End Function


Private Function BankTrLine( _
    ByVal Id As String, _
    ByVal NotionalText As String, _
    ByVal MtmText As String, _
    ByVal MaturityText As String, _
    ByVal NoteText As String) _
    As String

    Dim Fields(1 To 13)   As String    'The fields of a record

        Fields(1) = Id
        Fields(2) = NotionalText
        Fields(3) = MtmText
        Fields(4) = MaturityText
        Fields(13) = NoteText
        BankTrLine = Join(Fields, ";")

End Function


Private Function SameBlock( _
    ByVal A As Variant, _
    ByVal B As Variant) _
    As Boolean

    Dim r   As Long    'Row
    Dim c   As Long    'Column

        If UBound(A, 1) <> UBound(B, 1) Or UBound(A, 2) <> UBound(B, 2) Then
            Exit Function
        End If
        For r = LBound(A, 1) To UBound(A, 1)
            For c = LBound(A, 2) To UBound(A, 2)
                If CStr(A(r, c)) <> CStr(B(r, c)) Then
                    Exit Function
                End If
            Next c
        Next r
        SameBlock = True

End Function


Private Function SameReconciliation( _
    ByVal A As Variant, _
    ByVal B As Variant) _
    As Boolean

    Dim r   As Long    'Row

        If Not IsArray(A) Or Not IsArray(B) Then
            Exit Function
        End If
        If UBound(A, 1) <> UBound(B, 1) Then
            Exit Function
        End If
        For r = LBound(A, 1) To UBound(A, 1)
            If CStr(A(r, RC_ID)) <> CStr(B(r, RC_ID)) Or CStr(A(r, RC_MEASURE)) <> CStr(B(r, RC_MEASURE)) _
               Or CStr(A(r, RC_RESULT)) <> CStr(B(r, RC_RESULT)) Then
                Exit Function
            End If
            If IsNumeric(A(r, RC_BANK)) And IsNumeric(B(r, RC_BANK)) And Not IsEmpty(A(r, RC_BANK)) And Not IsEmpty(B(r, RC_BANK)) Then
                If Abs(CDbl(A(r, RC_BANK)) - CDbl(B(r, RC_BANK))) > TOL * (1 + Abs(CDbl(A(r, RC_BANK)))) Then
                    Exit Function
                End If
            End If
        Next r
        SameReconciliation = True

End Function



Private Function FileText( _
    ByVal FilePath As String) _
    As String
'
'==============================================================================
' PURPOSE
'   Read a file's bytes as text, one character per byte; enough to check
'   the ASCII content of an export.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FileNumber   As Integer    'File number
    Dim Bytes()      As Byte       'The bytes

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        FileNumber = FreeFile
        Open FilePath For Binary Access Read As #FileNumber
        If LOF(FileNumber) > 0 Then
            ReDim Bytes(0 To LOF(FileNumber) - 1)
            Get #FileNumber, , Bytes
            FileText = StrConv(Bytes, vbUnicode)
        End If
        Close #FileNumber

End Function


Private Sub RemoveFile( _
    ByVal FilePath As String)
'
'==============================================================================
' PURPOSE
'   Delete a test file when it exists.
'
' ERROR POLICY
'   Contained.
'==============================================================================
'
        On Error Resume Next
        If Len(FilePath) > 0 Then
            If Len(Dir$(FilePath, vbHidden)) > 0 Then
                SetAttr FilePath, vbNormal
                Kill FilePath
            End If
        End If
        Err.Clear

End Sub


Private Sub RestoreCell( _
    ByVal EditedCell As Range, _
    ByVal SavedFormula As Variant)
'
'==============================================================================
' PURPOSE
'   Put back a cell edited by a case, after an unexpected error.
'
' ERROR POLICY
'   Contained: a failure is reported as a failure of the case.
'==============================================================================
'
        On Error GoTo Failed
        If Not EditedCell Is Nothing Then
            EditedCell.Formula = SavedFormula
        End If
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "could not restore an edited cell: " & Err.Description

End Sub


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function NewBlock( _
    ByVal NumberOfRows As Long, _
    ByVal NumberOfColumns As Long) _
    As Variant
'
'==============================================================================
' PURPOSE
'   Return an empty 1-based block, as Range.Value2 gives one.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Block()   As Variant    'The block

'------------------------------------------------------------------------------
' CREATE
'------------------------------------------------------------------------------
        ReDim Block(1 To NumberOfRows, 1 To NumberOfColumns)
        NewBlock = Block

End Function


Private Sub SetBankRow( _
    ByRef BankRows As Variant, _
    ByVal RowIndex As Long, _
    ByVal RowId As String, _
    ByVal RegimeCode As String, _
    Optional ByVal EadValue As Variant, _
    Optional ByVal RcValue As Variant, _
    Optional ByVal PfeValue As Variant, _
    Optional ByVal AddOnValue As Variant)
'
'==============================================================================
' PURPOSE
'   Fill a bank row: ID, regime and, when given, EAD, RC, PFE and aggregate
'   add-on. A string "" leaves the cell empty.
'==============================================================================
'
        If Len(RowId) > 0 Then BankRows(RowIndex, BN_ID) = RowId
        If Len(RegimeCode) > 0 Then BankRows(RowIndex, BN_REGIME) = RegimeCode
        If Not IsMissing(EadValue) Then BankRows(RowIndex, BN_EAD) = EadValue
        If Not IsMissing(RcValue) Then BankRows(RowIndex, BN_EAD + 1) = RcValue
        If Not IsMissing(PfeValue) Then BankRows(RowIndex, BN_EAD + 2) = PfeValue
        If Not IsMissing(AddOnValue) Then BankRows(RowIndex, BN_EAD + 3) = AddOnValue

End Sub


Private Sub SetCalcRow( _
    ByRef CalcRows As Variant, _
    ByVal RowIndex As Long, _
    ByVal RowId As String, _
    ByVal RegimeCode As String, _
    ByVal StatusText As String, _
    ByVal EadValue As Variant, _
    ByVal RcValue As Variant, _
    ByVal PfeValue As Variant, _
    ByVal Multiplier As Variant)
'
'==============================================================================
' PURPOSE
'   Fill a Results row: ID, regime, status, EAD, RC, PFE and multiplier;
'   the aggregate add-on equals the PFE.
'==============================================================================
'
        CalcRows(RowIndex, RS_ID) = RowId
        CalcRows(RowIndex, RS_REGIME) = RegimeCode
        CalcRows(RowIndex, RS_STATUS_COL) = StatusText
        CalcRows(RowIndex, RS_EAD) = EadValue
        CalcRows(RowIndex, RS_RC) = RcValue
        CalcRows(RowIndex, RS_PFE) = PfeValue
        CalcRows(RowIndex, RS_ADDON) = PfeValue
        CalcRows(RowIndex, RS_MULT) = Multiplier

End Sub


Private Function Compare( _
    ByVal BankRows As Variant, _
    ByVal CalcRows As Variant, _
    ByVal ScaleFactor As Double, _
    ByVal AbsTolerance As Double, _
    ByVal RelTolerance As Double) _
    As Variant
'
'==============================================================================
' PURPOSE
'   Run CORE_Reconcile.CompareNettingSets with the bank rows starting on sheet
'   row 1, and keep its counts in mCounts.
'==============================================================================
'
        Compare = CORE_Reconcile.CompareNettingSets(BankRows, 1, CalcRows, ScaleFactor, AbsTolerance, RelTolerance, mCounts)

End Function


Private Function CompareT( _
    ByVal BankRows As Variant, _
    ByVal CalcRows As Variant, _
    ByVal ScaleFactor As Double, _
    ByVal AbsTolerance As Double, _
    ByVal RelTolerance As Double) _
    As Variant
'
'==============================================================================
' PURPOSE
'   Run CORE_Reconcile.CompareTrades with the bank rows starting on sheet
'   row 1, and keep its counts in mCounts.
'==============================================================================
'
        CompareT = CORE_Reconcile.CompareTrades(BankRows, 1, CalcRows, ScaleFactor, AbsTolerance, RelTolerance, mCounts)

End Function


Private Sub SetTradeCalcRow( _
    ByRef CalcRows As Variant, _
    ByVal RowIndex As Long, _
    ByVal RowId As String, _
    ByVal NettingSetCode As String, _
    ByVal ClassCode As String, _
    ByVal StatusText As String, _
    ByVal Notional As Variant, _
    ByVal DeltaValue As Variant, _
    ByVal UnmarginedMf As Variant, _
    ByVal MarginedMf As Variant, _
    ByVal Messages As String)
'
'==============================================================================
' PURPOSE
'   Fill a TradeCalc row: ID, netting set, asset class, status, notional,
'   delta, the two maturity factors and the messages.
'==============================================================================
'
        CalcRows(RowIndex, TC_ID) = RowId
        CalcRows(RowIndex, TC_NS) = NettingSetCode
        CalcRows(RowIndex, TC_AC) = ClassCode
        CalcRows(RowIndex, TC_STATUS) = StatusText
        CalcRows(RowIndex, TC_NOTIONAL) = Notional
        CalcRows(RowIndex, TC_DELTA) = DeltaValue
        CalcRows(RowIndex, TC_MFU) = UnmarginedMf
        CalcRows(RowIndex, TC_MFM) = MarginedMf
        CalcRows(RowIndex, TC_MESSAGES) = Messages

End Sub


Private Function RowOf( _
    ByVal ReconRows As Variant, _
    ByVal RowId As String, _
    ByVal Measure As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   Return the first Reconciliation row of an ID and measure; 0 when there
'   is none. A measure "" finds a row without a measure.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim r   As Long    'Row

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
        For r = 1 To RowCount(ReconRows)
            If SafeStr(ReconRows(r, RC_ID)) = RowId And SafeStr(ReconRows(r, RC_MEASURE)) = Measure Then
                RowOf = r
                Exit Function
            End If
        Next r

End Function


Private Function ResultOf( _
    ByVal ReconRows As Variant, _
    ByVal RowId As String, _
    ByVal Measure As String) _
    As String
'
'==============================================================================
' PURPOSE
'   Return the result of an ID and measure; "(no row)" when there is none.
'==============================================================================
'
        ResultOf = SafeStr(CellOf(ReconRows, RowId, Measure, RC_RESULT))
        If RowOf(ReconRows, RowId, Measure) = 0 Then
            ResultOf = "(no row)"
        End If

End Function


Private Function CellOf( _
    ByVal ReconRows As Variant, _
    ByVal RowId As String, _
    ByVal Measure As String, _
    ByVal ColumnIndex As Long) _
    As Variant
'
'==============================================================================
' PURPOSE
'   Return one column of the row of an ID and measure; Empty when there is
'   no such row.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FoundRow   As Long    'Row

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        FoundRow = RowOf(ReconRows, RowId, Measure)
        If FoundRow > 0 Then
            CellOf = ReconRows(FoundRow, ColumnIndex)
        End If

End Function


Private Function CountResult( _
    ByVal ReconRows As Variant, _
    ByVal ResultLabel As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   Count the Reconciliation rows with a result.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim r   As Long    'Row

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
        For r = 1 To RowCount(ReconRows)
            If SafeStr(ReconRows(r, RC_RESULT)) = ResultLabel Then
                CountResult = CountResult + 1
            End If
        Next r

End Function


Private Function CountTotals( _
    ByVal ResultsSheet As Worksheet) _
    As Long
'
'==============================================================================
' PURPOSE
'   Count the TOTAL rows on Results.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim r   As Long    'Results row

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
        For r = OutputFirstRow(SH_RESULTS) To LastDataRow(ResultsSheet, OutputFirstRow(SH_RESULTS), RS_ID)
            If UTxt(TableCell(ResultsSheet, r, RS_ID).Value) = "TOTAL " & RG_CRR Or _
               UTxt(TableCell(ResultsSheet, r, RS_ID).Value) = "TOTAL " & RG_BCBS Then
                CountTotals = CountTotals + 1
            End If
        Next r

End Function


Private Function ReconciliationRows( _
    ByVal ReconSheet As Worksheet) _
    As Variant
'
'==============================================================================
' PURPOSE
'   Read the rows on a reconciliation sheet, Reconciliation or
'   TradeReconciliation; Empty when there are none.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FirstRow   As Long    'First data row
    Dim LastRow    As Long    'Last row with a result

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        FirstRow = OutputFirstRow(ReconSheet.Name)
        LastRow = LastDataRow(ReconSheet, FirstRow, RC_RESULT)
        If LastRow >= FirstRow Then
            ReconciliationRows = TableRange(ReconSheet, FirstRow, 1, LastRow, _
                                            IIf(ReconSheet.Name = SH_TRADE_RECON, TRC_NCOLS, RC_NCOLS)).Value2
        End If

End Function


Private Function RowCount( _
    ByVal Block As Variant) _
    As Long
'
'==============================================================================
' PURPOSE
'   Return the number of rows of a block; 0 when it is not an array.
'==============================================================================
'
        If IsArray(Block) Then
            RowCount = UBound(Block, 1) - LBound(Block, 1) + 1
        End If

End Function


Private Sub CheckStatus( _
    ByVal ReconSheet As Worksheet, _
    ByVal ExpectedStart As String, _
    ByVal Moment As String)
'
'==============================================================================
' PURPOSE
'   Check that the status formula in C5 of a reconciliation sheet,
'   Reconciliation or TradeReconciliation, starts with ExpectedStart, after
'   Excel has recalculated what changed.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Shown   As String    'Text in Reconciliation C5

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        DoEvents
        Application.Calculate
        Shown = SafeStr(ReconSheet.Range(RECON_STATUS_CELL).Value)
        TEST_Kit.Check Left$(Shown, Len(ExpectedStart)) = ExpectedStart, _
                       "Reconciliation C5 " & Moment & ": expected """ & ExpectedStart & "..."", found """ & Shown & """"

End Sub


Private Sub CheckText( _
    ByVal CheckLabel As String, _
    ByVal Actual As String, _
    ByVal Expected As String)
'
'==============================================================================
' PURPOSE
'   Check that a text equals the expected one.
'==============================================================================
'
        TEST_Kit.Check Actual = Expected, CheckLabel & ": expected " & Expected & ", found " & Actual

End Sub


Private Sub CheckNear( _
    ByVal CheckLabel As String, _
    ByVal Actual As Variant, _
    ByVal Expected As Double)
'
'==============================================================================
' PURPOSE
'   Check that a value is a number within TOL of the expected one.
'==============================================================================
'
        If IsError(Actual) Or IsEmpty(Actual) Or Not IsNumeric(Actual) Then
            TEST_Kit.Check False, CheckLabel & ": expected " & CStr(Expected) & ", found no number"
        Else
            TEST_Kit.Check Abs(CDbl(Actual) - Expected) <= TOL, CheckLabel & ": expected " & CStr(Expected) & ", found " & _
                           CStr(Actual)
        End If

End Sub
