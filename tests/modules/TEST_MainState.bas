Attribute VB_Name = "TEST_MainState"
'==============================================================================
' MODULE: TEST_MainState
'------------------------------------------------------------------------------
' PURPOSE
'   Check that the workbook macros in M_Main put Excel back exactly as they
'   found it, on success and on failure, report operation and cleanup
'   failures separately, and leave the workbook ready for the next run
'   (issue #43); that a Checks sheet that cannot be written, or any error
'   after the outputs are being written, fails the run and withdraws its
'   results; and that results are reported as out of date once an input
'   changes (issue #36), also on Params after its tables have moved
'   (issue #152), when a number becomes the same digits as text, a header
'   is renamed or the date system changes, but not after a formatting
'   change (issue #197); that an output cell edited after a run is
'   reported as EDITED, refused by the evidence export and cleared by a
'   new run (issue #315); that a run summary that cannot be composed does
'   not fail the run (issue #60); that a run in manual calculation
'   recalculates its formula inputs before reading them, and stops without
'   reporting old results as current when that recalculation does not
'   finish (issue #195) or raises an error (issue #204); and that every
'   output table is located through the workbook name of its first header
'   cell, so that it can move; and that M_Main.ProtectWorkbook protects
'   every sheet and the structure for the user interface only, again
'   after a maintenance unlock or a reopening, but leaves a sheet a test
'   made unwritable as it is (issue #421); and that
'   M_Main.RestoreRegulatoryParameters_Silent puts changed reference
'   parameters and factor rows back to the regulatory set, so that the
'   next run is REGULATORY and as before, reports a repeat as unchanged,
'   puts Params back when a write fails, and refuses with a key below the
'   factor table (issue #357); and that the Ribbon's state table
'   (M_Ribbon.EnabledFor) and the stored pointer's format and save handling
'   follow the contract (issue #216); and that the navigation bar of every
'   sheet is hidden and shown at once, with the sheets protected and the
'   Saved flag kept, and is shown for a save and hidden again after it,
'   and that protecting the workbook again keeps the Saved flag (issue
'   #620).
'
' PUBLIC SURFACE
'   RunMainStateTests is the entry point. Option Private Module keeps it out
'   of the external workbook automation API.
'
' DEPENDENCIES
'   M_Main, its flags gSilent and gQuietLog and its test seam gTestFault,
'   the CORE_Engine test seam gEngineFault, the sheet and table helpers of
'   CORE_Util, the names, columns and error numbers in CORE_Config, and
'   TEST_Kit for the suite lifecycle and the log lines (#536). The
'   workbook must be built from the template with the full source,
'   because the macros calculate and write the output sheets.
'
' WORKSHEET SAFETY
'   Unlike TEST_Harness, this module runs the real macros: they clear and
'   rewrite TradeCalc, Buckets, HedgingSets, Results, Checks and the
'   reconciliation sheets, and activate the Checks sheet. Several cases
'   edit an input or output cell and put it back. Some cases protect the
'   Checks sheet or output sheets against the macros too for one run
'   (M_Main.gKeepProtection) and give them back the workbook's
'   protection. One case
'   unprotects Params and the workbook structure, as a maintenance unlock
'   does, and lets the next run protect them again. One
'   case inserts a column before the Params tables for its run and deletes
'   it again. One case switches the workbook to the 1904 date system and
'   back. One case inserts a row above the HedgingSets table for its run
'   and deletes it again, and breaks the Checks_Header name and restores
'   it. Three cases change reference parameters and factor rows on Params
'   and restore the regulatory set, one also types a key below the factor
'   table; each puts Params back as it found it. One case takes the
'   Ribbon's hidden pointer name out and puts it back, as a save does, and
'   gives the workbook its Saved flag back. Each of these is undone
'   also after an unexpected error. The last
'   case leaves the outputs of a normal run. Use a development workbook
'   only.
'
' STATE OWNERSHIP
'   Sets calculation mode, events and screen updating to known values for
'   each case. At the end it restores the caller's values, gSilent and
'   gQuietLog, and leaves gTestFault, gEngineFault and gKeepProtection
'   empty; a case that fails unexpectedly does not stop the others from
'   running.
'   gQuietLog is set for the run: the macros' run messages would push the
'   report out of the Immediate window, which keeps about 200 lines.
'
' ERROR POLICY
'   Expected errors are captured and asserted. An unexpected error is
'   recorded against its case and the remaining cases still run.
'
' USAGE
'   Import with the production modules, compile, then run
'   TEST_MainState.RunMainStateTests from the Immediate window.
'
' UPDATED
'   2026-12-19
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
        Private Const EXPECTED_CASES   As Long = 53   'Cases in a complete run

'------------------------------------------------------------------------------
' MODULE STATE
'------------------------------------------------------------------------------
        Private mParamsRunLine  As String    'Result line of the unshifted Params run
    'Params as a restore case found it (#357), put back at its end.
        Private mSavedParams    As Variant    'Formula of each parameter cell and factor row
        Private mParamsBefore   As String     'CORE_Engine.InputFingerprint before the case


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub RunMainStateTests()

'
'------------------------------------------------------------------------------
'                           RUN THE MAIN-STATE TESTS
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every case and prints one CASE line per case, each failed check,
'   and a final RESULT line
'
' WHY THIS EXISTS
'   The entry point of the suite for Test_RunAll and for a run by hand
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Starts the suite and keeps the caller's calculation mode, events,
'     screen updating, gSilent and gQuietLog
'   - Runs the cases in silent mode, with no fault injected and the
'     workbook protected
'   - Restores the caller's settings and ends the suite, which checks them
'     and prints the RESULT line
'
' ERROR POLICY
'   Each case contains its own errors as failures of the case
'
' DEPENDENCIES
'   TEST_Kit.BeginSuite, TEST_Kit.EndSuite, M_Main.ProtectWorkbook and the
'   Case procedures below
'
' NOTES
'   CaseCommodityLambdaFormat checks the lambda format of the commodity
'   rows of TradeCalc (#708, #771)
'
' STATE OWNERSHIP
'   Restores the caller's calculation mode, events, screen updating,
'   gSilent and gQuietLog, and empties gTestFault, gEngineFault and
'   gKeepProtection, before TEST_Kit.EndSuite checks them and prints the
'   result
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME           As String = "TEST_MainState.RunMainStateTests"

    Dim CallerCalculation     As XlCalculation    'Caller's calculation mode
    Dim CallerEvents          As Boolean          'Caller's EnableEvents
    Dim CallerScreen          As Boolean          'Caller's ScreenUpdating
    Dim CallerSilent          As Boolean          'Caller's M_Main.gSilent
    Dim CallerQuiet           As Boolean          'Caller's M_Main.gQuietLog
    Dim Restored              As Boolean          'Caller's settings read back equal

'------------------------------------------------------------------------------
' START
'------------------------------------------------------------------------------
    'Stop when another suite is running
        If Not TEST_Kit.BeginSuite("TEST_MainState", EXPECTED_CASES, TEST_Kit.ANY_CHECKS) Then Exit Sub
    'Keep the caller's settings
        CallerCalculation = Application.Calculation
        CallerEvents = Application.EnableEvents
        CallerScreen = Application.ScreenUpdating
        CallerSilent = M_Main.gSilent
        CallerQuiet = M_Main.gQuietLog

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Silent mode keeps message boxes from blocking the run and makes the
    'macros raise their errors; gQuietLog keeps their run messages out of
    'the report
        M_Main.gSilent = True
        M_Main.gQuietLog = True
        M_Main.gTestFault = vbNullString
        M_Main.gKeepProtection = vbNullString
        M_Main.ProtectWorkbook
    'Every case, in order
        CaseRestoresState "clear.automatic-on", "clear", xlCalculationAutomatic, True, True
        CaseRestoresState "clear.manual-off", "clear", xlCalculationManual, False, False
        CaseRestoresState "validate.manual-off", "validate", xlCalculationManual, False, False
        CaseRestoresState "run.manual-off", "run", xlCalculationManual, False, False
        CaseOperationFailure
        CaseCleanupFailure
        CaseChecksUnwritable
        CaseOutputWriteFailure
        CaseOutputCleanupFailure
        CaseRunInfoFailure
        CaseProtectedOutput SH_TRADECALC
        CaseProtectedOutput SH_BUCKETS
        CaseProtectedOutput SH_HEDGING
        CaseProtectedOutput SH_RESULTS
        CaseProtectedOutput SH_TRADECALC, SH_HEDGING
        CaseProtectedOutput SH_BUCKETS, SH_RESULTS
        CaseProtectedOutput SH_TRADECALC, SH_RESULTS, True
        CaseStaleResults
        CaseFingerprintHold
        CaseEditedOutput
        CaseStaleParams False
        CaseStaleParams True
        CaseRestoreParams
        CaseYearConvention
        CaseDownloadClosingPrices
        CaseEcbAnswer
        CaseDownloadEcbRates
        CaseRebaseFxTable
        CaseOutputFilters
        CaseRestoreFailures
        CaseRestoreRefused
        CaseRibbonEnabledStates
        CaseRibbonPointer
        CaseStaleValueType
        CaseStaleHeaders
        CaseStaleDateSystem
        CaseManualRecalculation
        CaseRecalculationPending
        CaseRecalculationError
        CaseOutputHeaderNames
        CaseSilentFlagPreserved
        CaseProgressText
        CaseProgressWrite
        CaseProtectionApplied
        CaseProtectionRelock
        CaseFaultProtectionKept
        CaseProtectionKeepsSaved
        CaseNavigationBar
        CaseCoverOpening
        CaseReportViews
        CaseDirtyWorkbook
        CaseTextHashUnchanged
        CaseCommodityLambdaFormat

'------------------------------------------------------------------------------
' RESTORE THE CALLER AND REPORT
'------------------------------------------------------------------------------
    'Empty the test seams and give the caller its settings back
        M_Main.gTestFault = vbNullString
        CORE_Engine.gEngineFault = vbNullString
        M_Main.gKeepProtection = vbNullString
        M_Main.gSilent = CallerSilent
        M_Main.gQuietLog = CallerQuiet
        Application.Calculation = CallerCalculation
        Application.EnableEvents = CallerEvents
        Application.ScreenUpdating = CallerScreen
    'Read them back, and end the suite
        Restored = (Application.Calculation = CallerCalculation) And _
            (Application.EnableEvents = CallerEvents) And _
            (Application.ScreenUpdating = CallerScreen)
        TEST_Kit.EndSuite Restored

End Sub


'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseRestoresState( _
    ByVal CaseName As String, _
    ByVal Operation As String, _
    ByVal CalcMode As XlCalculation, _
    ByVal EventsOn As Boolean, _
    ByVal ScreenOn As Boolean)
'
'==============================================================================
'                              CaseRestoresState
'------------------------------------------------------------------------------
' PURPOSE
'   Set known settings, run one operation, and check that every setting is
'   back to its value, including settings that were off before the run.
'
' INPUTS
'   CaseName: case identifier.
'   Operation: "clear", "validate" or "run".
'   CalcMode, EventsOn, ScreenOn: the settings before the operation.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result   As String    'Result line of a run

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase CaseName
        SetState CalcMode, EventsOn, ScreenOn
        Select Case Operation
            Case "clear"
                M_Main.ClearOutputs
            Case "validate"
                M_Main.ValidateInputs
            Case "run"
                Result = M_Main.RunSACCR_Silent()
                TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "run result: " & Result
        End Select
        CheckState CalcMode, EventsOn, ScreenOn
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail CaseName, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseOperationFailure()
'
'==============================================================================
'                             CaseOperationFailure
'------------------------------------------------------------------------------
' PURPOSE
'   An error during the operation is raised unchanged after Excel has been
'   restored, and the next run works.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result        As String    'Result line of the follow-up run
    Dim ErrorNumber   As Long      'Error raised by the failed run
    Dim ErrorText     As String    'Its description

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "run.operation-failure"
        SetState xlCalculationAutomatic, False, False
        M_Main.gTestFault = "operation"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        ErrorText = Err.Description
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT, "expected the injected error, got " & ErrorNumber & ": " & ErrorText
        CheckState xlCalculationAutomatic, False, False

    'The re-entry flag must have been cleared: the next run completes.
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "follow-up run: " & Result
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "run.operation-failure", "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseCleanupFailure()
'
'==============================================================================
'                              CaseCleanupFailure
'------------------------------------------------------------------------------
' PURPOSE
'   A failed restoration is reported as ERR_CLEANUP_FAILED, the other
'   settings are still restored, and the next run works.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result        As String    'Result line of the follow-up run
    Dim ErrorNumber   As Long      'Error raised by the failed run
    Dim ErrorText     As String    'Its description

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'The injected fault stops the calculation-mode restoration, so the mode
    'stays manual; events and screen updating must still come back False.
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "run.cleanup-failure"
        SetState xlCalculationAutomatic, False, False
        M_Main.gTestFault = "cleanup"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        ErrorText = Err.Description
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check ErrorNumber = ERR_CLEANUP_FAILED, "expected the cleanup error, got " & ErrorNumber & ": " & ErrorText
        TEST_Kit.Check InStr(ErrorText, "Calculation:") > 0, "cleanup detail names calculation: " & ErrorText
        TEST_Kit.Check InStr(ErrorText, "RESULT=OK") > 0, "cleanup error keeps the run result: " & ErrorText
        CheckState xlCalculationManual, False, False

    'After the user restores the mode by hand, the next run works.
        Application.Calculation = xlCalculationAutomatic
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "follow-up run: " & Result
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "run.cleanup-failure", "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseChecksUnwritable()
'
'==============================================================================
'                             CaseChecksUnwritable
'------------------------------------------------------------------------------
' PURPOSE
'   When the Checks sheet cannot be written, here because it is protected,
'   the run raises ERR_CHECKS_WRITE, clears its results, says why on
'   Results, restores Excel, and the next run works once the sheet is
'   writable again (#36).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ResultsSheet   As Worksheet    'Results sheet
    Dim Result         As String       'Result line of the follow-up run
    Dim ErrorNumber    As Long         'Error raised by the failed run
    Dim ErrorText      As String       'Its description

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "run.checks-unwritable"
        SetState xlCalculationAutomatic, False, False
        Set ResultsSheet = GetSheet(SH_RESULTS)
        LockForFault SH_CHECKS
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        ErrorText = Err.Description
        On Error GoTo Unexpected
        UnlockFromFault SH_CHECKS
        TEST_Kit.Check ErrorNumber = ERR_CHECKS_WRITE, "expected the Checks write error, got " & ErrorNumber & ": " & ErrorText
        TEST_Kit.Check IsBlankCell(TableCell(ResultsSheet, OutputFirstRow(SH_RESULTS), 1).Value), "Results rows were not withdrawn"
        TEST_Kit.Check InStr(1, SafeStr(ResultsSheet.Range(RUNINFO_CELL).Value), "Checks sheet could not be written", _
                             vbTextCompare) > 0, "run summary does not say why: " & SafeStr(ResultsSheet.Range(RUNINFO_CELL).Value)
        CheckState xlCalculationAutomatic, False, False

    'With the sheet writable again, the next run works.
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "follow-up run: " & Result
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "run.checks-unwritable", "unexpected error " & Err.Number & ": " & Err.Description
        UnprotectChecks

End Sub


Private Sub UnprotectChecks()
'
'==============================================================================
'                               UnprotectChecks
'------------------------------------------------------------------------------
' PURPOSE
'   Unprotect the Checks sheet after an unexpected error in
'   CaseChecksUnwritable, so that the protection never outlives the case.
'
' ERROR POLICY
'   Contained: a failure is reported as a test failure.
'
' UPDATED
'   2026-10-07
'==============================================================================
'
        On Error GoTo Failed
        UnlockFromFault SH_CHECKS
        Exit Sub

Failed:
        TEST_Kit.Fail "run.checks-unwritable", "could not unprotect the Checks sheet: " & Err.Description

End Sub


Private Sub CaseOutputWriteFailure()
'
'==============================================================================
'                            CaseOutputWriteFailure
'------------------------------------------------------------------------------
' PURPOSE
'   An error after TradeCalc, Results and Buckets have been written, and
'   before HedgingSets, is raised unchanged; the output sheets are cleared
'   so that no table of the stopped run is left, Checks and Results C4 say
'   why, Excel is restored, and the next run works (#36).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result        As String    'Result line of the follow-up run
    Dim ErrorNumber   As Long      'Error raised by the failed run
    Dim ErrorSource   As String    'Original error source
    Dim ErrorText     As String    'Its description
    Dim Summary       As String    'Results C4 after the failed run

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "run.output-write-failure"
        SetState xlCalculationAutomatic, False, False
        CORE_Engine.gEngineFault = "outputs"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        ErrorText = Err.Description
        ErrorSource = Err.Source
        On Error GoTo Unexpected
        CORE_Engine.gEngineFault = ""
        TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT, "expected the injected error, got " & ErrorNumber & ": " & ErrorText
        TEST_Kit.Check ErrorSource = "CORE_Engine.Calculate", "injected error source was replaced: " & ErrorSource
        TEST_Kit.Check ErrorText = "Injected output failure.", "injected error description was replaced: " & ErrorText
        TEST_Kit.Check IsBlankCell(TableCell(GetSheet(SH_TRADECALC), OutputFirstRow(SH_TRADECALC), 1).Value), "TradeCalc rows were not withdrawn"
        TEST_Kit.Check IsBlankCell(TableCell(GetSheet(SH_RESULTS), OutputFirstRow(SH_RESULTS), 1).Value), "Results rows were not withdrawn"
        TEST_Kit.Check IsBlankCell(TableCell(GetSheet(SH_BUCKETS), OutputFirstRow(SH_BUCKETS), 1).Value), "Buckets rows were not withdrawn"
        Summary = SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value)
        TEST_Kit.Check InStr(1, Summary, "results withdrawn", vbTextCompare) > 0, "run summary does not say why: " & Summary
        TEST_Kit.Check ChecksMention("Injected output failure"), "Checks does not show the error"
        TEST_Kit.Check M_Main.ResultsStatus() = "NONE", "results status after a failed run: " & M_Main.ResultsStatus()
        CheckState xlCalculationAutomatic, False, False

    'The next run works and writes every sheet again.
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "follow-up run: " & Result
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        CORE_Engine.gEngineFault = ""
        TEST_Kit.Fail "run.output-write-failure", "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseRunInfoFailure()
'
'==============================================================================
'                              CaseRunInfoFailure
'------------------------------------------------------------------------------
' PURPOSE
'   A run summary that cannot be composed does not fail the run: the run
'   completes, its results are CURRENT, and Results C4 says the summary is
'   unavailable instead of being left empty or partial. The next run
'   writes the full summary again (#60).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result    As String    'Result line of a run
    Dim Summary   As String    'Results C4

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "run.summary-unavailable"
        SetState xlCalculationAutomatic, False, False
        CORE_Engine.gEngineFault = "runinfo"
        Result = M_Main.RunSACCR_Silent()
        CORE_Engine.gEngineFault = ""
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "run with a failed summary: " & Result
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "results status: " & M_Main.ResultsStatus()
        Summary = SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value)
        TEST_Kit.Check InStr(1, Summary, "run summary unavailable", vbTextCompare) > 0 And _
                       InStr(1, Summary, "Injected run-summary failure", vbTextCompare) > 0, _
                       "Results C4 does not say the summary is unavailable: " & Summary
        CheckState xlCalculationAutomatic, False, False

    'The next run writes the full summary again.
        Result = M_Main.RunSACCR_Silent()
        Summary = SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value)
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "follow-up run: " & Result
        TEST_Kit.Check InStr(1, Summary, " | inputs ", vbBinaryCompare) > 0, "follow-up summary: " & Summary
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        CORE_Engine.gEngineFault = ""
        TEST_Kit.Fail "run.summary-unavailable", "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseOutputCleanupFailure()
'
'==============================================================================
'                           CaseOutputCleanupFailure
'------------------------------------------------------------------------------
' PURPOSE
'   A known primary write error survives two different cleanup errors. This
'   complements the real protection cases, whose Excel errors can be alike.
' ERROR POLICY
'   Always reset the fault seam; the normal recovery run clears retained data.
' UPDATED
'   2026-10-17
'==============================================================================
    Dim Result        As String    'Silent result
    Dim ErrorNumber   As Long      'Raised primary error
    Dim ErrorSource   As String    'Raised source
    Dim ErrorText     As String    'Primary text with appended cleanup diagnostics
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "run.output-and-cleanup-failure"
        SetState xlCalculationAutomatic, False, False
        CORE_Engine.gEngineFault = "outputs+cleanup"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorText = Err.Description
        On Error GoTo Unexpected
        CORE_Engine.gEngineFault = ""
        TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT, "cleanup replaced the primary error number"
        TEST_Kit.Check ErrorSource = "CORE_Engine.Calculate", "cleanup replaced the primary source"
        TEST_Kit.Check Left$(ErrorText, Len("Injected output failure.")) = "Injected output failure.", "primary text lost"
        TEST_Kit.Check InStr(ErrorText, SH_TRADECALC & " [error " & CStr(ERR_CLEANUP_FAILED)) > 0, "first cleanup error lost"
        TEST_Kit.Check InStr(ErrorText, SH_RESULTS & " [error " & CStr(ERR_CLEANUP_FAILED)) > 0, "second cleanup error lost"
        TEST_Kit.Check InStr(ErrorText, "source=CORE_Engine.TryClearOutput]: Injected output cleanup failure.") > 0, _
                       "cleanup source/description lost"
        TEST_Kit.Check InStr(1, ErrorText, "results withdrawn", vbTextCompare) = 0, "incomplete cleanup reported as withdrawn"
        TEST_Kit.Check Not IsBlankCell(TableCell(GetSheet(SH_RESULTS), OutputFirstRow(SH_RESULTS), 1).Value), "expected retained partial Results"
        TEST_Kit.Check IsBlankCell(TableCell(GetSheet(SH_BUCKETS), OutputFirstRow(SH_BUCKETS), 1).Value), "Buckets skipped after first cleanup failure"
        TEST_Kit.Check IsBlankCell(TableCell(GetSheet(SH_HEDGING), OutputFirstRow(SH_HEDGING), 1).Value), "HedgingSets not cleared"
        TEST_Kit.Check ChecksMention("Injected output failure."), "Checks lost primary failure"
        TEST_Kit.Check ChecksMention("Injected output cleanup failure."), "Checks lost cleanup failure"
        TEST_Kit.Check M_Main.ResultsStatus() = "NONE", "failed run left valid results"
        CheckState xlCalculationAutomatic, False, False
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "recovery run: " & Result
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "recovery fingerprint missing"
        TEST_Kit.Check Not ChecksMention("Injected output cleanup failure."), "recovery retained cleanup diagnostic"
        CheckState xlCalculationAutomatic, False, False
        Exit Sub
Unexpected:
        CORE_Engine.gEngineFault = ""
        TEST_Kit.Fail "run.output-and-cleanup-failure", "unexpected error " & Err.Number & ": " & Err.Description
End Sub


Private Sub CaseProtectedOutput( _
    ByVal ProtectedSheet As String, _
    Optional ByVal SecondSheet As String = "", _
    Optional ByVal ProtectChecks As Boolean = False)
'
'==============================================================================
'                             CaseProtectedOutput
'------------------------------------------------------------------------------
' PURPOSE
'   Protect early/late outputs, singly and together, with Checks writable or
'   protected. Every writable output must clear, all cleanup failures must
'   be named, the primary error must survive, and an unprotected rerun works.
' INPUTS
'   ProtectedSheet, SecondSheet: outputs to protect (SecondSheet may be
'   empty).
'   ProtectChecks: also make the Checks sheet unwritable.
' ERROR POLICY
'   Undo only protection owned by this case, including on unexpected errors.
' UPDATED
'   2026-10-17
'==============================================================================
    Dim Result                    As String     'Run result
    Dim ErrorNumber               As Long       'Reported run error
    Dim ErrorSource               As String     'Reported error source
    Dim ErrorText                 As String     'Reported error description
    Dim PrimaryNumber             As Long       'Error of the first protected clear, probed before the run
    Dim PrimarySource             As String     'Expected primary source
    Dim PrimaryText               As String     'Expected primary description
    Dim ProbeNumber               As Long       'One protected clear's error
    Dim ProbeSource               As String     'One protected clear's source
    Dim ProbeText                 As String     'One protected clear's description
    Dim ExpectedDetails(0 To 3)   As String     'Expected exact cleanup detail per sheet
    Dim LastRows(0 To 3)          As Long       'Last used row before clearing (UsedRange may shrink)
    Dim OwnsProtection(0 To 3)    As Boolean    'Protection set by this case, per output
    Dim OwnsChecks                As Boolean    'Only undo protection set by this case
    Dim SheetNames                As Variant    'Output names in engine clear order
    Dim Widths                    As Variant    'Corresponding output table widths
    Dim i                         As Long       'Output index
    Dim OldSummary                As String     'Successful summary before protection
    Dim StatusFormula             As Variant    'C5 formula/text must not be overwritten
    Dim CaseName                  As String     'Distinct regression identifier
        On Error GoTo Unexpected
        CaseName = "run.protected-output." & ProtectedSheet
        If Len(SecondSheet) > 0 Then CaseName = CaseName & "+" & SecondSheet
        If ProtectChecks Then CaseName = CaseName & "+Checks"
        TEST_Kit.BeginCase CaseName
        SetState xlCalculationAutomatic, False, False
        SheetNames = Array(SH_TRADECALC, SH_BUCKETS, SH_HEDGING, SH_RESULTS)
        Widths = Array(TC_NCOLS, BK_NCOLS, HS_NCOLS, RS_NCOLS)
        For i = 0 To 3
            If LockedForMacros(CStr(SheetNames(i))) Then
                TEST_Kit.Fail CaseName, "test requires " & CStr(SheetNames(i)) & " writable by the macros"
                Exit Sub
            End If
        Next i
        If LockedForMacros(SH_CHECKS) Then
            TEST_Kit.Fail CaseName, "test requires Checks writable by the macros"
            Exit Sub
        End If
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "setup run: " & Result
        OldSummary = SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value)
        StatusFormula = GetSheet(SH_RESULTS).Range(RESULTS_STATUS_CELL).Formula
        For i = 0 To 3
            TableCell(GetSheet(CStr(SheetNames(i))), OutputFirstRow(CStr(SheetNames(i))), 1).Value = "OLD-OUTPUT"
            LastRows(i) = UsedLastRow(GetSheet(CStr(SheetNames(i))))
            If CStr(SheetNames(i)) = ProtectedSheet Or CStr(SheetNames(i)) = SecondSheet Then
                LockForFault CStr(SheetNames(i))
                OwnsProtection(i) = True
                'Capture Excel's localized error independently, before the run.
                On Error Resume Next
                ClearOutputBlock GetSheet(CStr(SheetNames(i))), OutputFirstRow(CStr(SheetNames(i))), CLng(Widths(i))
                ProbeNumber = Err.Number
                ProbeSource = Err.Source
                ProbeText = Err.Description
                On Error GoTo Unexpected
                TEST_Kit.Check ProbeNumber <> 0, "protected clear probe did not fail"
                If PrimaryNumber = 0 Then
                    PrimaryNumber = ProbeNumber
                    PrimarySource = ProbeSource
                    PrimaryText = ProbeText
                End If
                ExpectedDetails(i) = CStr(SheetNames(i)) & " [error " & CStr(ProbeNumber) & _
                            "; source=" & ProbeSource & "]: " & ProbeText
            End If
        Next i
        If ProtectChecks Then
            LockForFault SH_CHECKS
            OwnsChecks = True
        End If
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorText = Err.Description
        On Error GoTo Unexpected
        TEST_Kit.Check ErrorNumber = PrimaryNumber And ErrorNumber <> 0, "primary error number was replaced"
        TEST_Kit.Check ErrorSource = PrimarySource, "primary error source was replaced: " & ErrorSource
        TEST_Kit.Check Left$(ErrorText, Len(PrimaryText)) = PrimaryText, "original error description was lost: " & ErrorText
        TEST_Kit.Check InStr(1, ErrorText, "output cleanup incomplete", vbTextCompare) > 0, "missing incomplete cleanup warning"
        TEST_Kit.Check InStr(1, ErrorText, "results withdrawn", vbTextCompare) = 0, "reported withdrawal despite retained outputs"
        For i = 0 To 3
            If OwnsProtection(i) Then
                TEST_Kit.Check SafeStr(TableCell(GetSheet(CStr(SheetNames(i))), OutputFirstRow(CStr(SheetNames(i))), 1).Value) = "OLD-OUTPUT", _
                               CStr(SheetNames(i)) & " protected sentinel unexpectedly changed"
                TEST_Kit.Check InStr(1, ErrorText, ExpectedDetails(i), vbBinaryCompare) > 0, "missing cleanup detail: " & ExpectedDetails(i)
                If Not ProtectChecks Then TEST_Kit.Check ChecksMention(ExpectedDetails(i)), "Checks lacks detail: " & ExpectedDetails(i)
            Else
                TEST_Kit.Check Application.CountA(GetSheet(CStr(SheetNames(i))).Range( _
                               TableCell(GetSheet(CStr(SheetNames(i))), OutputFirstRow(CStr(SheetNames(i))), 1), _
                               TableCell(GetSheet(CStr(SheetNames(i))), LastRows(i), CLng(Widths(i))))) = 0, _
                               CStr(SheetNames(i)) & " retained output cells"
            End If
        Next i
        If OwnsProtection(3) Then
            TEST_Kit.Check SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value) = OldSummary, _
                           "protected Results summary unexpectedly changed"
            TEST_Kit.Check InStr(1, ErrorText, "old results may remain", vbTextCompare) > 0, "retained Results not disclosed"
        Else
            TEST_Kit.Check InStr(1, SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value), _
                           "output cleanup incomplete", vbTextCompare) > 0, "Results summary hides cleanup failure"
        End If
        If ProtectChecks Then
            TEST_Kit.Check InStr(1, ErrorText, "Checks could not be updated", vbTextCompare) > 0, "Checks failure was not reported"
        Else
            TEST_Kit.Check ChecksMention("output cleanup incomplete"), "Checks did not report incomplete cleanup"
        End If
        TEST_Kit.Check GetSheet(SH_RESULTS).Range(RESULTS_STATUS_CELL).Formula = StatusFormula, "cleanup overwrote the status formula"
        TEST_Kit.Check M_Main.ResultsStatus() = "NONE", "failed run retained a current fingerprint"
        TEST_Kit.Check Len(CORE_Engine.RunInputs) = 0, "failed run retained in-memory run inputs"
        CheckState xlCalculationAutomatic, False, False
        For i = 0 To 3
            If OwnsProtection(i) Then
                UnlockFromFault CStr(SheetNames(i))
                OwnsProtection(i) = False
            End If
        Next i
        If OwnsChecks Then
            UnlockFromFault SH_CHECKS
            OwnsChecks = False
        End If
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "recovery run: " & Result
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "recovery did not publish a valid fingerprint"
        TEST_Kit.Check Not ChecksMention("output cleanup incomplete"), "recovery retained obsolete failure diagnostics"
        For i = 0 To 3
            TEST_Kit.Check SafeStr(TableCell(GetSheet(CStr(SheetNames(i))), OutputFirstRow(CStr(SheetNames(i))), 1).Value) <> "OLD-OUTPUT", _
                           CStr(SheetNames(i)) & " retained the old sentinel after recovery"
        Next i
        CheckState xlCalculationAutomatic, False, False
        Exit Sub
Unexpected:
        TEST_Kit.Fail CaseName, "unexpected error " & Err.Number & ": " & Err.Description
        For i = 0 To 3
            If OwnsProtection(i) Then UnprotectOutput CStr(SheetNames(i))
        Next i
        If OwnsChecks Then UnprotectOutput SH_CHECKS
End Sub


Private Sub UnprotectOutput(ByVal SheetName As String)
'
'==============================================================================
' PURPOSE
'   Release protection owned by CaseProtectedOutput after an unexpected error.
'==============================================================================
        On Error GoTo Failed
        UnlockFromFault SheetName
        Exit Sub
Failed:
        TEST_Kit.Fail "protected-output", "could not unprotect " & SheetName & ": " & Err.Description
End Sub


Private Sub CaseStaleResults()
'
'==============================================================================
'                               CaseStaleResults
'------------------------------------------------------------------------------
' PURPOSE
'   After a run the results are CURRENT; an edited input makes them STALE
'   and the status formula in Results C5 says OUT OF DATE; undoing the edit
'   makes them CURRENT again; Clear outputs makes them NONE (#36). Each
'   status is checked both through ResultsStatus and in the cell.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result         As String     'Result line of a run
    Dim MtmCell        As Range      'MtM of the first trade, edited and restored
    Dim SavedFormula   As Variant    'Its formula

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "results.stale-after-input-change"
        SetState xlCalculationAutomatic, False, False
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(Result, "; inputs=") > 0 And InStr(Result, "; inputs=;") = 0, "result line names no inputs: " & Result
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a run: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after a run"

    'Edit one input, as a user would: the formula recalculates by itself.
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        SavedFormula = MtmCell.Formula
        MtmCell.Value = ToDbl(MtmCell.Value, 0#) + 1#
        TEST_Kit.Check M_Main.ResultsStatus() = "STALE", "after an edit: " & M_Main.ResultsStatus()
        CheckStatusCell "OUT OF DATE", "after an edit"

    'Undoing the edit brings the results back in line.
        MtmCell.Formula = SavedFormula
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after undoing the edit: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after undoing the edit"

    'Clear outputs leaves no results; a new run makes them current again.
        M_Main.ClearOutputs
        TEST_Kit.Check M_Main.ResultsStatus() = "NONE", "after Clear outputs: " & M_Main.ResultsStatus()
        CheckStatusCell "No results", "after Clear outputs"
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a new run: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after a new run"
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "results.stale-after-input-change", "unexpected error " & Err.Number & ": " & Err.Description
        RestoreCell MtmCell, SavedFormula

End Sub


Private Sub CaseFingerprintHold()
'
'------------------------------------------------------------------------------
'          THE INPUT FINGERPRINT IS HELD ONLY WHILE AN OPERATION ENDS
'------------------------------------------------------------------------------
' PURPOSE
'   Held (CORE_Engine.HoldInputFingerprint), the input fingerprint keeps
'   its first value through an edit; released, it follows the edit. A run
'   that fails releases it too, so the next edit is seen. An input whose
'   formula is volatile changes when the run returns Excel to automatic
'   calculation: Results C5 then says OUT OF DATE, not the value held
'   before. InputFingerprintHeld is True only once a value is held
'   (#1054).
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result         As String     'Result line of the failed run
    Dim ErrorNumber    As Long       'Error raised by the failed run
    Dim Before         As String     'Fingerprint before an edit
    Dim MtmCell        As Range      'MtM of the first trade, edited and restored
    Dim SavedFormula   As Variant    'Its formula
    Dim Shown          As String     'Text in Results C5 as the run left it
    Dim Trace          As String     'What the recheck and the fingerprints said

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "fingerprint.held-while-an-operation-ends"
        SetState xlCalculationAutomatic, False, False
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        SavedFormula = MtmCell.Formula

    'Held, an edit does not change the fingerprint; released, it does.
    'A value is held only once the fingerprint has been asked for
        CORE_Engine.HoldInputFingerprint
        TEST_Kit.Check Not CORE_Engine.InputFingerprintHeld(), "held before any fingerprint was asked for"
        Before = CORE_Engine.InputFingerprint()
        TEST_Kit.Check CORE_Engine.InputFingerprintHeld(), "not held after the fingerprint was asked for"
        MtmCell.Value = ToDbl(MtmCell.Value, 0#) + 1#
        TEST_Kit.Check CORE_Engine.InputFingerprint() = Before, "held: the fingerprint followed the edit"
        CORE_Engine.ReleaseInputFingerprint
        TEST_Kit.Check Not CORE_Engine.InputFingerprintHeld(), "still held after the release"
        TEST_Kit.Check CORE_Engine.InputFingerprint() <> Before, "released: the fingerprint missed the edit"
        RestoreCell MtmCell, SavedFormula

    'A run that fails releases it as well
        M_Main.gTestFault = "operation"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT, "expected the injected error, got " & ErrorNumber
        Before = CORE_Engine.InputFingerprint()
        MtmCell.Value = ToDbl(MtmCell.Value, 0#) + 1#
        TEST_Kit.Check CORE_Engine.InputFingerprint() <> Before, "after a failed run the fingerprint missed the edit"
        RestoreCell MtmCell, SavedFormula

    'A volatile input recalculated by the return to automatic calculation
    'makes the results out of date, in ResultsStatus as in Results C5 read
    'as the run left it: CheckStatusCell recalculates, and a recalculation
    'may evaluate the status before the input it reads outside its
    'arguments
        MtmCell.Formula = "=" & VBA.Trim$(VBA.Str$(ToDbl(MtmCell.Value, 0#))) & "+ROUND(RAND()*1000000,0)"
        M_Main.gLastRecheck = "not run"
        Result = M_Main.RunSACCR_Silent()
        Shown = SafeStr(GetSheet(SH_RESULTS).Range(RESULTS_STATUS_CELL).Value)
        Trace = "recheck " & M_Main.gLastRecheck & "; stored " & CORE_Engine.LastRunInputs() & _
                "; now " & CORE_Engine.InputFingerprint() & "; state " & CStr(Application.CalculationState) & _
                "; MtM " & SafeStr(MtmCell.Value2)
        TEST_Kit.Check Left$(Shown, 11) = "OUT OF DATE", "Results C5 after a run with a volatile input: " & Shown & _
                       " (" & Trace & "; MtM after " & SafeStr(MtmCell.Value2) & ")"
        TEST_Kit.Check M_Main.ResultsStatus() = "STALE", "volatile input after a run: " & M_Main.ResultsStatus()
        RestoreCell MtmCell, SavedFormula
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "fingerprint.held-while-an-operation-ends", "unexpected error " & Err.Number & ": " & Err.Description
        M_Main.gTestFault = ""
        CORE_Engine.ReleaseInputFingerprint
        RestoreCell MtmCell, SavedFormula

End Sub


Private Sub CaseEditedOutput()
'
'==============================================================================
'                               CaseEditedOutput
'------------------------------------------------------------------------------
' PURPOSE
'   An EAD edited on Results after a run, with the inputs unchanged, makes
'   ResultsStatus() EDITED while Results C5, which checks the inputs only,
'   still says the inputs are unchanged; the evidence export refuses it.
'   An input edited as well makes the results STALE. Restoring the value
'   makes them CURRENT, and so does a new run after another edit (#315).
'   A leg status edited on TradeCalc, which Record run counts, makes them
'   EDITED as well (#832).
'
' UPDATED
'   2026-12-13
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result        As String     'Result line of a run or an export
    Dim OutputCell    As Range      'EAD of the first netting set, edited
    Dim SavedOutput   As Variant    'Its value
    Dim MtmCell       As Range      'MtM of the first trade, edited and restored
    Dim SavedMtm      As Variant    'Its formula
    Dim ExportPath    As String     'Export file, never written
    Dim DiagnosticCell As Range    'Code/Field mutation target
    Dim SavedDiagnostic As Variant 'Original diagnostic value
    Dim c As Long                  'Appended column
    Dim LegCell As Range           'Status of the first TradeCalc leg, edited
    Dim SavedLeg As Variant        'Its value

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "results.edited-output"
        SetState xlCalculationAutomatic, False, False
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a run: " & M_Main.ResultsStatus()

    'Edit an output, as a user could: C5 checks the inputs only.
        Set OutputCell = TableCell(GetSheet(SH_RESULTS), OutputFirstRow(SH_RESULTS), RS_EAD)
        SavedOutput = OutputCell.Value2
        OutputCell.Value2 = ToDbl(SavedOutput, 0#) + 1#
        TEST_Kit.Check M_Main.ResultsStatus() = "EDITED", "after an output edit: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after an output edit"
        ExportPath = Environ$("TEMP")
        If Len(ExportPath) = 0 Then
            ExportPath = ThisWorkbook.Path
        End If
        ExportPath = ExportPath & Application.PathSeparator & "K-SACCR_evidence_test_edited.csv"
        Result = M_Main.ExportEvidence_Silent(ExportPath)
        TEST_Kit.Check Left$(Result, 14) = "RESULT=REFUSED" And InStr(Result, "output cell") > 0, _
                       "export after an output edit: " & Result

    'An input edited as well: the inputs decide first.
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        SavedMtm = MtmCell.Formula
        MtmCell.Value = ToDbl(MtmCell.Value, 0#) + 1#
        TEST_Kit.Check M_Main.ResultsStatus() = "STALE", "after an output and an input edit: " & M_Main.ResultsStatus()
        MtmCell.Formula = SavedMtm

    'Restoring the output, or a new run, makes the results current again.
        OutputCell.Value2 = SavedOutput
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after restoring the output: " & M_Main.ResultsStatus()
        OutputCell.Value2 = ToDbl(SavedOutput, 0#) + 1#
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a new run: " & M_Main.ResultsStatus()
        For c = CK_CODE_COL To CK_FIELD_COL
            Set DiagnosticCell = TableCell(GetSheet(SH_CHECKS), OutputFirstRow(SH_CHECKS), c)
            SavedDiagnostic = DiagnosticCell.Value2
            DiagnosticCell.Value2 = "mutated diagnostic"
            TEST_Kit.Check M_Main.ResultsStatus() = "EDITED", "diagnostic edit was not detected, column " & c
            DiagnosticCell.Value2 = SavedDiagnostic
            TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "diagnostic restore was not detected, column " & c
        Next c

    'A leg edited on TradeCalc, which Record run counts, is an output edit too (#832).
        Set LegCell = TableCell(GetSheet(SH_TRADECALC), OutputFirstRow(SH_TRADECALC), TC_STATUS)
        SavedLeg = LegCell.Value2
        If CStr(SavedLeg) = "OK" Then
            LegCell.Value2 = "EXCLUDED"
        Else
            LegCell.Value2 = "OK"
        End If
        TEST_Kit.Check M_Main.ResultsStatus() = "EDITED", "TradeCalc leg edit was not detected: " & M_Main.ResultsStatus()
        LegCell.Value2 = SavedLeg
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "TradeCalc leg restore was not detected: " & M_Main.ResultsStatus()
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "results.edited-output", "unexpected error " & Err.Number & ": " & Err.Description
        If Not DiagnosticCell Is Nothing Then DiagnosticCell.Value2 = SavedDiagnostic
        If Not LegCell Is Nothing Then LegCell.Value2 = SavedLeg
        RestoreCell MtmCell, SavedMtm
        If Not OutputCell Is Nothing Then
            OutputCell.Value2 = SavedOutput
        End If

End Sub


Private Sub CaseStaleValueType()
'
'==============================================================================
'                              CaseStaleValueType
'------------------------------------------------------------------------------
' PURPOSE
'   After a run, the MtM of the first trade replaced by the same digits as
'   text makes the results STALE, since the engine reads the two
'   differently (#185); putting the number back makes them CURRENT. Two
'   error values give different fingerprints. A number format on the cell
'   leaves the results CURRENT (#197).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim MtmCell            As Range      'MtM of the first trade
    Dim SavedFormula       As Variant    'Its formula
    Dim SavedFormat        As Variant    'Its number format
    Dim NaFingerprint      As String     'Fingerprint with #N/A in the cell
    Dim ValueFingerprint   As String     'Fingerprint with #VALUE! in the cell

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "results.stale-value-type"
        SetState xlCalculationAutomatic, False, False
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        SavedFormula = MtmCell.Formula
        SavedFormat = MtmCell.NumberFormat
        TEST_Kit.Check VarType(MtmCell.Value2) = vbDouble, "the first trade's MtM is not a number"
        M_Main.RunSACCR_Silent
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a run: " & M_Main.ResultsStatus()

    'The same digits, entered as text.
        MtmCell.Value = "'" & CStr(MtmCell.Value2)
        TEST_Kit.Check VarType(MtmCell.Value2) = vbString, "the MtM was not stored as text"
        TEST_Kit.Check M_Main.ResultsStatus() = "STALE", "number as text: " & M_Main.ResultsStatus()
        CheckStatusCell "OUT OF DATE", "number as text"
        MtmCell.Formula = SavedFormula
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "number restored: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "number restored"

    'Two error values.
        MtmCell.Value = CVErr(xlErrNA)
        NaFingerprint = CORE_Engine.InputFingerprint()
        MtmCell.Value = CVErr(xlErrValue)
        ValueFingerprint = CORE_Engine.InputFingerprint()
        TEST_Kit.Check NaFingerprint <> ValueFingerprint, "#N/A and #VALUE! give the same fingerprint " & NaFingerprint
        MtmCell.Formula = SavedFormula

    'Formatting only.
        MtmCell.NumberFormat = "0.000%"
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a number format: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after a number format"
        MtmCell.NumberFormat = SavedFormat
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        RestoreCell MtmCell, SavedFormula
        On Error Resume Next
        If Not MtmCell Is Nothing Then MtmCell.NumberFormat = SavedFormat

End Sub


Private Sub CaseStaleHeaders()
'
'==============================================================================
'                               CaseStaleHeaders
'------------------------------------------------------------------------------
' PURPOSE
'   After a run, a renamed header on Trades or NettingSets makes the
'   results STALE, since the run would stop (#35), and the original header
'   makes them CURRENT again. A bold header, or one changed only in case
'   and spacing, which the schema check accepts, leaves them CURRENT
'   (#197).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim HeaderCell   As Range      'Header edited, Nothing once restored
    Dim SavedBold    As Variant    'Its bold setting
    Dim SavedText    As Variant    'Its formula

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "results.stale-headers"
        SetState xlCalculationAutomatic, False, False
        M_Main.RunSACCR_Silent
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a run: " & M_Main.ResultsStatus()
        EditAndUndo TableCell(GetSheet(SH_TRADES), TableHeaderRow(SH_TRADES), TR_MTM), "Trades MtM header"
        EditAndUndo TableCell(GetSheet(SH_NS), TableHeaderRow(SH_NS), NS_ID), "NettingSets ID header"

    'Formatting only.
        Set HeaderCell = TableCell(GetSheet(SH_TRADES), TableHeaderRow(SH_TRADES), TR_MTM)
        SavedBold = HeaderCell.Font.Bold
        HeaderCell.Font.Bold = Not CBool(SavedBold)
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a bold header: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after a bold header"
        HeaderCell.Font.Bold = SavedBold

    'Case and spacing only: "MtM" as " m tM ".
        SavedText = HeaderCell.Formula
        HeaderCell.Value = " " & LCase$(Left$(CStr(SavedText), 1)) & " " & Mid$(CStr(SavedText), 2) & " "
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a case and spacing edit: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after a case and spacing edit"
        HeaderCell.Formula = SavedText
        Set HeaderCell = Nothing
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        If Not HeaderCell Is Nothing Then
            HeaderCell.Font.Bold = SavedBold
            If Not IsEmpty(SavedText) Then HeaderCell.Formula = SavedText
        End If

End Sub


Private Sub CaseStaleDateSystem()
'
'==============================================================================
'                              CaseStaleDateSystem
'------------------------------------------------------------------------------
' PURPOSE
'   After a run, switching the workbook to the other date system makes the
'   results STALE, since the run stops in a 1904 workbook (#185), and
'   switching back makes them CURRENT (#197).
'
' METHOD
'   Excel need not recalculate Results C5 when only the date system
'   changes, because no input cell changed; the case recalculates the cell
'   itself, as the next input edit would.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SavedDateSystem   As Boolean    'Date system of the workbook
    Dim Switched          As Boolean    'The date system is switched

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "results.stale-date-system"
        SetState xlCalculationAutomatic, False, False
        SavedDateSystem = ThisWorkbook.Date1904
        M_Main.RunSACCR_Silent
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a run: " & M_Main.ResultsStatus()
        ThisWorkbook.Date1904 = Not SavedDateSystem
        Switched = True
        TEST_Kit.Check M_Main.ResultsStatus() = "STALE", "date system switched: " & M_Main.ResultsStatus()
        GetSheet(SH_RESULTS).Range(RESULTS_STATUS_CELL).Calculate
        CheckStatusCell "OUT OF DATE", "date system switched"
        ThisWorkbook.Date1904 = SavedDateSystem
        Switched = False
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "date system restored: " & M_Main.ResultsStatus()
        GetSheet(SH_RESULTS).Range(RESULTS_STATUS_CELL).Calculate
        CheckStatusCell "Inputs unchanged", "date system restored"
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        If Switched Then ThisWorkbook.Date1904 = SavedDateSystem
        If Err.Number <> 0 Then
            TEST_Kit.Fail TEST_Kit.CurrentCase, "could not restore the date system: " & Err.Description
        End If

End Sub


Private Sub CaseManualRecalculation()
'
'==============================================================================
'                           CaseManualRecalculation
'------------------------------------------------------------------------------
' PURPOSE
'   In manual calculation, a formula input whose precedent changed since
'   the last recalculation is brought up to date before the run reads it
'   (#195). The first trade's MtM becomes a formula on its own Comment
'   cell, which the engine does not read; the Comment changes from 1,000 to
'   2,000 without a recalculation, and the run must use an MtM of 2,000
'   (the trade's MtM currency is the reporting currency). The results are
'   then current, and the caller's manual mode is kept.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result      As String     'Result line of the run
    Dim MtmCell     As Range      'MtM of the first trade, made a formula
    Dim NoteCell    As Range      'Comment of the first trade, its precedent
    Dim SavedMtm    As Variant    'Formula of MtmCell before the case
    Dim SavedNote   As Variant    'Formula of NoteCell before the case
    Dim CalcRow     As Long       'TradeCalc row of the first trade

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "run.manual-recalculates-inputs"
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        Set NoteCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_COMMENT)
        SavedMtm = MtmCell.Formula
        SavedNote = NoteCell.Formula
        SetState xlCalculationManual, False, False
        NoteCell.Value = 1000
        MtmCell.Formula = "=" & NoteCell.Address(False, False)
        Application.Calculate
        NoteCell.Value = 2000
        TEST_Kit.Check ToDbl(MtmCell.Value, 0#) = 1000#, "set-up: the MtM formula was recalculated before the run"
        Result = M_Main.RunSACCR_Silent()

    'The first trade is the first TradeCalc row; column 9 is its MtM in
    'the reporting currency.
        CalcRow = OutputFirstRow(SH_TRADECALC)
        TEST_Kit.Check UTxt(TableCell(GetSheet(SH_TRADECALC), CalcRow, 1).Value) = _
                       UTxt(TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_ID).Value), _
                       "the first TradeCalc row is not the first trade"
        TEST_Kit.Check ToDbl(TableCell(GetSheet(SH_TRADECALC), CalcRow, 9).Value, 0#) = 2000#, _
                       "the run read an MtM of " & TableCell(GetSheet(SH_TRADECALC), CalcRow, 9).Value & ", expected 2000"
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after the run: " & M_Main.ResultsStatus()
        CheckState xlCalculationManual, False, False
        RestoreCell MtmCell, SavedMtm
        RestoreCell NoteCell, SavedNote
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "run.manual-recalculates-inputs", "unexpected error " & Err.Number & ": " & Err.Description
        RestoreCell MtmCell, SavedMtm
        RestoreCell NoteCell, SavedNote

End Sub


Private Sub CaseRecalculationPending()
'
'==============================================================================
'                           CaseRecalculationPending
'------------------------------------------------------------------------------
' PURPOSE
'   When the recalculation before a run does not finish (#195), simulated
'   through gTestFault = "recalc", the run raises ERR_RECALC_PENDING, the
'   previous results are no longer reported as current, Excel is restored,
'   and the next run works.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result        As String    'Result line of a run
    Dim ErrorNumber   As Long      'Error raised by the stopped run
    Dim ErrorText     As String    'Its description

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "run.recalculation-pending"
        SetState xlCalculationManual, False, False
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a run: " & M_Main.ResultsStatus()
        M_Main.gTestFault = "recalc"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        ErrorText = Err.Description
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check ErrorNumber = ERR_RECALC_PENDING, "expected ERR_RECALC_PENDING, got " & ErrorNumber & ": " & ErrorText
        TEST_Kit.Check M_Main.ResultsStatus() <> "CURRENT", "results still reported as current after the stopped run"
        CheckState xlCalculationManual, False, False

    'The next run completes and its results are current again.
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "follow-up run: " & Result
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after the follow-up run: " & M_Main.ResultsStatus()
        CheckState xlCalculationManual, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        M_Main.gTestFault = ""
        TEST_Kit.Fail "run.recalculation-pending", "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseRecalculationError()
'
'==============================================================================
'                            CaseRecalculationError
'------------------------------------------------------------------------------
' PURPOSE
'   When the recalculation before a run raises an error (#204), simulated
'   through gTestFault = "recalc-error", the previous results are no longer
'   reported as current, even though a formula input still holds the value
'   the last run used. The first trade's MtM becomes a formula on its own
'   Comment cell, as in CaseManualRecalculation; after a run in manual
'   calculation the Comment changes without a recalculation, so the cached
'   MtM still equals the one the run fingerprinted. The stopped run must
'   raise the injected error itself, restore Excel, and leave the next run
'   working. The status cell on Results must follow each step although
'   calculation stays manual.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result        As String     'Result line of a run
    Dim ErrorNumber   As Long       'Error raised by the stopped run
    Dim ErrorText     As String     'Its description
    Dim MtmCell       As Range      'MtM of the first trade, made a formula
    Dim NoteCell      As Range      'Comment of the first trade, its precedent
    Dim SavedMtm      As Variant    'Formula of MtmCell before the case
    Dim SavedNote     As Variant    'Formula of NoteCell before the case

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "run.recalculation-error"
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        Set NoteCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_COMMENT)
        SavedMtm = MtmCell.Formula
        SavedNote = NoteCell.Formula
        SetState xlCalculationManual, False, False
        NoteCell.Value = 1000
        MtmCell.Formula = "=" & NoteCell.Address(False, False)
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "set-up run: " & Result
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a run: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after a run in manual calculation"

    'The precedent changes but nothing recalculates: the cached MtM is the
    'value the run used, so only the withdrawn fingerprint can show that
    'the results may be out of date.
        NoteCell.Value = 2000
        TEST_Kit.Check ToDbl(MtmCell.Value, 0#) = 1000#, "set-up: the MtM formula was recalculated too early"
        M_Main.gTestFault = "recalc-error"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        ErrorText = Err.Description
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check ErrorNumber = ERR_INJECTED_FAULT, "expected ERR_INJECTED_FAULT, got " & ErrorNumber & ": " & ErrorText
        TEST_Kit.Check ToDbl(MtmCell.Value, 0#) = 1000#, "the cached MtM changed although the recalculation failed"
        TEST_Kit.Check M_Main.ResultsStatus() <> "CURRENT", "results still reported as current after the failed recalculation"
        CheckStatusCell "No results", "after the failed recalculation"
        CheckState xlCalculationManual, False, False

    'The next run recalculates, reads the new MtM and is current again.
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "follow-up run: " & Result
        TEST_Kit.Check ToDbl(TableCell(GetSheet(SH_TRADECALC), OutputFirstRow(SH_TRADECALC), 9).Value, 0#) = 2000#, _
                       "the follow-up run read an MtM of " & TableCell(GetSheet(SH_TRADECALC), OutputFirstRow(SH_TRADECALC), 9).Value & ", expected 2000"
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after the follow-up run: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after the follow-up run"
        CheckState xlCalculationManual, False, False
        RestoreCell MtmCell, SavedMtm
        RestoreCell NoteCell, SavedNote
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        M_Main.gTestFault = ""
        TEST_Kit.Fail "run.recalculation-error", "unexpected error " & Err.Number & ": " & Err.Description
        RestoreCell MtmCell, SavedMtm
        RestoreCell NoteCell, SavedNote

End Sub


Private Sub CaseStaleParams( _
    ByVal Shifted As Boolean)
'
'==============================================================================
'                               CaseStaleParams
'------------------------------------------------------------------------------
' PURPOSE
'   After a run, an edit to the Regimes field of a factor or its header,
'   to a parameter value or to an FX rate makes the results STALE and
'   Results C5 OUT OF DATE, and undoing it makes them CURRENT again; a
'   changed parameter description or cell colour leaves them CURRENT
'   (#152). With Shifted True a column is first inserted before the Params
'   tables, which moves every Params input and workbook name one column to
'   the right, as the issue describes; the run must then give the same
'   result line, fingerprint included, as the unshifted run, and the
'   column is deleted again at the end.
'
' INPUTS
'   Shifted: run the case with a column inserted before the Params tables.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParamsSheet        As Worksheet    'Params sheet
    Dim Inserted           As Boolean      'The extra column is on Params
    Dim Result             As String       'Result line of the run
    Dim FactorColumn       As Long         'Table column of the factor keys
    Dim FxColumn           As Long         'Table column of the FX currencies
    Dim DescriptionCell    As Range        'Description edited, Nothing once restored
    Dim SavedDescription   As Variant      'Its formula
    Dim ColorCell          As Range        'Cell recoloured, Nothing once restored
    Dim SavedColor         As Variant      'Its fill colour

'------------------------------------------------------------------------------
' LAYOUT AND RUN
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase IIf(Shifted, "results.stale-params-shifted", "results.stale-params")
        SetState xlCalculationAutomatic, False, False
        Set ParamsSheet = GetSheet(SH_PARAMS)
        If Shifted Then
            ParamsSheet.Columns(COL_OFFSET + 1).Insert
            Inserted = True
        End If
        FactorColumn = NamedTableCol(NM_SF_TABLE)
        FxColumn = NamedTableCol(NM_FX_TABLE)
        TEST_Kit.Check FactorColumn = IIf(Shifted, 2, 1), "factor table in table column " & FactorColumn
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a run: " & M_Main.ResultsStatus() & " (" & Result & ")"
        CheckStatusCell "Inputs unchanged", "after a run"
        If Shifted Then
            TEST_Kit.Check Result = mParamsRunLine, "shifted run differs: " & Result & " | unshifted: " & mParamsRunLine
        Else
            mParamsRunLine = Result
        End If

'------------------------------------------------------------------------------
' INPUTS: STALE, THEN CURRENT AGAIN
'------------------------------------------------------------------------------
    'Regimes is the eighth factor column: K once shifted, outside the
    'C:J block fingerprinted before #152.
        EditAndUndo TableCell(ParamsSheet, NamedRow(NM_SF_TABLE) + 1, FactorColumn + 7), "factor Regimes"
        EditAndUndo TableCell(ParamsSheet, NamedRow(NM_SF_TABLE), FactorColumn + 7), "factor Regimes header"
        EditAndUndo NamedCell(PRM_ALPHA), "parameter Alpha"
        EditAndUndo TableCell(ParamsSheet, NamedRow(NM_FX_TABLE) + 1, FxColumn + 2), "FX rate"

'------------------------------------------------------------------------------
' NOT INPUTS: STILL CURRENT
'------------------------------------------------------------------------------
    'The description beside a parameter code, then a fill colour.
        Set DescriptionCell = TableCell(ParamsSheet, NamedRow(PRM_ALPHA), ParamsCodeCol() + 1)
        SavedDescription = DescriptionCell.Formula
        DescriptionCell.Value = SafeStr(DescriptionCell.Value) & " (edited)"
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a description edit: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after a description edit"
        DescriptionCell.Formula = SavedDescription
        Set DescriptionCell = Nothing
        Set ColorCell = NamedCell(PRM_ALPHA)
        SavedColor = ColorCell.Interior.Color
        ColorCell.Interior.Color = RGB(255, 0, 0)
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after a colour change: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", "after a colour change"
        ColorCell.Interior.Color = SavedColor
        Set ColorCell = Nothing

'------------------------------------------------------------------------------
' RESTORE THE LAYOUT
'------------------------------------------------------------------------------
        If Inserted Then
            ParamsSheet.Columns(COL_OFFSET + 1).Delete
            Inserted = False
            TEST_Kit.Check NamedTableCol(NM_SF_TABLE) = 1, "factor table not back in table column 1"
            TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", "after deleting the column: " & M_Main.ResultsStatus()
        End If
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
    'Undo whatever is still changed: the description, the colour, the
    'inserted column.
Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        If Not DescriptionCell Is Nothing Then DescriptionCell.Formula = SavedDescription
        If Not ColorCell Is Nothing Then ColorCell.Interior.Color = SavedColor
        If Inserted Then ParamsSheet.Columns(COL_OFFSET + 1).Delete
        If Err.Number <> 0 Then
            TEST_Kit.Fail TEST_Kit.CurrentCase, "could not restore Params: " & Err.Description
        End If

End Sub


Private Sub CaseRestoreParams()
'
'==============================================================================
'                              CaseRestoreParams
'------------------------------------------------------------------------------
' PURPOSE
'   M_Main.RestoreRegulatoryParameters_Silent (#357): from Params holding
'   the regulatory set, a run is REGULATORY; after four parameters (one a
'   convention, one the logical IRBucketOffset) and three factor rows (a
'   factor, the regimes and a key) are changed, a run is WHAT-IF and the
'   restore reports exactly those, with Excel settings as they were.
'   The restore runs in manual calculation, and Results C5 reads OUT OF
'   DATE without a recalculation. Results is then STALE and the
'   evidence export refuses; the next run
'   gives the same result line as the first, fingerprint included, and a
'   second restore changes nothing. The interactive macro restores nothing
'   in silent mode. Params is put back as the case found it, also after an
'   unexpected error.
'
' UPDATED
'   2026-11-06
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result      As String    'What a call returned
    Dim BaseRun     As String    'Result line of the regulatory run
    Dim ExportPath  As String    'Evidence file the export would write

'------------------------------------------------------------------------------
' THE REGULATORY SET, THEN CHANGES
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "params.restore"
        SetState xlCalculationAutomatic, True, True
        SaveParams
        Result = M_Main.RestoreRegulatoryParameters_Silent()
        TEST_Kit.Check Left$(Result, 15) = "RESULT=RESTORED" Or Result = "RESULT=UNCHANGED", "first restore: " & Result
        BaseRun = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, BaseRun, "run_class=REGULATORY", vbBinaryCompare) > 0, "run on the set: " & BaseRun
        NamedCell(PRM_ALPHA).Value = 1.5
        NamedCell(PRM_MPOR_LARGE).Value = 25
        NamedCell(PRM_BDYEAR).Value = 252
        NamedCell(PRM_IRFULL).Value = False
        FactorCell("CR_A", 4).Value = 0.005
        FactorCell("CO_CLIMATIC", 8).Value = "BOTH"
        FactorCell("EQ_INDEX", 1).Value = "EQ_IDX"
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, Result, "run_class=WHAT-IF", vbBinaryCompare) > 0, "run on the changes: " & Result

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'In manual calculation, so that Results C5 is read as the restore left
    'it, without a recalculation.
        SetState xlCalculationManual, True, True
        Result = M_Main.RestoreRegulatoryParameters_Silent()
        TEST_Kit.Check Result = "RESULT=RESTORED; parameters=4; factor_rows=3", "restore: " & Result
        CheckState xlCalculationManual, True, True
        TEST_Kit.Check Left$(SafeStr(GetSheet(SH_RESULTS).Range(RESULTS_STATUS_CELL).Value), 11) = "OUT OF DATE", _
                       "Results C5 after the restore in manual calculation: " & _
                       SafeStr(GetSheet(SH_RESULTS).Range(RESULTS_STATUS_CELL).Value)
        SetState xlCalculationAutomatic, True, True
        TEST_Kit.Check M_Main.ResultsStatus() = "STALE", "after the restore: " & M_Main.ResultsStatus()
        ExportPath = Environ$("TEMP")
        If Len(ExportPath) = 0 Then
            ExportPath = ThisWorkbook.Path
        End If
        ExportPath = ExportPath & Application.PathSeparator & "K-SACCR_evidence_test_restore.csv"
        Result = M_Main.ExportEvidence_Silent(ExportPath)
        TEST_Kit.Check Result = "RESULT=REFUSED; reason=the results are not those of the current inputs; press Run SA-CCR first", _
                       "export after the restore: " & Result
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Result = BaseRun, "run after the restore: " & Result & " | on the set: " & BaseRun
        Result = M_Main.RestoreRegulatoryParameters_Silent()
        TEST_Kit.Check Result = "RESULT=UNCHANGED", "second restore: " & Result

'------------------------------------------------------------------------------
' THE INTERACTIVE MACRO IN SILENT MODE
'------------------------------------------------------------------------------
        NamedCell(PRM_ALPHA).Value = 1.5
        M_Main.RestoreRegulatoryParameters
        TEST_Kit.Check NamedCell(PRM_ALPHA).Value2 = 1.5, "the macro changed Alpha in silent mode"
        TEST_Kit.Check Left$(M_Main.gLastMessage, 21) = "Nothing was restored.", "message: " & M_Main.gLastMessage
        PutParamsBack
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        PutParamsBack

End Sub


Private Sub CaseYearConvention()
'
'==============================================================================
'                          CaseYearConvention
'------------------------------------------------------------------------------
' PURPOSE
'   The day count of Params (#721): with a year of 365 days and the calendar
'   TABLE, empty, the maturity of the first trade is its calendar days over
'   365; with a year of 250 days and the calendar TARGET it is the business
'   days after the reporting date, as SACCR_BusinessDays counts them, over
'   250; with WEEKENDS it is the weekdays alone over 250, more than on
'   TARGET; with NONE and 365 it is the calendar days again (#884); with
'   ACTUAL it is ACT/ACT ISDA on NONE, each calendar year over 365 or 366,
'   and on WEEKENDS each year's weekdays over those of the whole year
'   (#885); with the weekend mask 48 (Friday and Saturday) WEEKENDS counts
'   the other days, and 127 is refused (#892); the day count does not
'   change the class of the run.
'
' UPDATED
'   2026-12-01
'==============================================================================
'

    Dim Result      As String    'What a call returned
    Dim TradeSheet  As Worksheet 'TradeCalc
    Dim Inputs      As Worksheet 'Trades
    Dim FirstRow    As Long      'First TradeCalc row
    Dim TradeId     As String    'Its trade
    Dim InputRow    As Long      'The row of that trade on Trades
    Dim LastInput   As Long      'Last row of Trades
    Dim Maturity    As Double    'Its maturity date, or its end date
    Dim AsOf        As Double    'Reporting date
    Dim CalendarM   As Double    'M in calendar days over 365
    Dim BusinessM   As Double    'M in business days over 250
    Dim BusinessDays As Variant  'The count of the function
    Dim WeekdayM    As Double    'M in weekdays over 250 (#884)
    Dim FirstYear   As Long      'Year of the reporting date (#885)
    Dim LastYear    As Long      'Year of the maturity
    Dim NextJan     As Double    '1 January after the reporting date
    Dim LastJan     As Double    '1 January of the year of the maturity
    Dim Expected    As Double    'M on ACTUAL, derived here

        On Error GoTo Unexpected
        TEST_Kit.BeginCase "params.day-count"
        SetState xlCalculationAutomatic, True, True
        SaveParams
        Result = M_Main.RestoreRegulatoryParameters_Silent()
        NamedCell(PRM_DAYCOUNT).Value = 365
        NamedCell(PRM_CALENDAR).Value = "TABLE"
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, Result, "run_class=REGULATORY", vbBinaryCompare) > 0, "run on the set: " & Result
        Set TradeSheet = GetSheet(SH_TRADECALC)
        Set Inputs = GetSheet(SH_TRADES)
        FirstRow = OutputFirstRow(SH_TRADECALC)
        TradeId = SafeStr(TableCell(TradeSheet, FirstRow, TC_ID).Value2)
        LastInput = LastDataRow(Inputs, TableFirstRow(SH_TRADES), TR_ID)
        For InputRow = TableFirstRow(SH_TRADES) To LastInput
            If StrComp(SafeStr(TableCell(Inputs, InputRow, TR_ID).Value2), TradeId, vbTextCompare) = 0 Then
                Exit For
            End If
        Next InputRow
        Maturity = Val(SafeStr(TableCell(Inputs, InputRow, TR_MAT).Value2))
        If Maturity <= 0# Then
            Maturity = Val(SafeStr(TableCell(Inputs, InputRow, TR_END).Value2))
        End If
        AsOf = CDbl(NamedCell(PRM_ASOF).Value2)
        CalendarM = CDbl(TableCell(TradeSheet, FirstRow, TC_M).Value2)
        TEST_Kit.Check Abs(CalendarM - (Maturity - AsOf) / 365#) < 0.000000000001, _
                       "M on 365 days and the empty table is not the calendar days over 365: " & CStr(CalendarM)

        NamedCell(PRM_DAYCOUNT).Value = 250
        NamedCell(PRM_CALENDAR).Value = "TARGET"
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, Result, "run_class=REGULATORY", vbBinaryCompare) > 0, "the day count changed the class of the run: " & Result
        BusinessM = CDbl(TableCell(TradeSheet, FirstRow, TC_M).Value2)
        BusinessDays = SACCR_BusinessDays(AsOf, Maturity)
        TEST_Kit.Check Not IsError(BusinessDays), "SACCR_BusinessDays: " & CStr(BusinessDays)
        TEST_Kit.Check Abs(BusinessM - CDbl(BusinessDays) / 250#) < 0.000000000001, _
                       "M on 250 days and TARGET is not the business days over 250: " & CStr(BusinessM)
        TEST_Kit.Check Abs(BusinessM - CalendarM) > 0.000000001, "M is the same on both conventions: " & CStr(BusinessM)

        NamedCell(PRM_CALENDAR).Value = "WEEKENDS"
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, Result, "calendar=WEEKENDS", vbBinaryCompare) > 0, "the run does not record WEEKENDS: " & Result
        WeekdayM = CDbl(TableCell(TradeSheet, FirstRow, TC_M).Value2)
        BusinessDays = SACCR_BusinessDays(AsOf, Maturity, , False)
        TEST_Kit.Check Not IsError(BusinessDays), "SACCR_BusinessDays without TARGET: " & CStr(BusinessDays)
        TEST_Kit.Check Abs(WeekdayM - CDbl(BusinessDays) / 250#) < 0.000000000001, _
                       "M on 250 days and WEEKENDS is not the weekdays over 250: " & CStr(WeekdayM)
        TEST_Kit.Check WeekdayM > BusinessM, "M on WEEKENDS is not above M on TARGET: " & CStr(WeekdayM)

        NamedCell(PRM_DAYCOUNT).Value = 365
        NamedCell(PRM_CALENDAR).Value = "NONE"
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, Result, "holiday_table=unused", vbBinaryCompare) > 0, "NONE reads the table: " & Result
        TEST_Kit.Check Abs(CDbl(TableCell(TradeSheet, FirstRow, TC_M).Value2) - CalendarM) < 0.000000000001, _
                       "M on 365 days and NONE is not the calendar days over 365: " & _
                       CStr(TableCell(TradeSheet, FirstRow, TC_M).Value2)

    'ACTUAL (#885): the years split on 1 January, as ACT/ACT ISDA, the whole
    'years between counting 1 each
        FirstYear = Year(AsOf)
        LastYear = Year(Maturity)
        NextJan = CDbl(DateSerial(FirstYear + 1, 1, 1))
        LastJan = CDbl(DateSerial(LastYear, 1, 1))
        NamedCell(PRM_DAYCOUNT).Value = "ACTUAL"
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, Result, "year_convention=ACTUAL", vbBinaryCompare) > 0, "the run does not record ACTUAL: " & Result
        TEST_Kit.Check LastYear > FirstYear, "the first trade matures in the year of the reporting date: " & CStr(Maturity)
        Expected = (NextJan - AsOf) / (NextJan - CDbl(DateSerial(FirstYear, 1, 1))) + (LastYear - FirstYear - 1) + _
                   (Maturity - LastJan) / (CDbl(DateSerial(LastYear + 1, 1, 1)) - LastJan)
        TEST_Kit.Check Abs(CDbl(TableCell(TradeSheet, FirstRow, TC_M).Value2) - Expected) < 0.000000000001, _
                       "M on ACTUAL and NONE is not ACT/ACT ISDA: " & CStr(TableCell(TradeSheet, FirstRow, TC_M).Value2) & _
                       " for " & CStr(Expected)

        NamedCell(PRM_CALENDAR).Value = "WEEKENDS"
        Result = M_Main.RunSACCR_Silent()
        Expected = SACCR_BusinessDays(AsOf, NextJan, , False) / _
                   SACCR_BusinessDays(CDbl(DateSerial(FirstYear, 1, 1)), NextJan, , False) + (LastYear - FirstYear - 1) + _
                   SACCR_BusinessDays(LastJan, Maturity, , False) / _
                   SACCR_BusinessDays(LastJan, CDbl(DateSerial(LastYear + 1, 1, 1)), , False)
        TEST_Kit.Check Abs(CDbl(TableCell(TradeSheet, FirstRow, TC_M).Value2) - Expected) < 0.000000000001, _
                       "M on ACTUAL and WEEKENDS is not each year's weekdays over its own: " & _
                       CStr(TableCell(TradeSheet, FirstRow, TC_M).Value2) & " for " & CStr(Expected)

    'A Friday and Saturday weekend (#892): the business days of the mask 48
        NamedCell(PRM_DAYCOUNT).Value = 250
        NamedCell(PRM_WEEKEND).Value = 48
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, Result, "weekend_mask=48", vbBinaryCompare) > 0, "the run does not record the mask: " & Result
        Expected = SACCR_BusinessDays(AsOf, Maturity, , False, 48) / 250#
        TEST_Kit.Check Abs(CDbl(TableCell(TradeSheet, FirstRow, TC_M).Value2) - Expected) < 0.000000000001, _
                       "M on WEEKENDS and the mask 48 is not its business days over 250: " & _
                       CStr(TableCell(TradeSheet, FirstRow, TC_M).Value2) & " for " & CStr(Expected)
        NamedCell(PRM_WEEKEND).Value = 127
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, Result, DIAG_PRM_WEEKEND, vbBinaryCompare) > 0, "a weekend of every day was not refused: " & Result
        PutParamsBack
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        PutParamsBack

End Sub


Private Sub CaseDownloadClosingPrices()
'
'==============================================================================
'                        CaseDownloadClosingPrices
'------------------------------------------------------------------------------
' PURPOSE
'   Download prices on Params (#721). In an Excel without STOCKHISTORY, which
'   the faults "prices-unavailable" and "prices-name-error" stand for, the
'   lookup refuses and says why, the rates stay as they were, no formula is
'   left in the hidden scratch column and the calculation mode is as it
'   was. With the fault "prices-fixed", which stands for prices that came
'   (2 for every pair, none for the first), the rates of the others take the
'   price, the first keeps its rate, the reporting currency, set to 1.5
'   before, takes 1, the
'   date of the prices is the reporting date and the scratch column is
'   empty, and the source of the prices is the closing price (#745), which
'   a run records with the date while the table is as downloaded. The
'   rates, the date, the source and the fingerprint of the table are put
'   back.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result      As String    'What a call returned
    Dim ParamsSheet As Worksheet 'Params
    Dim HeaderRow   As Long      'Header row of the FX table
    Dim KeyColumn   As Long      'Its key column
    Dim LastRow     As Long      'Last row of the FX table
    Dim Rates       As Range     'The rates of the currencies below the reporting currency
    Dim Scratch     As Range     'The hidden scratch column of the lookup
    Dim SavedRates  As Variant   'The rates, formulas included
    Dim SavedDate   As Variant   'The date of the prices before
    Dim SavedSource As Variant   'The source of the prices before
    Dim SavedPrint  As Variant   'The fingerprint of the table as downloaded before (#745)
    Dim Reporting   As Range     'The rate of the reporting currency
    Dim SavedReport As Variant   'It, as a formula
    Dim Count       As Long      'Currencies below the reporting currency
    Dim i           As Long      'Currency

'------------------------------------------------------------------------------
' LOOK UP WITH FAULTS
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "params.download-closing-prices"
        SetState xlCalculationAutomatic, True, True
        Set ParamsSheet = GetSheet(SH_PARAMS)
        HeaderRow = NamedRow(NM_FX_TABLE)
        KeyColumn = NamedTableCol(NM_FX_TABLE)
        LastRow = HeaderRow + 1
        Do While Not IsBlankCell(TableCell(ParamsSheet, LastRow + 1, KeyColumn).Value)
            LastRow = LastRow + 1
        Loop
        Count = LastRow - HeaderRow - 1
        Set Rates = TableRange(ParamsSheet, HeaderRow + 2, KeyColumn + FX_COL_RATE, LastRow, KeyColumn + FX_COL_RATE)
        Set Scratch = TableRange(ParamsSheet, HeaderRow + 2, KeyColumn + FX_COL_PRICE, LastRow, KeyColumn + FX_COL_PRICE)
        SavedRates = Rates.Formula
        SavedDate = NamedCell(NM_FX_PRICE_DATE).Value2
        SavedSource = NamedCell(NM_FX_PRICE_SRC).Value2
        SavedPrint = NamedCell(NM_FX_PRICE_FP).Value2
        Set Reporting = TableCell(ParamsSheet, HeaderRow + 1, KeyColumn + FX_COL_RATE)
        SavedReport = Reporting.Formula
        M_Main.gTestFault = "prices-unavailable"
        Result = M_Main.DownloadClosingPrices_Silent()
        M_Main.gTestFault = ""
        TEST_Kit.Check InStr(Result, "RESULT=REFUSED; reason=STOCKHISTORY is not available") = 1, "refusal: " & Result
        TEST_Kit.Check RatesAsSaved(Rates, SavedRates), "the rates are as they were"
        TEST_Kit.Check Application.WorksheetFunction.CountA(Scratch) = 0, "the scratch column is empty"
        TEST_Kit.Check Application.Calculation = xlCalculationAutomatic, "the calculation mode is as it was"
        M_Main.gTestFault = "prices-name-error"
        Result = M_Main.DownloadClosingPrices_Silent()
        M_Main.gTestFault = ""
        TEST_Kit.Check InStr(Result, "RESULT=REFUSED; reason=STOCKHISTORY is not available") = 1, "#NAME? refusal: " & Result
        TEST_Kit.Check RatesAsSaved(Rates, SavedRates), "after #NAME? the rates are as they were"
        TEST_Kit.Check Application.WorksheetFunction.CountA(Scratch) = 0, "after #NAME? the scratch column is empty"
        M_Main.gTestFault = "prices-none"
        Result = M_Main.DownloadClosingPrices_Silent()
        M_Main.gTestFault = ""
        TEST_Kit.Check InStr(Result, "RESULT=REFUSED; reason=no price came for any currency") = 1, "no price: " & Result
        TEST_Kit.Check RatesAsSaved(Rates, SavedRates), "with no price the rates are as they were"
        TEST_Kit.Check ToDbl(NamedCell(NM_FX_PRICE_DATE).Value2, 0#) = ToDbl(SavedDate, 0#), "with no price the date is as it was"

'------------------------------------------------------------------------------
' LOOK UP WITH PRICES
'------------------------------------------------------------------------------
        Reporting.Value2 = 1.5
        M_Main.gTestFault = "prices-fixed"
        Result = M_Main.DownloadClosingPrices_Silent()
        M_Main.gTestFault = ""
        TEST_Kit.Check InStr(Result, "RESULT=PRICED; rates=" & (Count - 1) & "; without_price=1; codes=") = 1, "prices: " & Result
        TEST_Kit.Check CStr(Rates.Cells(1, 1).Formula) = CStr(SavedRates(1, 1)), "a currency with no price keeps its rate"
        TEST_Kit.Check ToDbl(Rates.Cells(2, 1).Value2, 0#) = 2#, "a rate takes the price"
        TEST_Kit.Check ToDbl(Rates.Cells(Count, 1).Value2, 0#) = 2#, "the last rate takes the price"
        TEST_Kit.Check ToDbl(Reporting.Value2, 0#) = 1#, "the rate of the reporting currency is set to 1"
        TEST_Kit.Check ToDbl(NamedCell(NM_FX_PRICE_DATE).Value2, 0#) = ToDbl(NamedCell(PRM_ASOF).Value2, -1#), _
                       "the date of the prices is the reporting date"
        TEST_Kit.Check SafeStr(NamedCell(NM_FX_PRICE_SRC).Value2) = FX_SOURCE_CLOSING, _
                       "the source of the prices is the closing price"
        TEST_Kit.Check CORE_Engine.FxSourceText() = FX_SOURCE_CLOSING & " of " & _
                       Format$(CDate(NamedCell(PRM_ASOF).Value2), "yyyy-mm-dd"), _
                       "a run records the closing prices of the reporting date (#745): " & CORE_Engine.FxSourceText()
        TEST_Kit.Check Application.WorksheetFunction.CountA(Scratch) = 0, "after the prices the scratch column is empty"
        Rates.Formula = SavedRates
        Reporting.Formula = SavedReport
        NamedCell(NM_FX_PRICE_DATE).Value2 = SavedDate
        NamedCell(NM_FX_PRICE_SRC).Value2 = SavedSource
        PutPrintBack SavedPrint
        Exit Sub

Unexpected:
        M_Main.gTestFault = ""
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        If Not Rates Is Nothing Then
            Rates.Formula = SavedRates
            NamedCell(NM_FX_PRICE_DATE).Value2 = SavedDate
            NamedCell(NM_FX_PRICE_SRC).Value2 = SavedSource
            PutPrintBack SavedPrint
        End If
        If Not Reporting Is Nothing Then
            Reporting.Formula = SavedReport
        End If

End Sub


Private Sub CaseEcbAnswer()
'
'==============================================================================
'                                CaseEcbAnswer
'------------------------------------------------------------------------------
' PURPOSE
'   The reading of an answer of the ECB data portal (#745), on the sample
'   of tests/fixtures/ecb/EXR_D_sample.csv (EcbSample): for each currency
'   the latest fixing on or before the date, as published, a later one
'   left aside; on a closing day the fixing before it; no rate for a
'   currency the ECB does not publish, nor in an empty answer; the full
'   layout of the portal, with quoted fields; and a refusal, with the line
'   and the reason, for a missing column, an HTML page, a decimal comma, a
'   number that is not one, a date that does not exist, an unclosed quote
'   and a rate not against the euro. The address of the request.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Codes(1 To 4)   As String    'USD, JPY, GBP and TWD
    Dim Pair(1 To 2)    As String    'USD and JPY
    Dim PerEuro()       As Double    'The rates read
    Dim Days()          As Date      'Their days
    Dim Problem         As String    'Why an answer was refused
    Dim Ok              As Boolean   'The answer was read
    Dim Header          As String    'The header of the sample
    Dim Line            As String    'A line of the sample

'------------------------------------------------------------------------------
' READ THE SAMPLE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "params.ecb-answer"
        Codes(1) = "USD"
        Codes(2) = "JPY"
        Codes(3) = "GBP"
        Codes(4) = "TWD"
        Ok = M_Main.EcbLatestRates(EcbSample(), Codes, DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Ok And Len(Problem) = 0, "the sample is read: " & Problem
        TEST_Kit.Check PerEuro(1) = 1.1725 And Days(1) = DateSerial(2026, 9, 30), _
                       "USD is the fixing of the date as published, not the later one: " & PerEuro(1)
        TEST_Kit.Check PerEuro(2) = 174.25 And PerEuro(3) = 0.8725, "JPY and GBP: " & PerEuro(2) & " " & PerEuro(3)
        TEST_Kit.Check PerEuro(4) = 0#, "a currency the ECB does not publish has no rate: " & PerEuro(4)
        Ok = M_Main.EcbLatestRates(EcbSample(), Codes, DateSerial(2026, 9, 27), PerEuro, Days, Problem)
        TEST_Kit.Check Ok And PerEuro(1) = 1.165 And Days(1) = DateSerial(2026, 9, 25), _
                       "on a closing day the fixing before it: " & PerEuro(1)
        Ok = M_Main.EcbLatestRates(vbNullString, Codes, DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Ok And PerEuro(1) = 0# And PerEuro(2) = 0# And PerEuro(3) = 0#, "an empty answer has no rate"
        Header = "KEY,FREQ,CURRENCY,CURRENCY_DENOM,EXR_TYPE,EXR_SUFFIX,TIME_PERIOD,OBS_VALUE,OBS_STATUS,OBS_CONF," & _
                 "OBS_PRE_BREAK,OBS_COM,TIME_FORMAT,BREAKS,COLLECTION,COMPILING_ORG,DISS_ORG,DOM_SER_IDS,PUBL_ECB," & _
                 "PUBL_MU,PUBL_PUBLIC,UNIT_INDEX_BASE,COMPILATION,COVERAGE,DECIMALS,NAT_TITLE,SOURCE_AGENCY," & _
                 "SOURCE_PUB,TITLE,TITLE_COMPL,UNIT,UNIT_MULT"
        Line = "EXR.D.JPY.EUR.SP00.A,D,JPY,EUR,SP00,A,2026-09-30,175.5,A,F,,,P1D,,A,,,,,,,99Q1=100,,,2,,4F0,," & _
               "Japanese yen/Euro ECB reference exchange rate," & _
               """ECB reference exchange rate, Japanese yen/Euro, 2.15 pm (C.E.T.)"",JPY,0"
        Ok = M_Main.EcbLatestRates(Header & vbCrLf & Line & vbCrLf, Codes, DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Ok And PerEuro(2) = 175.5, "the full layout, with quoted fields: " & Problem

'------------------------------------------------------------------------------
' REFUSE WHAT IS NOT THE CSV EXPECTED
'------------------------------------------------------------------------------
        Header = Split(EcbSample(), vbLf)(0)
        Ok = M_Main.EcbLatestRates("KEY,FREQ,CURRENCY" & vbLf & "EXR.D.USD.EUR.SP00.A,D,USD", Codes, _
                                   DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Not Ok And InStr(Problem, "no column TIME_PERIOD") > 0, "a missing column: " & Problem
        Ok = M_Main.EcbLatestRates("<!DOCTYPE html><html><body>Sign in to the proxy</body></html>", Codes, _
                                   DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Not Ok And InStr(Problem, "is not the CSV expected") > 0, "an HTML page: " & Problem
        Ok = M_Main.EcbLatestRates(Header & vbLf & "EXR.D.USD.EUR.SP00.A,D,USD,EUR,SP00,A,2026-09-30,1,17", Codes, _
                                   DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Not Ok And InStr(Problem, "line 2 of the answer") = 1 And InStr(Problem, "9 fields, the header 8") > 0, _
                       "a decimal comma: " & Problem
        Ok = M_Main.EcbLatestRates(Header & vbLf & "EXR.D.USD.EUR.SP00.A,D,USD,EUR,SP00,A,2026-09-30,1.17x", Codes, _
                                   DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Not Ok And InStr(Problem, "is not a number") > 0, "a rate that is not a number: " & Problem
        Ok = M_Main.EcbLatestRates(Header & vbLf & "EXR.D.USD.EUR.SP00.A,D,USD,EUR,SP00,A,2026-02-30,1.17", Codes, _
                                   DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Not Ok And InStr(Problem, "does not exist") > 0, "a date that does not exist: " & Problem
        Ok = M_Main.EcbLatestRates(Header & vbLf & """EXR.D.USD.EUR.SP00.A,D,USD,EUR,SP00,A,2026-09-30,1.17", Codes, _
                                   DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Not Ok And InStr(Problem, "a quote is not closed") > 0, "an unclosed quote: " & Problem
        Ok = M_Main.EcbLatestRates(Header & vbLf & "EXR.D.USD.GBP.SP00.A,D,USD,GBP,SP00,A,2026-09-30,1.17", Codes, _
                                   DateSerial(2026, 9, 30), PerEuro, Days, Problem)
        TEST_Kit.Check Not Ok And InStr(Problem, "not against the euro") > 0, "a rate not against the euro: " & Problem

'------------------------------------------------------------------------------
' THE REQUEST
'------------------------------------------------------------------------------
        Pair(1) = "USD"
        Pair(2) = "JPY"
        TEST_Kit.Check M_Main.EcbRequestUrl(Pair, DateSerial(2026, 9, 30)) = _
                       "https://data-api.ecb.europa.eu/service/data/EXR/D.USD+JPY.EUR.SP00.A?startPeriod=2026-09-23" & _
                       "&endPeriod=2026-09-30&format=csvdata&detail=dataonly", _
                       "the request: " & M_Main.EcbRequestUrl(Pair, DateSerial(2026, 9, 30))
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseDownloadEcbRates()
'
'==============================================================================
'                            CaseDownloadEcbRates
'------------------------------------------------------------------------------
' PURPOSE
'   Download prices from the ECB (#745), with the fault "ecb-answer" that
'   hands the sample (EcbSample) back in place of the portal: the rates of
'   the reporting date as published, the other currencies kept, the date
'   and the source written; the source read from FX_Source; on a closing
'   day the fixing before it, named in the result; with USD as reporting
'   currency every rate crossed through the euro; the rate of the
'   reporting currency set to 1 each time. A run records the ECB as the
'   source while the table is as downloaded, "Manual (edited after ...)"
'   once a rate is edited, and the ECB again when the rate is typed back.
'   Refusals that change
'   nothing: no rate of the reporting currency, no connection, HTTP 503, a
'   time-out, an HTML page, an empty answer, a reporting date changed
'   while the answer was awaited (fault "ecb-edit") and an unknown source. A
'   failure while the rates are written puts them back with their date,
'   source and fingerprint. Params is put back as the case found it.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result        As String       'What a call returned
    Dim ParamsSheet   As Worksheet    'Params
    Dim HeaderRow     As Long         'Header row of the FX table
    Dim KeyColumn     As Long         'Its key column
    Dim LastRow       As Long         'Last row of the FX table
    Dim AllRates      As Range        'Every rate of the table
    Dim SavedRates    As Variant      'The rates, formulas included
    Dim SavedDate     As Variant      'The date of the rates before
    Dim SavedSource   As Variant      'Their source before
    Dim SavedPrint    As Variant      'The fingerprint of the table as downloaded before (#745)
    Dim SavedAsOf     As Variant      'The reporting date, as a formula
    Dim SavedCcy      As Variant      'The reporting currency
    Dim SavedChoice   As Variant      'FX_Source
    Dim SavedCny      As Double       'The rate of CNY, which the sample does not have
    Dim SavedUsd      As Double       'The rate of USD
    Dim Count         As Long         'Currencies below the reporting currency
    Dim Faults        As Variant      'Faults that refuse
    Dim Reasons       As Variant      'The start of each refusal
    Dim f             As Long         'Fault
    Dim ErrNumber     As Long         'An error raised by the lookup

'------------------------------------------------------------------------------
' FROM THE SAMPLE ANSWER
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "params.download-ecb-rates"
        SetState xlCalculationAutomatic, True, True
        Set ParamsSheet = GetSheet(SH_PARAMS)
        HeaderRow = NamedRow(NM_FX_TABLE)
        KeyColumn = NamedTableCol(NM_FX_TABLE)
        LastRow = HeaderRow + 1
        Do While Not IsBlankCell(TableCell(ParamsSheet, LastRow + 1, KeyColumn).Value)
            LastRow = LastRow + 1
        Loop
        Count = LastRow - HeaderRow - 1
        Set AllRates = TableRange(ParamsSheet, HeaderRow + 1, KeyColumn + FX_COL_RATE, LastRow, KeyColumn + FX_COL_RATE)
        SavedRates = AllRates.Formula
        SavedDate = NamedCell(NM_FX_PRICE_DATE).Value2
        SavedSource = NamedCell(NM_FX_PRICE_SRC).Value2
        SavedPrint = NamedCell(NM_FX_PRICE_FP).Value2
        SavedAsOf = NamedCell(PRM_ASOF).Formula
        SavedCcy = NamedCell(PRM_REPCCY).Formula
        SavedChoice = NamedCell(NM_FX_SOURCE).Formula
        SavedCny = FxRateOf("CNY")
        SavedUsd = FxRateOf("USD")
        NamedCell(PRM_REPCCY).Value2 = "EUR"
        NamedCell(PRM_ASOF).Value2 = CDbl(DateSerial(2026, 9, 30))
        AllRates.Cells(1, 1).Value2 = 1.5
        M_Main.gTestEcbAnswer = EcbSample()
        M_Main.gTestFault = "ecb-answer"
        Result = M_Main.DownloadClosingPrices_Silent(FX_SOURCE_ECB)
        TEST_Kit.Check InStr(Result, "RESULT=PRICED; rates=3; without_price=" & (Count - 3) & "; codes=") = 1 And _
                       InStr(Result, "; source=ECB") > 0 And InStr(Result, "; fixing=") = 0, "ECB: " & Result
        TEST_Kit.Check FxRateOf("USD") = 1.1725 And FxRateOf("JPY") = 174.25 And FxRateOf("GBP") = 0.8725, _
                       "the rates are the fixings of the reporting date as published: " & FxRateOf("USD")
        TEST_Kit.Check FxRateOf("CNY") = SavedCny, "a currency the answer has no rate for keeps its rate"
        TEST_Kit.Check FxRateOf("EUR") = 1#, "the rate of the reporting currency, 1.5 before, is set to 1"
        TEST_Kit.Check ToDbl(NamedCell(NM_FX_PRICE_DATE).Value2, 0#) = CDbl(DateSerial(2026, 9, 30)), _
                       "the date of the rates is the reporting date"
        TEST_Kit.Check SafeStr(NamedCell(NM_FX_PRICE_SRC).Value2) = FX_SOURCE_ECB, "the source of the rates is the ECB"

    'A run records the source while the table is as downloaded, and a
    'rate edited after the download as manual (#745)
        TEST_Kit.Check CORE_Engine.FxSourceText() = FX_SOURCE_ECB & " of 2026-09-30", _
                       "the source recorded: " & CORE_Engine.FxSourceText()
        FxRateCell("USD").Value2 = 1.2
        TEST_Kit.Check CORE_Engine.FxSourceText() = FX_SOURCE_MANUAL & " (edited after " & FX_SOURCE_ECB & " download)", _
                       "a rate edited after the download: " & CORE_Engine.FxSourceText()
        FxRateCell("USD").Value2 = 1.1725
        TEST_Kit.Check CORE_Engine.FxSourceText() = FX_SOURCE_ECB & " of 2026-09-30", _
                       "the rate typed back as downloaded: " & CORE_Engine.FxSourceText()

'------------------------------------------------------------------------------
' FROM THE CELL, ON A CLOSING DAY, AND CROSSED
'------------------------------------------------------------------------------
        AllRates.Formula = SavedRates
        NamedCell(NM_FX_SOURCE).Value2 = FX_SOURCE_ECB
        NamedCell(PRM_ASOF).Value2 = CDbl(DateSerial(2026, 9, 27))
        Result = M_Main.DownloadClosingPrices_Silent()
        TEST_Kit.Check InStr(Result, "; source=ECB; fixing=2026-09-25") > 0, "the source in the cell, on a Sunday: " & Result
        TEST_Kit.Check FxRateOf("USD") = 1.165, "on a closing day the rate is the fixing before it: " & FxRateOf("USD")
        AllRates.Formula = SavedRates
        NamedCell(PRM_ASOF).Value2 = CDbl(DateSerial(2026, 9, 30))
        NamedCell(PRM_REPCCY).Value2 = "USD"
        Result = M_Main.DownloadClosingPrices_Silent(FX_SOURCE_ECB)
        TEST_Kit.Check InStr(Result, "RESULT=PRICED; rates=3; without_price=" & (Count - 3) & "; codes=") = 1, _
                       "crossed: " & Result
        TEST_Kit.Check Abs(FxRateOf("EUR") - 1# / 1.1725) < 0.000000000001 And _
                       Abs(FxRateOf("JPY") - 174.25 / 1.1725) < 0.000000000001 And _
                       Abs(FxRateOf("GBP") - 0.8725 / 1.1725) < 0.000000000001, _
                       "the rates are crossed through the euro: " & FxRateOf("EUR") & " " & FxRateOf("JPY")
        TEST_Kit.Check FxRateOf("USD") = 1# And SavedUsd <> 1#, "the rate of the reporting currency USD is set to 1"

'------------------------------------------------------------------------------
' REFUSALS CHANGE NOTHING
'------------------------------------------------------------------------------
        AllRates.Formula = SavedRates
        NamedCell(NM_FX_PRICE_DATE).Value2 = SavedDate
        NamedCell(NM_FX_PRICE_SRC).Value2 = SavedSource
        PutPrintBack SavedPrint
        NamedCell(PRM_REPCCY).Value2 = "CNY"
        Result = M_Main.DownloadClosingPrices_Silent(FX_SOURCE_ECB)
        TEST_Kit.Check InStr(Result, "RESULT=REFUSED; reason=the ECB published no reference rate of the " & _
                       "reporting currency CNY") = 1, "no rate of the reporting currency: " & Result
        NamedCell(PRM_REPCCY).Value2 = "EUR"
        Faults = Array("ecb-offline", "ecb-http", "ecb-timeout", "ecb-answer", "ecb-answer")
        Reasons = Array("the ECB data portal could not be reached", "the ECB data portal answered HTTP 503", _
                        "the ECB data portal did not answer within", _
                        "the answer of the ECB data portal is not the CSV expected", _
                        "the ECB published no reference rate for any currency")
        For f = 0 To 4
            M_Main.gTestEcbAnswer = IIf(f = 3, "<html><body>Sign in to the proxy</body></html>", vbNullString)
            M_Main.gTestFault = CStr(Faults(f))
            Result = M_Main.DownloadClosingPrices_Silent(FX_SOURCE_ECB)
            TEST_Kit.Check InStr(Result, "RESULT=REFUSED; reason=" & Reasons(f)) = 1, Faults(f) & ": " & Result
        Next f
        M_Main.gTestEcbAnswer = EcbSample()
        M_Main.gTestFault = "ecb-edit"
        Result = M_Main.DownloadClosingPrices_Silent(FX_SOURCE_ECB)
        TEST_Kit.Check InStr(Result, "RESULT=REFUSED; reason=the reporting date, the reporting currency or a currency " & _
                       "code was changed while the rates came in") = 1, "an input changed while waiting: " & Result
        NamedCell(PRM_ASOF).Value2 = CDbl(DateSerial(2026, 9, 30))
        TEST_Kit.Check RatesAsSaved(AllRates, SavedRates) And _
                       ToDbl(NamedCell(NM_FX_PRICE_DATE).Value2, 0#) = ToDbl(SavedDate, 0#) And _
                       SafeStr(NamedCell(NM_FX_PRICE_SRC).Value2) = SafeStr(SavedSource) And _
                       SafeStr(NamedCell(NM_FX_PRICE_FP).Value2) = SafeStr(SavedPrint), _
                       "after the refusals the rates, their date, source and fingerprint are as they were"
        TEST_Kit.Check Application.Calculation = xlCalculationAutomatic, "the calculation mode is as it was"

'------------------------------------------------------------------------------
' A FAILURE WHILE THE RATES ARE WRITTEN, AN UNKNOWN SOURCE
'------------------------------------------------------------------------------
        M_Main.gTestEcbAnswer = EcbSample()
        M_Main.gTestFault = "ecb-write"
        On Error Resume Next
        Result = M_Main.DownloadClosingPrices_Silent(FX_SOURCE_ECB)
        ErrNumber = Err.Number
        On Error GoTo Unexpected
        TEST_Kit.Check ErrNumber = ERR_INJECTED_FAULT, "the failure is raised: " & ErrNumber
        TEST_Kit.Check RatesAsSaved(AllRates, SavedRates) And _
                       ToDbl(NamedCell(NM_FX_PRICE_DATE).Value2, 0#) = ToDbl(SavedDate, 0#) And _
                       SafeStr(NamedCell(NM_FX_PRICE_SRC).Value2) = SafeStr(SavedSource) And _
                       SafeStr(NamedCell(NM_FX_PRICE_FP).Value2) = SafeStr(SavedPrint), _
                       "after the failure the rates, their date, source and fingerprint are put back"
        M_Main.gTestFault = ""
        Result = M_Main.DownloadClosingPrices_Silent("Bloomberg")
        TEST_Kit.Check InStr(Result, "RESULT=REFUSED; reason=the source of the rates is 'Bloomberg'") = 1, _
                       "unknown source: " & Result
        PutEcbCaseBack AllRates, SavedRates, SavedDate, SavedSource, SavedAsOf, SavedCcy, SavedChoice, SavedPrint
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        PutEcbCaseBack AllRates, SavedRates, SavedDate, SavedSource, SavedAsOf, SavedCcy, SavedChoice, SavedPrint

End Sub


Private Sub CaseRebaseFxTable()
'
'==============================================================================
'                              CaseRebaseFxTable
'------------------------------------------------------------------------------
' PURPOSE
'   The rebase of the FX table on a new reporting currency (#725): with
'   USD at 1.25, every rate is divided by 1.25, USD is 1 and EUR 0.8, and
'   a table as downloaded is still as downloaded (#745); a second rebase
'   changes nothing; a rate that is a formula stays and is
'   listed; a currency not in the table, or whose own rate is a formula,
'   is refused; a failure while the
'   rates are written puts them back; events are on again. Params is put
'   back as the case found it.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result        As String       'What a call returned
    Dim ParamsSheet   As Worksheet    'Params
    Dim HeaderRow     As Long         'Header row of the FX table
    Dim KeyColumn     As Long         'Its key column
    Dim LastRow       As Long         'Last row of the FX table
    Dim AllRates      As Range        'Every rate of the table
    Dim SavedRates    As Variant      'The rates, formulas included
    Dim SetUp         As Variant      'The rates with USD at 1.25
    Dim SavedJpy      As Double       'The rate of JPY
    Dim Total         As Long         'Currencies of the table
    Dim ErrNumber     As Long         'An error raised by the rebase
    Dim SavedDate     As Variant      'The date of the rates before
    Dim SavedSource   As Variant      'Their source before
    Dim SavedPrint    As Variant      'The fingerprint of the table as downloaded before (#745)

'------------------------------------------------------------------------------
' REBASE ON USD
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "params.rebase-fx-table"
        SetState xlCalculationAutomatic, True, True
        Set ParamsSheet = GetSheet(SH_PARAMS)
        HeaderRow = NamedRow(NM_FX_TABLE)
        KeyColumn = NamedTableCol(NM_FX_TABLE)
        LastRow = HeaderRow + 1
        Do While Not IsBlankCell(TableCell(ParamsSheet, LastRow + 1, KeyColumn).Value)
            LastRow = LastRow + 1
        Loop
        Total = LastRow - HeaderRow
        SavedDate = NamedCell(NM_FX_PRICE_DATE).Value2
        SavedSource = NamedCell(NM_FX_PRICE_SRC).Value2
        SavedPrint = NamedCell(NM_FX_PRICE_FP).Value2
        Set AllRates = TableRange(ParamsSheet, HeaderRow + 1, KeyColumn + FX_COL_RATE, LastRow, KeyColumn + FX_COL_RATE)
        SavedRates = AllRates.Formula
        SavedJpy = FxRateOf("JPY")
        FxRateCell("EUR").Value2 = 1#
        FxRateCell("USD").Value2 = 1.25
        SetUp = AllRates.Formula
    'The table as an ECB download of the reporting date left it (#745)
        NamedCell(NM_FX_PRICE_DATE).Value2 = CDbl(DateSerial(2026, 9, 30))
        NamedCell(NM_FX_PRICE_SRC).Value2 = FX_SOURCE_ECB
        PutPrintBack CORE_Engine.FxTableFingerprint()
        Result = M_Main.RebaseFxTable_Silent("USD")
        TEST_Kit.Check Result = "RESULT=REBASED; currency=USD; divisor=1.25; rates=" & Total, "rebase: " & Result
        TEST_Kit.Check CORE_Engine.FxSourceText() = FX_SOURCE_ECB & " of 2026-09-30", _
                       "a table rebased is still as downloaded: " & CORE_Engine.FxSourceText()
        TEST_Kit.Check FxRateOf("USD") = 1# And Abs(FxRateOf("EUR") - 0.8) < 0.000000000001 And _
                       Abs(FxRateOf("JPY") - SavedJpy / 1.25) < 0.000000001, _
                       "every rate is divided by 1.25: EUR " & FxRateOf("EUR") & ", JPY " & FxRateOf("JPY")
        Result = M_Main.RebaseFxTable_Silent("USD")
        TEST_Kit.Check Result = "RESULT=UNCHANGED; currency=USD", "a second rebase changes nothing: " & Result

'------------------------------------------------------------------------------
' A FORMULA, AN UNKNOWN CURRENCY, A FAILURE
'------------------------------------------------------------------------------
        AllRates.Formula = SetUp
        FxRateCell("GBP").Formula = "=0.86"
        Result = M_Main.RebaseFxTable_Silent("USD")
        TEST_Kit.Check InStr(Result, "; not_rebased=GBP") > 0 And FxRateCell("GBP").Formula = "=0.86", _
                       "a rate that is a formula stays and is listed: " & Result
        Result = M_Main.RebaseFxTable_Silent("XYZ")
        TEST_Kit.Check InStr(Result, "RESULT=REFUSED; reason=XYZ is not in the FX table") = 1, "unknown currency: " & Result
        AllRates.Formula = SetUp
        FxRateCell("USD").Formula = "=1.25"
        Result = M_Main.RebaseFxTable_Silent("USD")
        TEST_Kit.Check InStr(Result, "RESULT=REFUSED; reason=the rate of USD is a formula") = 1 And _
                       FxRateCell("USD").Formula = "=1.25", "a formula as the divisor is refused and kept: " & Result
        AllRates.Formula = SetUp
        M_Main.gTestFault = "rebase-write"
        On Error Resume Next
        Result = M_Main.RebaseFxTable_Silent("USD")
        ErrNumber = Err.Number
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check ErrNumber = ERR_INJECTED_FAULT, "the failure is raised: " & ErrNumber
        TEST_Kit.Check RatesAsSaved(AllRates, SetUp), "after the failure the rates are put back"
        TEST_Kit.Check Application.EnableEvents, "events are on again"
        AllRates.Formula = SavedRates
        NamedCell(NM_FX_PRICE_DATE).Value2 = SavedDate
        NamedCell(NM_FX_PRICE_SRC).Value2 = SavedSource
        PutPrintBack SavedPrint
        Exit Sub

Unexpected:
        M_Main.gTestFault = ""
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        If Not AllRates Is Nothing Then
            AllRates.Formula = SavedRates
            NamedCell(NM_FX_PRICE_DATE).Value2 = SavedDate
            NamedCell(NM_FX_PRICE_SRC).Value2 = SavedSource
            PutPrintBack SavedPrint
        End If

End Sub


Private Function FxRateCell( _
    ByVal Code As String) _
    As Range
'
'==============================================================================
'                                 FxRateCell
'------------------------------------------------------------------------------
' PURPOSE
'   The rate cell of Code in the FX table; Nothing when the table has no
'   such currency (#725).
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParamsSheet   As Worksheet    'Params
    Dim KeyColumn     As Long         'Key column of the FX table
    Dim r             As Long         'Row

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
        Set ParamsSheet = GetSheet(SH_PARAMS)
        KeyColumn = NamedTableCol(NM_FX_TABLE)
        r = NamedRow(NM_FX_TABLE) + 1
        Do While Not IsBlankCell(TableCell(ParamsSheet, r, KeyColumn).Value)
            If UCase$(Trim$(SafeStr(TableCell(ParamsSheet, r, KeyColumn).Value2))) = Code Then
                Set FxRateCell = TableCell(ParamsSheet, r, KeyColumn + FX_COL_RATE)
                Exit Function
            End If
            r = r + 1
        Loop

End Function


Private Sub CaseOutputFilters()
'
'==============================================================================
'                             CaseOutputFilters
'------------------------------------------------------------------------------
' PURPOSE
'   The filter buttons of the five output sheets (#754): the template has
'   them on Results, HedgingSets, Buckets, TradeCalc and Checks, and the
'   sheets allow their use while protected; a run and Clear outputs keep
'   them; a filter the user sets on TradeCalc stays applied after the next
'   run, which shows only the rows the rule keeps. The filter is cleared at
'   the end.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Names       As Variant   'The five sheets
    Dim i           As Long      'Sheet
    Dim Sheet       As Worksheet 'One of them
    Dim TradeCalc   As Worksheet 'TradeCalc
    Dim FirstId     As String    'The first trade of TradeCalc
    Dim Result      As String    'What a run returned

'------------------------------------------------------------------------------
' THE TEMPLATE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "outputs.filter-buttons"
        SetState xlCalculationAutomatic, False, False
        Names = Split(OUTPUT_FILTER_SHEETS, "|")
        For i = LBound(Names) To UBound(Names)
            Set Sheet = GetSheet(CStr(Names(i)))
            TEST_Kit.Check Sheet.AutoFilterMode, Names(i) & " has no filter buttons in the template"
            TEST_Kit.Check Sheet.Protection.AllowFiltering, Names(i) & " does not allow filtering while protected"
        Next i

'------------------------------------------------------------------------------
' A RUN, A FILTER, ANOTHER RUN
'------------------------------------------------------------------------------
        Result = M_Main.RunSACCR_Silent()
        CheckFilterButtons "after a run"
        Set TradeCalc = GetSheet(SH_TRADECALC)
        FirstId = SafeStr(TableCell(TradeCalc, OutputFirstRow(SH_TRADECALC), TC_ID).Value2)
        TradeCalc.AutoFilter.Range.AutoFilter Field:=1, Criteria1:="=" & FirstId
        TEST_Kit.Check TradeCalc.FilterMode, "the filter on TradeCalc is set"
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check TradeCalc.FilterMode, "the filter on TradeCalc stays set after a run: " & Result
        TEST_Kit.Check Application.WorksheetFunction.Subtotal(103, TradeCalc.Range("C" & OutputFirstRow(SH_TRADECALC) & ":C" & _
                       TradeCalc.Rows.Count)) = 1, "the run shows only the rows the filter keeps"
        TradeCalc.ShowAllData

'------------------------------------------------------------------------------
' CLEAR OUTPUTS, AND ANOTHER RUN
'------------------------------------------------------------------------------
        M_Main.ClearOutputs
        CheckFilterButtons "after Clear outputs"
        Result = M_Main.RunSACCR_Silent()
        CheckFilterButtons "after a new run"
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

Unexpected:
        TEST_Kit.Fail "outputs.filter-buttons", "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        If Not TradeCalc Is Nothing Then
            If TradeCalc.FilterMode Then
                TradeCalc.ShowAllData
            End If
        End If

End Sub


Private Sub CheckFilterButtons( _
    ByVal Moment As String)
'
'==============================================================================
'                              CheckFilterButtons
'------------------------------------------------------------------------------
' PURPOSE
'   Check that each of the five output sheets still has the filter buttons
'   on its header (#754): one check per sheet.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Names       As Variant   'The five sheets
    Dim i           As Long      'Sheet

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        Names = Split(OUTPUT_FILTER_SHEETS, "|")
        For i = LBound(Names) To UBound(Names)
            TEST_Kit.Check GetSheet(CStr(Names(i))).AutoFilterMode, Names(i) & " has no filter buttons " & Moment
        Next i

End Sub


Private Sub PutEcbCaseBack( _
    ByVal AllRates As Range, _
    ByVal SavedRates As Variant, _
    ByVal SavedDate As Variant, _
    ByVal SavedSource As Variant, _
    ByVal SavedAsOf As Variant, _
    ByVal SavedCcy As Variant, _
    ByVal SavedChoice As Variant, _
    ByVal SavedPrint As Variant)
'
'==============================================================================
'                               PutEcbCaseBack
'------------------------------------------------------------------------------
' PURPOSE
'   Put Params back as CaseDownloadEcbRates found it, and clear the faults
'   (#745). Does nothing to the rates when the case stopped before it read
'   them.
'
' UPDATED
'   2026-11-22
'==============================================================================
'
        On Error Resume Next
        M_Main.gTestFault = ""
        M_Main.gTestEcbAnswer = vbNullString
        If AllRates Is Nothing Then
            Exit Sub
        End If
        AllRates.Formula = SavedRates
        NamedCell(NM_FX_PRICE_DATE).Value2 = SavedDate
        NamedCell(NM_FX_PRICE_SRC).Value2 = SavedSource
        PutPrintBack SavedPrint
        NamedCell(PRM_ASOF).Formula = SavedAsOf
        NamedCell(PRM_REPCCY).Formula = SavedCcy
        NamedCell(NM_FX_SOURCE).Formula = SavedChoice

End Sub


Private Sub PutPrintBack( _
    ByVal SavedPrint As Variant)
'
'==============================================================================
'                                 PutPrintBack
'------------------------------------------------------------------------------
' PURPOSE
'   Put back the fingerprint of the FX table as downloaded (#745) as the
'   case found it: as text, with an apostrophe, as Download prices writes
'   it, or empty.
'
' ERROR POLICY
'   Never raises.
'
' UPDATED
'   2026-11-22
'==============================================================================
'
        On Error Resume Next
        If Len(SafeStr(SavedPrint)) = 0 Then
            NamedCell(NM_FX_PRICE_FP).Value2 = vbNullString
        Else
            NamedCell(NM_FX_PRICE_FP).Value2 = "'" & SafeStr(SavedPrint)
        End If

End Sub


Private Function FxRateOf( _
    ByVal Code As String) _
    As Double
'
'==============================================================================
'                                  FxRateOf
'------------------------------------------------------------------------------
' PURPOSE
'   The rate of Code in the FX table; -1 when the table has no such
'   currency or its rate is not a number (#745).
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParamsSheet   As Worksheet    'Params
    Dim KeyColumn     As Long         'Key column of the FX table
    Dim r             As Long         'Row

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
        FxRateOf = -1#
        Set ParamsSheet = GetSheet(SH_PARAMS)
        KeyColumn = NamedTableCol(NM_FX_TABLE)
        r = NamedRow(NM_FX_TABLE) + 1
        Do While Not IsBlankCell(TableCell(ParamsSheet, r, KeyColumn).Value)
            If UCase$(Trim$(SafeStr(TableCell(ParamsSheet, r, KeyColumn).Value2))) = Code Then
                FxRateOf = ToDbl(TableCell(ParamsSheet, r, KeyColumn + FX_COL_RATE).Value2, -1#)
                Exit Function
            End If
            r = r + 1
        Loop

End Function


Private Function EcbSample() As String
'
'==============================================================================
'                                  EcbSample
'------------------------------------------------------------------------------
' PURPOSE
'   The answer of the ECB data portal in tests/fixtures/ecb/EXR_D_sample.csv,
'   line by line, with illustrative rates (#745). test_params_layout.py
'   checks that the two hold the same lines.
'
' UPDATED
'   2026-11-22
'==============================================================================
'
        EcbSample = Join(Array( _
            "KEY,FREQ,CURRENCY,CURRENCY_DENOM,EXR_TYPE,EXR_SUFFIX,TIME_PERIOD,OBS_VALUE", _
            "EXR.D.GBP.EUR.SP00.A,D,GBP,EUR,SP00,A,2026-09-25,0.865", _
            "EXR.D.GBP.EUR.SP00.A,D,GBP,EUR,SP00,A,2026-09-29,0.87", _
            "EXR.D.GBP.EUR.SP00.A,D,GBP,EUR,SP00,A,2026-09-30,0.8725", _
            "EXR.D.JPY.EUR.SP00.A,D,JPY,EUR,SP00,A,2026-09-25,172.1", _
            "EXR.D.JPY.EUR.SP00.A,D,JPY,EUR,SP00,A,2026-09-29,173.5", _
            "EXR.D.JPY.EUR.SP00.A,D,JPY,EUR,SP00,A,2026-09-30,174.25", _
            "EXR.D.USD.EUR.SP00.A,D,USD,EUR,SP00,A,2026-09-25,1.165", _
            "EXR.D.USD.EUR.SP00.A,D,USD,EUR,SP00,A,2026-09-29,1.17", _
            "EXR.D.USD.EUR.SP00.A,D,USD,EUR,SP00,A,2026-09-30,1.1725", _
            "EXR.D.USD.EUR.SP00.A,D,USD,EUR,SP00,A,2026-10-01,1.18"), vbLf)

End Function


Private Function RatesAsSaved( _
    ByVal Rates As Range, _
    ByVal SavedRates As Variant) _
    As Boolean
'
'==============================================================================
'                              RatesAsSaved
'------------------------------------------------------------------------------
' PURPOSE
'   True when every cell of Rates holds, as a formula or a value, what
'   SavedRates holds (Rates.Formula read before): the rates are as they
'   were (#721).
'
' UPDATED
'   2026-11-21
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim i           As Long      'Cell

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        RatesAsSaved = True
        For i = 1 To Rates.Rows.Count
            If CStr(Rates.Cells(i, 1).Formula) <> CStr(SavedRates(i, 1)) Then
                RatesAsSaved = False
            End If
        Next i

End Function


Private Sub CaseRestoreFailures()
'
'==============================================================================
'                             CaseRestoreFailures
'------------------------------------------------------------------------------
' PURPOSE
'   A restore that fails once the first cell is written, or whose
'   read-back finds a difference, puts Params back and reports
'   rollback=VERIFIED (#357): the inputs read as they were, and Excel
'   settings, off before, are off again. A restore whose write-back fails
'   too reports rollback=FAILED with what failed, apart from the error.
'   Params is put back as the case found it.
'
' UPDATED
'   2026-11-06
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result      As String    'What a call returned
    Dim Changed     As String    'Input fingerprint with the changes

'------------------------------------------------------------------------------
' FAIL AND PUT BACK
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "params.restore-failures"
        SetState xlCalculationManual, False, False
        SaveParams
        NamedCell(PRM_ALPHA).Value = 1.5
        FactorCell("CR_A", 4).Value = 0.005
        Changed = CORE_Engine.InputFingerprint()
        M_Main.gTestFault = "restore-write"
        Result = M_Main.RestoreRegulatoryParameters_Silent()
        M_Main.gTestFault = ""
        TEST_Kit.Check Result = "RESULT=FAILED; error=Injected restore write failure.; rollback=VERIFIED", "write failure: " & Result
        TEST_Kit.Check CORE_Engine.InputFingerprint() = Changed, "write failure: Params was not put back"
        CheckState xlCalculationManual, False, False
        M_Main.gTestFault = "restore-verify"
        Result = M_Main.RestoreRegulatoryParameters_Silent()
        M_Main.gTestFault = ""
        TEST_Kit.Check Result = "RESULT=FAILED; error=Injected read-back difference on " & SH_PARAMS & "; rollback=VERIFIED", _
                       "read-back failure: " & Result
        TEST_Kit.Check CORE_Engine.InputFingerprint() = Changed, "read-back failure: Params was not put back"
        M_Main.gTestFault = "restore-rollback"
        Result = M_Main.RestoreRegulatoryParameters_Silent()
        M_Main.gTestFault = ""
        TEST_Kit.Check Result = "RESULT=FAILED; error=Injected restore write failure.; rollback=FAILED: " & SH_PARAMS & _
                       ": Injected write-back failure.", "write-back failure: " & Result
        PutParamsBack
        Exit Sub

Unexpected:
        M_Main.gTestFault = ""
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        PutParamsBack

End Sub


Private Sub CaseRestoreRefused()
'
'==============================================================================
'                             CaseRestoreRefused
'------------------------------------------------------------------------------
' PURPOSE
'   A key typed in the row below the regulatory factor rows makes the
'   restore refuse, naming it, and so does a factor without a key typed in
'   that row or further down, after a blank row, naming its row; Params is
'   left as it was (#357).
'   The cells typed and Params are put back as the case found them.
'
' UPDATED
'   2026-11-06
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result      As String     'What the call returned
    Dim Changed     As String     'Input fingerprint with the changes
    Dim BelowCell   As Range      'The key cell below the regulatory rows
    Dim SavedBelow  As Variant    'Its formula
    Dim Typed       As Boolean    'The key was typed and must be cleared
    Dim LowerCell   As Range      'A factor cell after a blank row
    Dim SavedLower  As Variant    'Its formula
    Dim LowerTyped  As Boolean    'The factor was typed and must be cleared
    Dim RowsDown    As Long       'Rows below the set's next row: 0, then 1

'------------------------------------------------------------------------------
' REFUSE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "params.restore-refused"
        SetState xlCalculationAutomatic, False, False
        SaveParams
        Set BelowCell = TableCell(GetSheet(SH_PARAMS), NamedRow(NM_SF_TABLE) + _
                        UBound(CORE_Engine.RegulatoryFactorRows()) + 2, NamedTableCol(NM_SF_TABLE))
        SavedBelow = BelowCell.Formula
        NamedCell(PRM_ALPHA).Value = 1.5
        Typed = True
        BelowCell.Value = "XX_EXTRA"
        Changed = CORE_Engine.InputFingerprint()
        Result = M_Main.RestoreRegulatoryParameters_Silent()
        TEST_Kit.Check Result = "RESULT=REFUSED; reason=the factor table holds a row below its " & _
                       UBound(CORE_Engine.RegulatoryFactorRows()) + 1 & " regulatory rows (XX_EXTRA); remove it by hand " & _
                       "after a maintenance unlock", "refusal: " & Result
        TEST_Kit.Check CORE_Engine.InputFingerprint() = Changed, "the refused restore changed Params"
        BelowCell.Formula = SavedBelow
        Typed = False

    'A factor without a key, in the row below the set, then after a blank
    'row: the factor column is the fourth from the key.
        For RowsDown = 0 To 1
            Set LowerCell = BelowCell.Offset(RowsDown, 3)
            SavedLower = LowerCell.Formula
            LowerTyped = True
            LowerCell.Value = 0.5
            Changed = CORE_Engine.InputFingerprint()
            Result = M_Main.RestoreRegulatoryParameters_Silent()
            TEST_Kit.Check Result = "RESULT=REFUSED; reason=the factor table holds a row below its " & _
                           UBound(CORE_Engine.RegulatoryFactorRows()) + 1 & " regulatory rows (" & SH_PARAMS & " row " & _
                           LowerCell.Row & "); remove it by hand after a maintenance unlock", _
                           "refusal, factor in row " & LowerCell.Row & ": " & Result
            TEST_Kit.Check CORE_Engine.InputFingerprint() = Changed, "the refused restore changed Params, row " & LowerCell.Row
            LowerCell.Formula = SavedLower
            LowerTyped = False
        Next RowsDown
        PutParamsBack
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        If Typed Then BelowCell.Formula = SavedBelow
        If LowerTyped Then LowerCell.Formula = SavedLower
        PutParamsBack

End Sub


Private Sub CaseRibbonEnabledStates()
'
'==============================================================================
'                           CaseRibbonEnabledStates
'------------------------------------------------------------------------------
' PURPOSE
'   The state table of docs/workbook/RIBBON.md (#216), through the pure
'   M_Ribbon.EnabledFor: nothing while an operation runs; Validate staging
'   with rows staged; Commit import with a VALID staging sheet; Export
'   evidence and Export report (#259) with CURRENT results; a status that
'   could not be read enables the control; any other control is enabled.
'
' UPDATED
'   2026-11-26
'==============================================================================
'
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "ribbon.enabled-states"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksRun", True, "CURRENT", "VALID", "VALID"), "Run while busy"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksExportEvidence", True, "CURRENT", "EMPTY", "EMPTY"), "export while busy"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksRun", False, "NONE", "EMPTY", "EMPTY"), "Run when idle"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksValidateStaging", False, "NONE", "EMPTY", "EMPTY"), "validate with nothing staged"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksValidateStaging", False, "NONE", "LOADED", "EMPTY"), "validate with netting sets staged"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksValidateStaging", False, "NONE", "EMPTY", "unavailable"), "validate, status unreadable"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksCommitImport", False, "NONE", "VALID", "EMPTY"), "commit with a VALID sheet"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksCommitImport", False, "NONE", "EDITED", "OUT OF DATE"), "commit, edited and out of date"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksCommitImport", False, "NONE", "INVALID", "COMMITTED"), "commit, invalid and committed"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksCommitImport", False, "NONE", "unavailable", "EMPTY"), "commit, status unreadable"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksExportEvidence", False, "CURRENT", "EMPTY", "EMPTY"), "export, results current"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksExportEvidence", False, "OUT OF DATE", "EMPTY", "EMPTY"), "export, results out of date"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksExportEvidence", False, "NONE", "EMPTY", "EMPTY"), "export, no results"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksExportEvidence", False, "UNKNOWN", "EMPTY", "EMPTY"), "export, status unreadable"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksExportReport", True, "CURRENT", "EMPTY", "EMPTY"), "report while busy"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksExportReport", False, "CURRENT", "EMPTY", "EMPTY"), "report, results current"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksExportReport", False, "OUT OF DATE", "EMPTY", "EMPTY"), "report, results out of date"
        TEST_Kit.Check Not M_Ribbon.EnabledFor("ksExportReport", False, "NONE", "EMPTY", "EMPTY"), "report, no results"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksExportReport", False, "UNKNOWN", "EMPTY", "EMPTY"), "report, status unreadable"
        TEST_Kit.Check M_Ribbon.EnabledFor("ksNoSuchControl", False, "NONE", "EMPTY", "EMPTY"), "unknown control"
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseNavigationBar()
'
'==============================================================================
'                              CaseNavigationBar
'------------------------------------------------------------------------------
' PURPOSE
'   The Ribbon's Navigation bar toggle (#620), through
'   M_Main.SetNavigationBar_Silent: hiding hides column A and both shape
'   groups of the bar on every sheet, NavigationBarShown reads it, the
'   sheets stay protected and the Saved flag is kept. The save handlers
'   show the bar for a save and hide it again after, keeping the Saved
'   flag; showing it puts every sheet back, and a save with the bar shown
'   leaves it shown. The bar is shown again also after an unexpected error.
'   The Cover carries no bar and is left as it is (#1038).
'
' UPDATED
'   2026-12-19
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result      As String     'What a call returned
    Dim WasSaved    As Boolean    'The workbook's Saved flag before the hide
    Dim SheetCount  As Long       'Worksheets in the workbook but the Cover (#1038)
    Dim BarCount    As Long       'Visible worksheets, which carry the bar (#863)

'------------------------------------------------------------------------------
' HIDE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "navigation.bar-toggle"
        SheetCount = ThisWorkbook.Worksheets.Count - 1
        BarCount = VisibleSheets()
        Result = M_Main.SetNavigationBar_Silent(True)
        TEST_Kit.Check Result = "RESULT=SHOWN; sheets=" & SheetCount, "show at the start: " & Result
        WasSaved = ThisWorkbook.Saved
        Result = M_Main.SetNavigationBar_Silent(False)
        TEST_Kit.Check Result = "RESULT=HIDDEN; sheets=" & SheetCount, "hide: " & Result
        TEST_Kit.Check Not M_Main.NavigationBarShown(), "NavigationBarShown after the hide"
        TEST_Kit.Check BarSheets(False) = BarCount, "sheets with the bar hidden: " & BarSheets(False) & " of " & BarCount
        TEST_Kit.Check ProtectedSheets() = SheetCount + 1 - NeverProtected(), "sheets protected after the hide: " & ProtectedSheets() & " of " & SheetCount + 1 - NeverProtected()
        TEST_Kit.Check ThisWorkbook.Saved = WasSaved, "the hide changed the Saved flag"

'------------------------------------------------------------------------------
' SAVE WITH THE BAR HIDDEN
'------------------------------------------------------------------------------
        M_Main.NavigationBarBeforeSave
        TEST_Kit.Check BarSheets(True) = BarCount, "sheets with the bar shown for a save: " & BarSheets(True) & " of " & BarCount
        TEST_Kit.Check ThisWorkbook.Saved = WasSaved, "NavigationBarBeforeSave changed the Saved flag"
        M_Main.NavigationBarAfterSave
        TEST_Kit.Check BarSheets(False) = BarCount, "sheets with the bar hidden after a save: " & BarSheets(False) & " of " & BarCount
        TEST_Kit.Check ThisWorkbook.Saved = WasSaved, "NavigationBarAfterSave changed the Saved flag"

'------------------------------------------------------------------------------
' SHOW, AND SAVE WITH THE BAR SHOWN
'------------------------------------------------------------------------------
        Result = M_Main.SetNavigationBar_Silent(True)
        TEST_Kit.Check Result = "RESULT=SHOWN; sheets=" & SheetCount, "show: " & Result
        TEST_Kit.Check M_Main.NavigationBarShown(), "NavigationBarShown after the show"
        TEST_Kit.Check BarSheets(True) = BarCount, "sheets with the bar shown: " & BarSheets(True) & " of " & BarCount
        TEST_Kit.Check ProtectedSheets() = SheetCount + 1 - NeverProtected(), "sheets protected after the show: " & ProtectedSheets() & " of " & SheetCount + 1 - NeverProtected()
        M_Main.NavigationBarBeforeSave
        M_Main.NavigationBarAfterSave
        TEST_Kit.Check BarSheets(True) = BarCount, "a save with the bar shown left it on " & BarSheets(True) & " of " & BarCount
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        Result = M_Main.SetNavigationBar_Silent(True)

End Sub


Private Sub CaseCoverOpening()
'
'==============================================================================
'                              CaseCoverOpening
'------------------------------------------------------------------------------
' PURPOSE
'   The Cover (#1038): M_Main.OpenOnCover, which Auto_Open runs, activates
'   the Cover from another sheet and hides the macro notice, keeping the
'   Saved flag; the save handlers show the notice for a save and hide it
'   again after, keeping the Saved flag; the Cover's four links name
'   existing sheets. 8 checks.
'
' UPDATED
'   2026-12-19
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Original    As Object       'The sheet that was active
    Dim WasSaved    As Boolean      'The workbook's Saved flag before
    Dim Sheet       As Worksheet    'Each worksheet
    Dim Names       As String       'Every sheet name, between bars
    Dim Link        As Hyperlink    'Each link of the Cover
    Dim Target      As String       'The sheet a link opens
    Dim Links       As Long         'Links of the Cover
    Dim Broken      As String       'Links to no sheet

'------------------------------------------------------------------------------
' OPEN
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "cover.opening"
        Set Original = ThisWorkbook.ActiveSheet
        GetSheet(SH_HOME).Activate
        WasSaved = ThisWorkbook.Saved
        M_Main.OpenOnCover
        TEST_Kit.Check ThisWorkbook.ActiveSheet.Name = SH_COVER, "OpenOnCover left " & ThisWorkbook.ActiveSheet.Name & " active"
        TEST_Kit.Check Not M_Main.CoverNoticeShown(), "the macro notice shows after the opening"
        TEST_Kit.Check ThisWorkbook.Saved = WasSaved, "OpenOnCover changed the Saved flag"

'------------------------------------------------------------------------------
' SAVE
'------------------------------------------------------------------------------
        M_Main.CoverNoticeBeforeSave
        TEST_Kit.Check M_Main.CoverNoticeShown(), "the macro notice is hidden for a save"
        TEST_Kit.Check ThisWorkbook.Saved = WasSaved, "CoverNoticeBeforeSave changed the Saved flag"
        M_Main.CoverNoticeAfterSave
        TEST_Kit.Check Not M_Main.CoverNoticeShown(), "the macro notice shows after a save"
        TEST_Kit.Check ThisWorkbook.Saved = WasSaved, "CoverNoticeAfterSave changed the Saved flag"

'------------------------------------------------------------------------------
' LINKS
'------------------------------------------------------------------------------
        Names = "|"
        For Each Sheet In ThisWorkbook.Worksheets
            Names = Names & Sheet.Name & "|"
        Next Sheet
        For Each Link In GetSheet(SH_COVER).Hyperlinks
            Links = Links + 1
            Target = Replace(Split(Link.SubAddress, "!")(0), "'", "")
            If InStr(1, Names, "|" & Target & "|", vbBinaryCompare) = 0 Then
                Broken = Broken & " " & Link.SubAddress
            End If
        Next Link
        TEST_Kit.Check Links = 4 And Len(Broken) = 0, Links & " links, to no sheet:" & Broken
        Original.Activate
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        If Not Original Is Nothing Then Original.Activate

End Sub


Private Sub CaseReportViews()
'
'==============================================================================
'                              CaseReportViews
'------------------------------------------------------------------------------
' PURPOSE
'   The navigation routine of the Reports sheet (#833), through
'   M_Main.ShowReportView_Silent: for each view, the view's columns are
'   visible with its widths and the other blocks' columns hidden, columns
'   A to C stay visible, every chart and shape named with a block's prefix
'   is visible only with its view, the view's tab alone is highlighted,
'   the bar stays visible and the selection is at the top of the block. A
'   repeated click on the view shown leaves the sheet as it is, an unknown
'   view fails, and the Saved flag and the protection are kept. 9 checks
'   per view and 6 more.
'
' UPDATED
'   2026-12-14
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Sheet       As Worksheet    'The Reports sheet
    Dim StartSheet  As Object       'The sheet active before the case
    Dim Views       As Variant      'The names of REPORT_VIEWS
    Dim ViewIndex   As Long         'Each view shown
    Dim View        As String       'The view shown
    Dim Result      As String       'What a call returned
    Dim WasSaved    As Boolean      'The workbook's Saved flag before the case
    Dim Before      As String       'The active cell before a repeated click

'------------------------------------------------------------------------------
' SHOW EACH VIEW
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "reports.views"
        Set StartSheet = ActiveSheet
        Set Sheet = ThisWorkbook.Worksheets(SH_REPORTS)
        Sheet.Activate
        WasSaved = ThisWorkbook.Saved
        Views = Split(REPORT_VIEWS, "|")
    'Start from the last view, so that every view of the loop changes the sheet
        Result = M_Main.ShowReportView_Silent(CStr(Views(UBound(Views))))
        For ViewIndex = LBound(Views) To UBound(Views)
            View = Views(ViewIndex)
            Result = M_Main.ShowReportView_Silent(View)
            TEST_Kit.Check Result = "RESULT=SHOWN; view=" & View, View & ": " & Result
            TEST_Kit.Check M_Main.ReportViewShown() = View, View & ": the sheet reads as " & M_Main.ReportViewShown()
            TEST_Kit.Check ReportColumnsFor(Sheet, View), View & ": the blocks' columns are not shown for the view alone"
            TEST_Kit.Check ReportWidthsFor(Sheet, View), View & ": the block's widths are not " & M_Main.ReportViewWidths(View)
            TEST_Kit.Check Not (Sheet.Columns(1).Hidden Or Sheet.Columns(2).Hidden Or Sheet.Columns(3).Hidden), _
                View & ": a column of A to C is hidden"
            TEST_Kit.Check ReportShapesFor(Sheet, View), View & ": a block's chart or shape does not follow the view"
            TEST_Kit.Check ReportTabsFor(Sheet, View), View & ": the tabs do not highlight the view alone"
            TEST_Kit.Check Sheet.Shapes(REPORT_BAR).Visible = msoTrue, View & ": the bar is hidden"
            TEST_Kit.Check ActiveCell.Address = Sheet.Range(REPORT_BLOCK_PREFIX & View).Cells(1, 1).Address, _
                View & ": the selection is " & ActiveCell.Address
        Next ViewIndex

'------------------------------------------------------------------------------
' REPEAT A CLICK, AND ASK FOR AN UNKNOWN VIEW
'------------------------------------------------------------------------------
    'A repeated click on the view shown leaves the selection where the user put it
        Sheet.Range(REPORT_BLOCK_PREFIX & View).Cells(3, 2).Select
        Before = ActiveCell.Address
        Result = M_Main.ShowReportView_Silent(View)
        TEST_Kit.Check Result = "RESULT=UNCHANGED; view=" & View, "repeated click: " & Result
        TEST_Kit.Check ActiveCell.Address = Before, "the repeated click moved the selection to " & ActiveCell.Address
        TEST_Kit.Check M_Main.ReportViewShown() = View, "the repeated click changed the view to " & M_Main.ReportViewShown()
        Result = M_Main.ShowReportView_Silent("NoSuchView")
        TEST_Kit.Check Left$(Result, 14) = "RESULT=FAILED;", "unknown view: " & Result
        TEST_Kit.Check ThisWorkbook.Saved = WasSaved, "the views changed the Saved flag"
        TEST_Kit.Check Sheet.ProtectContents, "Reports is no longer protected"

'------------------------------------------------------------------------------
' PUT THE TEMPLATE'S VIEW BACK
'------------------------------------------------------------------------------
        Result = M_Main.ShowReportView_Silent(CStr(Views(LBound(Views))))
        StartSheet.Activate
        ThisWorkbook.Saved = WasSaved
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        Result = M_Main.ShowReportView_Silent(CStr(Views(LBound(Views))))
        StartSheet.Activate

End Sub


Private Function ReportColumnsFor( _
    ByVal Sheet As Worksheet, _
    ByVal View As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when every column of the view's block is visible and every column
'   of the other blocks hidden (#833).
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Views       As Variant    'The names of REPORT_VIEWS
    Dim ViewIndex   As Long       'Each block
    Dim Block       As Range      'A block
    Dim ColumnIndex As Long       'Each column of a block

        Views = Split(REPORT_VIEWS, "|")
        For ViewIndex = LBound(Views) To UBound(Views)
            Set Block = Sheet.Range(REPORT_BLOCK_PREFIX & Views(ViewIndex))
            For ColumnIndex = 1 To Block.Columns.Count
                If Block.Columns(ColumnIndex).EntireColumn.Hidden <> (Views(ViewIndex) <> View) Then Exit Function
            Next ColumnIndex
        Next ViewIndex
        ReportColumnsFor = True

End Function


Private Function ReportWidthsFor( _
    ByVal Sheet As Worksheet, _
    ByVal View As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when each column of the view's block has the width
'   M_Main.ReportViewWidths gives it, within a hundredth (#833).
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Widths      As Variant    'The view's widths
    Dim Block       As Range      'The view's block
    Dim ColumnIndex As Long       'Each column of the block

        Widths = Split(M_Main.ReportViewWidths(View), "|")
        Set Block = Sheet.Range(REPORT_BLOCK_PREFIX & View)
        If UBound(Widths) - LBound(Widths) + 1 <> Block.Columns.Count Then Exit Function
        For ColumnIndex = 1 To Block.Columns.Count
            If Abs(Block.Columns(ColumnIndex).ColumnWidth - Val(Widths(LBound(Widths) + ColumnIndex - 1))) > 0.01 Then Exit Function
        Next ColumnIndex
        ReportWidthsFor = True

End Function


Private Function ReportShapesFor( _
    ByVal Sheet As Worksheet, _
    ByVal View As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when every chart and shape named with a block's prefix is visible
'   exactly when its view is shown, and every block has one (#833).
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Views       As Variant    'The names of REPORT_VIEWS
    Dim ViewIndex   As Long       'Each block
    Dim Item        As Shape      'Each shape of the sheet
    Dim Found       As Long       'Shapes of a block

        Views = Split(REPORT_VIEWS, "|")
        For ViewIndex = LBound(Views) To UBound(Views)
            Found = 0
            For Each Item In Sheet.Shapes
                If InStr(1, Item.Name, REPORT_SHAPE_PREFIX & Views(ViewIndex) & "_", vbBinaryCompare) = 1 Then
                    Found = Found + 1
                    If (Item.Visible = msoTrue) <> (Views(ViewIndex) = View) Then Exit Function
                End If
            Next Item
            If Found = 0 Then Exit Function
        Next ViewIndex
        ReportShapesFor = True

End Function


Private Function ReportTabsFor( _
    ByVal Sheet As Worksheet, _
    ByVal View As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when the view's tab alone has the active fill and text colour and
'   the others the plain ones (#833).
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Views       As Variant    'The names of REPORT_VIEWS
    Dim ViewIndex   As Long       'Each tab
    Dim ViewTab     As Shape      'A tab of the bar
    Dim Active      As Boolean    'The tab is the view's

        Views = Split(REPORT_VIEWS, "|")
        For ViewIndex = LBound(Views) To UBound(Views)
            Set ViewTab = Sheet.Shapes(REPORT_BAR).GroupItems(REPORT_TAB_PREFIX & Views(ViewIndex))
            Active = (Views(ViewIndex) = View)
            If ViewTab.Fill.ForeColor.RGB <> IIf(Active, REPORT_TAB_ACTIVE_FILL, REPORT_TAB_FILL) Then Exit Function
            If ViewTab.TextFrame2.TextRange.Font.Fill.ForeColor.RGB <> IIf(Active, REPORT_TAB_ACTIVE_TEXT, REPORT_TAB_TEXT) Then Exit Function
        Next ViewIndex
        ReportTabsFor = True

End Function


Private Sub CaseDirtyWorkbook()
'
'==============================================================================
'                              CaseDirtyWorkbook
'------------------------------------------------------------------------------
' PURPOSE
'   A suite refuses to start on a dirty workbook (#536). While this suite
'   runs, the workbook carries the run mark that names it. TEST_Kit.Refusal,
'   which TEST_Kit.BeginSuite prints before any case runs, lets a suite
'   start on a clean workbook and refuses it, with the reason and the way
'   to recover, when a run mark is left, a suite has not ended, or a test
'   seam is still armed; the refusal ends with RESULT=FAIL and
'   restore=NOT_RUN.
'
' UPDATED
'   2026-11-11
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Text      As String     'A refusal
    Dim Parts     As Variant    'Its lines

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "suite.dirty-workbook-refused"
        TEST_Kit.Check TEST_Kit.RunningSuite() = "TEST_MainState", _
                       "the run mark names '" & TEST_Kit.RunningSuite() & "', expected TEST_MainState"
        Text = TEST_Kit.Refusal("TEST_Import", "", False, "")
        TEST_Kit.Check Len(Text) = 0, "a clean workbook was refused: " & Text
    'A run mark left by a suite that did not finish.
        Text = TEST_Kit.Refusal("TEST_Import", "TEST_Reconcile", False, "")
        Parts = Split(Text, vbLf)
        TEST_Kit.Check UBound(Parts) = 3, "the refusal has " & (UBound(Parts) + 1) & " lines, expected 4: " & Text
        If UBound(Parts) = 3 Then
            TEST_Kit.Check Parts(0) = "SUITE=TEST_Import" And Parts(1) = "MODE=NORMAL", _
                           "the refusal does not start with the SUITE and MODE lines: " & Text
            TEST_Kit.Check InStr(Parts(2), "FAILURE=suite: refused, the workbook is dirty: the run of " & _
                                 "TEST_Reconcile did not finish") = 1 And _
                           InStr(Parts(2), "TEST_Kit.ClearAbortedRun") > 0, _
                           "the refusal does not give the reason and the recovery: " & Parts(2)
            TEST_Kit.Check Parts(3) = "RESULT=FAIL; cases=0; checks=0; failures=1; restore=NOT_RUN", _
                           "the refusal ends with " & Parts(3)
        Else
            TEST_Kit.Check False, "the refusal's SUITE and MODE lines could not be read"
            TEST_Kit.Check False, "the refusal's FAILURE line could not be read"
            TEST_Kit.Check False, "the refusal's RESULT line could not be read"
        End If
    'A suite of this session that has not ended, and a test seam left armed.
        Text = TEST_Kit.Refusal("TEST_Import", "", True, "")
        TEST_Kit.Check InStr(Text, "FAILURE=suite: refused, the workbook is dirty: the suite TEST_MainState " & _
                                   "is still running") > 0, "an unfinished suite was not refused: " & Text
        Text = TEST_Kit.Refusal("TEST_Import", "", False, "gTestFault=operation")
        TEST_Kit.Check InStr(Text, "test seams are still armed (gTestFault=operation)") > 0, _
                       "an armed test seam was not refused: " & Text
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description

End Sub

Private Function BarSheets( _
    ByVal Shown As Boolean) _
    As Long
'
'------------------------------------------------------------------------------
'              COUNT THE WORKSHEETS WHOSE BAR IS IN A GIVEN STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the worksheets whose navigation bar is in the given state
'
' WHY THIS EXISTS
'   CaseNavigationBar checks the state after a hide, a save and a show
'   (#620), the triangles of B1 included (#777)
'
' INPUTS
'   Shown
'     True for the bar shown, False for the bar hidden
'
' RETURNS
'   The worksheets where column A is hidden exactly when the bar is not
'   shown, both shape groups and the triangle that hides the bar are
'   present and visible exactly when it is, and the triangle that shows it
'   is present and visible exactly when it is not
'
' BEHAVIOR
'   Reads every shape of every worksheet; nothing is changed
'
' ERROR POLICY
'   None: an error reaches the case, which reports it
'
' DEPENDENCIES
'   CORE_Config (NAV_GROUP_TOP, NAV_GROUP_REST, NAV_TOGGLE_HIDE,
'   NAV_TOGGLE_SHOW)
'
' NOTES
'   None
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME       As String = "TEST_MainState.BarSheets"

    Dim Sheet             As Worksheet    'Each worksheet
    Dim Item              As Shape        'Each shape of a sheet
    Dim Matching          As Long         'Bar shapes found in the state
    Dim Wanted            As Long         'msoTrue or msoFalse for the bar
    Dim Opposite          As Long         'The other one, for the triangle that shows the bar

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'The visibility the bar's shapes should have
        Wanted = IIf(Shown, msoTrue, msoFalse)
        Opposite = IIf(Shown, msoFalse, msoTrue)
    'A sheet counts when its four shapes and column A are in the state
        For Each Sheet In ThisWorkbook.Worksheets
            Matching = 0
            For Each Item In Sheet.Shapes
                Select Case Item.Name
                    Case NAV_GROUP_TOP, NAV_GROUP_REST, NAV_TOGGLE_HIDE
                        If Item.Visible = Wanted Then Matching = Matching + 1
                    Case NAV_TOGGLE_SHOW
                        If Item.Visible = Opposite Then Matching = Matching + 1
                    Case Else
                End Select
            Next Item
            If Matching = 4 And Sheet.Columns(1).Hidden = Not Shown Then
                BarSheets = BarSheets + 1
            End If
        Next Sheet

End Function


Private Function ZoomsAfterOpening() As String
'
'==============================================================================
'                              ZoomsAfterOpening
'------------------------------------------------------------------------------
' PURPOSE
'   Set the zoom of the Results sheet to 80%, run ApplyOpeningView, and return
'   the names of the sheets whose zoom is not 100% afterwards, or "" when
'   every sheet is at 100% and the sheet that was active still is (#726).
'==============================================================================
'
    Dim Sheet      As Worksheet    'Each worksheet
    Dim Original   As Object       'The sheet that was active
    Dim Wrong      As String       'Sheets not at 100%

        Set Original = ThisWorkbook.ActiveSheet
        ThisWorkbook.Worksheets(SH_RESULTS).Activate
        ThisWorkbook.Windows(1).Zoom = 80
        Original.Activate
        M_Main.ApplyOpeningView
        If Not ThisWorkbook.ActiveSheet Is Original Then
            Wrong = Wrong & " (the active sheet changed)"
        End If
        For Each Sheet In ThisWorkbook.Worksheets
            If Sheet.Visible = xlSheetVisible Then
                Sheet.Activate
                If ThisWorkbook.Windows(1).Zoom <> 100 Then
                    Wrong = Wrong & " " & Sheet.Name
                End If
            End If
        Next Sheet
        Original.Activate
        ZoomsAfterOpening = Wrong

End Function


Private Function VisibleSheets() As Long
'
'------------------------------------------------------------------------------
'                          COUNT THE VISIBLE SHEETS
'------------------------------------------------------------------------------
' PURPOSE
'   The number of visible worksheets that carry the navigation bar. A
'   hidden sheet, such as Lists (#863), carries none, and neither does the
'   Cover (#1038)
'
' UPDATED
'   2026-12-19
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Sheet   As Worksheet    'Each worksheet

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Every sheet the user sees, but the Cover
        For Each Sheet In ThisWorkbook.Worksheets
            If Sheet.Visible = xlSheetVisible And Sheet.Name <> SH_COVER Then
                VisibleSheets = VisibleSheets + 1
            End If
        Next Sheet

End Function


Private Function NeverProtected() As Long
'
'==============================================================================
'                               NeverProtected
'------------------------------------------------------------------------------
' PURPOSE
'   The number of sheets that PROTECT_NONE lists: they are never protected
'   (#720), so the protected sheets are the others.
'==============================================================================
'
    Dim Sheet   As Worksheet    'Each worksheet

        For Each Sheet In ThisWorkbook.Worksheets
            If InStr(1, PROTECT_NONE, "|" & Sheet.Name & "|") > 0 Then
                NeverProtected = NeverProtected + 1
            End If
        Next Sheet

End Function


Private Function ProtectedSheets() As Long
'
'==============================================================================
'                               ProtectedSheets
'------------------------------------------------------------------------------
' PURPOSE
'   The worksheets whose contents are protected.
'
' UPDATED
'   2026-11-07
'==============================================================================
'
    Dim Sheet       As Worksheet    'Each worksheet

        For Each Sheet In ThisWorkbook.Worksheets
            If Sheet.ProtectContents Then
                ProtectedSheets = ProtectedSheets + 1
            End If
        Next Sheet

End Function


Private Sub CaseRibbonPointer()
'
'==============================================================================
'                              CaseRibbonPointer
'------------------------------------------------------------------------------
' PURPOSE
'   The stored Ribbon pointer (#216): M_Ribbon.PointerText writes
'   "pointer|handle"; PointerFromText reads the pointer back only for this
'   session's handle, also a negative one as 32-bit Excel can have, and
'   gives 0 for any other handle or malformed text.
'   M_Ribbon.HidePointer takes the hidden name out, as before a save, and
'   ShowPointer puts it back as it was, as after a save, both keeping the
'   workbook's Saved flag. The name is put back as the case found it, and
'   so is the Saved flag, also after an unexpected error.
'
' UPDATED
'   2026-11-06
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'The name M_Ribbon keeps private as RIBBON_POINTER_NAME.
    Const POINTER_NAME  As String = "ksRibbonPointer"
    Dim SavedFlag       As Boolean    'The workbook's Saved flag before the case
    Dim HadName         As Boolean    'The name existed before the case
    Dim OriginalRefers  As String     'Its RefersTo
    Dim Expected        As Boolean    'ShowPointer should store a pointer
    Dim Stored          As Boolean    'The name is there after ShowPointer

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "ribbon.pointer"
        SavedFlag = ThisWorkbook.Saved
        TEST_Kit.Check M_Ribbon.PointerText(123456, 789) = "123456|789", "text: " & M_Ribbon.PointerText(123456, 789)
        TEST_Kit.Check M_Ribbon.PointerFromText("123456|789", 789) = 123456, "this session's pointer not read back"
        TEST_Kit.Check M_Ribbon.PointerFromText("123456|789", 790) = 0, "another session's pointer read"
        TEST_Kit.Check M_Ribbon.PointerFromText("12a456|789", 789) = 0, "a pointer with a letter read"
        TEST_Kit.Check M_Ribbon.PointerFromText("123456", 789) = 0, "a pointer without a handle read"
        TEST_Kit.Check M_Ribbon.PointerFromText("|789", 789) = 0, "an empty pointer read"
        TEST_Kit.Check M_Ribbon.PointerFromText("0|789", 789) = 0, "a zero pointer read"
        TEST_Kit.Check M_Ribbon.PointerText(-123456, 789) = "-123456|789", "negative text: " & M_Ribbon.PointerText(-123456, 789)
        TEST_Kit.Check M_Ribbon.PointerFromText("-123456|789", 789) = -123456, "a negative pointer, as 32-bit Excel can have, not read back"

'------------------------------------------------------------------------------
' OUT FOR A SAVE AND BACK
'------------------------------------------------------------------------------
        OriginalRefers = PointerRefers(POINTER_NAME, HadName)
        Expected = HadName Or M_Ribbon.RibbonLoaded()
        ThisWorkbook.Saved = True
        M_Ribbon.HidePointer
        TEST_Kit.Check Len(PointerRefers(POINTER_NAME)) = 0, "the name is still there after HidePointer"
        TEST_Kit.Check ThisWorkbook.Saved, "HidePointer marked the workbook changed"
        M_Ribbon.ShowPointer
    'A statement that starts "Check (" and contains "=" reads as an
    'assignment, so the comparison goes through Stored.
        Stored = Len(PointerRefers(POINTER_NAME)) > 0
        TEST_Kit.Check Stored = Expected, "after ShowPointer the name is " & IIf(Expected, "missing", "there")
        TEST_Kit.Check ThisWorkbook.Saved, "ShowPointer marked the workbook changed"
        TEST_Kit.Check Not HadName Or PointerRefers(POINTER_NAME) = OriginalRefers, "the name changed: " & _
                       PointerRefers(POINTER_NAME) & " | before: " & OriginalRefers
        ThisWorkbook.Saved = SavedFlag
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        If HadName And Len(PointerRefers(POINTER_NAME)) = 0 Then
            ThisWorkbook.Names.Add Name:=POINTER_NAME, RefersTo:=OriginalRefers, Visible:=False
        End If
        ThisWorkbook.Saved = SavedFlag

End Sub


Private Function PointerRefers( _
    ByVal NameText As String, _
    Optional ByRef Exists As Boolean) _
    As String
'
'==============================================================================
' PURPOSE
'   A workbook name's RefersTo, and whether the name exists; "" when it
'   does not.
' UPDATED
'   2026-11-06
'==============================================================================
'
        Exists = False
        On Error GoTo Missing
        PointerRefers = ThisWorkbook.Names(NameText).RefersTo
        Exists = True

Missing:

End Function


Private Function FactorCell( _
    ByVal Key As String, _
    ByVal Field As Long) _
    As Range
'
'==============================================================================
'                                  FactorCell
'------------------------------------------------------------------------------
' PURPOSE
'   The cell of a field of the factor table's row with a key: 1 key, 4
'   factor, 8 regimes. Raises ERR_TEST_SETUP when no row has the key.
'
' UPDATED
'   2026-11-06
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParamsSheet     As Worksheet    'Params
    Dim r               As Long         'Row

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
        Set ParamsSheet = GetSheet(SH_PARAMS)
        r = NamedRow(NM_SF_TABLE) + 1
        Do While Len(SafeStr(TableCell(ParamsSheet, r, NamedTableCol(NM_SF_TABLE)).Value2)) > 0
            If SafeStr(TableCell(ParamsSheet, r, NamedTableCol(NM_SF_TABLE)).Value2) = Key Then
                Set FactorCell = TableCell(ParamsSheet, r, NamedTableCol(NM_SF_TABLE) + Field - 1)
                Exit Function
            End If
            r = r + 1
        Loop
        Err.Raise ERR_TEST_SETUP, "TEST_MainState.FactorCell", "No factor row " & Key & " on " & SH_PARAMS

End Function


Private Sub SaveParams()
'
'==============================================================================
'                                  SaveParams
'------------------------------------------------------------------------------
' PURPOSE
'   Keep what a restore case may change on Params (#357), for
'   PutParamsBack: the formula of each parameter cell the restore writes,
'   and of the factor table's regulatory rows, key to regimes, with the
'   input fingerprint.
'
' UPDATED
'   2026-11-06
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Codes   As Variant    'Parameter codes the restore writes
    Dim Kept()  As Variant    'One formula per cell, then the factor block
    Dim i       As Long       'Code

'------------------------------------------------------------------------------
' KEEP
'------------------------------------------------------------------------------
    'The day count and the calendar are settings of the run, not in the
    'restore (#721), and cases change them: they are kept too.
        Codes = CORE_Engine.RegulatoryParameterCodes()
        ReDim Kept(LBound(Codes) To UBound(Codes) + 4)
        For i = LBound(Codes) To UBound(Codes)
            Kept(i) = NamedCell(CStr(Codes(i))).Formula
        Next i
        Kept(UBound(Codes) + 1) = NamedCell(PRM_DAYCOUNT).Formula
        Kept(UBound(Codes) + 2) = NamedCell(PRM_CALENDAR).Formula
        Kept(UBound(Codes) + 3) = FactorBlock().Formula
        Kept(UBound(Codes) + 4) = NamedCell(PRM_WEEKEND).Formula
        mSavedParams = Kept
        mParamsBefore = CORE_Engine.InputFingerprint()

End Sub


Private Sub PutParamsBack()
'
'==============================================================================
'                                PutParamsBack
'------------------------------------------------------------------------------
' PURPOSE
'   Write back what SaveParams kept, and check that the inputs read as
'   they did then.
'
' UPDATED
'   2026-11-06
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Codes   As Variant    'Parameter codes the restore writes
    Dim i       As Long       'Code

'------------------------------------------------------------------------------
' PUT BACK
'------------------------------------------------------------------------------
        On Error GoTo Failed
        M_Main.gTestFault = ""
        Codes = CORE_Engine.RegulatoryParameterCodes()
        For i = LBound(Codes) To UBound(Codes)
            NamedCell(CStr(Codes(i))).Formula = mSavedParams(i)
        Next i
        NamedCell(PRM_DAYCOUNT).Formula = mSavedParams(UBound(Codes) + 1)
        NamedCell(PRM_CALENDAR).Formula = mSavedParams(UBound(Codes) + 2)
        FactorBlock().Formula = mSavedParams(UBound(Codes) + 3)
        NamedCell(PRM_WEEKEND).Formula = mSavedParams(UBound(Codes) + 4)
        TEST_Kit.Check CORE_Engine.InputFingerprint() = mParamsBefore, "Params was not put back as the case found it"
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "could not put Params back: " & Err.Description

End Sub


Private Function FactorBlock() As Range
'
'==============================================================================
' PURPOSE
'   The factor table's regulatory rows on Params, key to regimes.
' UPDATED
'   2026-11-06
'==============================================================================
'
        Set FactorBlock = TableRange(GetSheet(SH_PARAMS), NamedRow(NM_SF_TABLE) + 1, NamedTableCol(NM_SF_TABLE), _
                                     NamedRow(NM_SF_TABLE) + UBound(CORE_Engine.RegulatoryFactorRows()) + 1, _
                                     NamedTableCol(NM_SF_TABLE) + 7)

End Function


Private Sub EditAndUndo( _
    ByVal EditedCell As Range, _
    ByVal InputLabel As String)
'
'==============================================================================
'                                 EditAndUndo
'------------------------------------------------------------------------------
' PURPOSE
'   Change an input cell, check that the results are STALE and Results C5
'   says OUT OF DATE, put the cell back, and check that they are CURRENT
'   again. A number is raised by 1; any other value gets an X appended.
'
' INPUTS
'   EditedCell: the input cell to change.
'   InputLabel: what the cell is, for the failure messages.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SavedFormula   As Variant    'The cell's formula

'------------------------------------------------------------------------------
' EDIT AND UNDO
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        SavedFormula = EditedCell.Formula
        If VarType(EditedCell.Value2) = vbDouble Then
            EditedCell.Value = EditedCell.Value2 + 1#
        Else
            EditedCell.Value = SafeStr(EditedCell.Value2) & "X"
        End If
        TEST_Kit.Check M_Main.ResultsStatus() = "STALE", InputLabel & " edited: " & M_Main.ResultsStatus()
        CheckStatusCell "OUT OF DATE", InputLabel & " edited"
        EditedCell.Formula = SavedFormula
        TEST_Kit.Check M_Main.ResultsStatus() = "CURRENT", InputLabel & " restored: " & M_Main.ResultsStatus()
        CheckStatusCell "Inputs unchanged", InputLabel & " restored"
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, InputLabel & ": unexpected error " & Err.Number & ": " & Err.Description
        RestoreCell EditedCell, SavedFormula

End Sub


Private Sub CheckStatusCell( _
    ByVal ExpectedStart As String, _
    ByVal Moment As String)
'
'==============================================================================
'                               CheckStatusCell
'------------------------------------------------------------------------------
' PURPOSE
'   Check that the status formula in Results C5 starts with ExpectedStart,
'   after Excel has recalculated what changed.
'
' INPUTS
'   ExpectedStart: the start of the expected text.
'   Moment: when the check is made, for the failure message.
'
' METHOD
'   DoEvents and Application.Calculate let Excel recalculate the cells an
'   edit or a changed workbook name has marked as changed, as Excel does
'   when a macro returns to a user, or on F9 in manual calculation; without
'   them the cell could still show the previous state. The cell itself is
'   not forced to recalculate (Range.Calculate), so the check still shows
'   that Excel marks the status as changed by itself.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Shown   As String    'Text in Results C5

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        DoEvents
        Application.Calculate
        Shown = SafeStr(GetSheet(SH_RESULTS).Range(RESULTS_STATUS_CELL).Value)
        TEST_Kit.Check Left$(Shown, Len(ExpectedStart)) = ExpectedStart, _
                       "Results C5 " & Moment & ": expected """ & ExpectedStart & "..."", found """ & Shown & """"

End Sub


Private Sub RestoreCell( _
    ByVal EditedCell As Range, _
    ByVal SavedFormula As Variant)
'
'==============================================================================
'                                 RestoreCell
'------------------------------------------------------------------------------
' PURPOSE
'   Put back a cell edited by a case (CaseStaleResults, CaseEditedOutput,
'   CaseStaleValueType, CaseManualRecalculation, CaseRecalculationError or
'   EditAndUndo), at its end or after an unexpected error.
'
' INPUTS
'   EditedCell: the cell, or Nothing when the case had not reached it.
'   SavedFormula: its formula before the edit.
'
' ERROR POLICY
'   Contained: a failure is reported as a test failure of the current
'   case.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        On Error GoTo Failed
        If Not EditedCell Is Nothing Then
            EditedCell.Formula = SavedFormula
        End If
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "could not restore the edited input: " & Err.Description

End Sub


Private Function ChecksMention( _
    ByVal Fragment As String) _
    As Boolean
'
'==============================================================================
'                                ChecksMention
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a message on the Checks sheet contains Fragment, ignoring
'   case.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ChecksSheet   As Worksheet    'Checks sheet
    Dim r             As Long         'Row being read

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Checks column 5 holds the message.
        Set ChecksSheet = GetSheet(SH_CHECKS)
        For r = OutputFirstRow(SH_CHECKS) To UsedLastRow(ChecksSheet)
            If InStr(1, SafeStr(TableCell(ChecksSheet, r, 5).Value), Fragment, vbTextCompare) > 0 Then
                ChecksMention = True
                Exit Function
            End If
        Next r

End Function


Private Sub CaseOutputHeaderNames()
'
'==============================================================================
'                            CaseOutputHeaderNames
'------------------------------------------------------------------------------
' PURPOSE
'   Every output table is located through the workbook name of its first
'   header cell. A row inserted above the HedgingSets table moves the name,
'   and the next run writes directly below the moved headers, leaving the
'   inserted row empty; deleting the row moves the table back. A broken
'   Checks_Header stops OutputFirstRow with ERR_OUTPUT_LAYOUT, naming it.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SheetNames         As Variant      'Output sheets
    Dim FirstHeaders       As Variant      'Their first headers
    Dim i                  As Long         'Output sheet
    Dim LocatedRow         As Long         'A header row, or OutputFirstRow's result
    Dim HedgingSheet       As Worksheet    'HedgingSets
    Dim InsertedRow        As Long         'Row inserted above HedgingSets; 0 when none
    Dim ChecksHeaderName   As Name         'Checks_Header, Nothing once restored
    Dim SavedReference     As String       'Its reference
    Dim ErrorNumber        As Long         'Error raised by OutputFirstRow
    Dim ErrorText          As String       'Its description

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "layout.output-header-names"
        SetState xlCalculationAutomatic, False, False

    'Each name is on the first header of its table, in column C.
        SheetNames = Array(SH_RESULTS, SH_HEDGING, SH_BUCKETS, SH_TRADECALC, SH_CHECKS, SH_RECON, SH_TRADE_RECON)
        FirstHeaders = Array("NettingSetID", "NettingSetID", "NettingSetID", "TradeID", "Severity", "NettingSetID", "TradeID")
        For i = 0 To UBound(SheetNames)
            LocatedRow = TableHeaderRow(CStr(SheetNames(i)))
            TEST_Kit.Check LocatedRow > 0, CStr(SheetNames(i)) & ": " & TableHeaderName(CStr(SheetNames(i))) & " does not locate the table"
            If LocatedRow > 0 Then
                TEST_Kit.Check SafeStr(TableCell(GetSheet(CStr(SheetNames(i))), LocatedRow, 1).Value) = CStr(FirstHeaders(i)), _
                               CStr(SheetNames(i)) & ": the named cell is not the first header"
            End If
        Next i

    'A row inserted above HedgingSets moves the table with its name.
        Set HedgingSheet = GetSheet(SH_HEDGING)
        LocatedRow = TableHeaderRow(SH_HEDGING)
        HedgingSheet.Rows(LocatedRow).Insert
        InsertedRow = LocatedRow
        TEST_Kit.Check TableHeaderRow(SH_HEDGING) = LocatedRow + 1, "the HedgingSets header name did not move with the inserted row"
        M_Main.RunSACCR_Silent
        TEST_Kit.Check SafeStr(TableCell(HedgingSheet, LocatedRow + 1, 1).Value) = "NettingSetID", "the HedgingSets headers were overwritten"
        TEST_Kit.Check Not IsBlankCell(TableCell(HedgingSheet, LocatedRow + 2, 1).Value), "HedgingSets was not written below the moved headers"
        TEST_Kit.Check Application.CountA(HedgingSheet.Rows(LocatedRow)) = 0, "the run wrote into the row inserted above the headers"
        HedgingSheet.Rows(LocatedRow).Delete
        InsertedRow = 0
        TEST_Kit.Check TableHeaderRow(SH_HEDGING) = LocatedRow, "the HedgingSets header name did not move back"
        M_Main.RunSACCR_Silent
        TEST_Kit.Check Not IsBlankCell(TableCell(HedgingSheet, LocatedRow + 1, 1).Value), "HedgingSets was not written below its headers"

    'A broken name stops OutputFirstRow, naming the name.
        Set ChecksHeaderName = ThisWorkbook.Names(NM_CK_HEADER)
        SavedReference = ChecksHeaderName.RefersTo
        ChecksHeaderName.RefersTo = "=#REF!"
        On Error Resume Next
        LocatedRow = OutputFirstRow(SH_CHECKS)
        ErrorNumber = Err.Number
        ErrorText = Err.Description
        On Error GoTo Unexpected
        ChecksHeaderName.RefersTo = SavedReference
        Set ChecksHeaderName = Nothing
        TEST_Kit.Check ErrorNumber = ERR_OUTPUT_LAYOUT, "a broken " & NM_CK_HEADER & " raised error " & ErrorNumber
        TEST_Kit.Check InStr(1, ErrorText, NM_CK_HEADER, vbBinaryCompare) > 0, "the error does not name " & NM_CK_HEADER & ": " & ErrorText
        TEST_Kit.Check OutputFirstRow(SH_CHECKS) = TableHeaderRow(SH_CHECKS) + 1, "Checks_Header was not restored"
        CheckState xlCalculationAutomatic, False, False
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase, "unexpected error " & Err.Number & ": " & Err.Description
        On Error Resume Next
        If Not ChecksHeaderName Is Nothing Then ChecksHeaderName.RefersTo = SavedReference
        If InsertedRow > 0 Then HedgingSheet.Rows(InsertedRow).Delete

End Sub


Private Sub CaseSilentFlagPreserved()
'
'==============================================================================
'                           CaseSilentFlagPreserved
'------------------------------------------------------------------------------
' PURPOSE
'   RunSACCR_Silent restores gSilent to its previous value, False or True,
'   on success and when the run raises.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result   As String    'Result line

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "silent.flag-preserved"
        SetState xlCalculationAutomatic, True, True
        M_Main.gSilent = False
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check InStr(1, Result, "; codes=" & CORE_Engine.DiagnosticCodes & ";", vbBinaryCompare) > 0, _
                       "silent result lacks current diagnostic codes: " & Result
        TEST_Kit.Check M_Main.gSilent = False, "gSilent was False before a successful run"
        M_Main.gSilent = True
        M_Main.gTestFault = "operation"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check M_Main.gSilent = True, "gSilent was True before a failed run"
        M_Main.gSilent = False
        M_Main.gTestFault = "operation"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        On Error GoTo Unexpected
        M_Main.gTestFault = ""
        TEST_Kit.Check M_Main.gSilent = False, "gSilent was False before a failed run"
        M_Main.gSilent = True
        CheckState xlCalculationAutomatic, True, True
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        M_Main.gTestFault = ""
        M_Main.gSilent = True
        TEST_Kit.Fail "silent.flag-preserved", "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseProgressText()
'
'==============================================================================
'                              CaseProgressText
'------------------------------------------------------------------------------
' PURPOSE
'   CORE_Util.ProgressText, the text of the progress indicator in the
'   status bar (#807): a bar of 20 blocks, one full block per 5% done,
'   the percentage rounded down, a step outside 0..Total held within, and
'   no bar for an operation whose steps are unknown.
'
' UPDATED
'   2026-11-27
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Full    As String    'A full block
    Dim Light   As String    'A light block
    Dim Head    As String    'The operation, as the text begins

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "progress.text"
        Full = ChrW$(&H2588)
        Light = ChrW$(&H2591)
        Head = "K-SACCR - Report  "
        TEST_Kit.Check CORE_Util.ProgressText("Report", 0, 10, "Run") = _
                       Head & String$(20, Light) & "  0%  Run", "0 of 10 steps"
        TEST_Kit.Check CORE_Util.ProgressText("Report", 5, 10, "") = _
                       Head & String$(10, Full) & String$(10, Light) & "  50%", "5 of 10 steps, no detail"
        TEST_Kit.Check CORE_Util.ProgressText("Report", 1, 3, "Totals") = _
                       Head & String$(6, Full) & String$(14, Light) & "  33%  Totals", "1 of 3 steps rounds down"
        TEST_Kit.Check CORE_Util.ProgressText("Report", 10, 10, "saving") = _
                       Head & String$(20, Full) & "  100%  saving", "10 of 10 steps"
        TEST_Kit.Check CORE_Util.ProgressText("Report", 12, 10, "") = _
                       Head & String$(20, Full) & "  100%", "a step above the total is held at 100%"
        TEST_Kit.Check CORE_Util.ProgressText("Report", -3, 10, "") = _
                       Head & String$(20, Light) & "  0%", "a step below zero is held at 0%"
        TEST_Kit.Check CORE_Util.ProgressText("Report", 3, 0, "reading") = _
                       "K-SACCR - Report  reading", "no total, no bar"
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "progress.text", "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseProgressWrite()
'
'==============================================================================
'                              CaseProgressWrite
'------------------------------------------------------------------------------
' PURPOSE
'   CORE_Util.ProgressWriteDue, the rule M_Main.WriteProgress applies
'   (#807): the status bar is written when the shown percentage changes,
'   never for the same text, and for a new detail alone at most once per
'   0.25 seconds, at once when forced or after midnight.
'
' UPDATED
'   2026-11-27
'==============================================================================
'

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "progress.write"
        TEST_Kit.Check CORE_Util.ProgressWriteDue("a", "", 0, -1, 0!, 0.25!, False), "the first write"
        TEST_Kit.Check Not CORE_Util.ProgressWriteDue("a", "a", 5, 4, 1!, 0.25!, True), "never the same text"
        TEST_Kit.Check CORE_Util.ProgressWriteDue("b", "a", 5, 4, 0!, 0.25!, False), "a new percentage at once"
        TEST_Kit.Check Not CORE_Util.ProgressWriteDue("b", "a", 5, 5, 0.1!, 0.25!, False), _
                       "a new detail alone waits within 0.25 s"
        TEST_Kit.Check CORE_Util.ProgressWriteDue("b", "a", 5, 5, 0.3!, 0.25!, False), _
                       "a new detail alone after 0.25 s"
        TEST_Kit.Check CORE_Util.ProgressWriteDue("b", "a", 5, 5, 0.1!, 0.25!, True), "a forced write at once"
        TEST_Kit.Check CORE_Util.ProgressWriteDue("b", "a", 5, 5, -86000!, 0.25!, False), _
                       "after midnight, when Timer restarts"
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "progress.write", "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseProtectionApplied()
'
'==============================================================================
'                            CaseProtectionApplied
'------------------------------------------------------------------------------
' PURPOSE
'   After ProtectWorkbook every worksheet, except those PROTECT_NONE lists,
'   which stay unprotected (#720), is protected for the user
'   interface only, with its drawing objects and scenarios, and allows
'   sorting, filtering, inserting rows and opening row groups exactly as
'   the PROTECT_ lists of CORE_Config say; the structure is protected
'   (#421). Sample cells of the editability matrix read as it says, found
'   through their workbook names: an input cell just below a header and
'   5,000 rows further down unlocked, the header locked, the reporting
'   date and an FX rate unlocked, a regulatory parameter and a Results
'   cell locked (#422).
'
' UPDATED
'   2026-11-03
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Sheet   As Worksheet    'Each worksheet
    Dim Listed  As String       'Its name between bars
    Dim Wrong   As String       'Sheets protected otherwise
    Dim ZoomWrong As String     'Sheets not at 100% after the opening view (#726)

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "protection.applied"
        M_Main.ProtectWorkbook
        ZoomWrong = ZoomsAfterOpening()
        TEST_Kit.Check Len(ZoomWrong) = 0, "sheets not at 100% after ApplyOpeningView:" & ZoomWrong
        For Each Sheet In ThisWorkbook.Worksheets
            Listed = "|" & Sheet.Name & "|"
            If InStr(1, PROTECT_NONE, Listed) > 0 Then
                If Sheet.ProtectContents Then
                    Wrong = Wrong & " " & Sheet.Name
                End If
            ElseIf Not SheetProtected(Sheet.Name) Then
                Wrong = Wrong & " " & Sheet.Name
            ElseIf Sheet.Protection.AllowSorting <> (InStr(1, PROTECT_SORTING, Listed) > 0) Or _
                   Sheet.Protection.AllowFiltering <> (InStr(1, PROTECT_FILTERING, Listed) > 0) Or _
                   Sheet.Protection.AllowInsertingRows <> (InStr(1, PROTECT_INSERTING_ROWS, Listed) > 0) Then
                Wrong = Wrong & " " & Sheet.Name
            ElseIf InStr(1, PROTECT_OUTLINING, Listed) > 0 And Not Sheet.EnableOutlining Then
                Wrong = Wrong & " " & Sheet.Name
            End If
        Next Sheet
        TEST_Kit.Check Len(Wrong) = 0, "sheets not protected as the PROTECT_ lists say:" & Wrong
        TEST_Kit.Check ThisWorkbook.ProtectStructure, "the workbook structure is not protected"
        TEST_Kit.Check Not NamedCell(NM_TR_HEADER).Offset(1, 0).Locked And Not NamedCell(NM_TR_HEADER).Offset(5000, 0).Locked And _
                       NamedCell(NM_TR_HEADER).Locked And Not NamedCell(NM_NS_HEADER).Offset(1, 0).Locked And _
                       Not NamedCell("AsOfDate").Locked And Not NamedCell(NM_FX_TABLE).Offset(1, 2).Locked And _
                       NamedCell("Alpha").Locked And NamedCell(NM_RS_HEADER).Offset(1, 0).Locked, _
                       "an input, parameter or output cell is not locked as the editability matrix says"
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "protection.applied", "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseProtectionKeepsSaved()
'
'==============================================================================
'                          CaseProtectionKeepsSaved
'------------------------------------------------------------------------------
' PURPOSE
'   M_Main.ProtectWorkbook, which Auto_Open runs when the workbook opens,
'   protects again a sheet protected as the saved file has it (not for the
'   user interface only) and keeps the workbook's Saved flag, so opening
'   the workbook does not mark it changed (#620).
'
' UPDATED
'   2026-11-07
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WasSaved    As Boolean    'The workbook's Saved flag before the case

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "protection.keeps-saved"
        WasSaved = ThisWorkbook.Saved
        With GetSheet(SH_RESULTS)
            .Unprotect
            .Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, UserInterfaceOnly:=False
        End With
        ThisWorkbook.Saved = True
        M_Main.ProtectWorkbook
        TEST_Kit.Check SheetProtected(SH_RESULTS), "ProtectWorkbook did not protect Results for the user interface only"
        TEST_Kit.Check ThisWorkbook.Saved, "ProtectWorkbook marked the workbook changed"
        ThisWorkbook.Saved = WasSaved
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "protection.keeps-saved", "unexpected error " & Err.Number & ": " & Err.Description
        ThisWorkbook.Saved = WasSaved
        M_Main.ProtectWorkbook

End Sub


Private Sub CaseProtectionRelock()
'
'==============================================================================
'                             CaseProtectionRelock
'------------------------------------------------------------------------------
' PURPOSE
'   A maintenance unlock of Params and of the structure, and Results
'   protected as the saved file has it (not for the user interface only,
'   as after a reopening without Auto_Open), do not stop a run: the run
'   protects them again for the user interface only, writes Results and
'   succeeds (#421).
'
' UPDATED
'   2026-11-03
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result   As String    'Result line of the run

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "protection.relock"
        GetSheet(SH_PARAMS).Unprotect
        ThisWorkbook.Unprotect
        With GetSheet(SH_RESULTS)
            .Unprotect
            .Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, UserInterfaceOnly:=False
        End With
        TEST_Kit.Check Not GetSheet(SH_PARAMS).ProtectContents And Not ThisWorkbook.ProtectStructure, _
                       "the maintenance unlock did not take"
        TEST_Kit.Check LockedForMacros(SH_RESULTS), "Results is not protected as saved before the run"
        Result = M_Main.RunSACCR_Silent()
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK", "run: " & Result
        TEST_Kit.Check SheetProtected(SH_PARAMS), "the run did not protect Params again"
        TEST_Kit.Check SheetProtected(SH_RESULTS), "the run did not protect Results for the user interface only"
        TEST_Kit.Check ThisWorkbook.ProtectStructure, "the run did not protect the structure again"
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "protection.relock", "unexpected error " & Err.Number & ": " & Err.Description
        M_Main.ProtectWorkbook

End Sub


Private Sub CaseFaultProtectionKept()
'
'==============================================================================
'                           CaseFaultProtectionKept
'------------------------------------------------------------------------------
' PURPOSE
'   ProtectWorkbook leaves a sheet that gKeepProtection lists as it is,
'   so that a test that makes a sheet unwritable for the macros is not
'   undone by the operation it runs; once the sheet is released, it is
'   protected for the user interface only again (#421).
'
' UPDATED
'   2026-11-03
'==============================================================================
'

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "protection.fault-kept"
        LockForFault SH_CHECKS
        M_Main.ProtectWorkbook
        TEST_Kit.Check LockedForMacros(SH_CHECKS), "ProtectWorkbook undid the test protection of Checks"
        UnlockFromFault SH_CHECKS
        TEST_Kit.Check SheetProtected(SH_CHECKS), "Checks was not protected again for the user interface only"
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "protection.fault-kept", "unexpected error " & Err.Number & ": " & Err.Description
        UnprotectOutput SH_CHECKS

End Sub


Private Sub CaseTextHashUnchanged()
'
'==============================================================================
'                            CaseTextHashUnchanged
'------------------------------------------------------------------------------
' PURPOSE
'   CORE_Util.TextHash, which adds three bytes per modulus since #771,
'   returns the same fingerprint as ReferenceTextHash, the method before
'   it, which takes the modulus after every byte: on values computed
'   independently in Python (tools/test_text_hash.py), on texts of 0 to 12
'   bytes, on every byte value, on texts whose groups of three bytes reach
'   a multiple of 2^31 - 1 or one less with a quotient near 2.2 million,
'   where a rounded quotient would be most at risk, on a long text and on
'   the text of the demo trades. Stored fingerprints stay valid.
'
' UPDATED
'   2026-11-25
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Known       As Variant    'Text and expected fingerprint, in pairs
    Dim Edges       As Variant    'Byte sequences, in hexadecimal, and fingerprint
    Dim Fill        As Variant    'Byte values the short texts repeat
    Dim Text        As String     'Text being hashed
    Dim LongText    As String     'Text of 200,000 characters
    Dim Ascending   As String     'Bytes 0 to 255
    Dim Descending  As String     'Bytes 255 to 0
    Dim Wrong       As String     'Texts whose fingerprint differs
    Dim Length      As Long       'Bytes of a short text
    Dim k           As Long       'Entry or character

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "fingerprint.text-hash-unchanged"

    'Values of the method before #771, computed in Python.
        Known = Array("", "00000000", "A", "00002143", "K-SACCR", "6F1505D8", _
                      "EUR|2026-09-30|" & ChrW$(8364), "0BCB808F")
        Wrong = ""
        For k = LBound(Known) To UBound(Known) Step 2
            If TextHash(Known(k)) <> Known(k + 1) Or ReferenceTextHash(Known(k)) <> Known(k + 1) Then
                Wrong = Wrong & " '" & Known(k) & "' gives " & TextHash(Known(k)) & " and " & _
                        ReferenceTextHash(Known(k)) & ", not " & Known(k + 1)
            End If
        Next k
        TEST_Kit.Check Len(Wrong) = 0, "known values:" & Wrong

    'Every length from 0 to 12 bytes, so every count of bytes left after
    'the whole groups of three.
        Fill = Array("00", "FF", "7F")
        Wrong = ""
        For k = LBound(Fill) To UBound(Fill)
            For Length = 0 To 12
                Text = BytesText(Replace$(Space$(Length), " ", Fill(k)))
                If TextHash(Text) <> ReferenceTextHash(Text) Then
                    Wrong = Wrong & " " & Length & " bytes of " & Fill(k)
                End If
            Next Length
        Next k
        TEST_Kit.Check Len(Wrong) = 0, "short texts differ:" & Wrong

    'Every byte value, in both orders.
        For k = 0 To 255
            Ascending = Ascending & Right$("0" & Hex$(k), 2)
            Descending = Descending & Right$("0" & Hex$(255 - k), 2)
        Next k
        Ascending = BytesText(Ascending)
        Descending = BytesText(Descending)
        TEST_Kit.Check TextHash(Ascending) = "4DACC373" And ReferenceTextHash(Ascending) = "4DACC373" And _
                       TextHash(Descending) = "7BD9AFBA" And ReferenceTextHash(Descending) = "7BD9AFBA", _
                       "bytes 0 to 255 give " & TextHash(Ascending) & " and " & ReferenceTextHash(Ascending) & _
                       "; 255 to 0 give " & TextHash(Descending) & " and " & ReferenceTextHash(Descending)

    'Groups of three bytes that reach k * (2^31 - 1), or one less, with a
    'quotient near 2.2 million (found by tools/test_text_hash.py).
        Edges = Array("459ABE7E9E24D4123F", "00000000", "20BE26A2B54CB55366", "00000000", _
                      "2B9539906EF2713631", "00000000", "459ABE7E9E24D4123E", "7FFFFFFE", _
                      "20BE26A2B54CB55365", "7FFFFFFE", "2B9539906EF2713630", "7FFFFFFE")
        Wrong = ""
        For k = LBound(Edges) To UBound(Edges) Step 2
            Text = BytesText(Edges(k))
            If TextHash(Text) <> Edges(k + 1) Or ReferenceTextHash(Text) <> Edges(k + 1) Then
                Wrong = Wrong & " " & Edges(k) & " gives " & TextHash(Text) & " and " & ReferenceTextHash(Text)
            End If
        Next k
        TEST_Kit.Check Len(Wrong) = 0, "edge groups:" & Wrong

    'A long text over the whole range of characters.
        LongText = Space$(200000)
        For k = 1 To 200000
            Mid$(LongText, k, 1) = ChrW$(CLng((k * 7919&) Mod 65536) - 32768)
        Next k
        TEST_Kit.Check TextHash(LongText) = ReferenceTextHash(LongText), _
                       "a long text gives " & TextHash(LongText) & ", not " & ReferenceTextHash(LongText)

    'The text the input fingerprint reads from the demo trades.
        Text = CORE_Engine.BlockText(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_COMMENT - 1)
        TEST_Kit.Check Len(Text) > 0 And TextHash(Text) = ReferenceTextHash(Text), _
                       "the trades text (" & Len(Text) & " characters) gives " & TextHash(Text) & _
                       ", not " & ReferenceTextHash(Text)
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE UNEXPECTED ERROR
'------------------------------------------------------------------------------
Unexpected:
        TEST_Kit.Fail "fingerprint.text-hash-unchanged", "unexpected error " & Err.Number & ": " & Err.Description

End Sub

Private Sub CaseCommodityLambdaFormat()

'
'------------------------------------------------------------------------------
'                  CHECK THE FORMAT OF THE COMMODITY LAMBDAS
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that a run of the demo portfolio formats the lambda of every
'   commodity row of TradeCalc as a number, 0.0000, and of every other row
'   as the column's percentage
'
' WHY THIS EXISTS
'   A commodity lambda shifts a price, not a rate (#708); since #771 the
'   format is set once per run of consecutive commodity rows, and the demo
'   has runs of one, three and five rows, the last at the end of TradeCalc
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs SA-CCR on the workbook's inputs, then reads the asset class and
'   the lambda format of every TradeCalc row
'
' ERROR POLICY
'   An unexpected error is a failure of the case
'
' DEPENDENCIES
'   M_Main.RunSACCR_Silent, TEST_Kit
'
' NOTES
'   None
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME       As String = "TEST_MainState.CaseCommodityLambdaFormat"

    Dim Result            As String       'Result line of the run
    Dim TradeCalcSheet    As Worksheet    'TradeCalc sheet
    Dim RowNumber         As Long         'TradeCalc row
    Dim Commodities       As Long         'Commodity rows seen
    Dim Others            As Long         'Other rows seen
    Dim Expected          As String       'Format the row's lambda should have
    Dim Wrong             As String       'First row whose format differs
    Dim Differences       As Long         'Rows whose format differs

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain an unexpected error as a failure
        On Error GoTo Unexpected
        TEST_Kit.BeginCase "tradecalc.commodity-lambda-format"

'------------------------------------------------------------------------------
' RUN AND READ
'------------------------------------------------------------------------------
    'One run of the workbook's inputs
        Result = M_Main.RunSACCR_Silent()
        Set TradeCalcSheet = GetSheet(SH_TRADECALC)
        RowNumber = OutputFirstRow(SH_TRADECALC)
    'Each row's lambda format against its asset class
        Do While Not IsBlankCell(TableCell(TradeCalcSheet, RowNumber, TC_ID).Value)
            If SafeStr(TableCell(TradeCalcSheet, RowNumber, TC_AC).Value) = "CO" Then
                Commodities = Commodities + 1
                Expected = "0.0000"
            Else
                Others = Others + 1
                Expected = "0.0000%"
            End If
            If TableCell(TradeCalcSheet, RowNumber, TC_LAMBDA).NumberFormat <> Expected Then
                Differences = Differences + 1
                If Len(Wrong) = 0 Then Wrong = "row " & RowNumber & " has " & _
                    TableCell(TradeCalcSheet, RowNumber, TC_LAMBDA).NumberFormat & ", not " & Expected
            End If
            RowNumber = RowNumber + 1
        Loop

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'The run wrote commodity rows and other rows
        TEST_Kit.Check Left$(Result, 9) = "RESULT=OK" And Commodities > 1 And Others > 0, _
            Result & "; " & Commodities & " commodity and " & Others & " other rows"
    'Every row has the format of its asset class
        TEST_Kit.Check Differences = 0, Differences & " lambda format(s) differ, the first " & Wrong

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Unexpected:
    'Report the error as a failure of the case
        TEST_Kit.Fail "tradecalc.commodity-lambda-format", PROC_NAME & ": unexpected error " & Err.Number & _
            ": " & Err.Description

End Sub

Public Function ReferenceTextHash( _
    ByVal Content As String) _
    As String
'
'==============================================================================
'                              ReferenceTextHash
'------------------------------------------------------------------------------
' PURPOSE
'   CORE_Util.TextHash as it was before #771, kept unchanged as the
'   reference of CaseTextHashUnchanged and of TEST_Benchmark: the
'   polynomial hash over the UTF-16 bytes of the text, base 131, with the
'   modulus 2^31 - 1 taken after every byte.
'
' RETURNS
'   The fingerprint as 8 hexadecimal digits.
'
' UPDATED
'   2026-11-25
'==============================================================================
'
    Const HASH_MODULUS As Double = 2147483647#    'Prime 2^31 - 1
    Const HASH_BASE    As Double = 131#           'Multiplier per byte
    Dim Bytes()   As Byte      'UTF-16 bytes of the text
    Dim Hash      As Double    'Running hash, 0 to HASH_MODULUS - 1
    Dim i         As Long      'Byte being added

        Bytes = Content
        For i = 0 To UBound(Bytes)
            Hash = Hash * HASH_BASE + Bytes(i)
            Hash = Hash - Int(Hash / HASH_MODULUS) * HASH_MODULUS
        Next i
        ReferenceTextHash = Right$("0000000" & Hex$(CLng(Hash)), 8)

End Function


Private Function BytesText( _
    ByVal HexDigits As String) _
    As String
'
'==============================================================================
'                                  BytesText
'------------------------------------------------------------------------------
' PURPOSE
'   The text whose bytes are HexDigits, two hexadecimal digits per byte,
'   also an odd number of bytes; an empty text for no digits.
'
' UPDATED
'   2026-11-25
'==============================================================================
'
    Dim Bytes()   As Byte    'The bytes
    Dim k         As Long    'Byte

        If Len(HexDigits) = 0 Then
            Exit Function
        End If
        ReDim Bytes(0 To Len(HexDigits) \ 2 - 1)
        For k = 0 To UBound(Bytes)
            Bytes(k) = CByte("&H" & Mid$(HexDigits, 2 * k + 1, 2))
        Next k
        BytesText = Bytes

End Function


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub LockForFault( _
    ByVal SheetName As String)
'
'==============================================================================
'                                 LockForFault
'------------------------------------------------------------------------------
' PURPOSE
'   Make a sheet unwritable for the macros too: protect it with
'   UserInterfaceOnly False, as the saved file has it, and list it in
'   M_Main.gKeepProtection, so that ProtectWorkbook, which every operation
'   runs first, leaves it as it is (#421).
'==============================================================================
'
        M_Main.gKeepProtection = M_Main.gKeepProtection & "|" & SheetName & "|"
        With GetSheet(SheetName)
            .Unprotect
            .Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, UserInterfaceOnly:=False
        End With

End Sub


Private Sub UnlockFromFault( _
    ByVal SheetName As String)
'
'==============================================================================
'                                UnlockFromFault
'------------------------------------------------------------------------------
' PURPOSE
'   Undo LockForFault: take the sheet off M_Main.gKeepProtection and give
'   it back the workbook's protection.
'==============================================================================
'
        M_Main.gKeepProtection = Replace(M_Main.gKeepProtection, "|" & SheetName & "|", "")
        GetSheet(SheetName).Unprotect
        M_Main.ProtectWorkbook

End Sub


Private Function LockedForMacros( _
    ByVal SheetName As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when a sheet is protected and not for the user interface only, so
'   that the macros cannot write it either.
'==============================================================================
'
        With GetSheet(SheetName)
            LockedForMacros = .ProtectContents And Not .ProtectionMode
        End With

End Function


Private Function SheetProtected( _
    ByVal SheetName As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when a sheet has the workbook's protection: contents, drawing
'   objects and scenarios, for the user interface only.
'==============================================================================
'
        With GetSheet(SheetName)
            SheetProtected = .ProtectContents And .ProtectionMode And .ProtectDrawingObjects And .ProtectScenarios
        End With

End Function


Private Sub SetState( _
    ByVal CalcMode As XlCalculation, _
    ByVal EventsOn As Boolean, _
    ByVal ScreenOn As Boolean)
'
'==============================================================================
'                                   SetState
'------------------------------------------------------------------------------
' PURPOSE
'   Put the three settings into a known state before an operation.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        Application.Calculation = CalcMode
        Application.EnableEvents = EventsOn
        Application.ScreenUpdating = ScreenOn

End Sub


Private Sub CheckState( _
    ByVal CalcMode As XlCalculation, _
    ByVal EventsOn As Boolean, _
    ByVal ScreenOn As Boolean)
'
'==============================================================================
'                                  CheckState
'------------------------------------------------------------------------------
' PURPOSE
'   Check each of the three settings against its expected value.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_Kit.Check Application.Calculation = CalcMode, _
                       "Calculation expected " & CalcMode & ", found " & Application.Calculation
        TEST_Kit.Check Application.EnableEvents = EventsOn, _
                       "EnableEvents expected " & EventsOn & ", found " & Application.EnableEvents
        TEST_Kit.Check Application.ScreenUpdating = ScreenOn, _
                       "ScreenUpdating expected " & ScreenOn & ", found " & Application.ScreenUpdating

End Sub
