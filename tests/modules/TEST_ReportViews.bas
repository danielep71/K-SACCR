Attribute VB_Name = "TEST_ReportViews"
'==============================================================================
' MODULE: TEST_ReportViews
'------------------------------------------------------------------------------
' PURPOSE
'   Check the Overview of the Reports sheet (#834): after a run, its EAD,
'   RC and PFE equal the TOTAL row of Results of the default regime, or of
'   the first TOTAL row when that regime has none, and the key figures of
'   the Dashboard; with no earlier period of the regime on RunHistory it
'   shows no change and no trend; with one row, or several among rows of
'   another regime, of the same or a later date and a duplicate date, it
'   compares the latest earlier period and draws the latest ones; Record
'   run and an import of a RunHistory file refresh it, and the suite's
'   cleanup leaves no row on RunHistory or ResultsHistory; Clear outputs
'   and a failed run leave no figure, an import without results writes
'   none, and an edited input shows the view out of date.
'
' PUBLIC SURFACE
'   RunReportViewTests is the entry point. Option Private Module keeps it out
'   of the external workbook automation API.
'
' DEPENDENCIES
'   TEST_CaseRunner, which writes the inputs, records the checks and
'   restores the workbook; M_Main for the run, Record run, the import,
'   Clear outputs and the test fault; CORE_Engine.ReportOverview for the
'   cases without a sheet; CORE_Util and CORE_Config for the sheets,
'   columns and names. The expected figures are read from Results, the
'   Dashboard and the rows the suite writes on RunHistory.
'
' WORKSHEET SAFETY
'   As TEST_CaseRunner: inputs and outputs are rewritten during the run and
'   restored at the end. RunHistory and ResultsHistory, which Record run
'   writes together (#1011), are emptied before the first case and after
'   the last (#1017). Use a development workbook.
'
' USAGE
'   Run TEST_ReportViews.RunReportViewTests from the Immediate window.
'
' UPDATED
'   2026-12-16
'
' AUTHOR
'   Daniele Penza
'==============================================================================

'------------------------------------------------------------------------------
' MODULE SETTINGS
'------------------------------------------------------------------------------
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' MODULE CONSTANTS
'------------------------------------------------------------------------------
        Private Const VALUATION   As String = "2026-09-30"    'Valuation date of the built cases
        Private Const CASES       As Long = 10                'Cases in a complete run
        Private Const CHECKS      As Long = 43                'Checks in a complete run
        Private Const REL_TOL     As Double = 0.000000001     'Relative tolerance of a figure
        Private Const CLASS_TAG   As String = "illustrative"  'Reference class of every check
        Private Const FINGERPRINT As String = "0A1B2C3D"      'Input fingerprint of a written row


Public Sub RunReportViewTests()
'
'==============================================================================
'                               RunReportViewTests
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case and report through TEST_CaseRunner.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim ErrNumber   As Long      'Error of an unexpected failure
    Dim ErrText     As String    'Its description

        If Not TEST_CaseRunner.BeginSuite("TEST_ReportViews", CASES, CHECKS) Then Exit Sub
        On Error GoTo Failed
        M_Main.ProtectWorkbook
        ClearHistory

        CaseTotals
        CaseRegimes
        CaseOneRow
        CaseSeveralRows
        CaseRefresh
        CaseClear
        CaseFailedRun
        CaseStale
        CaseEngine

        ClearHistory
        M_Main.gTestFault = ""
        TEST_CaseRunner.EndSuite ""
        Exit Sub

Failed:
    'Keep the error before the cleanup clears it
        ErrNumber = Err.Number
        ErrText = Err.Description
        M_Main.gTestFault = ""
        On Error Resume Next
        ClearHistory
        On Error GoTo 0
        TEST_CaseRunner.EndSuite "unexpected error " & ErrNumber & ": " & ErrText

End Sub


'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseTotals()
'
'==============================================================================
'                                  CaseTotals
'------------------------------------------------------------------------------
' PURPOSE
'   The demonstration portfolio with no history: the totals of the CRR
'   regime, as Results and the Dashboard show them, the line under the
'   title and the reference date; no change, no trend, and the note that
'   says why. 8 checks.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim Result   As String    'Result line of the run
    Dim Sheet    As Worksheet 'Reports
    Dim AsOf     As Double    'Reference date of the run

        TEST_CaseRunner.BeginCase "overview-totals", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        ClearHistory
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG
        Set Sheet = GetSheet(SH_REPORTS)
        AsOf = Int(ToSerial(GetParam(PRM_ASOF)))
        CheckTotals RG_CRR, 1

        TEST_CaseRunner.ExpectTrue "info", SafeStr(Sheet.Range(NM_OV_INFO).Value2) = _
            "Reference date " & IsoText(AsOf) & "   |   CRR netting sets   |   Amounts in " & _
            SafeStr(GetParam(PRM_REPCCY)), SafeStr(Sheet.Range(NM_OV_INFO).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "current-date", ToDbl(Sheet.Range(NM_OV_DATES).Cells(1, 1).Value2, -1#) = AsOf, _
            SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 1).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "no-history-note", SafeStr(Sheet.Range(NM_OV_NOTE).Value2) = _
            "No earlier CRR run is recorded on RunHistory: no change and no trend are shown.", _
            SafeStr(Sheet.Range(NM_OV_NOTE).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "no-change", SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2) = "Previous" And _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_OV_FIGURES).Offset(0, 1).Resize(3, 3)) = 0, _
            SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2) & ", " & _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_OV_FIGURES).Offset(0, 1).Resize(3, 3)) & _
            " cells of the change filled", CLASS_TAG
        TEST_CaseRunner.ExpectTrue "no-trend", _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_OV_HISTORY)) = 0 And Len(TrendDetail(1)) = 0, _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_OV_HISTORY)) & " cells of the history filled; " & _
            TrendDetail(1), CLASS_TAG

End Sub


Private Sub CaseRegimes()
'
'==============================================================================
'                                 CaseRegimes
'------------------------------------------------------------------------------
' PURPOSE
'   The regime shown: the default regime of Params, BCBS on the
'   demonstration portfolio; the first TOTAL row when that regime has no
'   netting set. 7 checks.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim Result   As String    'Result line of a run

    'BCBS is the default regime and has netting sets.
        TEST_CaseRunner.BeginCase "overview-bcbs", "BCBS", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        TEST_CaseRunner.SetParameter PRM_REGIME, RG_BCBS
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG
        CheckTotals RG_BCBS, 2
        TEST_CaseRunner.ExpectTrue "info", _
            InStr(1, SafeStr(GetSheet(SH_REPORTS).Range(NM_OV_INFO).Value2), "|   BCBS netting sets   |", vbBinaryCompare) > 0, _
            SafeStr(GetSheet(SH_REPORTS).Range(NM_OV_INFO).Value2), CLASS_TAG

    'BCBS is the default regime, but the only netting set is CRR.
        TEST_CaseRunner.BeginCase "overview-fallback", "BCBS", VALUATION, "EUR"
        TEST_CaseRunner.SetParameter PRM_REGIME, RG_BCBS
        BuildSwapSet
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_REGIME, RG_CRR
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK" And _
            Not IsEmpty(TotalRowOf(RG_CRR)) And IsEmpty(TotalRowOf(RG_BCBS)), _
            Result & " (expected TOTAL CRR only)", CLASS_TAG
        TEST_CaseRunner.ExpectTrue "totals-results", Len(FiguresDetail(TotalFigures(RG_CRR), 1)) = 0, _
            FiguresDetail(TotalFigures(RG_CRR), 1), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "info", _
            InStr(1, SafeStr(GetSheet(SH_REPORTS).Range(NM_OV_INFO).Value2), "|   CRR netting sets   |", vbBinaryCompare) > 0, _
            SafeStr(GetSheet(SH_REPORTS).Range(NM_OV_INFO).Value2), CLASS_TAG

End Sub


Private Sub CaseOneRow()
'
'==============================================================================
'                                  CaseOneRow
'------------------------------------------------------------------------------
' PURPOSE
'   One earlier CRR period on RunHistory: the change against it, as an
'   amount and as a share, its date over the Previous column, the note,
'   and a trend of two points, the period and the run. 7 checks.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Reports
    Dim Earlier    As Double     'Date of the recorded period
    Dim Previous   As Variant    'Its EAD, RC and PFE
    Dim Current    As Variant    'The run's
    Dim Detail     As String     'The first difference
    Dim Measure    As Long       'EAD, RC or PFE

        TEST_CaseRunner.BeginCase "overview-one-row", "CRR", VALUATION, "EUR"
        BuildSwapSet
        ClearHistory
        Earlier = CDbl(DateSerial(2026, 6, 30))
        Previous = Array(1000#, 400#, 600#)
        AddHistoryRow 1, Earlier, RG_CRR, Previous(0), Previous(1), Previous(2), RH_RECORDED_SOURCE
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG
        Set Sheet = GetSheet(SH_REPORTS)
        Current = TotalFigures(RG_CRR)

        TEST_CaseRunner.ExpectTrue "previous", ToDbl(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2, -1#) = Earlier And _
            Len(FiguresDetail(Previous, 2)) = 0, _
            SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2) & "; " & FiguresDetail(Previous, 2), CLASS_TAG
        For Measure = 0 To 2
            If Not Near(ToDbl(Sheet.Range(NM_OV_FIGURES).Cells(Measure + 1, 3).Value2, -1E+300), _
                        Current(Measure) - Previous(Measure)) And Len(Detail) = 0 Then
                Detail = "change of row " & (Measure + 1) & ": " & SafeStr(Sheet.Range(NM_OV_FIGURES).Cells(Measure + 1, 3).Value2)
            End If
        Next Measure
        TEST_CaseRunner.ExpectTrue "change", Len(Detail) = 0, Detail, CLASS_TAG
        Detail = vbNullString
        For Measure = 0 To 2
            If Not Near(ToDbl(Sheet.Range(NM_OV_FIGURES).Cells(Measure + 1, 4).Value2, -1E+300), _
                        (Current(Measure) - Previous(Measure)) / Previous(Measure)) And Len(Detail) = 0 Then
                Detail = "share of row " & (Measure + 1) & ": " & SafeStr(Sheet.Range(NM_OV_FIGURES).Cells(Measure + 1, 4).Value2)
            End If
        Next Measure
        TEST_CaseRunner.ExpectTrue "share", Len(Detail) = 0, Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "note", SafeStr(Sheet.Range(NM_OV_NOTE).Value2) = _
            "Change against the CRR run of 2026-06-30 on RunHistory; 1 earlier CRR period recorded.", _
            SafeStr(Sheet.Range(NM_OV_NOTE).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "history", _
            PointIs(1, Earlier, Previous(0), Previous(1), Previous(2), RH_RECORDED_SOURCE) And _
            PointIs(2, CDbl(DateSerial(2026, 9, 30)), Current(0), Current(1), Current(2), OV_THIS_RUN) And _
            RowsEmpty(3), PointText(1) & " / " & PointText(2) & " / " & PointText(3), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "trend", Len(TrendDetail(2)) = 0, TrendDetail(2), CLASS_TAG
        ClearHistory

End Sub


Private Sub CaseSeveralRows()
'
'==============================================================================
'                               CaseSeveralRows
'------------------------------------------------------------------------------
' PURPOSE
'   Twelve earlier CRR month ends written latest first, a second row of
'   the latest date, a BCBS row, and CRR rows of the run's date and of a
'   later date: the change compares the latest month end as first found;
'   the history keeps the nine latest month ends in date order, then the
'   run; the rows of another regime, of the same or a later date and the
'   duplicate are left out. 5 checks.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Reports
    Dim Current    As Variant    'The run's EAD, RC and PFE
    Dim Period     As Long       'Month end, 1 to 12
    Dim Position   As Long       'Row written on RunHistory
    Dim Ordered    As Boolean    'The history holds the expected periods
    Dim Detail     As String     'The history as found

        TEST_CaseRunner.BeginCase "overview-several-rows", "CRR", VALUATION, "EUR"
        BuildSwapSet
        ClearHistory
        For Period = 12 To 1 Step -1
            Position = Position + 1
            AddHistoryRow Position, MonthEnd(Period), RG_CRR, 100# * Period, 40# * Period, 60# * Period, RH_IMPORTED_SOURCE
        Next Period
        AddHistoryRow 13, MonthEnd(12), RG_CRR, 1#, 1#, 1#, RH_RECORDED_SOURCE
        AddHistoryRow 14, CDbl(DateSerial(2026, 9, 15)), RG_BCBS, 5#, 5#, 5#, RH_RECORDED_SOURCE
        AddHistoryRow 15, CDbl(DateSerial(2026, 9, 30)), RG_CRR, 7#, 7#, 7#, RH_RECORDED_SOURCE
        AddHistoryRow 16, CDbl(DateSerial(2026, 12, 31)), RG_CRR, 9#, 9#, 9#, RH_RECORDED_SOURCE
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG
        Set Sheet = GetSheet(SH_REPORTS)
        Current = TotalFigures(RG_CRR)

        TEST_CaseRunner.ExpectTrue "previous", ToDbl(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2, -1#) = MonthEnd(12) And _
            Len(FiguresDetail(Array(1200#, 480#, 720#), 2)) = 0, _
            SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2) & "; " & FiguresDetail(Array(1200#, 480#, 720#), 2), _
            CLASS_TAG
        TEST_CaseRunner.ExpectTrue "note", SafeStr(Sheet.Range(NM_OV_NOTE).Value2) = _
            "Change against the CRR run of 2026-08-31 on RunHistory; 12 earlier CRR periods recorded.", _
            SafeStr(Sheet.Range(NM_OV_NOTE).Value2), CLASS_TAG
        Ordered = True
        For Period = 4 To 12
            If Not PointIs(Period - 3, MonthEnd(Period), 100# * Period, 40# * Period, 60# * Period, RH_IMPORTED_SOURCE) Then
                Ordered = False
                If Len(Detail) = 0 Then Detail = "row " & (Period - 3) & ": " & PointText(Period - 3)
            End If
        Next Period
        If Not PointIs(10, CDbl(DateSerial(2026, 9, 30)), Current(0), Current(1), Current(2), OV_THIS_RUN) Then
            Ordered = False
            If Len(Detail) = 0 Then Detail = "row 10: " & PointText(10)
        End If
        TEST_CaseRunner.ExpectTrue "history", Ordered, Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "trend", Len(TrendDetail(10)) = 0, TrendDetail(10), CLASS_TAG
        ClearHistory

End Sub


Private Sub CaseRefresh()
'
'==============================================================================
'                                 CaseRefresh
'------------------------------------------------------------------------------
' PURPOSE
'   The view follows RunHistory without a new run: Record run adds the
'   run's rows and the view then compares a row written before it; an
'   import of a RunHistory file replaces the rows and the view compares
'   the latest imported period; Record run also writes ResultsHistory, and
'   the cleanup leaves no row on either sheet (#1017). 7 checks.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Result     As String     'Result line of an operation
    Dim Sheet      As Worksheet  'Reports
    Dim Current    As Variant    'The run's EAD, RC and PFE
    Dim CsvFile    As String     'The RunHistory file imported
    Dim Lines()    As String     'Its lines
    Dim Recorded   As Long       'ResultsHistory cells after Record run

        TEST_CaseRunner.BeginCase "overview-refresh", "CRR", VALUATION, "EUR"
        BuildSwapSet
        ClearHistory
        Result = M_Main.RunSACCR_Silent()
        Set Sheet = GetSheet(SH_REPORTS)
        Current = TotalFigures(RG_CRR)

    'Record run: the row written before it now counts.
        AddHistoryRow 1, CDbl(DateSerial(2026, 6, 30)), RG_CRR, 1000#, 400#, 600#, RH_RECORDED_SOURCE
        Result = M_Main.RecordRun_Silent()
        TEST_CaseRunner.ExpectTrue "record", Left$(Result, 16) = "RESULT=RECORDED;", Result, CLASS_TAG
        Recorded = HistoryCells(SH_RESULTS_HISTORY, HD_SHEET_COLS)
        TEST_CaseRunner.ExpectTrue "record-previous", _
            ToDbl(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2, -1#) = CDbl(DateSerial(2026, 6, 30)) And _
            SafeStr(Sheet.Range(NM_OV_NOTE).Value2) = _
            "Change against the CRR run of 2026-06-30 on RunHistory; 1 earlier CRR period recorded.", _
            SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2) & "; " & SafeStr(Sheet.Range(NM_OV_NOTE).Value2), _
            CLASS_TAG
        TEST_CaseRunner.ExpectTrue "record-trend", Len(TrendDetail(2)) = 0 And _
            PointIs(2, CDbl(DateSerial(2026, 9, 30)), Current(0), Current(1), Current(2), OV_THIS_RUN), _
            TrendDetail(2) & " " & PointText(2), CLASS_TAG

    'Import: the file's rows replace RunHistory.
        CsvFile = TestFile()
        ReDim Lines(1 To 3)
        Lines(1) = CSV_RH_HEADER
        Lines(2) = "2026-03-31;CRR;2000;800;1200;1;1;" & FINGERPRINT & ";2026-04-01 10:00:00"
        Lines(3) = "2026-08-31;CRR;3000;1200;1800;1;1;" & FINGERPRINT & ";2026-09-01 10:00:00"
        WriteTestFile CsvFile, Lines
        Result = M_Main.ImportRunHistory_Silent(CsvFile, True)
        RemoveFile CsvFile
        TEST_CaseRunner.ExpectTrue "import", Left$(Result, 14) = "RESULT=LOADED;", Result, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "import-previous", _
            ToDbl(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2, -1#) = CDbl(DateSerial(2026, 8, 31)) And _
            Len(FiguresDetail(Array(3000#, 1200#, 1800#), 2)) = 0 And _
            SafeStr(Sheet.Range(NM_OV_NOTE).Value2) = _
            "Change against the CRR run of 2026-08-31 on RunHistory; 2 earlier CRR periods recorded.", _
            FiguresDetail(Array(3000#, 1200#, 1800#), 2) & "; " & SafeStr(Sheet.Range(NM_OV_NOTE).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "import-history", _
            PointIs(1, CDbl(DateSerial(2026, 3, 31)), 2000#, 800#, 1200#, RH_IMPORTED_SOURCE) And _
            PointIs(2, CDbl(DateSerial(2026, 8, 31)), 3000#, 1200#, 1800#, RH_IMPORTED_SOURCE) And _
            SafeStr(Sheet.Range(NM_OV_HISTORY).Cells(3, 5).Value2) = OV_THIS_RUN And Len(TrendDetail(3)) = 0, _
            PointText(1) & " / " & PointText(2) & " / " & PointText(3) & "; " & TrendDetail(3), CLASS_TAG

    'Cleanup: Record run wrote ResultsHistory too, and neither sheet keeps a row.
        ClearHistory
        TEST_CaseRunner.ExpectTrue "history-cleared", Recorded > 0 And _
            HistoryCells(SH_RUN_HISTORY, RH_SHEET_COLS) = 0 And _
            HistoryCells(SH_RESULTS_HISTORY, HD_SHEET_COLS) = 0, _
            "ResultsHistory cells after Record run " & Recorded & "; left on RunHistory " & _
            HistoryCells(SH_RUN_HISTORY, RH_SHEET_COLS) & ", on ResultsHistory " & _
            HistoryCells(SH_RESULTS_HISTORY, HD_SHEET_COLS), CLASS_TAG

End Sub


Private Sub CaseClear()
'
'==============================================================================
'                                  CaseClear
'------------------------------------------------------------------------------
' PURPOSE
'   Clear outputs empties the view; an import of a RunHistory file then
'   writes no figure, as there are no results to compare. 2 checks.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim Result     As String     'Result line of an operation
    Dim CsvFile    As String     'The RunHistory file imported
    Dim Lines()    As String     'Its lines

        TEST_CaseRunner.BeginCase "overview-clear", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        ClearHistory
        Result = M_Main.RunSACCR_Silent()
        Result = M_Main.ClearOutputs_Silent()
        TEST_CaseRunner.ExpectTrue "empty", Len(EmptyDetail()) = 0, EmptyDetail(), CLASS_TAG

        CsvFile = TestFile()
        ReDim Lines(1 To 2)
        Lines(1) = CSV_RH_HEADER
        Lines(2) = "2026-08-31;CRR;3000;1200;1800;1;1;" & FINGERPRINT & ";2026-09-01 10:00:00"
        WriteTestFile CsvFile, Lines
        Result = M_Main.ImportRunHistory_Silent(CsvFile, True)
        RemoveFile CsvFile
        TEST_CaseRunner.ExpectTrue "import-without-results", Left$(Result, 14) = "RESULT=LOADED;" And _
            Len(EmptyDetail()) = 0, Result & "; " & EmptyDetail(), CLASS_TAG
        ClearHistory

End Sub


Private Sub CaseFailedRun()
'
'==============================================================================
'                                CaseFailedRun
'------------------------------------------------------------------------------
' PURPOSE
'   A run that fails after the view was withdrawn leaves it empty; the
'   silent entry point raises the failure to its caller. 2 checks.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim Result        As String    'Result line of a run
    Dim ErrorNumber   As Long      'Error the failed run raised

        TEST_CaseRunner.BeginCase "overview-failed-run", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        Result = M_Main.RunSACCR_Silent()
        M_Main.gTestFault = "operation"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        On Error GoTo 0
        M_Main.gTestFault = ""
        TEST_CaseRunner.ExpectTrue "failed", ErrorNumber = ERR_INJECTED_FAULT, _
            "expected the injected error, got " & ErrorNumber, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "empty", Len(EmptyDetail()) = 0, EmptyDetail(), CLASS_TAG

End Sub


Private Sub CaseStale()
'
'==============================================================================
'                                  CaseStale
'------------------------------------------------------------------------------
' PURPOSE
'   The status of the view: current after the run, which recalculates it
'   in manual calculation, and out of date once an input changes, as on
'   the Dashboard. 2 checks.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim Result      As String    'Result line of the run
    Dim StatusCell  As Range     'The status formula
    Dim MtmCell     As Range     'Market value of the first trade

        TEST_CaseRunner.BeginCase "overview-stale", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        Result = M_Main.RunSACCR_Silent()
        Set StatusCell = GetSheet(SH_REPORTS).Range(OV_STATUS_CELL)
        TEST_CaseRunner.ExpectTrue "status-after-run", Left$(SafeStr(StatusCell.Value), 16) = "Inputs unchanged", _
            SafeStr(StatusCell.Value), CLASS_TAG
        Set MtmCell = TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_MTM)
        MtmCell.Value = ToDbl(MtmCell.Value, 0#) + 1#
        StatusCell.Calculate
        TEST_CaseRunner.ExpectTrue "status", Left$(SafeStr(StatusCell.Value), 11) = "OUT OF DATE", _
            SafeStr(StatusCell.Value), CLASS_TAG

End Sub


Private Sub CaseEngine()
'
'==============================================================================
'                                  CaseEngine
'------------------------------------------------------------------------------
' PURPOSE
'   CORE_Engine.ReportOverview without a sheet: a previous total of zero
'   gives a change but no share; rows without a valid date are left out;
'   a history of two rows keeps the latest earlier period and the run; a
'   history of fewer than two rows is refused. 3 checks.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim History       As Variant    'Rows as RunHistory holds them
    Dim Overview      As Variant    'The result
    Dim Figures       As Variant    'Its figures
    Dim Points        As Variant    'Its history
    Dim RunDate       As Double     'Reference date of the run
    Dim ErrorNumber   As Long       'Error of a history too short

        TEST_CaseRunner.BeginCase "overview-engine", "CRR", VALUATION, "EUR"
        RunDate = CDbl(DateSerial(2026, 9, 30))
        ReDim History(1 To 4, 1 To RH_SHEET_COLS)
        SetHistoryRow History, 1, CDbl(DateSerial(2026, 3, 31)), RG_CRR, 0#, 0#, 50#, RH_RECORDED_SOURCE
        SetHistoryRow History, 2, CDbl(DateSerial(2026, 6, 30)), RG_CRR, 0#, 0#, 50#, RH_RECORDED_SOURCE
        SetHistoryRow History, 3, 0#, RG_CRR, 1#, 1#, 1#, RH_RECORDED_SOURCE
        History(3, RH_DATE) = "not a date"
        SetHistoryRow History, 4, 0#, RG_CRR, 2#, 2#, 2#, RH_RECORDED_SOURCE
        History(4, RH_DATE) = Empty
        Overview = CORE_Engine.ReportOverview(RG_CRR, RunDate, Array(10#, 20#, 30#), History, 4, 2)
        Figures = Overview(OV_FIGURES)
        Points = Overview(OV_POINTS)

        TEST_CaseRunner.ExpectTrue "zero-previous", Near(ToDbl(Figures(1, 3), -1#), 10#) And IsEmpty(Figures(1, 4)) And _
            Near(ToDbl(Figures(2, 3), -1#), 20#) And IsEmpty(Figures(2, 4)) And _
            Near(ToDbl(Figures(3, 3), 0#), -20#) And Near(ToDbl(Figures(3, 4), 0#), -0.4) And _
            Overview(OV_EARLIER) = 2, _
            "changes " & SafeStr(Figures(1, 3)) & ", " & SafeStr(Figures(2, 3)) & ", " & SafeStr(Figures(3, 3)) & _
            "; PFE share " & SafeStr(Figures(3, 4)) & "; earlier periods " & SafeStr(Overview(OV_EARLIER)), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "two-points", Overview(OV_POINT_COUNT) = 2 And _
            Points(1, 1) = CDbl(DateSerial(2026, 6, 30)) And Points(2, 1) = RunDate And _
            Points(2, 5) = OV_THIS_RUN And Overview(OV_PREVIOUS_DATE) = CDbl(DateSerial(2026, 6, 30)), _
            "points " & SafeStr(Overview(OV_POINT_COUNT)) & ", first " & SafeStr(Points(1, 1)), CLASS_TAG

        On Error Resume Next
        Overview = CORE_Engine.ReportOverview(RG_CRR, RunDate, Array(10#, 20#, 30#), History, 4, 1)
        ErrorNumber = Err.Number
        On Error GoTo 0
        TEST_CaseRunner.ExpectTrue "one-point-refused", ErrorNumber <> 0, _
            "a history of one row was accepted", CLASS_TAG

End Sub


'
'------------------------------------------------------------------------------
'
'                                   CHECKS
'
'------------------------------------------------------------------------------
'

Private Sub CheckTotals( _
    ByVal Regime As String, _
    ByVal DashboardColumn As Long)
'
'==============================================================================
'                                 CheckTotals
'------------------------------------------------------------------------------
' PURPOSE
'   The view's EAD, RC and PFE against the regime's TOTAL row on Results
'   and against the regime's column of the Dashboard's key figures, in
'   units of the reporting currency. 2 checks.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim KeyFigures   As Range      'Dashboard_KeyFigures
    Dim Divisor      As Double     'Its divisor
    Dim Shown(0 To 2) As Variant   'EAD, RC and PFE on the Dashboard
    Dim Measure      As Long       'EAD, RC or PFE

        TEST_CaseRunner.ExpectTrue "totals-results", Len(FiguresDetail(TotalFigures(Regime), 1)) = 0, _
            FiguresDetail(TotalFigures(Regime), 1), CLASS_TAG
        Set KeyFigures = ThisWorkbook.Names("Dashboard_KeyFigures").RefersToRange
        Divisor = ToDbl(ThisWorkbook.Names("Dashboard_Scale").RefersToRange.Cells(1, 1).Value2, 1#)
        If Divisor = 0# Then Divisor = 1#
        For Measure = 0 To 2
            Shown(Measure) = ToDbl(KeyFigures.Cells(Measure + 1, DashboardColumn).Value2, -1E+300) * Divisor
        Next Measure
        TEST_CaseRunner.ExpectTrue "totals-dashboard", Len(FiguresDetail(Shown, 1)) = 0, _
            FiguresDetail(Shown, 1), CLASS_TAG

End Sub


Private Function FiguresDetail( _
    ByVal Expected As Variant, _
    ByVal Column As Long) _
    As String
'
'==============================================================================
' PURPOSE
'   "" when a column of the view's figures holds the expected EAD, RC and
'   PFE (Expected, 0-based); else the first difference.
'==============================================================================
'
    Dim Figures   As Range    'Reports_OverviewFigures
    Dim Measure   As Long     'EAD, RC or PFE
        Set Figures = GetSheet(SH_REPORTS).Range(NM_OV_FIGURES)
        For Measure = 0 To 2
            If Not Near(ToDbl(Figures.Cells(Measure + 1, Column).Value2, -1E+300), ToDbl(Expected(Measure), 1E+300)) Then
                FiguresDetail = Choose(Measure + 1, "EAD", "RC", "PFE") & " " & _
                                SafeStr(Figures.Cells(Measure + 1, Column).Value2) & ", expected " & SafeStr(Expected(Measure))
                Exit Function
            End If
        Next Measure

End Function


Private Function PointIs( _
    ByVal RowIndex As Long, _
    ByVal PointDate As Double, _
    ByVal Ead As Double, _
    ByVal Rc As Double, _
    ByVal Pfe As Double, _
    ByVal Source As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when a row of the view's history holds the date, the three totals
'   and the source given.
'==============================================================================
'
    Dim Point   As Range    'The row
        Set Point = GetSheet(SH_REPORTS).Range(NM_OV_HISTORY).Rows(RowIndex)
        PointIs = ToDbl(Point.Cells(1, 1).Value2, -1#) = PointDate And _
                  Near(ToDbl(Point.Cells(1, 2).Value2, -1E+300), Ead) And _
                  Near(ToDbl(Point.Cells(1, 3).Value2, -1E+300), Rc) And _
                  Near(ToDbl(Point.Cells(1, 4).Value2, -1E+300), Pfe) And _
                  SafeStr(Point.Cells(1, 5).Value2) = Source

End Function


Private Function PointText( _
    ByVal RowIndex As Long) _
    As String
'
'==============================================================================
' PURPOSE
'   A row of the view's history as text, for the detail of a check.
'==============================================================================
'
    Dim Point    As Range     'The row
    Dim Column   As Long      'Its column
        Set Point = GetSheet(SH_REPORTS).Range(NM_OV_HISTORY).Rows(RowIndex)
        For Column = 1 To 5
            PointText = PointText & IIf(Column > 1, "|", vbNullString) & SafeStr(Point.Cells(1, Column).Value2)
        Next Column

End Function


Private Function RowsEmpty( _
    ByVal FirstRow As Long) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when the view's history holds nothing from a row to its end.
'==============================================================================
'
    Dim History   As Range    'Reports_OverviewHistory
        Set History = GetSheet(SH_REPORTS).Range(NM_OV_HISTORY)
        RowsEmpty = Application.WorksheetFunction.CountA( _
                        History.Rows(FirstRow).Resize(History.Rows.Count - FirstRow + 1)) = 0

End Function


Private Function TrendDetail( _
    ByVal RowCount As Long) _
    As String
'
'==============================================================================
' PURPOSE
'   "" when each of the three series of the trend reads the first RowCount
'   rows of the history: the dates, then its measure's column, and the
'   value axis shows its labels only when RowCount is above 1 (an empty
'   history); else the first difference.
'==============================================================================
'
    Dim Sheet       As Worksheet    'Reports
    Dim First       As Range        'First cell of the history
    Dim Formula     As String       'SERIES formula of a series
    Dim Index       As Long         'Series: 1 EAD, 2 RC, 3 PFE
    Dim LabelPlace  As Long         'Where the value axis shows its labels
        Set Sheet = GetSheet(SH_REPORTS)
        Set First = Sheet.Range(NM_OV_HISTORY).Cells(1, 1)
        For Index = 1 To 3
            Formula = Sheet.ChartObjects(OV_CHART).Chart.SeriesCollection(Index).Formula
            If InStr(1, Formula, "!" & First.Resize(RowCount, 1).Address & ",", vbBinaryCompare) = 0 Or _
               InStr(1, Formula, "!" & First.Offset(0, Index).Resize(RowCount, 1).Address & ",", vbBinaryCompare) = 0 Then
                TrendDetail = "series " & Index & ": " & Formula
                Exit Function
            End If
        Next Index
        LabelPlace = Sheet.ChartObjects(OV_CHART).Chart.Axes(xlValue).TickLabelPosition
        If (RowCount = 1) <> (LabelPlace = xlTickLabelPositionNone) Then
            TrendDetail = "axis labels " & LabelPlace & " for " & RowCount & " rows"
        End If

End Function


Private Function EmptyDetail() As String
'
'==============================================================================
' PURPOSE
'   "" when the view holds no figure: the line under the title says there
'   are no results, the headers are Current and Previous, the figures, the
'   note and the history are empty and the trend reads one empty row;
'   else what is still there.
'==============================================================================
'
    Dim Sheet   As Worksheet    'Reports
        Set Sheet = GetSheet(SH_REPORTS)
        Select Case True
            Case SafeStr(Sheet.Range(NM_OV_INFO).Value2) <> OV_NO_RESULTS
                EmptyDetail = "info: " & SafeStr(Sheet.Range(NM_OV_INFO).Value2)
            Case SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 1).Value2) <> "Current" Or _
                 SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2) <> "Previous"
                EmptyDetail = "headers: " & SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 1).Value2) & ", " & _
                              SafeStr(Sheet.Range(NM_OV_DATES).Cells(1, 2).Value2)
            Case Application.WorksheetFunction.CountA(Sheet.Range(NM_OV_FIGURES)) > 0
                EmptyDetail = "figures: " & Application.WorksheetFunction.CountA(Sheet.Range(NM_OV_FIGURES)) & " cells"
            Case Len(SafeStr(Sheet.Range(NM_OV_NOTE).Value2)) > 0
                EmptyDetail = "note: " & SafeStr(Sheet.Range(NM_OV_NOTE).Value2)
            Case Not RowsEmpty(1)
                EmptyDetail = "history: " & PointText(1)
            Case Else
                EmptyDetail = TrendDetail(1)
        End Select

End Function


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub BuildSwapSet()
'
'==============================================================================
' PURPOSE
'   One netting set NS1, unmargined, with a five-year EUR swap of notional
'   10,000 and market value 100.
'==============================================================================
'
        TEST_CaseRunner.AddNettingSet "NS1", "N", "N", "", "N", "N", "", "0", "0", "0", "0", ""
        TEST_CaseRunner.AddTrade "NS1-1", "IR", "", "EUR", "Linear", "Long", "", "Standard", "", _
                                 "10000", "100", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""

End Sub


Private Function TotalRowOf( _
    ByVal Regime As String) _
    As Variant
'
'==============================================================================
' PURPOSE
'   The regime's TOTAL row of Results, 1 x RS_NCOLS; Empty when it has
'   none.
'==============================================================================
'
    Dim Sheet      As Worksheet    'Results
    Dim FirstRow   As Long         'Its first data row
    Dim RowIndex   As Long         'Row of Results
        Set Sheet = GetSheet(SH_RESULTS)
        FirstRow = OutputFirstRow(SH_RESULTS)
        For RowIndex = FirstRow To LastDataRow(Sheet, FirstRow, RS_ID)
            If UTxt(TableCell(Sheet, RowIndex, RS_ID).Value2) = "TOTAL " & Regime Then
                TotalRowOf = TableRange(Sheet, RowIndex, 1, RowIndex, RS_NCOLS).Value2
                Exit Function
            End If
        Next RowIndex

End Function


Private Function TotalFigures( _
    ByVal Regime As String) _
    As Variant
'
'==============================================================================
' PURPOSE
'   The EAD, RC and PFE of the regime's TOTAL row of Results, 0-based;
'   three Empty values when it has none.
'==============================================================================
'
    Dim TotalRow   As Variant    'The row
        TotalRow = TotalRowOf(Regime)
        If IsEmpty(TotalRow) Then
            TotalFigures = Array(Empty, Empty, Empty)
        Else
            TotalFigures = Array(ToDbl(TotalRow(1, RS_EAD)), ToDbl(TotalRow(1, RS_RC)), ToDbl(TotalRow(1, RS_PFE)))
        End If

End Function


Private Sub AddHistoryRow( _
    ByVal Position As Long, _
    ByVal RowDate As Double, _
    ByVal Regime As String, _
    ByVal Ead As Double, _
    ByVal Rc As Double, _
    ByVal Pfe As Double, _
    ByVal Source As String)
'
'==============================================================================
' PURPOSE
'   Write a row of RunHistory directly, at a position from its first data
'   row, as Record run or an import would leave it.
'==============================================================================
'
    Dim Block   As Variant    'The row
        ReDim Block(1 To 1, 1 To RH_SHEET_COLS)
        SetHistoryRow Block, 1, RowDate, Regime, Ead, Rc, Pfe, Source
        TableRange(GetSheet(SH_RUN_HISTORY), OutputFirstRow(SH_RUN_HISTORY) + Position - 1, 1, _
                   OutputFirstRow(SH_RUN_HISTORY) + Position - 1, RH_SHEET_COLS).Value2 = Block

End Sub


Private Sub SetHistoryRow( _
    ByRef Block As Variant, _
    ByVal RowIndex As Long, _
    ByVal RowDate As Double, _
    ByVal Regime As String, _
    ByVal Ead As Double, _
    ByVal Rc As Double, _
    ByVal Pfe As Double, _
    ByVal Source As String)
'
'==============================================================================
' PURPOSE
'   Fill a row of a RunHistory block: one netting set, one leg, a fixed
'   fingerprint, recorded the day after its reference date.
'==============================================================================
'
        Block(RowIndex, RH_DATE) = RowDate
        Block(RowIndex, RH_REGIME) = Regime
        Block(RowIndex, RH_EAD) = Ead
        Block(RowIndex, RH_RC) = Rc
        Block(RowIndex, RH_PFE) = Pfe
        Block(RowIndex, RH_SETS) = 1
        Block(RowIndex, RH_LEGS) = 1
        Block(RowIndex, RH_FINGERPRINT) = FINGERPRINT
        Block(RowIndex, RH_RECORDED) = RowDate + 1#
        Block(RowIndex, RH_SOURCE) = Source
        If Source = RH_IMPORTED_SOURCE Then Block(RowIndex, RH_SOURCE_FILE) = "overview-test.csv"

End Sub


Private Sub ClearHistory()
'
'==============================================================================
' PURPOSE
'   Empty RunHistory and ResultsHistory, which the macros protect for the
'   user interface only (#832, #1011) and Record run writes together, so
'   that a case starts from no row and leaves none (#1017).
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


Private Function HistoryCells( _
    ByVal SheetName As String, _
    ByVal ColumnCount As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   Count the filled cells of a history sheet's data rows: zero when the
'   sheet holds no row. The used range, which formats keep, is only the
'   bound of the count.
'==============================================================================
'
    Dim HistorySheet   As Worksheet    'The history sheet
    Dim FirstRow       As Long         'Its first data row
    Dim LastRow        As Long         'Its last used row

        Set HistorySheet = GetSheet(SheetName)
        FirstRow = OutputFirstRow(SheetName)
        LastRow = UsedLastRow(HistorySheet)
        If LastRow >= FirstRow Then
            HistoryCells = Application.WorksheetFunction.CountA( _
                TableRange(HistorySheet, FirstRow, 1, LastRow, ColumnCount))
        End If

End Function


Private Function MonthEnd( _
    ByVal Period As Long) _
    As Double
'
'==============================================================================
' PURPOSE
'   The last day of the month of a period: 1 is 2025-09-30, 12 is
'   2026-08-31.
'==============================================================================
'
        MonthEnd = CDbl(DateSerial(2025, 9 + Period, 0))

End Function


Private Function IsoText( _
    ByVal Serial As Double) _
    As String
'
'==============================================================================
' PURPOSE
'   A date serial as yyyy-mm-dd.
'==============================================================================
'
        IsoText = Format$(Year(Serial), "0000") & "-" & Format$(Month(Serial), "00") & "-" & _
                  Format$(Day(Serial), "00")

End Function


Private Function Near( _
    ByVal Actual As Double, _
    ByVal Expected As Double) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when two figures agree within the relative tolerance.
'==============================================================================
'
        Near = Abs(Actual - Expected) <= REL_TOL * IIf(Abs(Expected) > 1#, Abs(Expected), 1#)

End Function


Private Function TestFile() As String
'
'==============================================================================
' PURPOSE
'   The path of the RunHistory file the suite writes, in the temporary
'   folder, else beside the workbook.
'==============================================================================
'
    Dim Folder   As String    'Folder of the file
        Folder = Environ$("TEMP")
        If Len(Folder) = 0 Then Folder = ThisWorkbook.Path
        TestFile = Folder & Application.PathSeparator & "K-SACCR_overview_test_RunHistory.csv"

End Function


Private Sub WriteTestFile( _
    ByVal FilePath As String, _
    ByRef Lines() As String)
'
'==============================================================================
' PURPOSE
'   Write the lines of a test file, each ended by the line break of Print.
'==============================================================================
'
    Dim FileNumber   As Integer    'File number
    Dim LineIndex    As Long       'Line
        RemoveFile FilePath
        FileNumber = FreeFile
        Open FilePath For Output As #FileNumber
        For LineIndex = LBound(Lines) To UBound(Lines)
            Print #FileNumber, Lines(LineIndex)
        Next LineIndex
        Close #FileNumber

End Sub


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
