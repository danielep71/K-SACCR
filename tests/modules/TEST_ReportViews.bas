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
'   none, and an edited input shows the view out of date. The Counterparty
'   type view (#835): the RC, PFE, EAD and share of each counterparty type
'   against the netting sets of Results and the Overview, the netting sets
'   not classified (no counterparty ID, an unknown ID, no category), a bank
'   without the intragroup flag, an empty category, a second regime, both
'   charts, and the change against ResultsHistory with and without the
'   netting sets of the previous period. The Top 10 view (#836): the
'   ranking of the counterparties against the netting sets of Results,
'   a counterparty with two netting sets, a tie ordered by identifier,
'   netting sets without an ID and with an unknown ID, a second regime,
'   fewer than ten counterparties, the summary against the Overview, the
'   Overview's table Exposure concentration, the chart, and the previous
'   EAD and rank with and without the netting sets of the previous period
'   on ResultsHistory. The Limits sheet and view (#837): the status at,
'   just above and just below each level, a limit of zero, no limit, a
'   limit that is not usable, netting sets that are not VALID, the order
'   of the rows, the summary, netting sets with no ID or an unknown one,
'   levels that are not valid, the lines on Checks, the table and cards of
'   the Reports view, and both emptied by Clear outputs. The Netting set
'   view (#838): the figures of an unmargined set and of a margined set
'   with and without the cap against Results, the counterparty filter and
'   the drop-down lists, an unknown selection, the previous periods of a
'   set with and without rows on ResultsHistory, a selection written on
'   the protected sheet that leaves the results current, and the view
'   emptied by Clear outputs with the selection kept. The views as one
'   piece (#839): a sequence of clicks and repeated clicks with figures in
'   every view, after each the layout, the charts, the navigation bar and
'   the figures unchanged; the reconciliations of the views with one
'   another, Results and the Limits sheet; the Netting set view of every
'   VALID netting set of the demonstration portfolio against its Results
'   row, in both regimes; and each view with its sources
'   empty. RunAtScale runs the reconciliations and times the clicks on the
'   pseudo-real portfolio, for the quick check.
'
' PUBLIC SURFACE
'   RunReportViewTests is the entry point; RunAtScale is called by
'   TEST_Suite.ReportsAtScale (#839). Option Private Module keeps them out
'   of the external workbook automation API.
'
' DEPENDENCIES
'   TEST_CaseRunner, which writes the inputs, records the checks and
'   restores the workbook; M_Main for the run, Record run, the import,
'   Clear outputs and the test fault; CORE_Engine.ReportOverview,
'   ReportCounterpartyType, ReportCounterpartyTypeChange, ReportTop10 and
'   ReportTop10Change, and CORE_Reports.LimitsFigures, for the cases without a sheet; CORE_Util and CORE_Config for the sheets,
'   columns and names. The expected figures are read from Results, the
'   Dashboard and the rows the suite writes on RunHistory. RunAtScale also
'   uses the silent imports, ValidateStaging_Silent, CommitStaging_Silent
'   and TEST_Suite.Say.
'
' WORKSHEET SAFETY
'   As TEST_CaseRunner: inputs and outputs are rewritten during the run and
'   restored at the end. RunHistory and ResultsHistory, which Record run
'   writes together (#1011), are emptied before the first case and after
'   the last (#1017). The Counterparty type and Top 10 cases keep the
'   first rows of Counterparties and put them back (#835, #836). Use a development workbook.
'   RunAtScale replaces the inputs, the bank figures and the histories: it
'   is meant for the workbook of a quick check, closed without saving.
'
' USAGE
'   Run TEST_ReportViews.RunReportViewTests from the Immediate window.
'
' UPDATED
'   2026-12-28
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
        Private Const CASES       As Long = 25                'Cases in a complete run
        Private Const CHECKS      As Long = 154               'Checks in a complete run
        Private Const REL_TOL     As Double = 0.000000001     'Relative tolerance of a figure
        Private Const CLASS_TAG   As String = "illustrative"  'Reference class of every check
        Private Const FINGERPRINT As String = "0A1B2C3D"      'Input fingerprint of a written row
        Private Const CPTY_ROWS   As Long = 200               'Counterparties rows saved and restored (#835)
        Private Const NV_RS_MPOR          As Long = 6         'Results: MPOR of the netting set, business days (#838)
        Private Const NV_RS_COLLATERAL    As Long = 8         'Results: collateral C (#838)
        Private Const NV_RS_ALPHA         As Long = 19        'Results: alpha (#838)
        Private Const NV_RS_EAD_MARGINED  As Long = 20        'Results: EAD on the margined basis (#838)
        Private Const NV_RS_CAP_AMOUNT    As Long = 21        'Results: EAD on the unmargined basis, the cap (#838)
        Private Const RECONCILIATIONS As String = "overview|type|top10|limits-summary|limits-ranking|limits-total|netting-set"    'Of the views (#839)
        Private Const SHAPE_LINK      As Long = 1             'Hyperlink.Type of a shape's link, msoHyperlinkShape (#839)
        Private Const SCALE_FILES     As String = "Counterparties|NettingSets|Trades|BankNettingSets|BankTrades|RunHistory|ResultsHistory"    'Pseudo-real files (#839)
        Private Const REFERENCE_CODES As String = "REF-SUMMARY|TR-NETTING-SET|NS-COUNTERPARTY-UNKNOWN|NS-NO-TRADES|CP-NO-NETTING-SET"    'Checks codes of the references between the input sheets (#864)

'------------------------------------------------------------------------------
' MODULE STATE
'------------------------------------------------------------------------------
        Private mSavedCpty        As Variant                  'Counterparties rows kept by SaveCounterparties
        Private mCptySaved        As Boolean                  'They are kept and not yet restored
        Private mCptyEvents       As Boolean                  'EnableEvents before SaveCounterparties


Public Sub RunReportViewTests()
'
'==============================================================================
'                               RunReportViewTests
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case and report through TEST_CaseRunner.
'
' UPDATED
'   2026-12-20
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
        CaseCounterpartyType
        CasePreviousTypes
        CaseTypeEngine
        CaseTop10
        CaseTop10Few
        CaseTop10Previous
        CaseTop10Engine
        CaseLimitsFigures
        CaseLimitsRun
        CaseNettingSetView
        CaseViewSequence
        CaseViewReconcile
        CaseViewEverySet RG_CRR
        CaseViewEverySet RG_BCBS
        CaseViewEmpty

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
        RestoreCounterparties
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
'   the Dashboard; so are the status of the Counterparty type view (#835)
'   and of the Top 10 view (#836). 4 checks.
'
' UPDATED
'   2026-12-16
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
        Set StatusCell = GetSheet(SH_REPORTS).Range(CT_STATUS_CELL)
        StatusCell.Calculate
        TEST_CaseRunner.ExpectTrue "status-counterparty-type", Left$(SafeStr(StatusCell.Value), 11) = "OUT OF DATE", _
            SafeStr(StatusCell.Value), CLASS_TAG
        Set StatusCell = GetSheet(SH_REPORTS).Range(T10_STATUS_CELL)
        StatusCell.Calculate
        TEST_CaseRunner.ExpectTrue "status-top10", Left$(SafeStr(StatusCell.Value), 11) = "OUT OF DATE", _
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


Private Sub CaseCounterpartyType()
'
'==============================================================================
'                             CaseCounterpartyType
'------------------------------------------------------------------------------
' PURPOSE
'   The Counterparty type view (#835) of eight CRR netting sets and one
'   BCBS: three banks, one intragroup and one without the intragroup
'   flag, an NBFI and a corporate; a netting set without a counterparty
'   ID, one naming an ID that is not on Counterparties and one whose
'   counterparty has no category, which are not classified; no CCP and no
'   clearing broker. Each row against the netting sets of Results, the
'   total against the Overview, the shares, the closing line, no change
'   without an earlier period, the line under the title and the series of
'   both charts. 8 checks.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Reports
    Dim Expected   As Variant    'CT_ROWS x RC, PFE, EAD
    Dim Figures    As Range      'Reports_CounterpartyTypeFigures
    Dim Detail     As String     'The first difference
    Dim Place      As Long       'Row of the table
    Dim Measure    As Long       'RC, PFE or EAD

        TEST_CaseRunner.BeginCase "counterparty-type", "CRR", VALUATION, "EUR"
        SaveCounterparties
        BuildTypedSets
        ClearHistory
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK" And Not IsEmpty(TotalRowOf(RG_BCBS)), _
            Result & " (expected TOTAL CRR and TOTAL BCBS)", CLASS_TAG
        Set Sheet = GetSheet(SH_REPORTS)
        Set Figures = Sheet.Range(NM_CT_FIGURES)

    'Each row: banks NS1 to NS3, of which intragroup NS1, NBFI NS4, corporate NS5, none
    'for CCPs and clearing brokers, not classified NS6 to NS8; NS9 is BCBS and left out
        Expected = TypedExpected(Array("NS1|NS2|NS3", "NS1", "NS4", "NS5", "", "", "NS6|NS7|NS8", _
                                       "NS1|NS2|NS3|NS4|NS5|NS6|NS7|NS8"))
        For Place = 1 To CT_ROWS
            For Measure = 1 To 3
                If Not Near(ToDbl(Figures.Cells(Place, Measure).Value2, -1E+300), CDbl(Expected(Place, Measure))) And _
                   Len(Detail) = 0 Then
                    Detail = "row " & Place & ", column " & Measure & ": " & SafeStr(Figures.Cells(Place, Measure).Value2) & _
                             ", expected " & Expected(Place, Measure)
                End If
            Next Measure
        Next Place
        TEST_CaseRunner.ExpectTrue "rows", Len(Detail) = 0, Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "total-overview", _
            Near(ToDbl(Figures.Cells(CT_ROW_TOTAL, 3).Value2, -1#), ToDbl(Sheet.Range(NM_OV_FIGURES).Cells(1, 1).Value2, 1#)) And _
            Near(ToDbl(Figures.Cells(CT_ROW_TOTAL, 1).Value2, -1#), ToDbl(Sheet.Range(NM_OV_FIGURES).Cells(2, 1).Value2, 1#)) And _
            Near(ToDbl(Figures.Cells(CT_ROW_TOTAL, 2).Value2, -1#), ToDbl(Sheet.Range(NM_OV_FIGURES).Cells(3, 1).Value2, 1#)), _
            "total EAD " & SafeStr(Figures.Cells(CT_ROW_TOTAL, 3).Value2) & ", Overview " & _
            SafeStr(Sheet.Range(NM_OV_FIGURES).Cells(1, 1).Value2), CLASS_TAG
        Detail = vbNullString
        For Place = 1 To CT_ROWS
            If Not Near(ToDbl(Figures.Cells(Place, 4).Value2, -1#), CDbl(Expected(Place, 3)) / CDbl(Expected(CT_ROW_TOTAL, 3))) And _
               Len(Detail) = 0 Then
                Detail = "share of row " & Place & ": " & SafeStr(Figures.Cells(Place, 4).Value2)
            End If
        Next Place
        TEST_CaseRunner.ExpectTrue "shares", Len(Detail) = 0, Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "coverage", SafeStr(Sheet.Range(NM_CT_COVERAGE).Value2) = _
            "3 netting sets are not classified: no counterparty ID, an ID that is not on Counterparties, " & _
            "or a counterparty without a category. The intragroup flag is missing for 1 netting set of banks.", _
            SafeStr(Sheet.Range(NM_CT_COVERAGE).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "no-previous", _
            SafeStr(Sheet.Range(NM_CT_PREVIOUS).Value2) = CT_PREVIOUS_LABEL And _
            Application.WorksheetFunction.CountA(Figures.Offset(0, 4).Resize(CT_ROWS, 3)) = 0 And _
            SafeStr(Sheet.Range(NM_CT_NOTE).Value2) = _
            "No earlier CRR run is recorded on RunHistory: no change is shown.", _
            SafeStr(Sheet.Range(NM_CT_PREVIOUS).Value2) & "; " & _
            Application.WorksheetFunction.CountA(Figures.Offset(0, 4).Resize(CT_ROWS, 3)) & " cells of the change; " & _
            SafeStr(Sheet.Range(NM_CT_NOTE).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "info", SafeStr(Sheet.Range(NM_CT_INFO).Value2) = SafeStr(Sheet.Range(NM_OV_INFO).Value2) And _
            InStr(1, SafeStr(Sheet.Range(NM_CT_INFO).Value2), "|   CRR netting sets   |", vbBinaryCompare) > 0, _
            SafeStr(Sheet.Range(NM_CT_INFO).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "charts", Len(ChartDetail()) = 0, ChartDetail(), CLASS_TAG
        RestoreCounterparties

End Sub


Private Sub CasePreviousTypes()
'
'==============================================================================
'                              CasePreviousTypes
'------------------------------------------------------------------------------
' PURPOSE
'   The change of the Counterparty type view (#835): an earlier CRR period
'   on RunHistory without its netting sets on ResultsHistory gives no
'   change and says why; once they are there, Record run refreshes the
'   view, which compares each row with the EAD of that period, each
'   netting set in the category recorded then: NS4, an NBFI today, was
'   recorded as a corporate. 6 checks.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Result     As String     'Result line of an operation
    Dim Sheet      As Worksheet  'Reports
    Dim Figures    As Range      'Reports_CounterpartyTypeFigures
    Dim Earlier    As Double     'Date of the recorded period
    Dim Previous   As Variant    'Its EAD by row of the table
    Dim Detail     As String     'The first difference
    Dim Place      As Long       'Row of the table
    Dim Change     As Double     'Expected change of a row

        TEST_CaseRunner.BeginCase "counterparty-type-previous", "CRR", VALUATION, "EUR"
        SaveCounterparties
        BuildTypedSets
        ClearHistory
        Earlier = CDbl(DateSerial(2026, 6, 30))
    'The period of 2026-06-30: an intragroup bank 100, a corporate 50, one not classified 25
        AddHistoryRow 1, Earlier, RG_CRR, 175#, 70#, 105#, RH_RECORDED_SOURCE
        TableCell(GetSheet(SH_RUN_HISTORY), OutputFirstRow(SH_RUN_HISTORY), RH_SETS).Value2 = 3
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG
        Set Sheet = GetSheet(SH_REPORTS)
        Set Figures = Sheet.Range(NM_CT_FIGURES)
        TEST_CaseRunner.ExpectTrue "no-detail", _
            SafeStr(Sheet.Range(NM_CT_PREVIOUS).Value2) = CT_PREVIOUS_LABEL And _
            Application.WorksheetFunction.CountA(Figures.Offset(0, 4).Resize(CT_ROWS, 3)) = 0 And _
            SafeStr(Sheet.Range(NM_CT_NOTE).Value2) = _
            "The CRR run of 2026-06-30 on RunHistory has no netting sets on ResultsHistory: no change is shown.", _
            SafeStr(Sheet.Range(NM_CT_PREVIOUS).Value2) & "; " & SafeStr(Sheet.Range(NM_CT_NOTE).Value2), CLASS_TAG

    'Its netting sets on ResultsHistory, then Record run, which refreshes the view
        AddDetailRow 1, Earlier, RG_CRR, "NS1", CP_CATEGORY_BANK, "Y", 40#, 60#, 100#
        AddDetailRow 2, Earlier, RG_CRR, "NS4", "CORPORATE", "", 20#, 30#, 50#
        AddDetailRow 3, Earlier, RG_CRR, "NS6", "", "", 10#, 15#, 25#
        Result = M_Main.RecordRun_Silent()
        TEST_CaseRunner.ExpectTrue "record", Left$(Result, 16) = "RESULT=RECORDED;", Result, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "previous-date", ToDbl(Sheet.Range(NM_CT_PREVIOUS).Value2, -1#) = Earlier, _
            SafeStr(Sheet.Range(NM_CT_PREVIOUS).Value2), CLASS_TAG
    'Banks 100, of which intragroup 100, corporates 50, not classified 25, total 175
        Previous = Array(100#, 100#, 0#, 50#, 0#, 0#, 25#, 175#)
        For Place = 1 To CT_ROWS
            Change = ToDbl(Figures.Cells(Place, 3).Value2, 0#) - Previous(Place - 1)
            If Not Near(ToDbl(Figures.Cells(Place, 5).Value2, -1E+300), CDbl(Previous(Place - 1))) Or _
               Not Near(ToDbl(Figures.Cells(Place, 6).Value2, -1E+300), Change) Then
                If Len(Detail) = 0 Then
                    Detail = "row " & Place & ": previous " & SafeStr(Figures.Cells(Place, 5).Value2) & _
                             ", change " & SafeStr(Figures.Cells(Place, 6).Value2)
                End If
            ElseIf Previous(Place - 1) = 0# Then
                If Not IsEmpty(Figures.Cells(Place, 7).Value2) And Len(Detail) = 0 Then
                    Detail = "row " & Place & ": change % " & SafeStr(Figures.Cells(Place, 7).Value2) & " over 0"
                End If
            ElseIf Not Near(ToDbl(Figures.Cells(Place, 7).Value2, -1E+300), Change / Previous(Place - 1)) Then
                If Len(Detail) = 0 Then Detail = "row " & Place & ": change % " & SafeStr(Figures.Cells(Place, 7).Value2)
            End If
        Next Place
        TEST_CaseRunner.ExpectTrue "change", Len(Detail) = 0, Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "note", SafeStr(Sheet.Range(NM_CT_NOTE).Value2) = _
            "Change against the CRR run of 2026-06-30 on ResultsHistory, each netting set in the category recorded then.", _
            SafeStr(Sheet.Range(NM_CT_NOTE).Value2), CLASS_TAG
        ClearHistory
        RestoreCounterparties

End Sub


Private Sub CaseTypeEngine()
'
'==============================================================================
'                                CaseTypeEngine
'------------------------------------------------------------------------------
' PURPOSE
'   CORE_Engine.ReportCounterpartyType without a sheet: rows of another
'   date or regime are left out, a category the contract does not allow
'   is not classified, a bank without the flag is counted, and a total
'   EAD of zero gives no share; ReportCounterpartyTypeChange gives no
'   change without an earlier period, nor when the netting sets of the
'   earlier period on ResultsHistory differ from its RunHistory row in
'   number or in EAD (#1035). 3 checks.
'
' UPDATED
'   2026-12-18
'==============================================================================
'
    Dim Detail     As Variant    'Rows as ResultsHistory holds them
    Dim Typed      As Variant    'The result
    Dim Figures    As Variant    'Its figures
    Dim Change     As Variant    'The change without a history
    Dim RunDate    As Double     'Reference date of the run
    Dim Totals     As Variant    'A RunHistory row of the earlier period
    Dim Earlier    As Variant    'Its netting sets on ResultsHistory
    Dim Outcome    As String     'What each comparison gave

        TEST_CaseRunner.BeginCase "counterparty-type-engine", "CRR", VALUATION, "EUR"
        RunDate = CDbl(DateSerial(2026, 9, 30))
        ReDim Detail(1 To 4, 1 To HD_SHEET_COLS)
        SetDetailRow Detail, 1, RunDate, RG_CRR, "A", CP_CATEGORY_BANK, "", 1#, 2#, 0#
        SetDetailRow Detail, 2, RunDate, RG_CRR, "B", "OTHER", "", 3#, 4#, 0#
        SetDetailRow Detail, 3, RunDate, RG_BCBS, "C", "NBFI", "", 5#, 5#, 5#
        SetDetailRow Detail, 4, RunDate - 1#, RG_CRR, "D", "NBFI", "", 6#, 6#, 6#
        Typed = CORE_Engine.ReportCounterpartyType(RG_CRR, RunDate, Detail, 4)
        Figures = Typed(CT_FIGURES)
        TEST_CaseRunner.ExpectTrue "filters", Typed(CT_SETS) = 2 And _
            Near(ToDbl(Figures(CT_ROW_BANK, 1), -1#), 1#) And Near(ToDbl(Figures(CT_ROW_UNCLASSIFIED, 2), -1#), 4#) And _
            Near(ToDbl(Figures(CT_ROW_NBFI, 1), -1#), 0#) And Near(ToDbl(Figures(CT_ROW_TOTAL, 2), -1#), 6#) And _
            IsEmpty(Figures(CT_ROW_TOTAL, 4)) And IsEmpty(Figures(CT_ROW_BANK, 4)) And _
            Typed(CT_COVERAGE) = "1 netting set is not classified: no counterparty ID, an ID that is not on " & _
            "Counterparties, or a counterparty without a category. The intragroup flag is missing for 1 netting " & _
            "set of banks.", _
            "sets " & SafeStr(Typed(CT_SETS)) & "; bank RC " & SafeStr(Figures(CT_ROW_BANK, 1)) & "; total share " & _
            SafeStr(Figures(CT_ROW_TOTAL, 4)) & "; " & SafeStr(Typed(CT_COVERAGE)), CLASS_TAG
        Change = CORE_Engine.ReportCounterpartyTypeChange(RG_CRR, RunDate, Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#), _
                                                          Empty, 0, Detail, 4)
        TEST_CaseRunner.ExpectTrue "no-earlier", IsEmpty(Change(CT_PREVIOUS_DATE)) And IsEmpty(Change(CT_CHANGES)) And _
            Change(CT_NOTE) = "No earlier CRR run is recorded on RunHistory: no change is shown.", _
            SafeStr(Change(CT_NOTE)), CLASS_TAG
    'An earlier period of one netting set and EAD 10: other detail gives no change, the same detail does
        ReDim Totals(1 To 1, 1 To RH_SHEET_COLS)
        SetHistoryRow Totals, 1, RunDate - 92#, RG_CRR, 10#, 4#, 6#, RH_IMPORTED_SOURCE
        ReDim Earlier(1 To 2, 1 To HD_SHEET_COLS)
        SetDetailRow Earlier, 1, RunDate - 92#, RG_CRR, "A", "NBFI", "", 3#, 4#, 7#
        SetDetailRow Earlier, 2, RunDate - 92#, RG_CRR, "B", "NBFI", "", 1#, 2#, 3#
        Outcome = TypeChangeNote(RunDate, Totals, Earlier, 1) & " | " & TypeChangeNote(RunDate, Totals, Earlier, 2)
        Earlier(1, HD_EAD) = 10#
        Change = CORE_Engine.ReportCounterpartyTypeChange(RG_CRR, RunDate, Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#), _
                                                          Totals, 1, Earlier, 1)
        TEST_CaseRunner.ExpectTrue "detail-disagrees", _
            Outcome = "The netting sets of the CRR run of 2026-06-30 on ResultsHistory do not add up to its totals " & _
            "on RunHistory: no change is shown. | The netting sets of the CRR run of 2026-06-30 on ResultsHistory " & _
            "do not add up to its totals on RunHistory: no change is shown." And _
            ToDbl(Change(CT_PREVIOUS_DATE), -1#) = RunDate - 92#, _
            Outcome & " | agreeing: " & SafeStr(Change(CT_PREVIOUS_DATE)) & " " & SafeStr(Change(CT_NOTE)), CLASS_TAG

End Sub


Private Function TypeChangeNote( _
    ByVal RunDate As Double, _
    ByVal Totals As Variant, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long) _
    As String
'
'==============================================================================
' PURPOSE
'   The note of ReportCounterpartyTypeChange against one RunHistory row,
'   with a mark when it shows a change all the same.
'==============================================================================
'
    Dim Change   As Variant    'The result
        Change = CORE_Engine.ReportCounterpartyTypeChange(RG_CRR, RunDate, Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#), _
                                                          Totals, 1, Detail, DetailCount)
        TypeChangeNote = SafeStr(Change(CT_NOTE))
        If Not IsEmpty(Change(CT_CHANGES)) Then TypeChangeNote = TypeChangeNote & " [changes shown]"

End Function


Private Sub CaseTop10()
'
'==============================================================================
'                                  CaseTop10
'------------------------------------------------------------------------------
' PURPOSE
'   The Top 10 view (#836) of fifteen CRR netting sets and one BCBS:
'   twelve counterparties, CP-A with two netting sets and CP-T1 and CP-T2
'   of equal EAD; a netting set without a counterparty ID and one naming
'   an ID that is not on Counterparties, which are not ranked; the BCBS
'   netting set of CP-A is left out. The ranking against the netting sets
'   of Results, the tie ordered by identifier, the shares, the summary
'   against the Overview, the Overview's table Exposure concentration, the
'   closing line, no previous figures without an earlier period, the line
'   under the title and the series of the chart. 10 checks.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Reports
    Dim Ranking    As Range      'Reports_Top10Ranking
    Dim Summary    As Range      'Reports_Top10Summary
    Dim Concentration As Range   'Reports_OverviewConcentration
    Dim Expected   As Variant    'The counterparties: ID and EAD, largest first
    Dim Detail     As String     'The first difference
    Dim Rank       As Long       'Row of the ranking
    Dim Total      As Double     'The Overview's EAD
    Dim Cumulative As Double     'EAD of the rows so far
    Dim Unranked   As Double     'EAD of the netting sets not ranked
    Dim Levels     As Variant    'The rows of the concentration table
    Dim Level      As Long       'One of them
    Dim Counted    As Long       'Its counterparties

        TEST_CaseRunner.BeginCase "top10", "CRR", VALUATION, "EUR"
        SaveCounterparties
        BuildRankedSets
        ClearHistory
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK" And Not IsEmpty(TotalRowOf(RG_BCBS)), _
            Result & " (expected TOTAL CRR and TOTAL BCBS)", CLASS_TAG
        Set Sheet = GetSheet(SH_REPORTS)
        Set Ranking = Sheet.Range(NM_T10_RANKING)
        Set Summary = Sheet.Range(NM_T10_SUMMARY)
        Total = ToDbl(Sheet.Range(NM_OV_FIGURES).Cells(1, 1).Value2, 0#)

    'The ten largest of the twelve, with their name and category; NS16 is BCBS and left out
        Expected = RankedExpected(Array("CP-A", "CP-T1", "CP-T2", "CP-02", "CP-03", "CP-04", "CP-05", "CP-06", _
                                        "CP-07", "CP-08", "CP-09", "CP-10"), _
                                  Array("NS1|NS15", "NS14", "NS13", "NS2", "NS3", "NS4", "NS5", "NS6", "NS7", "NS8", _
                                        "NS9", "NS10"))
        For Rank = 1 To T10_ROWS
            If Len(Detail) = 0 Then
                If ToDbl(Ranking.Cells(Rank, 1).Value2, -1#) <> Rank Or _
                   SafeStr(Ranking.Cells(Rank, 3).Value2) <> Expected(Rank, 1) Or _
                   SafeStr(Ranking.Cells(Rank, 2).Value2) <> "Name of " & Expected(Rank, 1) Or _
                   SafeStr(Ranking.Cells(Rank, 4).Value2) <> RankedCategory(CStr(Expected(Rank, 1))) Or _
                   Not Near(ToDbl(Ranking.Cells(Rank, 5).Value2, -1E+300), CDbl(Expected(Rank, 2))) Then
                    Detail = "rank " & Rank & ": " & SafeStr(Ranking.Cells(Rank, 1).Value2) & ", " & _
                             SafeStr(Ranking.Cells(Rank, 2).Value2) & ", " & SafeStr(Ranking.Cells(Rank, 3).Value2) & _
                             ", " & SafeStr(Ranking.Cells(Rank, 4).Value2) & ", " & SafeStr(Ranking.Cells(Rank, 5).Value2) & _
                             "; expected " & Expected(Rank, 1) & " " & Expected(Rank, 2)
                End If
            End If
        Next Rank
        TEST_CaseRunner.ExpectTrue "ranking", Len(Detail) = 0, Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "ties", SafeStr(Ranking.Cells(2, 3).Value2) = "CP-T1" And _
            SafeStr(Ranking.Cells(3, 3).Value2) = "CP-T2" And _
            ToDbl(Ranking.Cells(2, 5).Value2, -1#) = ToDbl(Ranking.Cells(3, 5).Value2, 1#), _
            SafeStr(Ranking.Cells(2, 3).Value2) & " " & SafeStr(Ranking.Cells(2, 5).Value2) & ", " & _
            SafeStr(Ranking.Cells(3, 3).Value2) & " " & SafeStr(Ranking.Cells(3, 5).Value2), CLASS_TAG

    'Each row's share of the Overview's EAD and the cumulative share
        Detail = vbNullString
        For Rank = 1 To T10_ROWS
            Cumulative = Cumulative + CDbl(Expected(Rank, 2))
            If (Not Near(ToDbl(Ranking.Cells(Rank, 6).Value2, -1#), CDbl(Expected(Rank, 2)) / Total) Or _
                Not Near(ToDbl(Ranking.Cells(Rank, 7).Value2, -1#), Cumulative / Total)) And Len(Detail) = 0 Then
                Detail = "rank " & Rank & ": share " & SafeStr(Ranking.Cells(Rank, 6).Value2) & ", cumulative " & _
                         SafeStr(Ranking.Cells(Rank, 7).Value2)
            End If
        Next Rank
        TEST_CaseRunner.ExpectTrue "shares", Len(Detail) = 0, Detail, CLASS_TAG

    'The ten, the two others, NS11 and NS12 not ranked, and the total, which is the Overview's EAD
        Unranked = SetEad("NS11") + SetEad("NS12")
        TEST_CaseRunner.ExpectTrue "summary", _
            Near(ToDbl(Summary.Cells(T10_SUM_TOP, 1).Value2, -1#), Cumulative) And _
            Near(ToDbl(Summary.Cells(T10_SUM_OTHERS, 1).Value2, -1#), CDbl(Expected(11, 2)) + CDbl(Expected(12, 2))) And _
            Near(ToDbl(Summary.Cells(T10_SUM_UNRANKED, 1).Value2, -1#), Unranked) And _
            Near(ToDbl(Summary.Cells(T10_SUM_TOTAL, 1).Value2, -1#), Total) And _
            Near(ToDbl(Summary.Cells(T10_SUM_TOP, 1).Value2, 0#) + ToDbl(Summary.Cells(T10_SUM_OTHERS, 1).Value2, 0#) + _
                 ToDbl(Summary.Cells(T10_SUM_UNRANKED, 1).Value2, 0#), Total) And _
            Near(ToDbl(Summary.Cells(T10_SUM_TOTAL, 2).Value2, -1#), 1#) And _
            Near(ToDbl(Summary.Cells(T10_SUM_UNRANKED, 2).Value2, -1#), Unranked / Total), _
            "top " & SafeStr(Summary.Cells(1, 1).Value2) & ", others " & SafeStr(Summary.Cells(2, 1).Value2) & _
            ", not ranked " & SafeStr(Summary.Cells(3, 1).Value2) & ", total " & SafeStr(Summary.Cells(4, 1).Value2) & _
            "; Overview " & Total, CLASS_TAG

    'The Overview's table: the largest, the top 3, 5 and 10 of the same ranking
        Set Concentration = Sheet.Range(NM_OV_CONCENTRATION)
        Levels = Split(T10_LEVELS, "|")
        Detail = vbNullString
        For Level = 1 To UBound(Levels) + 1
            Counted = CLng(Levels(Level - 1))
            Cumulative = 0#
            For Rank = 1 To Counted
                Cumulative = Cumulative + ToDbl(Ranking.Cells(Rank, 5).Value2, 0#)
            Next Rank
            If (ToDbl(Concentration.Cells(Level, 1).Value2, -1#) <> Counted Or _
                Not Near(ToDbl(Concentration.Cells(Level, 2).Value2, -1#), Cumulative) Or _
                Not Near(ToDbl(Concentration.Cells(Level, 3).Value2, -1#), Cumulative / Total)) And Len(Detail) = 0 Then
                Detail = "row " & Level & ": " & SafeStr(Concentration.Cells(Level, 1).Value2) & ", " & _
                         SafeStr(Concentration.Cells(Level, 2).Value2) & ", " & SafeStr(Concentration.Cells(Level, 3).Value2)
            End If
        Next Level
        TEST_CaseRunner.ExpectTrue "concentration", Len(Detail) = 0, Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "coverage", SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2) = _
            "The run has 12 counterparties on Counterparties: the ten largest are ranked, 2 are in Other " & _
            "counterparties. Not ranked: 1 netting set without a counterparty ID and 1 naming an ID that is not on " & _
            "Counterparties.", SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "no-previous", _
            SafeStr(Sheet.Range(NM_T10_PREVIOUS).Value2) = T10_PREVIOUS_LABEL And _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_T10_CHANGES)) = 0 And _
            SafeStr(Sheet.Range(NM_T10_NOTE).Value2) = _
            "No earlier CRR run is recorded on RunHistory: no previous EAD and rank are shown.", _
            SafeStr(Sheet.Range(NM_T10_PREVIOUS).Value2) & "; " & _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_T10_CHANGES)) & " cells of the previous period; " & _
            SafeStr(Sheet.Range(NM_T10_NOTE).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "info", SafeStr(Sheet.Range(NM_T10_INFO).Value2) = SafeStr(Sheet.Range(NM_OV_INFO).Value2) And _
            InStr(1, SafeStr(Sheet.Range(NM_T10_INFO).Value2), "|   CRR netting sets   |", vbBinaryCompare) > 0, _
            SafeStr(Sheet.Range(NM_T10_INFO).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "chart", Len(Top10ChartDetail()) = 0, Top10ChartDetail(), CLASS_TAG
        RestoreCounterparties

End Sub


Private Sub CaseTop10Few()
'
'==============================================================================
'                                 CaseTop10Few
'------------------------------------------------------------------------------
' PURPOSE
'   The Top 10 view (#836) of the netting sets of the Counterparty type
'   cases: six counterparties, fewer than ten, all ranked, the others row
'   zero, the rows after the sixth empty, the category of each, the
'   closing line and the Overview's table, whose top 5 and top 10 hold
'   five and six counterparties. 5 checks.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Reports
    Dim Ranking    As Range      'Reports_Top10Ranking
    Dim Summary    As Range      'Reports_Top10Summary
    Dim Concentration As Range   'Reports_OverviewConcentration
    Dim Order      As Variant    'The IDs expected, largest first
    Dim Labels     As Variant    'Their categories
    Dim Detail     As String     'The first difference
    Dim Rank       As Long       'Row of the ranking

        TEST_CaseRunner.BeginCase "top10-few", "CRR", VALUATION, "EUR"
        SaveCounterparties
        BuildTypedSets
        ClearHistory
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG
        Set Sheet = GetSheet(SH_REPORTS)
        Set Ranking = Sheet.Range(NM_T10_RANKING)
        Set Summary = Sheet.Range(NM_T10_SUMMARY)
        Set Concentration = Sheet.Range(NM_OV_CONCENTRATION)

    'The EAD grows with the netting set: NS8, NS5, NS4, NS3, NS2, NS1
        Order = Array("CP-U", "CP-C", "CP-N", "CP-B3", "CP-B2", "CP-B1")
        Labels = Array("Not classified", "Corporate", "NBFI", "Bank", "Bank", "Bank")
        For Rank = 1 To 6
            If (SafeStr(Ranking.Cells(Rank, 3).Value2) <> Order(Rank - 1)) And Len(Detail) = 0 Then
                Detail = "rank " & Rank & ": " & SafeStr(Ranking.Cells(Rank, 3).Value2) & ", expected " & Order(Rank - 1)
            End If
        Next Rank
        TEST_CaseRunner.ExpectTrue "fewer", Len(Detail) = 0 And _
            Application.WorksheetFunction.CountA(Ranking.Offset(6, 0).Resize(4)) = 0 And _
            ToDbl(Summary.Cells(T10_SUM_OTHERS, 1).Value2, -1#) = 0# And _
            ToDbl(Summary.Cells(T10_SUM_OTHERS, 2).Value2, -1#) = 0#, _
            Detail & "; " & Application.WorksheetFunction.CountA(Ranking.Offset(6, 0).Resize(4)) & " cells after the sixth; others " & _
            SafeStr(Summary.Cells(T10_SUM_OTHERS, 1).Value2), CLASS_TAG
        Detail = vbNullString
        For Rank = 1 To 6
            If SafeStr(Ranking.Cells(Rank, 4).Value2) <> Labels(Rank - 1) And Len(Detail) = 0 Then
                Detail = "rank " & Rank & ": " & SafeStr(Ranking.Cells(Rank, 4).Value2) & ", expected " & Labels(Rank - 1)
            End If
        Next Rank
        TEST_CaseRunner.ExpectTrue "categories", Len(Detail) = 0, Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "coverage", SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2) = _
            "The run has 6 counterparties on Counterparties: all are ranked. Not ranked: 1 netting set without a " & _
            "counterparty ID and 1 naming an ID that is not on Counterparties.", _
            SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "concentration", ToDbl(Concentration.Cells(3, 1).Value2, -1#) = 5# And _
            ToDbl(Concentration.Cells(4, 1).Value2, -1#) = 6# And _
            Near(ToDbl(Concentration.Cells(4, 2).Value2, -1#), ToDbl(Summary.Cells(T10_SUM_TOP, 1).Value2, 1#)), _
            "top 5 " & SafeStr(Concentration.Cells(3, 1).Value2) & ", top 10 " & SafeStr(Concentration.Cells(4, 1).Value2) & _
            " " & SafeStr(Concentration.Cells(4, 2).Value2), CLASS_TAG
        RestoreCounterparties

End Sub


Private Sub CaseTop10Previous()
'
'==============================================================================
'                              CaseTop10Previous
'------------------------------------------------------------------------------
' PURPOSE
'   The previous period of the Top 10 view (#836): an earlier CRR period
'   on RunHistory without its netting sets on ResultsHistory gives no
'   previous figures and says why; once they are there, Record run
'   refreshes the view, which gives each counterparty its EAD and rank
'   then, each netting set under the counterparty NettingSets gives it
'   today, and leaves blank those that had no netting set then. 6 checks.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Result     As String     'Result line of an operation
    Dim Sheet      As Worksheet  'Reports
    Dim Ranking    As Range      'Reports_Top10Ranking
    Dim Changes    As Range      'Reports_Top10Changes
    Dim Earlier    As Double     'Date of the recorded period
    Dim Detail     As String     'The first difference
    Dim Rank       As Long       'Row of the ranking
    Dim Previous   As Double     'Expected previous EAD of a row; 0 for none
    Dim Before     As Long       'Expected previous rank; 0 for none

        TEST_CaseRunner.BeginCase "top10-previous", "CRR", VALUATION, "EUR"
        SaveCounterparties
        BuildTypedSets
        ClearHistory
        Earlier = CDbl(DateSerial(2026, 6, 30))
    'The period of 2026-06-30: four netting sets, EAD 475
        AddHistoryRow 1, Earlier, RG_CRR, 475#, 170#, 305#, RH_RECORDED_SOURCE
        TableCell(GetSheet(SH_RUN_HISTORY), OutputFirstRow(SH_RUN_HISTORY), RH_SETS).Value2 = 4
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG
        Set Sheet = GetSheet(SH_REPORTS)
        Set Ranking = Sheet.Range(NM_T10_RANKING)
        Set Changes = Sheet.Range(NM_T10_CHANGES)
        TEST_CaseRunner.ExpectTrue "no-detail", _
            SafeStr(Sheet.Range(NM_T10_PREVIOUS).Value2) = T10_PREVIOUS_LABEL And _
            Application.WorksheetFunction.CountA(Changes) = 0 And _
            SafeStr(Sheet.Range(NM_T10_NOTE).Value2) = "The CRR run of 2026-06-30 on RunHistory has no netting sets " & _
            "on ResultsHistory: no previous EAD and rank are shown.", _
            SafeStr(Sheet.Range(NM_T10_PREVIOUS).Value2) & "; " & SafeStr(Sheet.Range(NM_T10_NOTE).Value2), CLASS_TAG

    'Its netting sets: CP-B2 300, CP-B1 100, NS4 recorded as a corporate but CP-N today 50, NS6 without ID 25
        AddDetailRow 1, Earlier, RG_CRR, "NS2", CP_CATEGORY_BANK, "", 100#, 200#, 300#
        AddDetailRow 2, Earlier, RG_CRR, "NS1", CP_CATEGORY_BANK, "Y", 40#, 60#, 100#
        AddDetailRow 3, Earlier, RG_CRR, "NS4", "CORPORATE", "", 20#, 30#, 50#
        AddDetailRow 4, Earlier, RG_CRR, "NS6", "", "", 10#, 15#, 25#
        Result = M_Main.RecordRun_Silent()
        TEST_CaseRunner.ExpectTrue "record", Left$(Result, 16) = "RESULT=RECORDED;", Result, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "previous-date", ToDbl(Sheet.Range(NM_T10_PREVIOUS).Value2, -1#) = Earlier, _
            SafeStr(Sheet.Range(NM_T10_PREVIOUS).Value2), CLASS_TAG
        For Rank = 1 To 6
            Select Case SafeStr(Ranking.Cells(Rank, 3).Value2)
                Case "CP-B2"
                    Previous = 300#
                    Before = 1
                Case "CP-B1"
                    Previous = 100#
                    Before = 2
                Case "CP-N"
                    Previous = 50#
                    Before = 3
                Case Else
                    Previous = 0#
                    Before = 0
            End Select
            If Before = 0 Then
                If Application.WorksheetFunction.CountA(Changes.Rows(Rank)) > 0 And Len(Detail) = 0 Then
                    Detail = "rank " & Rank & ": previous figures for " & SafeStr(Ranking.Cells(Rank, 3).Value2)
                End If
            ElseIf (Not Near(ToDbl(Changes.Cells(Rank, 1).Value2, -1#), Previous) Or _
                    ToDbl(Changes.Cells(Rank, 2).Value2, -1#) <> Before Or _
                    Not Near(ToDbl(Changes.Cells(Rank, 3).Value2, -1E+300), _
                             ToDbl(Ranking.Cells(Rank, 5).Value2, 0#) - Previous)) And Len(Detail) = 0 Then
                Detail = "rank " & Rank & " " & SafeStr(Ranking.Cells(Rank, 3).Value2) & ": previous " & _
                         SafeStr(Changes.Cells(Rank, 1).Value2) & ", rank " & SafeStr(Changes.Cells(Rank, 2).Value2) & _
                         ", change " & SafeStr(Changes.Cells(Rank, 3).Value2)
            End If
        Next Rank
        TEST_CaseRunner.ExpectTrue "previous", Len(Detail) = 0, Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "note", SafeStr(Sheet.Range(NM_T10_NOTE).Value2) = _
            "Previous EAD and rank: the CRR run of 2026-06-30 on ResultsHistory, each netting set under the " & _
            "counterparty NettingSets gives it today.", SafeStr(Sheet.Range(NM_T10_NOTE).Value2), CLASS_TAG
        ClearHistory
        RestoreCounterparties

End Sub


Private Sub CaseTop10Engine()
'
'==============================================================================
'                               CaseTop10Engine
'------------------------------------------------------------------------------
' PURPOSE
'   CORE_Engine.ReportTop10 without a sheet: rows of another date or
'   regime are left out, IDs compare without case, a tie is ordered by
'   identifier, a netting set that is not on NettingSets or has no ID is
'   not ranked, and a total EAD of zero gives no share;
'   ReportTop10Change gives no previous figures without an earlier
'   period, nor when the netting sets of the earlier period on
'   ResultsHistory differ from its RunHistory row in number or in EAD
'   (#1035). 4 checks.
'
' UPDATED
'   2026-12-18
'==============================================================================
'
    Dim Detail     As Variant    'Rows as ResultsHistory holds them
    Dim Sets       As Variant    'Rows as NettingSets holds them
    Dim Parties    As Variant    'Rows as Counterparties holds them
    Dim Top10      As Variant    'The result
    Dim Ranking    As Variant    'Its ranking
    Dim Summary    As Variant    'Its summary
    Dim Change     As Variant    'The previous period without a history
    Dim RunDate    As Double     'Reference date of the run
    Dim Totals     As Variant    'A RunHistory row of the earlier period
    Dim Earlier    As Variant    'Its netting sets on ResultsHistory
    Dim Outcome    As String     'What each comparison gave

        TEST_CaseRunner.BeginCase "top10-engine", "CRR", VALUATION, "EUR"
        RunDate = CDbl(DateSerial(2026, 9, 30))
        ReDim Detail(1 To 6, 1 To HD_SHEET_COLS)
        SetDetailRow Detail, 1, RunDate, RG_CRR, "A", "", "", 1#, 1#, 5#
        SetDetailRow Detail, 2, RunDate, RG_CRR, "b", "", "", 1#, 1#, 5#
        SetDetailRow Detail, 3, RunDate, RG_CRR, "C", "", "", 1#, 1#, 7#
        SetDetailRow Detail, 4, RunDate, RG_BCBS, "A", "", "", 1#, 1#, 100#
        SetDetailRow Detail, 5, RunDate - 1#, RG_CRR, "A", "", "", 1#, 1#, 100#
        SetDetailRow Detail, 6, RunDate, RG_CRR, "Z", "", "", 1#, 1#, 2#
        ReDim Sets(1 To 3, 1 To NS_NCOLS)
        Sets(1, NS_ID) = "A"
        Sets(1, NS_CPTY_ID) = "cp-2"
        Sets(2, NS_ID) = "B"
        Sets(2, NS_CPTY_ID) = "CP-1"
        Sets(3, NS_ID) = "C"
        ReDim Parties(1 To 2, 1 To CP_NCOLS)
        Parties(1, CP_ID) = "CP-2"
        Parties(1, CP_NAME) = "Two"
        Parties(2, CP_ID) = "CP-1"
        Parties(2, CP_NAME) = "One"
        Parties(2, CP_CATEGORY) = CP_CATEGORY_BANK
    'CP-1 and CP-2 tie at 5; C has no ID and Z is not on NettingSets: 9 not ranked of 19
        Top10 = CORE_Engine.ReportTop10(RG_CRR, RunDate, Detail, 6, Sets, Parties)
        Ranking = Top10(T10_RANKING)
        Summary = Top10(T10_SUMMARY)
        TEST_CaseRunner.ExpectTrue "figures", Top10(T10_SETS) = 4 And Top10(T10_PARTIES) = 2 And _
            Top10(T10_RANKED) = 2 And Ranking(1, 3) = "CP-1" And Ranking(1, 2) = "One" And Ranking(1, 4) = "Bank" And _
            Ranking(2, 3) = "CP-2" And Ranking(2, 4) = "Not classified" And IsEmpty(Ranking(3, 1)) And _
            Near(ToDbl(Ranking(2, 7), -1#), 10# / 19#) And Near(ToDbl(Summary(T10_SUM_UNRANKED, 1), -1#), 9#) And _
            Near(ToDbl(Summary(T10_SUM_TOTAL, 1), -1#), 19#) And Near(ToDbl(Summary(T10_SUM_OTHERS, 1), -1#), 0#) And _
            Top10(T10_COVERAGE) = "The run has 2 counterparties on Counterparties: all are ranked. Not ranked: " & _
            "2 netting sets without a counterparty ID and 0 naming an ID that is not on Counterparties.", _
            "sets " & SafeStr(Top10(T10_SETS)) & "; first " & SafeStr(Ranking(1, 3)) & "; second " & _
            SafeStr(Ranking(2, 3)) & "; not ranked " & SafeStr(Summary(T10_SUM_UNRANKED, 1)) & "; " & _
            SafeStr(Top10(T10_COVERAGE)), CLASS_TAG
    'A total of zero gives no share
        ReDim Detail(1 To 1, 1 To HD_SHEET_COLS)
        SetDetailRow Detail, 1, RunDate, RG_CRR, "B", "", "", 0#, 0#, 0#
        Top10 = CORE_Engine.ReportTop10(RG_CRR, RunDate, Detail, 1, Sets, Parties)
        Ranking = Top10(T10_RANKING)
        Summary = Top10(T10_SUMMARY)
        TEST_CaseRunner.ExpectTrue "zero", Ranking(1, 3) = "CP-1" And IsEmpty(Ranking(1, 6)) And _
            IsEmpty(Ranking(1, 7)) And IsEmpty(Summary(T10_SUM_TOTAL, 2)), _
            SafeStr(Ranking(1, 3)) & "; share " & SafeStr(Ranking(1, 6)), CLASS_TAG
        Change = CORE_Engine.ReportTop10Change(RG_CRR, RunDate, Array("CP-1", "", "", "", "", "", "", "", "", ""), _
                                               Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#), Empty, 0, Detail, 1, _
                                               Sets, Parties)
        TEST_CaseRunner.ExpectTrue "no-earlier", IsEmpty(Change(T10_PREVIOUS_DATE)) And IsEmpty(Change(T10_CHANGES)) And _
            Change(T10_NOTE) = "No earlier CRR run is recorded on RunHistory: no previous EAD and rank are shown.", _
            SafeStr(Change(T10_NOTE)), CLASS_TAG
    'An earlier period of one netting set and EAD 10: other detail gives no previous figures, the same detail does
        ReDim Totals(1 To 1, 1 To RH_SHEET_COLS)
        SetHistoryRow Totals, 1, RunDate - 92#, RG_CRR, 10#, 4#, 6#, RH_IMPORTED_SOURCE
        ReDim Earlier(1 To 2, 1 To HD_SHEET_COLS)
        SetDetailRow Earlier, 1, RunDate - 92#, RG_CRR, "B", "", "", 3#, 4#, 7#
        SetDetailRow Earlier, 2, RunDate - 92#, RG_CRR, "A", "", "", 1#, 2#, 3#
        Outcome = Top10ChangeNote(RunDate, Totals, Earlier, 1, Sets, Parties) & " | " & _
                  Top10ChangeNote(RunDate, Totals, Earlier, 2, Sets, Parties)
        Earlier(1, HD_EAD) = 10#
        Change = CORE_Engine.ReportTop10Change(RG_CRR, RunDate, Array("CP-1", "", "", "", "", "", "", "", "", ""), _
                                               Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#), Totals, 1, Earlier, 1, _
                                               Sets, Parties)
        TEST_CaseRunner.ExpectTrue "detail-disagrees", _
            Outcome = "The netting sets of the CRR run of 2026-06-30 on ResultsHistory do not add up to its totals " & _
            "on RunHistory: no previous EAD and rank are shown. | The netting sets of the CRR run of 2026-06-30 on " & _
            "ResultsHistory do not add up to its totals on RunHistory: no previous EAD and rank are shown." And _
            ToDbl(Change(T10_PREVIOUS_DATE), -1#) = RunDate - 92#, _
            Outcome & " | agreeing: " & SafeStr(Change(T10_PREVIOUS_DATE)) & " " & SafeStr(Change(T10_NOTE)), CLASS_TAG

End Sub


Private Function Top10ChangeNote( _
    ByVal RunDate As Double, _
    ByVal Totals As Variant, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long, _
    ByVal Sets As Variant, _
    ByVal Parties As Variant) _
    As String
'
'==============================================================================
' PURPOSE
'   The note of ReportTop10Change against one RunHistory row, with a mark
'   when it shows previous figures all the same.
'==============================================================================
'
    Dim Change   As Variant    'The result
        Change = CORE_Engine.ReportTop10Change(RG_CRR, RunDate, Array("CP-1", "", "", "", "", "", "", "", "", ""), _
                                               Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#), Totals, 1, Detail, _
                                               DetailCount, Sets, Parties)
        Top10ChangeNote = SafeStr(Change(T10_NOTE))
        If Not IsEmpty(Change(T10_CHANGES)) Then Top10ChangeNote = Top10ChangeNote & " [changes shown]"

End Function


Private Sub CaseLimitsFigures()
'
'==============================================================================
'                              CaseLimitsFigures
'------------------------------------------------------------------------------
' PURPOSE
'   CORE_Reports.LimitsFigures without a sheet (#837): the status at, just
'   above and just below each level, a limit of zero, no limit, a limit
'   that is not usable, netting sets that are not VALID, the order of the
'   rows, the summary, the netting sets with no ID or an unknown one, levels
'   that are not valid, and the table of the Reports view. 7 checks.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
    Dim Ids(1 To 12)       As String     'Counterparty IDs
    Dim Names(1 To 12)     As String     'Names
    Dim Categories(1 To 12) As String    'Report categories
    Dim Intras(1 To 12)    As String     'Intragroup flags
    Dim Limits(1 To 12)    As Double     'Limits
    Dim Kinds(1 To 12)     As Long       'Their kinds
    Dim SetKeys(1 To 20)   As String     'Netting sets: counterparty
    Dim SetValid(1 To 20)  As Boolean    'Whether VALID
    Dim SetEad(1 To 20)    As Double     'Their EAD
    Dim SetCount           As Long       'Netting sets
    Dim Figures            As Variant    'The result
    Dim Table              As Variant    'Its rows
    Dim Counts             As Variant    'Its numbers
    Dim Amounts            As Variant    'Its EAD
    Dim Report             As Variant    'The table of the Reports view
    Dim Wanted             As Variant    'Expected statuses, by counterparty
    Dim Place              As Long       'Counterparty
    Dim RowIndex           As Long       'Row of Table
    Dim Detail             As String     'The first difference
    Dim Order              As String     'The IDs in the order of the rows

        TEST_CaseRunner.BeginCase "limits-figures", "CRR", VALUATION, "EUR"
        For Place = 1 To 12
            Ids(Place) = "P" & Place
            Names(Place) = "Party " & Place
            Limits(Place) = 100#
            Kinds(Place) = LIMIT_VALID
        Next Place
        Categories(1) = CP_CATEGORY_BANK
        Intras(1) = "Y"
        Limits(7) = 0#
        Limits(8) = 0#
        Kinds(9) = LIMIT_NONE
        Kinds(12) = LIMIT_BAD
    'One VALID netting set each, but P10 and P11, which also have one that is not VALID
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P1", True, 120#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P2", True, 120.5
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P3", True, 100#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P4", True, 100.01
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P5", True, 80#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P6", True, 79.99
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P7", True, 5#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P8", True, 0#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P9", True, 50#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P10", True, 10#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P10", False, 0#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P11", True, 90#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "P11", False, 0#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, vbNullString, True, 7#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "#", False, 0#
        AddLimitSet SetKeys, SetValid, SetEad, SetCount, "ZZ", True, 3#
        Figures = CORE_Reports.LimitsFigures(True, 0.8, 1#, 1.2, 12, Ids, Names, Categories, Intras, Limits, Kinds, _
                                             SetCount, SetKeys, SetValid, SetEad)
        Table = Figures(LM_FIG_ROWS)
        Counts = Figures(LM_FIG_COUNTS)
        Amounts = Figures(LM_FIG_AMOUNTS)

    'At the level is not above it; each level is crossed just above
        Wanted = Array(LS_BREACH, LS_ESCALATION, LS_EARLY, LS_BREACH, LS_EARLY, LS_OK, LS_EARLY, LS_OK, LS_NO_LIMIT, _
                       LS_INCOMPLETE, LS_EARLY, LS_NO_LIMIT)
        For Place = 1 To 12
            RowIndex = LimitRowOf(Table, 12, Ids(Place))
            If RowIndex = 0 Then
                If Len(Detail) = 0 Then Detail = Ids(Place) & " is not listed"
            ElseIf SafeStr(Table(RowIndex, LM_STATUS)) <> Wanted(Place - 1) And Len(Detail) = 0 Then
                Detail = Ids(Place) & ": " & SafeStr(Table(RowIndex, LM_STATUS)) & ", expected " & Wanted(Place - 1)
            End If
        Next Place
        TEST_CaseRunner.ExpectTrue "statuses", Len(Detail) = 0, Detail, CLASS_TAG

    'Most critical first: the status, then the utilisation, a limit of zero above all, then the EAD
        For RowIndex = 1 To 12
            Order = Order & IIf(RowIndex > 1, ",", vbNullString) & SafeStr(Table(RowIndex, LM_ID))
        Next RowIndex
        TEST_CaseRunner.ExpectTrue "order", Order = "P2,P1,P4,P7,P3,P11,P5,P10,P6,P8,P9,P12", Order, CLASS_TAG

    'Utilisation, headroom and note
        TEST_CaseRunner.ExpectTrue "figures", Near(ToDbl(Table(LimitRowOf(Table, 12, "P1"), LM_UTILISATION), -1#), 1.2) And _
            Near(ToDbl(Table(LimitRowOf(Table, 12, "P1"), LM_HEADROOM), 0#), -20#) And _
            Table(LimitRowOf(Table, 12, "P1"), LM_CATEGORY) = "Bank" And _
            Table(LimitRowOf(Table, 12, "P1"), LM_INTRAGROUP) = "Y" And _
            IsEmpty(Table(LimitRowOf(Table, 12, "P7"), LM_UTILISATION)) And _
            Near(ToDbl(Table(LimitRowOf(Table, 12, "P7"), LM_HEADROOM), 0#), -5#) And _
            InStr(1, SafeStr(Table(LimitRowOf(Table, 12, "P7"), LM_NOTE)), "zero", vbTextCompare) > 0 And _
            IsEmpty(Table(LimitRowOf(Table, 12, "P9"), LM_LIMIT)) And IsEmpty(Table(LimitRowOf(Table, 12, "P9"), LM_HEADROOM)) And _
            InStr(1, SafeStr(Table(LimitRowOf(Table, 12, "P11"), LM_NOTE)), "lower bound", vbTextCompare) > 0 And _
            Table(LimitRowOf(Table, 12, "P10"), LM_SETS) = 2 And Table(LimitRowOf(Table, 12, "P10"), LM_VALID) = 1 And _
            InStr(1, SafeStr(Table(LimitRowOf(Table, 12, "P12"), LM_NOTE)), "CP-LIMIT", vbBinaryCompare) > 0, _
            "P1 " & SafeStr(Table(LimitRowOf(Table, 12, "P1"), LM_UTILISATION)) & "; P7 note " & _
            SafeStr(Table(LimitRowOf(Table, 12, "P7"), LM_NOTE)), CLASS_TAG

    'The summary counts counterparties and adds their EAD
        TEST_CaseRunner.ExpectTrue "summary", Counts(LM_SUM_OK) = 2 And Counts(LM_SUM_EARLY) = 4 And _
            Counts(LM_SUM_BREACH) = 2 And Counts(LM_SUM_ESCAL) = 1 And Counts(LM_SUM_NO_LIMIT) = 2 And _
            Counts(LM_SUM_INCOMPLETE) = 1 And Near(Amounts(LM_SUM_OK), 79.99) And Near(Amounts(LM_SUM_EARLY), 275#) And _
            Near(Amounts(LM_SUM_BREACH), 220.01) And Near(Amounts(LM_SUM_ESCAL), 120.5) And _
            Near(Amounts(LM_SUM_NO_LIMIT), 50#) And Near(Amounts(LM_SUM_INCOMPLETE), 10#), _
            "OK " & Counts(LM_SUM_OK) & ", early " & Counts(LM_SUM_EARLY) & ", breach " & Counts(LM_SUM_BREACH) & _
            ", escalation " & Counts(LM_SUM_ESCAL) & ", no limit " & Counts(LM_SUM_NO_LIMIT) & ", incomplete " & _
            Counts(LM_SUM_INCOMPLETE), CLASS_TAG

    'Netting sets with no ID (blank, or an error value) and with an ID that is not accepted
        TEST_CaseRunner.ExpectTrue "unlinked", Counts(LM_SUM_NO_ID) = 2 And Counts(LM_SUM_UNKNOWN) = 1 And _
            Near(Amounts(LM_SUM_NO_ID), 7#) And Near(Amounts(LM_SUM_UNKNOWN), 3#) And Figures(LM_FIG_SETS) = SetCount, _
            Counts(LM_SUM_NO_ID) & " without an ID, " & Counts(LM_SUM_UNKNOWN) & " unknown", CLASS_TAG

    'Levels that are not valid give no status, but a missing limit is still NO LIMIT
        Figures = CORE_Reports.LimitsFigures(False, 0.8, 1#, 1.2, 12, Ids, Names, Categories, Intras, Limits, Kinds, _
                                             SetCount, SetKeys, SetValid, SetEad)
        Table = Figures(LM_FIG_ROWS)
        Counts = Figures(LM_FIG_COUNTS)
        Detail = vbNullString
        For RowIndex = 1 To 12
            If SafeStr(Table(RowIndex, LM_STATUS)) <> IIf(SafeStr(Table(RowIndex, LM_ID)) = "P9" Or _
               SafeStr(Table(RowIndex, LM_ID)) = "P12", LS_NO_LIMIT, vbNullString) And Len(Detail) = 0 Then
                Detail = SafeStr(Table(RowIndex, LM_ID)) & ": " & SafeStr(Table(RowIndex, LM_STATUS))
            End If
            If Not IsEmpty(Table(RowIndex, LM_UTILISATION)) And Len(Detail) = 0 Then
                Detail = SafeStr(Table(RowIndex, LM_ID)) & ": utilisation " & CStr(Table(RowIndex, LM_UTILISATION))
            End If
        Next RowIndex
        TEST_CaseRunner.ExpectTrue "levels-invalid", Len(Detail) = 0 And Counts(LM_SUM_OK) = 0 And _
            Counts(LM_SUM_BREACH) = 0 And Counts(LM_SUM_NO_LIMIT) = 2 And _
            InStr(1, SafeStr(Table(LimitRowOf(Table, 12, "P1"), LM_NOTE)), "PRM-LIMITS", vbBinaryCompare) > 0, Detail, CLASS_TAG

    'The table of the Reports view leaves out NO LIMIT and holds at most ten rows
        Figures = CORE_Reports.LimitsFigures(True, 0.8, 1#, 1.2, 12, Ids, Names, Categories, Intras, Limits, Kinds, _
                                             SetCount, SetKeys, SetValid, SetEad)
        Report = CORE_Reports.LimitsReportRows(Figures(LM_FIG_ROWS), 12)
        TEST_CaseRunner.ExpectTrue "report-rows", Report(1) = 10 And Report(2) = 10 And Report(0)(1, 3) = "P2" And _
            Report(0)(1, 9) = LS_ESCALATION And Report(0)(10, 3) = "P8" And Report(0)(1, 1) = 1 And Report(0)(10, 1) = 10, _
            "shown " & Report(1) & " of " & Report(2) & "; first " & SafeStr(Report(0)(1, 3)), CLASS_TAG

End Sub


Private Sub CaseLimitsRun()
'
'==============================================================================
'                                CaseLimitsRun
'------------------------------------------------------------------------------
' PURPOSE
'   The Limits sheet and the Limits view of the Reports sheet after a run
'   (#837): the netting sets of the typed case, each counterparty with the
'   limit that gives one status, the rows most critical first against the
'   EAD of Results, the summary, the lines on Checks, the Reports table and
'   cards, and the sheets empty after Clear outputs. 10 checks.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Limits
    Dim Reports    As Worksheet  'Reports
    Dim FirstRow   As Long       'First data row of Limits
    Dim Ead(1 To 5) As Double    'EAD of NS1 to NS5
    Dim Place      As Long       'Netting set
    Dim Ratios     As Variant    'Utilisation wanted for CP-B1, CP-B2, CP-B3, CP-N
    Dim Order      As String     'The IDs in the order of the rows
    Dim Detail     As String     'The first difference
    Dim Counts     As Variant    'The summary on the sheet

        TEST_CaseRunner.BeginCase "limits-run", "CRR", VALUATION, "EUR"
        SaveCounterparties
        BuildTypedSets
        ClearHistory
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG

    'The limits that give 50%, 90%, 110% and 150% of the EAD of NS1 to NS4, a limit of zero for CP-U, none for CP-C
        For Place = 1 To 5
            Ead(Place) = ToDbl(ResultRowOf("NS" & Place, RG_CRR)(1, RS_EAD), 0#)
        Next Place
        Ratios = Array(0.5, 0.9, 1.1, 1.5)
        For Place = 1 To 4
            TEST_CaseRunner.SetInputCell SH_CPTY, Place, CP_LIMIT, Ead(Place) / Ratios(Place - 1)
        Next Place
        TEST_CaseRunner.SetInputCell SH_CPTY, 6, CP_LIMIT, 0#
        Result = M_Main.RunSACCR_Silent()
        Set Sheet = GetSheet(SH_LIMITS)
        Set Reports = GetSheet(SH_REPORTS)
        FirstRow = OutputFirstRow(SH_LIMITS)

    'ESCALATION, BREACH, EARLY WARNING (a limit of zero first), OK, NO LIMIT
        For Place = 0 To 5
            Order = Order & IIf(Place > 0, ",", vbNullString) & SafeStr(TableCell(Sheet, FirstRow + Place, LM_ID).Value2)
        Next Place
        TEST_CaseRunner.ExpectTrue "rows", Left$(Result, 9) = "RESULT=OK" And Order = "CP-N,CP-B3,CP-U,CP-B2,CP-B1,CP-C" And _
            SafeStr(TableCell(Sheet, FirstRow + 6, LM_ID).Value2) = vbNullString And _
            SafeStr(TableCell(Sheet, FirstRow, LM_STATUS).Value2) = LS_ESCALATION And _
            SafeStr(TableCell(Sheet, FirstRow + 1, LM_STATUS).Value2) = LS_BREACH And _
            SafeStr(TableCell(Sheet, FirstRow + 2, LM_STATUS).Value2) = LS_EARLY And _
            SafeStr(TableCell(Sheet, FirstRow + 3, LM_STATUS).Value2) = LS_EARLY And _
            SafeStr(TableCell(Sheet, FirstRow + 4, LM_STATUS).Value2) = LS_OK And _
            SafeStr(TableCell(Sheet, FirstRow + 5, LM_STATUS).Value2) = LS_NO_LIMIT, Result & "; " & Order, CLASS_TAG

    'The figures are those of Results: EAD, utilisation and headroom
        TEST_CaseRunner.ExpectTrue "figures", _
            Near(ToDbl(TableCell(Sheet, FirstRow, LM_EAD).Value2, -1#), Ead(4)) And _
            Near(ToDbl(TableCell(Sheet, FirstRow, LM_UTILISATION).Value2, -1#), 1.5) And _
            Near(ToDbl(TableCell(Sheet, FirstRow + 1, LM_UTILISATION).Value2, -1#), 1.1) And _
            Near(ToDbl(TableCell(Sheet, FirstRow + 1, LM_HEADROOM).Value2, 0#), Ead(3) / 1.1 - Ead(3)) And _
            IsEmpty(TableCell(Sheet, FirstRow + 2, LM_UTILISATION).Value2) And _
            Near(ToDbl(TableCell(Sheet, FirstRow + 4, LM_EAD).Value2, -1#), Ead(1)) And _
            IsEmpty(TableCell(Sheet, FirstRow + 5, LM_LIMIT).Value2), _
            SafeStr(TableCell(Sheet, FirstRow, LM_UTILISATION).Value2), CLASS_TAG

    'The summary of the sheet: one counterparty each, two for EARLY WARNING; one netting set with no ID, one unknown
        Counts = Sheet.Range(NM_LM_COUNTS).Value2
        TEST_CaseRunner.ExpectTrue "summary", Counts(1, LM_SUM_OK) = 1 And Counts(1, LM_SUM_EARLY) = 2 And _
            Counts(1, LM_SUM_BREACH) = 1 And Counts(1, LM_SUM_ESCAL) = 1 And Counts(1, LM_SUM_NO_LIMIT) = 1 And _
            Counts(1, LM_SUM_INCOMPLETE) = 0 And Counts(1, LM_SUM_NO_ID) = 1 And Counts(1, LM_SUM_UNKNOWN) = 1 And _
            Near(ToDbl(Sheet.Range(NM_LM_AMOUNTS).Cells(1, LM_SUM_OK).Value2, -1#), Ead(1)), _
            "OK " & SafeStr(Counts(1, LM_SUM_OK)) & ", early " & SafeStr(Counts(1, LM_SUM_EARLY)), CLASS_TAG

    'The same findings on Checks, with their codes
        TEST_CaseRunner.ExpectChecksCode "checks-escalation", SEV_WARN, DIAG_LIMIT_ESCALATION, CLASS_TAG
        TEST_CaseRunner.ExpectChecksCode "checks-breach", SEV_WARN, DIAG_LIMIT_BREACH, CLASS_TAG
        TEST_CaseRunner.ExpectChecksCode "checks-early", SEV_INFO, DIAG_LIMIT_EARLY, CLASS_TAG
        TEST_CaseRunner.ExpectChecksCode "checks-zero", SEV_INFO, DIAG_LIMIT_ZERO, CLASS_TAG

    'The Reports view: the five counterparties with a limit, the most critical first, and its cards
        TEST_CaseRunner.ExpectTrue "reports", _
            SafeStr(Reports.Range(NM_LMR_RANKING).Cells(1, 3).Value2) = "CP-N" And _
            SafeStr(Reports.Range(NM_LMR_RANKING).Cells(1, 9).Value2) = LS_ESCALATION And _
            SafeStr(Reports.Range(NM_LMR_RANKING).Cells(5, 3).Value2) = "CP-B1" And _
            IsEmpty(Reports.Range(NM_LMR_RANKING).Cells(6, 1).Value2) And _
            Reports.Range(NM_LMR_SUMMARY).Cells(LM_SUM_ESCAL, 1).Value2 = 1 And _
            Reports.Range(NM_LMR_SUMMARY).Cells(LM_SUM_EARLY, 1).Value2 = 2 And _
            InStr(1, SafeStr(Reports.Range(NM_LMR_INFO).Value2), "All 5 counterparties with a limit are shown", _
                  vbBinaryCompare) > 0, SafeStr(Reports.Range(NM_LMR_INFO).Value2), CLASS_TAG

    'Clear outputs empties both
        Result = M_Main.ClearOutputs_Silent()
        TEST_CaseRunner.ExpectTrue "clear", Application.WorksheetFunction.CountA(Sheet.Range(NM_LM_COUNTS)) = 0 And _
            IsEmpty(TableCell(Sheet, FirstRow, LM_ID).Value2) And _
            SafeStr(Sheet.Range(LM_INFO_CELL).Value2) = OV_NO_RESULTS And _
            Application.WorksheetFunction.CountA(Reports.Range(NM_LMR_RANKING)) = 0 And _
            Application.WorksheetFunction.CountA(Reports.Range(NM_LMR_SUMMARY)) = 0 And _
            SafeStr(Reports.Range(NM_LMR_INFO).Value2) = OV_NO_RESULTS, Result, CLASS_TAG
        RestoreCounterparties

End Sub


Private Sub CaseNettingSetView()
'
'==============================================================================
'                             CaseNettingSetView
'------------------------------------------------------------------------------
' PURPOSE
'   The Netting set view of the Reports sheet (#838): the figures of an
'   unmargined set, of a margined set whose cap applies and of one whose
'   cap does not, each equal to the Results row; the counterparty filter
'   and the lists of the drop-downs; a selection that is unknown, of
'   another regime or of another counterparty; the previous periods of a
'   set with and without ResultsHistory rows; a selection written on the
'   protected sheet, which leaves the results current; and the view empty
'   after Clear outputs with the selection kept. 15 checks.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Reports
    Dim Cpty       As String     'The counterparty of the typed sets
    Dim Row2       As Variant    'Results row of NS2
    Dim Row3       As Variant    'Results row of NS3
    Dim Detail     As String     'The first difference
    Dim Previous   As Variant    'The previous periods table

        TEST_CaseRunner.BeginCase "netting-set-view", "CRR", VALUATION, "EUR"
        SaveCounterparties
        BuildTypedSets
        ClearHistory
        Cpty = "Test case " & "netting-set-view.crr"
    'NS2 margined with a threshold far above its exposure, so that the cap applies; NS3 margined without one
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_MARGINED, "Y"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_FREQ, 1
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_TH, 100000000#
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_MTA, 0#
        TEST_CaseRunner.SetInputCell SH_NS, 3, NS_MARGINED, "Y"
        TEST_CaseRunner.SetInputCell SH_NS, 3, NS_FREQ, 1
        TEST_CaseRunner.SetInputCell SH_NS, 3, NS_TH, 0#
        TEST_CaseRunner.SetInputCell SH_NS, 3, NS_MTA, 0#
    'NS4 under another counterparty name
        TEST_CaseRunner.SetInputCell SH_NS, 4, NS_CPTY, "Other fund"
    'NS8 under an ID that starts with TOTAL but is not reserved, which the engine accepts
        TEST_CaseRunner.SetInputCell SH_NS, 8, NS_ID, "TOTAL DESK"
        TEST_CaseRunner.SetInputCell SH_TRADES, 8, TR_NS, "TOTAL DESK"
        Set Sheet = GetSheet(SH_REPORTS)
        ChooseInView Sheet, vbNullString, vbNullString
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG
        CalculateNettingView Sheet

    'Nothing chosen: the number of netting sets of the CRR run, and no figure
        TEST_CaseRunner.ExpectTrue "nothing-chosen", _
            SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2) = "Select a netting set (8 in the CRR run)." And _
            ViewIsBlank(Sheet), SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), CLASS_TAG

    'An unmargined set: every figure of the Results row, no margin and no cap
        ChooseInView Sheet, vbNullString, "NS1"
        Detail = ViewMismatch(Sheet, ResultRowOf("NS1", RG_CRR))
        TEST_CaseRunner.ExpectTrue "unmargined", Len(Detail) = 0 And _
            SafeStr(Sheet.Range(NM_NV_MARGIN).Value2) = "Unmargined" And _
            SafeStr(Sheet.Range(NM_NV_CAP).Cells(3, 1).Value2) = "n/a" And _
            SafeStr(Sheet.Range(NM_NV_CAP).Cells(6, 1).Value2) = "n/a" And _
            Left$(SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), Len(Cpty) + 13) = "Counterparty " & Cpty, _
            Detail & "; " & SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), CLASS_TAG

    'A netting set whose ID starts with TOTAL is listed and shown; only the reserved IDs are not
        ChooseInView Sheet, vbNullString, "TOTAL DESK"
        Detail = ViewMismatch(Sheet, ResultRowOf("TOTAL DESK", RG_CRR))
        TEST_CaseRunner.ExpectTrue "total-prefix", Len(Detail) = 0 And _
            Left$(SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), Len(Cpty) + 13) = "Counterparty " & Cpty And _
            Left$(SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), 9) <> "Netting s", _
            Detail & "; " & SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), CLASS_TAG

    'A margined set whose cap applies: EAD is the cap, the margin status gives the MPOR
        ChooseInView Sheet, vbNullString, "NS2"
        Row2 = ResultRowOf("NS2", RG_CRR)
        Detail = ViewMismatch(Sheet, Row2)
        TEST_CaseRunner.ExpectTrue "margined-cap", Len(Detail) = 0 And _
            SafeStr(Row2(1, RS_CAP)) = "Y" And _
            SafeStr(Sheet.Range(NM_NV_CAP).Cells(6, 1).Value2) = "Yes" And _
            Near(ToDbl(Row2(1, RS_EAD), -1#), ToDbl(Row2(1, NV_RS_CAP_AMOUNT), -2#)) And _
            SafeStr(Sheet.Range(NM_NV_MARGIN).Value2) = "Margined, MPOR " & SafeStr(Row2(1, NV_RS_MPOR)) & " business days", _
            Detail & "; cap " & SafeStr(Row2(1, RS_CAP)) & "; " & SafeStr(Sheet.Range(NM_NV_MARGIN).Value2), CLASS_TAG

    'A margined set whose cap does not apply: EAD is the margined basis
        ChooseInView Sheet, vbNullString, "NS3"
        Row3 = ResultRowOf("NS3", RG_CRR)
        Detail = ViewMismatch(Sheet, Row3)
        TEST_CaseRunner.ExpectTrue "margined-no-cap", Len(Detail) = 0 And _
            SafeStr(Row3(1, RS_CAP)) = "N" And _
            SafeStr(Sheet.Range(NM_NV_CAP).Cells(6, 1).Value2) = "No" And _
            Near(ToDbl(Row3(1, RS_EAD), -1#), ToDbl(Row3(1, NV_RS_EAD_MARGINED), -2#)), _
            Detail & "; cap " & SafeStr(Row3(1, RS_CAP)), CLASS_TAG

    'The counterparty filter: the drop-down lists, then the netting sets of the counterparty
        ChooseInView Sheet, "Other fund", vbNullString
        TEST_CaseRunner.ExpectTrue "filter", _
            ListText(NM_NV_COUNTERPARTIES) = "Other fund|" & Cpty And _
            ListText(NM_NV_NETTINGSETS) = "NS4" And _
            SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2) = "Select a netting set of Other fund (1).", _
            ListText(NM_NV_COUNTERPARTIES) & "; " & ListText(NM_NV_NETTINGSETS) & "; " & _
            SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), CLASS_TAG

    'A netting set of another counterparty is refused, the one of the counterparty is shown
        ChooseInView Sheet, "Other fund", "NS1"
        Detail = SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2)
        ChooseInView Sheet, "Other fund", "NS4"
        TEST_CaseRunner.ExpectTrue "filter-mismatch", _
            Detail = "Netting set NS1 is not a netting set of Other fund in the CRR run." And _
            Len(ViewMismatch(Sheet, ResultRowOf("NS4", RG_CRR))) = 0 And _
            SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2) = "Counterparty Other fund   |   CRR   |   VALID", _
            Detail & "; " & SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), CLASS_TAG

    'Unknown selections: an ID that is not in the run, one of the BCBS regime, a counterparty with no netting set
        ChooseInView Sheet, vbNullString, "NOPE"
        Detail = SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2) & "|" & IIf(ViewIsBlank(Sheet), "blank", "figures")
        ChooseInView Sheet, vbNullString, "NS9"
        Detail = Detail & "|" & SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2) & "|" & IIf(ViewIsBlank(Sheet), "blank", "figures")
        ChooseInView Sheet, "Nobody", vbNullString
        Detail = Detail & "|" & SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2)
        TEST_CaseRunner.ExpectTrue "unknown", Detail = _
            "Netting set NOPE is not a netting set of the CRR run.|blank|" & _
            "Netting set NS9 is not a netting set of the CRR run.|blank|" & _
            "Counterparty Nobody has no netting set in the CRR run.", Detail, CLASS_TAG

    'ResultsHistory: two CRR periods of NS1 before the run, one BCBS and one after it, which are not listed
        AddDetailRow 1, CDbl(DateSerial(2026, 6, 30)), RG_CRR, "NS1", CP_CATEGORY_BANK, "Y", 100#, 200#, 300#
        AddDetailRow 2, CDbl(DateSerial(2026, 3, 31)), RG_CRR, "NS1", CP_CATEGORY_BANK, "Y", 40#, 60#, 100#
        AddDetailRow 3, CDbl(DateSerial(2026, 8, 31)), RG_BCBS, "NS1", CP_CATEGORY_BANK, "Y", 5#, 5#, 10#
        AddDetailRow 4, CDbl(DateSerial(2026, 12, 31)), RG_CRR, "NS1", CP_CATEGORY_BANK, "Y", 7#, 7#, 14#
        ChooseInView Sheet, vbNullString, "NS1"
        Previous = Sheet.Range(NM_NV_PREVIOUS).Value2
        TEST_CaseRunner.ExpectTrue "history", _
            ToDbl(Previous(1, 1), -1#) = CDbl(DateSerial(2026, 6, 30)) And Near(ToDbl(Previous(1, 2), -1#), 300#) And _
            Near(ToDbl(Previous(1, 3), -1#), 100#) And Near(ToDbl(Previous(1, 4), -1#), 200#) And _
            ToDbl(Previous(2, 1), -1#) = CDbl(DateSerial(2026, 3, 31)) And Near(ToDbl(Previous(2, 2), -1#), 100#) And _
            Len(SafeStr(Previous(3, 1))) = 0 And Len(SafeStr(Previous(5, 4))) = 0 And _
            SafeStr(Sheet.Range(NM_NV_PREVIOUS_NOTE).Value2) = "Source: ResultsHistory, CRR.", _
            SafeStr(Previous(1, 1)) & "; " & SafeStr(Previous(2, 1)) & "; " & SafeStr(Previous(3, 1)), CLASS_TAG

    'A set with no row on ResultsHistory shows no period and says so
        ChooseInView Sheet, vbNullString, "NS2"
        Previous = Sheet.Range(NM_NV_PREVIOUS).Value2
        TEST_CaseRunner.ExpectTrue "no-history", Len(SafeStr(Previous(1, 1))) = 0 And _
            Len(SafeStr(Previous(1, 2))) = 0 And _
            SafeStr(Sheet.Range(NM_NV_PREVIOUS_NOTE).Value2) = "No earlier CRR period of it is recorded.", _
            SafeStr(Sheet.Range(NM_NV_PREVIOUS_NOTE).Value2), CLASS_TAG
        ClearHistory

    'The sheet is protected, with the two selection cells unlocked and a cell of the view locked (a macro can write
    'a locked cell, so the lock is read, not tried)
        TEST_CaseRunner.ExpectTrue "protected", Sheet.ProtectContents And _
            Sheet.Range(NM_NV_MESSAGE).Locked And Sheet.Range(NM_NV_CALCULATION).Locked And _
            Not Sheet.Range(NM_NV_COUNTERPARTY).Locked And Not Sheet.Range(NM_NV_ID).Locked, _
            "protected " & CStr(Sheet.ProtectContents) & ", message locked " & CStr(Sheet.Range(NM_NV_MESSAGE).Locked), CLASS_TAG

    'A selection does not change the inputs: the status stays current, as that of the Overview
        Sheet.Range(NV_STATUS_CELL).Calculate
        Sheet.Range(OV_STATUS_CELL).Calculate
        TEST_CaseRunner.ExpectTrue "status-current", _
            Left$(SafeStr(Sheet.Range(NV_STATUS_CELL).Value), 16) = "Inputs unchanged" And _
            Left$(SafeStr(Sheet.Range(OV_STATUS_CELL).Value), 16) = "Inputs unchanged", _
            SafeStr(Sheet.Range(NV_STATUS_CELL).Value), CLASS_TAG

    'Clear outputs empties the view and keeps the selection
        ChooseInView Sheet, "Other fund", "NS4"
        Result = M_Main.ClearOutputs_Silent()
        CalculateNettingView Sheet
        TEST_CaseRunner.ExpectTrue "clear", ViewIsBlank(Sheet) And _
            SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2) = OV_NO_RESULTS And _
            SafeStr(Sheet.Range(NM_NV_INFO).Value2) = OV_NO_RESULTS And _
            SafeStr(Sheet.Range(NM_NV_COUNTERPARTY).Value2) = "Other fund" And _
            SafeStr(Sheet.Range(NM_NV_ID).Value2) = "NS4", Result & "; " & SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), CLASS_TAG

    'A new run shows the kept selection again
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "rerun", Left$(Result, 9) = "RESULT=OK" And _
            Len(ViewMismatch(Sheet, ResultRowOf("NS4", RG_CRR))) = 0 And _
            SafeStr(Sheet.Range(NM_NV_ID).Value2) = "NS4", Result & "; " & SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), CLASS_TAG
        ChooseInView Sheet, vbNullString, vbNullString
        ClearHistory
        RestoreCounterparties

End Sub


Private Sub CaseViewSequence()
'
'==============================================================================
'                              CaseViewSequence
'------------------------------------------------------------------------------
' PURPOSE
'   The views of the Reports sheet as one piece (#839), on the demonstration
'   portfolio with a recorded earlier period, so that the five views hold
'   figures: from the Limits view, the clicks Overview, Top 10, Netting
'   set, Counterparty type, Limits and Overview, each followed by a
'   repeated click. After each click the view is shown with its columns,
'   widths, shapes and tab, the bar is in place, the navigation bar is in
'   column A with links to sheets that exist, no chart leaves its block or
'   overlaps another, and no figure of any view has changed; a repeated
'   click changes nothing and keeps the selection. 15 checks.
'
' UPDATED
'   2026-12-20
'==============================================================================
'
    Dim Result     As String     'Result line of a call
    Dim Sheet      As Worksheet  'Reports
    Dim StartSheet As Object     'The sheet active before the case
    Dim Regime     As String     'Regime of the Overview
    Dim Snapshot   As String     'Every figure of the five views after the runs
    Dim Clicks     As Variant    'The views clicked, in order
    Dim ClickIndex As Long       'Each click
    Dim View       As String     'The view clicked
    Dim Detail     As String     'The first difference
    Dim Before     As String     'The selection before a repeated click

        TEST_CaseRunner.BeginCase "views-sequence", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        ClearHistory
        Set StartSheet = ActiveSheet
        Set Sheet = GetSheet(SH_REPORTS)
        ChooseInView Sheet, vbNullString, vbNullString

    'A run recorded, moved a quarter back, and a second run: every view compares a previous period
        Result = M_Main.RunSACCR_Silent()
        Detail = M_Main.RecordRun_Silent(True)
        MoveHistory 3
        Result = M_Main.RunSACCR_Silent()
        Regime = OverviewRegime()
        ChooseInView Sheet, vbNullString, LargestSet(Regime)
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK" And _
            Left$(Detail, 16) = "RESULT=RECORDED;" And Len(Regime) > 0, Result & "; " & Detail, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "filled", Len(FilledDetail(Sheet)) = 0, FilledDetail(Sheet), CLASS_TAG
        Snapshot = BlocksText(Sheet)

    'From the Limits view, each click and its repeat
        Sheet.Activate
        Result = M_Main.ShowReportView_Silent("Limits")
        Clicks = Split("Overview|Top10|NettingSet|CounterpartyType|Limits|Overview", "|")
        For ClickIndex = LBound(Clicks) To UBound(Clicks)
            View = Clicks(ClickIndex)
            Result = M_Main.ShowReportView_Silent(View)
            Detail = ClickDetail(Sheet, View, Result, "RESULT=SHOWN; view=" & View, Snapshot)
            If Len(Detail) = 0 And ActiveCell.Address <> Sheet.Range(REPORT_BLOCK_PREFIX & View).Cells(1, 1).Address Then
                Detail = "selection " & ActiveCell.Address
            End If
            TEST_CaseRunner.ExpectTrue "click-" & (ClickIndex + 1) & "-" & LCase$(View), Len(Detail) = 0, Detail, CLASS_TAG
        'The repeated click keeps the selection the user moved
            Sheet.Range(REPORT_BLOCK_PREFIX & View).Cells(3, 2).Select
            Before = ActiveCell.Address
            Result = M_Main.ShowReportView_Silent(View)
            Detail = ClickDetail(Sheet, View, Result, "RESULT=UNCHANGED; view=" & View, Snapshot)
            If Len(Detail) = 0 And ActiveCell.Address <> Before Then Detail = "selection moved to " & ActiveCell.Address
            TEST_CaseRunner.ExpectTrue "repeat-" & (ClickIndex + 1) & "-" & LCase$(View), Len(Detail) = 0, Detail, CLASS_TAG
        Next ClickIndex

    'The sheet is still protected, and the template's view is put back
        TEST_CaseRunner.ExpectTrue "protected", Sheet.ProtectContents And M_Main.ReportViewShown() = "Overview", _
            "protected " & CStr(Sheet.ProtectContents) & ", view " & M_Main.ReportViewShown(), CLASS_TAG
        StartSheet.Activate
        ChooseInView Sheet, vbNullString, vbNullString
        ClearHistory

End Sub


Private Sub CaseViewReconcile()
'
'==============================================================================
'                              CaseViewReconcile
'------------------------------------------------------------------------------
' PURPOSE
'   The figures of the views agree with one another (#839), on the
'   demonstration portfolio, in the regime of the Overview: the Overview
'   against the TOTAL row of Results; the counterparty types, and the Top
'   10 with the other counterparties and the netting sets not ranked,
'   against the Overview; the summary and the ranking of the Limits view
'   against the Limits sheet, whose amounts add up to the Overview's EAD;
'   the Netting set view of the largest netting set against its Results
'   row. The same reconciliations run on the pseudo-real portfolio in
'   RunAtScale. 8 checks.
'
' UPDATED
'   2026-12-20
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Reports
    Dim ReconNames As Variant    'The reconciliations
    Dim Index      As Long       'Each of them
    Dim Detail     As String     'Its first difference

        TEST_CaseRunner.BeginCase "views-reconcile", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        ClearHistory
        Set Sheet = GetSheet(SH_REPORTS)
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK" And Len(OverviewRegime()) > 0, Result, CLASS_TAG
        ReconNames = Split(RECONCILIATIONS, "|")
        For Index = LBound(ReconNames) To UBound(ReconNames)
            Detail = ReconcileDetail(Sheet, CStr(ReconNames(Index)))
            TEST_CaseRunner.ExpectTrue CStr(ReconNames(Index)), Len(Detail) = 0, Detail, CLASS_TAG
        Next Index
        ChooseInView Sheet, vbNullString, vbNullString

End Sub


Private Sub CaseViewEverySet( _
    ByVal Regime As String)
'
'==============================================================================
'                              CaseViewEverySet
'------------------------------------------------------------------------------
' PURPOSE
'   The Netting set view of every VALID netting set of the demonstration
'   portfolio equals its Results row (#838), in the default regime set on
'   Params, which the Overview and the view follow: each set is
'   selected in turn and compared by ViewMismatch, the add-on of each
'   asset class and its share, the margin and cap table and the six steps
'   of the calculation. CaseViewReconcile compares the largest set only.
'   2 checks: the run, and every set with the first difference found.
'
' UPDATED
'   2026-12-28
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Reports
    Dim SetIds     As Collection 'The VALID netting sets of the regime
    Dim SetId      As Variant    'Each of them
    Dim Detail     As String     'The first difference

        TEST_CaseRunner.BeginCase "views-every-set", Regime, VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        TEST_CaseRunner.SetParameter PRM_REGIME, Regime
        ClearHistory
        Set Sheet = GetSheet(SH_REPORTS)
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK" And OverviewRegime() = Regime, _
            Result & "; Overview regime " & OverviewRegime(), CLASS_TAG
        Set SetIds = ValidSets(Regime)
        If SetIds.Count = 0 Then Detail = "no VALID " & Regime & " netting set"
        For Each SetId In SetIds
            ChooseInView Sheet, vbNullString, CStr(SetId)
            Detail = ViewMismatch(Sheet, ResultRowOf(UTxt(SetId), Regime))
            If Len(Detail) > 0 Then
                Detail = CStr(SetId) & ": " & Detail
                Exit For
            End If
        Next SetId
        TEST_CaseRunner.ExpectTrue "every-set", Len(Detail) = 0, _
            IIf(Len(Detail) = 0, SetIds.Count & " netting sets", Detail), CLASS_TAG
        ChooseInView Sheet, vbNullString, vbNullString

End Sub


Private Sub CaseViewEmpty()
'
'==============================================================================
'                                CaseViewEmpty
'------------------------------------------------------------------------------
' PURPOSE
'   Each view states what is missing and shows no simulated figure (#839),
'   after a run of the demonstration portfolio with Counterparties,
'   RunHistory and ResultsHistory empty and no netting set chosen: the
'   Overview has no previous period and no trend, every netting set of the
'   Counterparty type view is not classified, the Top 10 ranks nobody,
'   the Limits view has no counterparty with a limit and the Limits sheet
'   no row, and the Netting set view asks for a netting set. Then, with
'   the counterparties back but no limit, the Limits view says that no
'   counterparty has a limit. 8 checks.
'
' UPDATED
'   2026-12-20
'==============================================================================
'
    Dim Result     As String     'Result line of the run
    Dim Sheet      As Worksheet  'Reports
    Dim Figures    As Range      'Reports_CounterpartyTypeFigures
    Dim Summary    As Range      'Reports_Top10Summary
    Dim Place      As Long       'Row of a table
    Dim Filled     As Boolean    'A category row holds a figure other than zero
    Dim Info       As String     'The line under the title of the Limits view
    Dim Counts     As Variant    'The summary of the Limits sheet

        TEST_CaseRunner.BeginCase "views-empty", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        SaveCounterparties
        CounterpartyRows().ClearContents
        ClearHistory
        Set Sheet = GetSheet(SH_REPORTS)
        ChooseInView Sheet, vbNullString, vbNullString
        Result = M_Main.RunSACCR_Silent()
        CalculateNettingView Sheet
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG

    'Overview: the current figures, no previous period and no trend
        TEST_CaseRunner.ExpectTrue "overview", _
            SafeStr(Sheet.Range(NM_OV_NOTE).Value2) = "No earlier CRR run is recorded on RunHistory: " & _
                "no change and no trend are shown." And _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_OV_FIGURES).Columns(2)) = 0 And _
            Len(FiguresDetail(TotalFigures(RG_CRR), 1)) = 0 And RowsEmpty(2), _
            SafeStr(Sheet.Range(NM_OV_NOTE).Value2) & "; " & PointText(2), CLASS_TAG

    'Counterparty type: every netting set not classified, no category row filled, no previous EAD
        Set Figures = Sheet.Range(NM_CT_FIGURES)
        For Place = CT_ROW_BANK To CT_ROW_BROKER
            If ToDbl(Figures.Cells(Place, 3).Value2, 0#) <> 0# Then Filled = True
        Next Place
        TEST_CaseRunner.ExpectTrue "counterparty-type", Not Filled And _
            InStr(1, SafeStr(Sheet.Range(NM_CT_COVERAGE).Value2), " not classified: ", vbBinaryCompare) > 0 And _
            Near(ToDbl(Figures.Cells(CT_ROW_UNCLASSIFIED, 3).Value2, -1#), ToDbl(Figures.Cells(CT_ROW_TOTAL, 3).Value2, -2#)) And _
            SafeStr(Sheet.Range(NM_CT_PREVIOUS).Value2) = CT_PREVIOUS_LABEL And _
            Application.WorksheetFunction.CountA(Figures.Columns(5)) = 0 And _
            SafeStr(Sheet.Range(NM_CT_NOTE).Value2) = "No earlier CRR run is recorded on RunHistory: no change is shown.", _
            SafeStr(Sheet.Range(NM_CT_COVERAGE).Value2) & "; " & SafeStr(Sheet.Range(NM_CT_NOTE).Value2), CLASS_TAG

    'Top 10: nobody ranked, every netting set unranked, no previous EAD and rank
        Set Summary = Sheet.Range(NM_T10_SUMMARY)
        TEST_CaseRunner.ExpectTrue "top10", _
            InStr(1, SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2), _
                "No netting set names a counterparty on Counterparties: none is ranked.", vbBinaryCompare) = 1 And _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_T10_RANKING)) = 0 And _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_T10_CHANGES)) = 0 And _
            Near(ToDbl(Summary.Cells(T10_SUM_UNRANKED, 1).Value2, -1#), ToDbl(Summary.Cells(T10_SUM_TOTAL, 1).Value2, -2#)) And _
            SafeStr(Sheet.Range(NM_T10_NOTE).Value2) = "No earlier CRR run is recorded on RunHistory: " & _
                "no previous EAD and rank are shown.", _
            SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2) & "; " & SafeStr(Sheet.Range(NM_T10_NOTE).Value2), CLASS_TAG

    'Limits: no counterparty, no status, the Limits sheet without a row
        Info = SafeStr(Sheet.Range(NM_LMR_INFO).Value2)
        Counts = GetSheet(SH_LIMITS).Range(NM_LM_COUNTS).Value2
        Filled = False
        For Place = LM_SUM_OK To LM_SUM_INCOMPLETE
            If ToDbl(Counts(1, Place), 0#) <> 0# Then Filled = True
        Next Place
        TEST_CaseRunner.ExpectTrue "limits", Not Filled And _
            InStr(1, Info, "No counterparty has a limit with a status.", vbBinaryCompare) > 0 And _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_LMR_RANKING)) = 0 And _
            IsEmpty(TableCell(GetSheet(SH_LIMITS), OutputFirstRow(SH_LIMITS), LM_ID).Value2), Info, CLASS_TAG

    'Netting set: nothing chosen, nothing shown
        TEST_CaseRunner.ExpectTrue "netting-set", _
            Left$(SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), 21) = "Select a netting set " And ViewIsBlank(Sheet), _
            SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2), CLASS_TAG

    'The counterparties back without their limits: each has the status NO LIMIT, none is in the view
        CounterpartyRows().Value2 = mSavedCpty
        CounterpartyRows().Columns(CP_LIMIT).ClearContents
        Result = M_Main.RunSACCR_Silent()
        Info = SafeStr(Sheet.Range(NM_LMR_INFO).Value2)
        Counts = GetSheet(SH_LIMITS).Range(NM_LM_COUNTS).Value2
        TEST_CaseRunner.ExpectTrue "no-limit", Left$(Result, 9) = "RESULT=OK" And _
            InStr(1, Info, "No counterparty has a limit with a status.", vbBinaryCompare) > 0 And _
            ToDbl(Counts(1, LM_SUM_NO_LIMIT), 0#) > 0# And ToDbl(Counts(1, LM_SUM_OK), -1#) = 0# And _
            Application.WorksheetFunction.CountA(Sheet.Range(NM_LMR_RANKING)) = 0, _
            Result & "; " & Info, CLASS_TAG

    'The other views are as with the counterparties of the demonstration
        TEST_CaseRunner.ExpectTrue "restored", _
            InStr(1, SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2), "none is ranked", vbBinaryCompare) = 0, _
            SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2), CLASS_TAG
        RestoreCounterparties

End Sub


Private Sub ChooseInView( _
    ByVal Sheet As Worksheet, _
    ByVal Cpty As String, _
    ByVal SetId As String)
'
'==============================================================================
' PURPOSE
'   Write the two selection cells of the Netting set view, the only cells a
'   user fills on the protected Reports sheet (#838), empty for a blank
'   text, and recalculate the view as automatic calculation would.
'==============================================================================
'
        WriteSelection Sheet.Range(NM_NV_COUNTERPARTY), Cpty
        WriteSelection Sheet.Range(NM_NV_ID), SetId
        CalculateNettingView Sheet

End Sub


Private Sub WriteSelection( _
    ByVal Target As Range, _
    ByVal Text As String)
'
'==============================================================================
' PURPOSE
'   Write a selection cell, or empty it for a blank text (#838); the cell is
'   the first of a merged area, which is emptied whole.
'==============================================================================
'
        If Len(Text) = 0 Then
            Target.MergeArea.ClearContents
        Else
            Target.Value2 = Text
        End If

End Sub


Private Sub CalculateNettingView( _
    ByVal Sheet As Worksheet)
'
'==============================================================================
' PURPOSE
'   Recalculate the helper on Lists and the Netting set view, as the run
'   does in manual calculation (#838).
'==============================================================================
'
        GetSheet(SH_LISTS).Calculate
        Sheet.Range(REPORT_BLOCK_PREFIX & "NettingSet").Calculate

End Sub


Private Function ViewIsBlank( _
    ByVal Sheet As Worksheet) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when no figure of the Netting set view is shown: the add-on, margin
'   and cap, previous periods and calculation tables hold only "" (#838).
'==============================================================================
'
    Dim Tables     As Variant    'The tables
    Dim TableName  As Variant    'A table's name
    Dim Cell       As Range      'A cell of it
        Tables = Array(NM_NV_ADDON, NM_NV_CAP, NM_NV_PREVIOUS, NM_NV_CALCULATION, NM_NV_MARGIN)
        For Each TableName In Tables
            For Each Cell In Sheet.Range(CStr(TableName)).Cells
                If Len(SafeStr(Cell.Value2)) > 0 Then Exit Function
            Next Cell
        Next TableName
        ViewIsBlank = True

End Function


Private Function ViewMismatch( _
    ByVal Sheet As Worksheet, _
    ByVal ResultRow As Variant) _
    As String
'
'==============================================================================
' PURPOSE
'   The first figure of the Netting set view that differs from the Results
'   row of the selected netting set, or an empty text (#838): the add-on
'   of each asset class and its share, the figures of the margin and cap
'   table, and the six steps of the calculation with the engine's output
'   and a difference of nothing.
'==============================================================================
'
    Dim Addon      As Variant    'The add-on table
    Dim Cap        As Variant    'The margin and cap table
    Dim Steps      As Variant    'The calculation table
    Dim Engine     As Variant    'The columns of Results of the six steps
    Dim Index      As Long       'Row of a table
    Dim Amount     As Double     'A figure of Results
        If IsEmpty(ResultRow) Then
            ViewMismatch = "no Results row"
            Exit Function
        End If
        Addon = Sheet.Range(NM_NV_ADDON).Value2
        For Index = 1 To NV_CLASSES
            Amount = ToDbl(ResultRow(1, RS_ADDON_IR + Index - 1), 0#)
            If Not Near(ToDbl(Addon(Index, 1), -1#), Amount) Then
                ViewMismatch = "add-on " & Index & ": " & SafeStr(Addon(Index, 1)) & " against " & CStr(Amount)
                Exit Function
            End If
            If ToDbl(ResultRow(1, RS_ADDON), 0#) <> 0# Then
                If Not Near(ToDbl(Addon(Index, 2), -1#), Amount / ToDbl(ResultRow(1, RS_ADDON), 0#)) Then
                    ViewMismatch = "share " & Index & ": " & SafeStr(Addon(Index, 2))
                    Exit Function
                End If
            End If
        Next Index
        Cap = Sheet.Range(NM_NV_CAP).Value2
        If Not Near(ToDbl(Cap(1, 1), -1E+300), ToDbl(ResultRow(1, RS_V), 0#)) Or _
           Not Near(ToDbl(Cap(2, 1), -1E+300), ToDbl(ResultRow(1, NV_RS_COLLATERAL), 0#)) Then
            ViewMismatch = "V or C: " & SafeStr(Cap(1, 1)) & ", " & SafeStr(Cap(2, 1))
            Exit Function
        End If
        If SafeStr(ResultRow(1, RS_MARGINED)) = "Y" Then
            If Not Near(ToDbl(Cap(3, 1), -1#), ToDbl(ResultRow(1, NV_RS_MPOR), 0#)) Or _
               Not Near(ToDbl(Cap(4, 1), -1#), ToDbl(ResultRow(1, NV_RS_EAD_MARGINED), 0#)) Or _
               Not Near(ToDbl(Cap(5, 1), -1#), ToDbl(ResultRow(1, NV_RS_CAP_AMOUNT), 0#)) Then
                ViewMismatch = "margin and cap: " & SafeStr(Cap(3, 1)) & ", " & SafeStr(Cap(4, 1)) & ", " & SafeStr(Cap(5, 1))
                Exit Function
            End If
        End If
        Engine = Array(RS_RC, RS_ADDON, RS_MULT, RS_PFE, NV_RS_ALPHA, RS_EAD)
        Steps = Sheet.Range(NM_NV_CALCULATION).Value2
        For Index = 1 To NV_STEPS
            Amount = ToDbl(ResultRow(1, Engine(Index - 1)), 0#)
            If Not Near(ToDbl(Steps(Index, 2), -1#), Amount) Or Not Near(ToDbl(Steps(Index, 1), -1#), Amount) Or _
               Abs(ToDbl(Steps(Index, 3), 1#)) >= 0.005 Then
                ViewMismatch = "step " & Index & ": " & SafeStr(Steps(Index, 1)) & ", " & SafeStr(Steps(Index, 2)) & _
                               ", " & SafeStr(Steps(Index, 3)) & " against " & CStr(Amount)
                Exit Function
            End If
        Next Index
        If Left$(SafeStr(Sheet.Range(NM_NV_BAND).Value2), 41) <> "The figures above reproduce the engine's " Then
            ViewMismatch = "band: " & SafeStr(Sheet.Range(NM_NV_BAND).Value2)
        End If

End Function


Private Function ListText( _
    ByVal ListName As String) _
    As String
'
'==============================================================================
' PURPOSE
'   The entries of a drop-down list of the Netting set view (#838), joined
'   by "|": the cells of its dynamic name that are not empty. The name is
'   evaluated, as the drop-down does: RefersToRange refuses a name whose
'   formula is not a plain range.
'==============================================================================
'
    Dim Entries    As Variant    'The range the name gives
    Dim Cell       As Range      'A cell of the list
        Set Entries = GetSheet(SH_LISTS).Evaluate(ListName)
        For Each Cell In Entries.Cells
            If Len(SafeStr(Cell.Value2)) > 0 Then ListText = ListText & IIf(Len(ListText) > 0, "|", vbNullString) & SafeStr(Cell.Value2)
        Next Cell

End Function


Private Sub AddLimitSet( _
    ByRef Keys() As String, _
    ByRef Valid() As Boolean, _
    ByRef Amounts() As Double, _
    ByRef Count As Long, _
    ByVal Key As String, _
    ByVal IsValid As Boolean, _
    ByVal Amount As Double)
'
'==============================================================================
' PURPOSE
'   Add a netting set to the arrays CORE_Reports.LimitsFigures reads (#837).
'==============================================================================
'
        Count = Count + 1
        Keys(Count) = Key
        Valid(Count) = IsValid
        Amounts(Count) = Amount

End Sub


Private Function LimitRowOf( _
    ByVal Table As Variant, _
    ByVal RowCount As Long, _
    ByVal CptyId As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   The row of a counterparty in the rows LimitsFigures returned; 0 when
'   it is not listed.
'==============================================================================
'
    Dim RowIndex   As Long    'Row of Table
        For RowIndex = 1 To RowCount
            If SafeStr(Table(RowIndex, LM_ID)) = CptyId Then
                LimitRowOf = RowIndex
                Exit Function
            End If
        Next RowIndex

End Function


'
'------------------------------------------------------------------------------
'
'                                AT SCALE
'
'------------------------------------------------------------------------------
'

Public Function RunAtScale( _
    ByVal DataFolder As String) _
    As String
'
'==============================================================================
'                                 RunAtScale
'------------------------------------------------------------------------------
' PURPOSE
'   The Reports sheet at bank scale (#839): load the pseudo-real portfolio
'   of examples\pseudo-real (counterparties, netting sets and trades
'   through the staging sheets, the bank's figures, RunHistory and
'   ResultsHistory), run it, check the reconciliations of the views and
'   time each view switch of the click sequence of CaseViewSequence.
'
' WHY THIS EXISTS
'   The suites run on the small demonstration portfolio; the views must
'   also hold, and switch in a usable time, on a portfolio of a bank's
'   size. The timings depend on the machine, so the quick check on the
'   self-hosted runner records them.
'
' INPUTS
'   DataFolder
'     The folder of the eight K-SACCR_*_example.csv files
'
' RETURNS
'   "RESULT=PASS; reconciliations=R; switches=S; slowest_switch_seconds=X;
'   failures=F" when every step loaded, Validate inputs and the run
'   completed with no reference line on Checks, every reconciliation held,
'   every click showed its view and every repeat left it, and Excel's
'   calculation, screen updating and events are as before;
'   "RESULT=FAIL; ..." otherwise; "RESULT=REFUSED; reason=..." when a file
'   is missing, before anything is changed.
'
' BEHAVIOR
'   - Prints, through TEST_Suite.Say, a STEP line for each load, Validate
'     inputs and the run with its result and seconds, a CHECKS line after
'     Validate inputs and after the run with the count of each reference
'     code and of each severity on Checks (#864, #916), a SCALE line with
'     the counts of the run, a BANK line per reconciliation with the bank's
'     figures with the rows of each result (#916), a RECON line per
'     reconciliation of the views, a SWITCH line
'     per click with the seconds of the click and of its repeat, and the
'     RESULT line
'   - The pseudo-real files hold together: the Python reference of the
'     CSV contract finds no orphan and no unreferenced row in them
'     (tools/test_example_portfolio.py), so a reference line on Checks is
'     a failure
'   - Replaces the inputs, the bank figures and the histories of the
'     workbook, and leaves the largest netting set chosen on the Netting
'     set view, for the picture the quick check takes of it: it is meant
'     for the workbook of a quick check, which is closed without saving
'
' ERROR POLICY
'   An error stops the steps; it is counted as a failure and printed in a
'   FAILURE line, and Excel's state is still compared.
'
' DEPENDENCIES
'   M_Main's silent imports, ValidateStaging_Silent, CommitStaging_Silent,
'   ValidateInputs_Silent, RunSACCR_Silent and ShowReportView_Silent;
'   ChecksLine, BankLine, ReconcileDetail and ClickDetail; TEST_Suite.Say.
'
' NOTES
'   TEST_Suite.ReportsAtScale calls it into reports-scale.log, and
'   tools\Verify-SACCR-Branch.ps1 -Quick calls that after the sheet review.
'
' UPDATED
'   2026-12-26
'==============================================================================
'
    Dim Base        As String     'DataFolder with one path separator at its end
    Dim Steps       As Variant    'Kind|file|macro|expected start of the result
    Dim StepIndex   As Long       'Each step
    Dim Parts       As Variant    'Its fields
    Dim Result      As String     'What a macro returned
    Dim Started     As Double     'Timer at the start of a step
    Dim Seconds     As Double     'Seconds a step took
    Dim Failures    As Long       'Steps, reconciliations and switches that failed
    Dim Sheet       As Worksheet  'Reports
    Dim ReconNames  As Variant    'The reconciliations
    Dim Detail      As String     'A first difference
    Dim Clicks      As Variant    'The views clicked
    Dim ClickIndex  As Long       'Each click
    Dim View        As String     'The view clicked
    Dim Snapshot    As String     'Every figure of the views before the clicks
    Dim Repeat      As Double     'Seconds of the repeated click
    Dim Slowest     As Double     'The slowest click
    Dim Switches    As Long       'Clicks made
    Dim Checked     As Long       'Reconciliations made
    Dim ChecksText  As String     'A CHECKS line
    Dim SavedCalc   As Long       'Application.Calculation before
    Dim SavedScreen As Boolean    'Application.ScreenUpdating before
    Dim SavedEvents As Boolean    'Application.EnableEvents before

    'Refuse a folder without the eight files, before anything is changed
        Base = DataFolder
        If Right$(Base, 1) <> Application.PathSeparator Then Base = Base & Application.PathSeparator
        For Each Parts In Split(SCALE_FILES, "|")
            If Len(Dir$(Base & "K-SACCR_" & Parts & "_example.csv")) = 0 Then
                RunAtScale = "RESULT=REFUSED; reason=missing K-SACCR_" & Parts & "_example.csv in " & DataFolder
                TEST_Suite.Say RunAtScale
                Exit Function
            End If
        Next Parts
        SavedCalc = Application.Calculation
        SavedScreen = Application.ScreenUpdating
        SavedEvents = Application.EnableEvents
        On Error GoTo Failed

    'Load every file and run, timing each step
        Steps = Array("Counterparties|ImportBankCsv|RESULT=LOADED;", "NettingSets|ImportCsv|RESULT=LOADED;", _
                      "Trades|ImportCsv|RESULT=LOADED;", "|ValidateStaging|RESULT=VALID;", _
                      "|CommitStaging|RESULT=COMMITTED;", "BankNettingSets|ImportBankCsv|RESULT=LOADED;", _
                      "BankTrades|ImportBankCsv|RESULT=LOADED;", "RunHistory|ImportRunHistory|RESULT=LOADED;", _
                      "ResultsHistory|ImportResultsHistory|RESULT=LOADED;", "|ValidateInputs|RESULT=OK;", _
                      "|RunSACCR|RESULT=OK;")
        For StepIndex = LBound(Steps) To UBound(Steps)
            Parts = Split(Steps(StepIndex), "|")
            Started = Timer
            Select Case Parts(1)
                Case "ImportBankCsv"
                    Result = M_Main.ImportBankCsv_Silent(CStr(Parts(0)), ScaleFile(Base, CStr(Parts(0))), True)
                Case "ImportCsv"
                    Result = M_Main.ImportCsv_Silent(CStr(Parts(0)), ScaleFile(Base, CStr(Parts(0))), True)
                Case "ValidateStaging"
                    Result = M_Main.ValidateStaging_Silent()
                Case "CommitStaging"
                    Result = M_Main.CommitStaging_Silent()
                Case "ImportRunHistory"
                    Result = M_Main.ImportRunHistory_Silent(ScaleFile(Base, CStr(Parts(0))), True)
                Case "ImportResultsHistory"
                    Result = M_Main.ImportResultsHistory_Silent(ScaleFile(Base, CStr(Parts(0))), True)
                Case "ValidateInputs"
                    Result = M_Main.ValidateInputs_Silent()
                Case Else
                    Result = M_Main.RunSACCR_Silent()
            End Select
            Seconds = SecondsSince(Started)
            TEST_Suite.Say "STEP=" & Parts(1) & IIf(Len(Parts(0)) > 0, " " & Parts(0), vbNullString) & _
                           "; seconds=" & SecondsText(Seconds) & "; " & ShortResult(Result)
            If Left$(Result, Len(Parts(2))) <> Parts(2) Then
                Failures = Failures + 1
                TEST_Suite.Say "FAILURE=step " & Parts(1) & " " & Parts(0) & ": " & ShortResult(Result)
                GoTo Finish
            End If
            If Parts(1) = "ValidateInputs" Or Parts(1) = "RunSACCR" Then
                ChecksText = ChecksLine(IIf(Parts(1) = "RunSACCR", "run", "validate"))
                TEST_Suite.Say ChecksText
                If Right$(ChecksText, 4) <> "PASS" Then Failures = Failures + 1
            End If
        Next StepIndex
        Set Sheet = GetSheet(SH_REPORTS)
        TEST_Suite.Say "SCALE=" & ScaleText(Result)
        TEST_Suite.Say BankLine("netting-sets", SH_RECON)
        TEST_Suite.Say BankLine("trade-legs", SH_TRADE_RECON)

    'The reconciliations of the views
        ReconNames = Split(RECONCILIATIONS, "|")
        For StepIndex = LBound(ReconNames) To UBound(ReconNames)
            Detail = ReconcileDetail(Sheet, CStr(ReconNames(StepIndex)))
            Checked = Checked + 1
            If Len(Detail) = 0 Then
                TEST_Suite.Say "RECON=" & ReconNames(StepIndex) & "; PASS"
            Else
                Failures = Failures + 1
                TEST_Suite.Say "RECON=" & ReconNames(StepIndex) & "; FAIL; " & Detail
            End If
        Next StepIndex
        Detail = FilledDetail(Sheet)
        TEST_Suite.Say "RECON=filled; " & IIf(Len(Detail) = 0, "PASS", "FAIL; " & Detail)
        Checked = Checked + 1
        If Len(Detail) > 0 Then Failures = Failures + 1

    'Each click of the sequence and its repeat, timed, from the Limits view
        ChooseInView Sheet, vbNullString, LargestSet(OverviewRegime())
        Snapshot = BlocksText(Sheet)
        Sheet.Activate
        Result = M_Main.ShowReportView_Silent("Limits")
        Clicks = Split("Overview|Top10|NettingSet|CounterpartyType|Limits|Overview", "|")
        For ClickIndex = LBound(Clicks) To UBound(Clicks)
            View = Clicks(ClickIndex)
            Started = Timer
            Result = M_Main.ShowReportView_Silent(View)
            Seconds = SecondsSince(Started)
            Detail = ClickDetail(Sheet, View, Result, "RESULT=SHOWN; view=" & View, Snapshot)
            Started = Timer
            Result = M_Main.ShowReportView_Silent(View)
            Repeat = SecondsSince(Started)
            If Len(Detail) = 0 Then Detail = ClickDetail(Sheet, View, Result, "RESULT=UNCHANGED; view=" & View, Snapshot)
            Switches = Switches + 1
            If Seconds > Slowest Then Slowest = Seconds
            TEST_Suite.Say "SWITCH=" & View & "; seconds=" & SecondsText(Seconds) & "; repeat_seconds=" & _
                           SecondsText(Repeat) & "; " & IIf(Len(Detail) = 0, "PASS", "FAIL; " & Detail)
            If Len(Detail) > 0 Then Failures = Failures + 1
        Next ClickIndex
        GoTo Finish

Failed:
        Failures = Failures + 1
        TEST_Suite.Say "FAILURE=unexpected error " & Err.Number & ": " & Err.Description
        Resume Finish

Finish:
    'Excel as it was; the largest netting set stays chosen for the picture of its view
        If Application.Calculation <> SavedCalc Or Application.ScreenUpdating <> SavedScreen Or _
           Application.EnableEvents <> SavedEvents Then
            Failures = Failures + 1
            TEST_Suite.Say "FAILURE=Excel's state changed: calculation " & Application.Calculation & _
                           ", screen updating " & Application.ScreenUpdating & ", events " & Application.EnableEvents
        End If
        RunAtScale = "RESULT=" & IIf(Failures = 0, "PASS", "FAIL") & "; reconciliations=" & Checked & _
                     "; switches=" & Switches & "; slowest_switch_seconds=" & SecondsText(Slowest) & _
                     "; failures=" & Failures
        TEST_Suite.Say RunAtScale

End Function


'
'------------------------------------------------------------------------------
'
'                             VIEWS AS ONE PIECE
'
'------------------------------------------------------------------------------
'

Private Function ReconcileDetail( _
    ByVal Sheet As Worksheet, _
    ByVal Reconciliation As String) _
    As String
'
'==============================================================================
'                               ReconcileDetail
'------------------------------------------------------------------------------
' PURPOSE
'   One reconciliation of the views after a run (#839), in the regime of
'   the Overview; "" when it holds, else the first difference:
'     overview: EAD, RC and PFE against the regime's TOTAL row of Results
'     type: the rows of the Counterparty type view, banks to not
'       classified, add up to its total, which is the Overview's EAD, RC
'       and PFE
'     top10: the Top 10, the other counterparties and the netting sets
'       not ranked add up to the total, which is the Overview's EAD, and
'       the ranking adds up to the Top 10
'     limits-summary: the summary of the Limits view is that of the
'       Limits sheet
'     limits-ranking: the rows of the Limits view are the first rows of
'       the Limits sheet with a limit and a status
'     limits-total: the amounts of the Limits sheet add up to the
'       Overview's EAD
'     netting-set: the Netting set view of the largest VALID netting set
'       is its row of Results
'
' UPDATED
'   2026-12-20
'==============================================================================
'
    Dim Regime      As String     'Regime of the Overview
    Dim Overview    As Range      'Reports_OverviewFigures
    Dim Figures     As Range      'A table of a view
    Dim Measure     As Long       'RC, PFE, EAD of the Counterparty type table
    Dim Place       As Long       'Row of a table
    Dim Total       As Double     'A sum
    Dim Wanted      As Variant    'The Overview's row of each measure
    Dim Limits      As Worksheet  'The Limits sheet
    Dim FirstRow    As Long       'Its first data row
    Dim RowIndex    As Long       'Its row
    Dim Shown       As Long       'Rows of the Limits view compared
    Dim SetId       As String     'The largest netting set

        Regime = OverviewRegime()
        If Len(Regime) = 0 Then
            ReconcileDetail = "the Overview holds no run"
            Exit Function
        End If
        Set Overview = Sheet.Range(NM_OV_FIGURES)
        Select Case Reconciliation
            Case "overview"
                ReconcileDetail = FiguresDetail(TotalFigures(Regime), 1)
            Case "type"
                Set Figures = Sheet.Range(NM_CT_FIGURES)
                Wanted = Array(2, 3, 1)
                For Measure = 1 To 3
                    Total = 0#
                    For Place = CT_ROW_BANK To CT_ROW_UNCLASSIFIED
                        If Place <> CT_ROW_INTRAGROUP Then Total = Total + ToDbl(Figures.Cells(Place, Measure).Value2, 0#)
                    Next Place
                    If Not Near(Total, ToDbl(Figures.Cells(CT_ROW_TOTAL, Measure).Value2, -1E+300)) Or _
                       Not Near(Total, ToDbl(Overview.Cells(Wanted(Measure - 1), 1).Value2, -1E+300)) Then
                        ReconcileDetail = Choose(Measure, "RC", "PFE", "EAD") & ": rows " & CStr(Total) & ", total " & _
                            SafeStr(Figures.Cells(CT_ROW_TOTAL, Measure).Value2) & ", Overview " & _
                            SafeStr(Overview.Cells(Wanted(Measure - 1), 1).Value2)
                        Exit Function
                    End If
                Next Measure
            Case "top10"
                Set Figures = Sheet.Range(NM_T10_SUMMARY)
                Total = ToDbl(Figures.Cells(T10_SUM_TOP, 1).Value2, 0#) + ToDbl(Figures.Cells(T10_SUM_OTHERS, 1).Value2, 0#) + _
                        ToDbl(Figures.Cells(T10_SUM_UNRANKED, 1).Value2, 0#)
                If Not Near(Total, ToDbl(Figures.Cells(T10_SUM_TOTAL, 1).Value2, -1E+300)) Or _
                   Not Near(Total, ToDbl(Overview.Cells(1, 1).Value2, -1E+300)) Then
                    ReconcileDetail = "summary " & CStr(Total) & ", total " & SafeStr(Figures.Cells(T10_SUM_TOTAL, 1).Value2) & _
                                      ", Overview " & SafeStr(Overview.Cells(1, 1).Value2)
                    Exit Function
                End If
                Total = 0#
                For Place = 1 To T10_ROWS
                    Total = Total + ToDbl(Sheet.Range(NM_T10_RANKING).Cells(Place, 5).Value2, 0#)
                Next Place
                If Not Near(Total, ToDbl(Figures.Cells(T10_SUM_TOP, 1).Value2, -1E+300)) Then
                    ReconcileDetail = "ranking " & CStr(Total) & ", Top 10 " & SafeStr(Figures.Cells(T10_SUM_TOP, 1).Value2)
                End If
            Case "limits-summary"
                Set Limits = GetSheet(SH_LIMITS)
                For Place = 1 To LMR_SUMMARY_ROWS
                    If ToDbl(Sheet.Range(NM_LMR_SUMMARY).Cells(Place, 1).Value2, -1#) <> _
                       ToDbl(Limits.Range(NM_LM_COUNTS).Cells(1, Place).Value2, -2#) Or _
                       Not Near(ToDbl(Sheet.Range(NM_LMR_SUMMARY).Cells(Place, 2).Value2, -1E+300), _
                                ToDbl(Limits.Range(NM_LM_AMOUNTS).Cells(1, Place).Value2, 1E+300)) Then
                        ReconcileDetail = "item " & Place & ": " & SafeStr(Sheet.Range(NM_LMR_SUMMARY).Cells(Place, 1).Value2) & _
                                          " against " & SafeStr(Limits.Range(NM_LM_COUNTS).Cells(1, Place).Value2)
                        Exit Function
                    End If
                Next Place
            Case "limits-ranking"
                Set Limits = GetSheet(SH_LIMITS)
                Set Figures = Sheet.Range(NM_LMR_RANKING)
                FirstRow = OutputFirstRow(SH_LIMITS)
                For RowIndex = FirstRow To LastDataRow(Limits, FirstRow, LM_ID)
                    If Shown = LMR_ROWS Then Exit For
                    If Len(SafeStr(TableCell(Limits, RowIndex, LM_STATUS).Value2)) > 0 And _
                       SafeStr(TableCell(Limits, RowIndex, LM_STATUS).Value2) <> LS_NO_LIMIT Then
                        Shown = Shown + 1
                        If SafeStr(Figures.Cells(Shown, 3).Value2) <> SafeStr(TableCell(Limits, RowIndex, LM_ID).Value2) Or _
                           SafeStr(Figures.Cells(Shown, 9).Value2) <> SafeStr(TableCell(Limits, RowIndex, LM_STATUS).Value2) Or _
                           Not Near(ToDbl(Figures.Cells(Shown, 5).Value2, -1E+300), _
                                    ToDbl(TableCell(Limits, RowIndex, LM_EAD).Value2, 1E+300)) Or _
                           Not Near(ToDbl(Figures.Cells(Shown, 6).Value2, -1E+300), _
                                    ToDbl(TableCell(Limits, RowIndex, LM_LIMIT).Value2, 1E+300)) Then
                            ReconcileDetail = "row " & Shown & ": " & SafeStr(Figures.Cells(Shown, 3).Value2) & " " & _
                                              SafeStr(Figures.Cells(Shown, 9).Value2) & " against " & _
                                              SafeStr(TableCell(Limits, RowIndex, LM_ID).Value2) & " " & _
                                              SafeStr(TableCell(Limits, RowIndex, LM_STATUS).Value2)
                            Exit Function
                        End If
                    End If
                Next RowIndex
                If Shown < LMR_ROWS Then
                    If Application.WorksheetFunction.CountA(Figures.Rows(Shown + 1).Resize(LMR_ROWS - Shown)) > 0 Then
                        ReconcileDetail = "rows after the " & Shown & " counterparties with a limit are filled"
                    End If
                End If
            Case "limits-total"
                Set Limits = GetSheet(SH_LIMITS)
                For Place = 1 To LM_SUMMARY_ITEMS
                    Total = Total + ToDbl(Limits.Range(NM_LM_AMOUNTS).Cells(1, Place).Value2, 0#)
                Next Place
                If Not Near(Total, ToDbl(Overview.Cells(1, 1).Value2, -1E+300)) Then
                    ReconcileDetail = "amounts " & CStr(Total) & ", Overview " & SafeStr(Overview.Cells(1, 1).Value2)
                End If
            Case "netting-set"
                SetId = LargestSet(Regime)
                If Len(SetId) = 0 Then
                    ReconcileDetail = "no VALID " & Regime & " netting set"
                    Exit Function
                End If
                ChooseInView Sheet, vbNullString, SetId
                ReconcileDetail = ViewMismatch(Sheet, ResultRowOf(UTxt(SetId), Regime))
                If Len(ReconcileDetail) > 0 Then ReconcileDetail = SetId & ": " & ReconcileDetail
            Case Else
                ReconcileDetail = "unknown reconciliation " & Reconciliation
        End Select

End Function


Private Function ClickDetail( _
    ByVal Sheet As Worksheet, _
    ByVal View As String, _
    ByVal Result As String, _
    ByVal Expected As String, _
    ByVal Snapshot As String) _
    As String
'
'==============================================================================
'                                 ClickDetail
'------------------------------------------------------------------------------
' PURPOSE
'   "" when a click on a tab of the Reports sheet left it as it should
'   (#839), else the first difference: the result expected; the view read
'   from the sheet; its columns, widths, shapes and tab (LayoutDetail); its
'   charts inside the block and apart (ChartLayoutDetail); the navigation
'   bar (NavigationDetail); and the figures of the five views as they were.
'
' UPDATED
'   2026-12-20
'==============================================================================
'
        Select Case True
            Case Result <> Expected
                ClickDetail = "result " & Result
            Case M_Main.ReportViewShown() <> View
                ClickDetail = "the sheet reads as " & M_Main.ReportViewShown()
            Case Else
                ClickDetail = LayoutDetail(Sheet, View)
                If Len(ClickDetail) = 0 Then ClickDetail = ChartLayoutDetail(Sheet, View)
                If Len(ClickDetail) = 0 Then ClickDetail = NavigationDetail(Sheet)
                If Len(ClickDetail) = 0 And BlocksText(Sheet) <> Snapshot Then ClickDetail = "a figure of a view changed"
        End Select

End Function


Private Function LayoutDetail( _
    ByVal Sheet As Worksheet, _
    ByVal View As String) _
    As String
'
'==============================================================================
'                                LayoutDetail
'------------------------------------------------------------------------------
' PURPOSE
'   "" when the view's block alone is shown with the widths of
'   M_Main.ReportViewWidths, columns A to C are visible, the shapes of each
'   block follow their view, the view's tab alone is highlighted and the
'   bar is visible (#833, #839); else the first difference.
'
' UPDATED
'   2026-12-20
'==============================================================================
'
    Dim Views       As Variant    'The names of REPORT_VIEWS
    Dim ViewIndex   As Long       'Each block
    Dim Block       As Range      'A block
    Dim ColumnIndex As Long       'Each column of a block
    Dim Widths      As Variant    'The view's widths
    Dim Item        As Shape      'Each shape of the sheet
    Dim ViewTab     As Shape      'A tab of the bar
    Dim Active      As Boolean    'The block or tab is the view's

        Views = Split(REPORT_VIEWS, "|")
        Widths = Split(M_Main.ReportViewWidths(View), "|")
        For ViewIndex = LBound(Views) To UBound(Views)
            Set Block = Sheet.Range(REPORT_BLOCK_PREFIX & Views(ViewIndex))
            Active = (Views(ViewIndex) = View)
            For ColumnIndex = 1 To Block.Columns.Count
                If Block.Columns(ColumnIndex).EntireColumn.Hidden = Active Then
                    LayoutDetail = Views(ViewIndex) & ": column " & ColumnIndex & IIf(Active, " hidden", " shown")
                    Exit Function
                End If
                If Active Then
                    If Abs(Block.Columns(ColumnIndex).ColumnWidth - Val(Widths(LBound(Widths) + ColumnIndex - 1))) > 0.01 Then
                        LayoutDetail = View & ": column " & ColumnIndex & " width " & Block.Columns(ColumnIndex).ColumnWidth
                        Exit Function
                    End If
                End If
            Next ColumnIndex
            For Each Item In Sheet.Shapes
                If InStr(1, Item.Name, REPORT_SHAPE_PREFIX & Views(ViewIndex) & "_", vbBinaryCompare) = 1 Then
                    If (Item.Visible = msoTrue) <> Active Then
                        LayoutDetail = Item.Name & IIf(Active, " hidden", " shown")
                        Exit Function
                    End If
                End If
            Next Item
            Set ViewTab = Sheet.Shapes(REPORT_BAR).GroupItems(REPORT_TAB_PREFIX & Views(ViewIndex))
            If ViewTab.Fill.ForeColor.RGB <> IIf(Active, REPORT_TAB_ACTIVE_FILL, REPORT_TAB_FILL) Then
                LayoutDetail = "tab " & Views(ViewIndex) & " fill " & ViewTab.Fill.ForeColor.RGB
                Exit Function
            End If
        Next ViewIndex
        If Sheet.Columns(1).Hidden Or Sheet.Columns(2).Hidden Or Sheet.Columns(3).Hidden Then
            LayoutDetail = "a column of A to C is hidden"
        ElseIf Sheet.Shapes(REPORT_BAR).Visible <> msoTrue Then
            LayoutDetail = "the bar is hidden"
        End If

End Function


Private Function ChartLayoutDetail( _
    ByVal Sheet As Worksheet, _
    ByVal View As String) _
    As String
'
'==============================================================================
'                              ChartLayoutDetail
'------------------------------------------------------------------------------
' PURPOSE
'   "" when every visible chart of the view lies inside its block and
'   overlaps no other visible chart (#839), within half a point; else the
'   first that does not.
'
' UPDATED
'   2026-12-20
'==============================================================================
'
    Dim Block       As Range        'The view's block
    Dim Charts      As Collection   'The visible charts of the view
    Dim Holder      As Object       'A chart of the sheet, a ChartObject
    Dim First       As Long         'A chart of the view
    Dim Second      As Long         'Another one
    Dim One         As Object       'The first
    Dim Other       As Object       'The second

        Set Block = Sheet.Range(REPORT_BLOCK_PREFIX & View)
        Set Charts = New Collection
        For Each Holder In Sheet.ChartObjects
            If Holder.Visible And InStr(1, Holder.Name, REPORT_SHAPE_PREFIX & View & "_", vbBinaryCompare) = 1 Then
                If Holder.Left < Block.Left - 0.5 Or Holder.Top < Block.Top - 0.5 Or _
                   Holder.Left + Holder.Width > Block.Left + Block.Width + 0.5 Or _
                   Holder.Top + Holder.Height > Block.Top + Block.Height + 0.5 Then
                    ChartLayoutDetail = Holder.Name & " leaves the block " & Block.Address(False, False)
                    Exit Function
                End If
                Charts.Add Holder
            End If
        Next Holder
        For First = 1 To Charts.Count - 1
            For Second = First + 1 To Charts.Count
                Set One = Charts(First)
                Set Other = Charts(Second)
                If One.Left + One.Width > Other.Left + 0.5 And Other.Left + Other.Width > One.Left + 0.5 And _
                   One.Top + One.Height > Other.Top + 0.5 And Other.Top + Other.Height > One.Top + 0.5 Then
                    ChartLayoutDetail = One.Name & " overlaps " & Other.Name
                    Exit Function
                End If
            Next Second
        Next First

End Function


Private Function NavigationDetail( _
    ByVal Sheet As Worksheet) _
    As String
'
'==============================================================================
'                              NavigationDetail
'------------------------------------------------------------------------------
' PURPOSE
'   "" when the navigation bar of the sheet works (#839): both its blocks
'   are visible, in column A and not empty, column A is shown, and each
'   link of a shape names a sheet of the workbook; else the first
'   difference.
'
' UPDATED
'   2026-12-20
'==============================================================================
'
    Dim Groups      As Variant    'The two blocks of the bar
    Dim Index       As Long       'Each of them
    Dim Bar         As Shape      'A block
    Dim Link        As Object     'A link of the sheet, a Hyperlink
    Dim Target      As String     'The sheet it names
    Dim Links       As Long       'Links of shapes

        Groups = Array(NAV_GROUP_TOP, NAV_GROUP_REST)
        For Index = 0 To 1
            Set Bar = Sheet.Shapes(CStr(Groups(Index)))
            If Bar.Visible <> msoTrue Or Bar.Width <= 0 Or Bar.TopLeftCell.Column <> 1 Then
                NavigationDetail = Groups(Index) & ": visible " & Bar.Visible & ", width " & Bar.Width & _
                                   ", column " & Bar.TopLeftCell.Column
                Exit Function
            End If
        Next Index
        If Sheet.Columns(1).Hidden Then
            NavigationDetail = "column A is hidden"
            Exit Function
        End If
        For Each Link In Sheet.Hyperlinks
            If Link.Type = SHAPE_LINK Then
                Links = Links + 1
                Target = Link.SubAddress
                If InStr(1, Target, "!", vbBinaryCompare) > 0 Then Target = Left$(Target, InStr(1, Target, "!", vbBinaryCompare) - 1)
                Target = Replace(Target, "'", vbNullString)
                If Not SheetExists(Target) Then
                    NavigationDetail = "a link of the bar names " & Link.SubAddress
                    Exit Function
                End If
            End If
        Next Link
        If Links = 0 Then NavigationDetail = "the bar has no link"

End Function


Private Function FilledDetail( _
    ByVal Sheet As Worksheet) _
    As String
'
'==============================================================================
' PURPOSE
'   "" when the five views hold figures and a previous period (#839): the
'   Overview a previous EAD and two points of its trend, the Counterparty
'   type view a previous date, the Top 10 a ranked counterparty and a
'   previous date, the Limits view its line and summary, and the Netting
'   set view the netting set chosen; else the first that does not.
'==============================================================================
'
        Select Case True
            Case Len(SafeStr(Sheet.Range(NM_OV_FIGURES).Cells(1, 2).Value2)) = 0 Or RowsEmpty(2)
                FilledDetail = "overview: " & SafeStr(Sheet.Range(NM_OV_NOTE).Value2)
            Case SafeStr(Sheet.Range(NM_CT_PREVIOUS).Value2) = CT_PREVIOUS_LABEL
                FilledDetail = "counterparty type: " & SafeStr(Sheet.Range(NM_CT_NOTE).Value2)
            Case Len(SafeStr(Sheet.Range(NM_T10_RANKING).Cells(1, 3).Value2)) = 0 Or _
                 SafeStr(Sheet.Range(NM_T10_PREVIOUS).Value2) = T10_PREVIOUS_LABEL
                FilledDetail = "top 10: " & SafeStr(Sheet.Range(NM_T10_NOTE).Value2)
            Case Application.WorksheetFunction.CountA(Sheet.Range(NM_LMR_SUMMARY)) = 0 Or _
                 SafeStr(Sheet.Range(NM_LMR_INFO).Value2) = OV_NO_RESULTS
                FilledDetail = "limits: " & SafeStr(Sheet.Range(NM_LMR_INFO).Value2)
            Case ViewIsBlank(Sheet)
                FilledDetail = "netting set: " & SafeStr(Sheet.Range(NM_NV_MESSAGE).Value2)
            Case Else
                FilledDetail = vbNullString
        End Select

End Function


Private Function BlocksText( _
    ByVal Sheet As Worksheet) _
    As String
'
'==============================================================================
' PURPOSE
'   Every value of the five blocks of the Reports sheet as one text, to
'   compare before and after the clicks (#839).
'==============================================================================
'
    Dim Views       As Variant    'The names of REPORT_VIEWS
    Dim ViewIndex   As Long       'Each block
    Dim Values      As Variant    'Its values
    Dim RowIndex    As Long       'Row of the block
    Dim ColumnIndex As Long       'Column of the block
    Dim Parts()     As String     'The values as text
    Dim Written     As Long       'Values written

        Views = Split(REPORT_VIEWS, "|")
        For ViewIndex = LBound(Views) To UBound(Views)
            Values = Sheet.Range(REPORT_BLOCK_PREFIX & Views(ViewIndex)).Value2
            ReDim Parts(1 To (UBound(Values, 1) * UBound(Values, 2)))
            Written = 0
            For RowIndex = 1 To UBound(Values, 1)
                For ColumnIndex = 1 To UBound(Values, 2)
                    Written = Written + 1
                    Parts(Written) = SafeStr(Values(RowIndex, ColumnIndex))
                Next ColumnIndex
            Next RowIndex
            BlocksText = BlocksText & Views(ViewIndex) & ":" & Join(Parts, "|") & vbLf
        Next ViewIndex

End Function


Private Function OverviewRegime() As String
'
'==============================================================================
' PURPOSE
'   The regime of the Overview's figures, from the hidden name of its run,
'   ="CRR|46295" (#834); "" when the view holds no figures.
'==============================================================================
'
    Dim Text   As String    'The name's formula
        On Error Resume Next
        Text = ThisWorkbook.Names(NM_OV_RUN).RefersTo
        On Error GoTo 0
        If Len(Text) > 3 And Left$(Text, 2) = "=""" And InStr(1, Text, "|", vbBinaryCompare) > 3 Then
            OverviewRegime = Mid$(Text, 3, InStr(1, Text, "|", vbBinaryCompare) - 3)
        End If

End Function


Private Function LargestSet( _
    ByVal Regime As String) _
    As String
'
'==============================================================================
' PURPOSE
'   The ID, as written on Results, of the VALID netting set of a regime with
'   the largest EAD (#839); "" when the regime has none.
'==============================================================================
'
    Dim Sheet      As Worksheet    'Results
    Dim FirstRow   As Long         'Its first data row
    Dim LastRow    As Long         'Its last
    Dim Block      As Variant      'Its rows
    Dim RowIndex   As Long         'Row of Rows
    Dim Largest    As Double       'The largest EAD so far
        Set Sheet = GetSheet(SH_RESULTS)
        FirstRow = OutputFirstRow(SH_RESULTS)
        LastRow = LastDataRow(Sheet, FirstRow, RS_ID)
        If LastRow < FirstRow Then Exit Function
        Block = TableRange(Sheet, FirstRow, 1, LastRow, RS_NCOLS).Value2
        For RowIndex = 1 To UBound(Block, 1)
            If UTxt(Block(RowIndex, RS_REGIME)) = Regime And UTxt(Block(RowIndex, RS_STATUS_COL)) = "VALID" And _
               Left$(UTxt(Block(RowIndex, RS_ID)), 6) <> "TOTAL " Then
                If Len(LargestSet) = 0 Or ToDbl(Block(RowIndex, RS_EAD), 0#) > Largest Then
                    LargestSet = SafeStr(Block(RowIndex, RS_ID))
                    Largest = ToDbl(Block(RowIndex, RS_EAD), 0#)
                End If
            End If
        Next RowIndex

End Function

Private Function ValidSets( _
    ByVal Regime As String) _
    As Collection
'
'==============================================================================
' PURPOSE
'   The identifiers of the VALID netting sets of a regime on Results, in
'   the order of the sheet, without the TOTAL rows (#838).
'==============================================================================
'
    Dim Sheet      As Worksheet    'Results
    Dim FirstRow   As Long         'Its first data row
    Dim LastRow    As Long         'Its last
    Dim Block      As Variant      'Its rows
    Dim RowIndex   As Long         'Row of Block

        Set ValidSets = New Collection
        Set Sheet = GetSheet(SH_RESULTS)
        FirstRow = OutputFirstRow(SH_RESULTS)
        LastRow = LastDataRow(Sheet, FirstRow, RS_ID)
        If LastRow < FirstRow Then Exit Function
        Block = TableRange(Sheet, FirstRow, 1, LastRow, RS_NCOLS).Value2
        For RowIndex = 1 To UBound(Block, 1)
            If UTxt(Block(RowIndex, RS_REGIME)) = Regime And UTxt(Block(RowIndex, RS_STATUS_COL)) = "VALID" And _
               Left$(UTxt(Block(RowIndex, RS_ID)), 6) <> "TOTAL " Then
                ValidSets.Add SafeStr(Block(RowIndex, RS_ID))
            End If
        Next RowIndex

End Function


Private Sub MoveHistory( _
    ByVal Months As Long)
'
'==============================================================================
' PURPOSE
'   Move every row of RunHistory and ResultsHistory to the month end some
'   months before its reference date (#839), so that a run of the same
'   date finds an earlier period.
'==============================================================================
'
    Dim HistorySheets As Variant    'The two history sheets
    Dim DateColumns As Variant      'Their date column
    Dim Index       As Long         'Each sheet
    Dim Sheet       As Worksheet    'One of them
    Dim RowIndex    As Long         'Its row
    Dim Serial      As Double       'A reference date
        HistorySheets = Array(SH_RUN_HISTORY, SH_RESULTS_HISTORY)
        DateColumns = Array(RH_DATE, HD_DATE)
        For Index = 0 To 1
            Set Sheet = GetSheet(CStr(HistorySheets(Index)))
            For RowIndex = OutputFirstRow(CStr(HistorySheets(Index))) To UsedLastRow(Sheet)
                Serial = ToDbl(TableCell(Sheet, RowIndex, CLng(DateColumns(Index))).Value2, 0#)
                If Serial > 0# Then
                    TableCell(Sheet, RowIndex, CLng(DateColumns(Index))).Value2 = _
                        CDbl(DateSerial(Year(Serial), Month(Serial) - Months + 1, 0))
                End If
            Next RowIndex
        Next Index

End Sub


Private Function SheetExists( _
    ByVal SheetName As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when the workbook has a sheet of that name.
'==============================================================================
'
    Dim Item   As Object    'A sheet
        For Each Item In ThisWorkbook.Sheets
            If StrComp(Item.Name, SheetName, vbTextCompare) = 0 Then
                SheetExists = True
                Exit Function
            End If
        Next Item

End Function


Private Function ScaleFile( _
    ByVal Base As String, _
    ByVal Kind As String) _
    As String
'
'==============================================================================
' PURPOSE
'   The pseudo-real file of a kind in a folder (#839).
'==============================================================================
'
        ScaleFile = Base & "K-SACCR_" & Kind & "_example.csv"

End Function


Private Function SecondsSince( _
    ByVal Started As Double) _
    As Double
'
'==============================================================================
' PURPOSE
'   The seconds since a value of Timer, across midnight.
'==============================================================================
'
        SecondsSince = Timer - Started
        If SecondsSince < 0# Then SecondsSince = SecondsSince + 86400#

End Function


Private Function SecondsText( _
    ByVal Seconds As Double) _
    As String
'
'==============================================================================
' PURPOSE
'   Seconds to three decimals with a point, whatever the locale.
'==============================================================================
'
        SecondsText = Trim$(Str$(Round(Seconds, 3)))
        If Left$(SecondsText, 1) = "." Then SecondsText = "0" & SecondsText

End Function


Private Function ShortResult( _
    ByVal Result As String) _
    As String
'
'==============================================================================
' PURPOSE
'   A result line without its file path, which names the runner's folder.
'==============================================================================
'
    Dim Place   As Long    'Where "; file=" starts
        Place = InStr(1, Result, "; file=", vbBinaryCompare)
        If Place > 0 Then
            ShortResult = Left$(Result, Place - 1)
        Else
            ShortResult = Result
        End If

End Function


Private Function ScaleText( _
    ByVal Result As String) _
    As String
'
'==============================================================================
' PURPOSE
'   The counts of a run's result line that say its scale (#839): the
'   netting sets of Results, the legs and the totals.
'==============================================================================
'
    Dim Fields   As Variant    'The fields of the result line
    Dim Index    As Long       'Each of them
    Dim Wanted   As Variant    'The fields kept
    Dim Kept     As Variant    'One of them
        Fields = Split(Result, "; ")
        Wanted = Array("errors=", "warnings=", "trades_used=", "economic_trades_used=", "incomplete=", _
                       "total_ead_crr=", "total_ead_bcbs=")
        For Index = LBound(Fields) To UBound(Fields)
            For Each Kept In Wanted
                If Left$(Fields(Index), Len(Kept)) = Kept Then ScaleText = ScaleText & Fields(Index) & "; "
            Next Kept
        Next Index
        ScaleText = ScaleText & "nettingsets=" & ResultSets()

End Function


Private Function ChecksLine( _
    ByVal After As String) _
    As String
'
'==============================================================================
' PURPOSE
'   The CHECKS line of RunAtScale after Validate inputs or the run (#864,
'   #916): "CHECKS=After; " then each code of REFERENCE_CODES with the
'   count of its lines on Checks, the count of each severity, and PASS
'   when no reference line is there, FAIL otherwise.
'==============================================================================
'
    Dim Sheet      As Worksheet    'Checks
    Dim FirstRow   As Long         'Its first data row
    Dim LastRow    As Long         'Its last
    Dim Lines      As Variant      'Severity to code of every line
    Dim RowIndex   As Long         'Row of Lines
    Dim Codes      As Variant      'REFERENCE_CODES
    Dim CodeIndex  As Long         'Each code
    Dim Counts()   As Long         'Lines per code
    Dim Severity   As String       'Severity of a line
    Dim Errors     As Long         'ERROR lines
    Dim Warnings   As Long         'WARNING lines
    Dim Infos      As Long         'INFO lines
    Dim References As Long         'Reference lines
        Codes = Split(REFERENCE_CODES, "|")
        ReDim Counts(LBound(Codes) To UBound(Codes))
        Set Sheet = GetSheet(SH_CHECKS)
        FirstRow = OutputFirstRow(SH_CHECKS)
        LastRow = UsedLastRow(Sheet)
        If LastRow >= FirstRow Then
            Lines = TableRange(Sheet, FirstRow, 1, LastRow, CK_CODE_COL).Value2
            For RowIndex = 1 To UBound(Lines, 1)
                Severity = SafeStr(Lines(RowIndex, 1))
                If Severity = SEV_ERROR Then Errors = Errors + 1
                If Severity = SEV_WARN Then Warnings = Warnings + 1
                If Severity = SEV_INFO Then Infos = Infos + 1
                For CodeIndex = LBound(Codes) To UBound(Codes)
                    If SafeStr(Lines(RowIndex, CK_CODE_COL)) = Codes(CodeIndex) Then
                        Counts(CodeIndex) = Counts(CodeIndex) + 1
                        References = References + 1
                    End If
                Next CodeIndex
            Next RowIndex
        End If
        ChecksLine = "CHECKS=" & After & "; "
        For CodeIndex = LBound(Codes) To UBound(Codes)
            ChecksLine = ChecksLine & Codes(CodeIndex) & "=" & Counts(CodeIndex) & "; "
        Next CodeIndex
        ChecksLine = ChecksLine & "errors=" & Errors & "; warnings=" & Warnings & "; infos=" & Infos & "; " & _
                     IIf(References = 0, "PASS", "FAIL")

End Function


Private Function BankLine( _
    ByVal Label As String, _
    ByVal SheetName As String) _
    As String
'
'==============================================================================
' PURPOSE
'   The BANK line of RunAtScale for one reconciliation sheet (#916):
'   "BANK=Label; rows=N" then each result label of RC_RESULT with its rows,
'   the labels with no row left out. It records the run; it never fails.
'==============================================================================
'
    Dim Sheet      As Worksheet    'The reconciliation sheet
    Dim FirstRow   As Long         'Its first data row
    Dim LastRow    As Long         'Its last
    Dim Results    As Variant      'Its result column
    Dim RowIndex   As Long         'Row of Results
    Dim Labels     As Variant      'The result labels, in the order of CORE_Config
    Dim LabelIndex As Long         'Each label
    Dim Counts()   As Long         'Rows per label
    Dim Total      As Long         'Rows with a result
        Labels = Array(RES_MATCH, RES_DIFF, RES_MISSING, RES_NOTINBANK, RES_DUPLICATE, RES_REGIME, _
                       RES_WITHHELD, RES_INVALID, RES_EXCLUDED, RES_NA)
        ReDim Counts(LBound(Labels) To UBound(Labels))
        Set Sheet = GetSheet(SheetName)
        FirstRow = OutputFirstRow(SheetName)
        LastRow = LastDataRow(Sheet, FirstRow, RC_RESULT)
        If LastRow >= FirstRow Then
            Results = TableRange(Sheet, FirstRow, RC_RESULT, LastRow, RC_RESULT).Value2
            For RowIndex = 1 To UBound(Results, 1)
                For LabelIndex = LBound(Labels) To UBound(Labels)
                    If SafeStr(Results(RowIndex, 1)) = Labels(LabelIndex) Then
                        Counts(LabelIndex) = Counts(LabelIndex) + 1
                        Total = Total + 1
                    End If
                Next LabelIndex
            Next RowIndex
        End If
        BankLine = "BANK=" & Label & "; rows=" & Total
        For LabelIndex = LBound(Labels) To UBound(Labels)
            If Counts(LabelIndex) > 0 Then BankLine = BankLine & "; " & Labels(LabelIndex) & "=" & Counts(LabelIndex)
        Next LabelIndex

End Function


Private Function ResultSets() As Long
'
'==============================================================================
' PURPOSE
'   The netting sets on Results, TOTAL rows not counted.
'==============================================================================
'
    Dim Sheet      As Worksheet    'Results
    Dim FirstRow   As Long         'Its first data row
    Dim LastRow    As Long         'Its last
    Dim Ids        As Variant      'The IDs
    Dim RowIndex   As Long         'Row of Ids
        Set Sheet = GetSheet(SH_RESULTS)
        FirstRow = OutputFirstRow(SH_RESULTS)
        LastRow = LastDataRow(Sheet, FirstRow, RS_ID)
        If LastRow <= FirstRow Then Exit Function
        Ids = TableRange(Sheet, FirstRow, RS_ID, LastRow, RS_ID).Value2
        For RowIndex = 1 To UBound(Ids, 1)
            If Len(SafeStr(Ids(RowIndex, 1))) > 0 And Left$(UTxt(Ids(RowIndex, 1)), 6) <> "TOTAL " Then
                ResultSets = ResultSets + 1
            End If
        Next RowIndex

End Function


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
'   note and the history are empty and the trend reads one empty row, and
'   the Counterparty type view (#835) and the Top 10 view (#836) hold no
'   figure, no note and no closing line, nor the Overview's table Exposure
'   concentration; else what is still there.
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
            Case SafeStr(Sheet.Range(NM_CT_INFO).Value2) <> OV_NO_RESULTS Or _
                 SafeStr(Sheet.Range(NM_CT_PREVIOUS).Value2) <> CT_PREVIOUS_LABEL
                EmptyDetail = "counterparty type: " & SafeStr(Sheet.Range(NM_CT_INFO).Value2) & ", " & _
                              SafeStr(Sheet.Range(NM_CT_PREVIOUS).Value2)
            Case Application.WorksheetFunction.CountA(Sheet.Range(NM_CT_FIGURES)) > 0 Or _
                 Len(SafeStr(Sheet.Range(NM_CT_NOTE).Value2)) > 0 Or Len(SafeStr(Sheet.Range(NM_CT_COVERAGE).Value2)) > 0
                EmptyDetail = "counterparty type: " & Application.WorksheetFunction.CountA(Sheet.Range(NM_CT_FIGURES)) & _
                              " cells; " & SafeStr(Sheet.Range(NM_CT_NOTE).Value2) & SafeStr(Sheet.Range(NM_CT_COVERAGE).Value2)
            Case SafeStr(Sheet.Range(NM_T10_INFO).Value2) <> OV_NO_RESULTS Or _
                 SafeStr(Sheet.Range(NM_T10_PREVIOUS).Value2) <> T10_PREVIOUS_LABEL
                EmptyDetail = "top 10: " & SafeStr(Sheet.Range(NM_T10_INFO).Value2) & ", " & _
                              SafeStr(Sheet.Range(NM_T10_PREVIOUS).Value2)
            Case Application.WorksheetFunction.CountA(Sheet.Range(NM_T10_RANKING)) + _
                 Application.WorksheetFunction.CountA(Sheet.Range(NM_T10_CHANGES)) + _
                 Application.WorksheetFunction.CountA(Sheet.Range(NM_T10_SUMMARY)) + _
                 Application.WorksheetFunction.CountA(Sheet.Range(NM_OV_CONCENTRATION)) > 0 Or _
                 Len(SafeStr(Sheet.Range(NM_T10_NOTE).Value2)) > 0 Or Len(SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2)) > 0
                EmptyDetail = "top 10: " & Application.WorksheetFunction.CountA(Sheet.Range(NM_T10_RANKING)) & _
                              " cells of the ranking, " & _
                              Application.WorksheetFunction.CountA(Sheet.Range(NM_OV_CONCENTRATION)) & _
                              " of the concentration; " & SafeStr(Sheet.Range(NM_T10_NOTE).Value2) & _
                              SafeStr(Sheet.Range(NM_T10_COVERAGE).Value2)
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


Private Sub BuildTypedSets()
'
'==============================================================================
' PURPOSE
'   Nine unmargined netting sets NS1 to NS9, each with one EUR swap whose
'   notional grows with its number, NS9 in the BCBS regime and the others
'   in the CRR regime, and their counterparties (#835): NS1 an intragroup
'   bank, NS2 a bank without the intragroup flag, NS3 a bank outside the
'   group, NS4 an NBFI, NS5 a corporate; NS6 names no counterparty, NS7 an
'   ID that is not on Counterparties, NS8 a counterparty without a
'   category; NS9 the intragroup bank of NS1.
'==============================================================================
'
    Dim FirstSet    As Variant    'The row of NS1
    Dim SetIndex    As Long       'Netting set, 1 to 9
    Dim Column      As Long       'Column of NettingSets
    Dim CptyIds     As Variant    'The counterparty ID of each netting set

        TEST_CaseRunner.AddNettingSet "NS1", "N", "N", "", "N", "N", "", "0", "0", "0", "0", ""
        FirstSet = TableRange(GetSheet(SH_NS), TableFirstRow(SH_NS), 1, TableFirstRow(SH_NS), NS_NCOLS).Value2
        For SetIndex = 2 To 9
            For Column = 1 To NS_NCOLS
                TEST_CaseRunner.SetInputCell SH_NS, SetIndex, Column, FirstSet(1, Column)
            Next Column
            TEST_CaseRunner.SetInputCell SH_NS, SetIndex, NS_ID, "NS" & SetIndex
        Next SetIndex
        TEST_CaseRunner.SetInputCell SH_NS, 9, NS_REGIME, RG_BCBS
        For SetIndex = 1 To 9
            TEST_CaseRunner.AddTrade "T" & SetIndex, "IR", "", "EUR", "Linear", "Long", "", "Standard", "", _
                                     CStr(10000 * SetIndex), CStr(100 * SetIndex), "", "2031-09-30", "2031-09-30", _
                                     "", "", "", "", "", ""
            TEST_CaseRunner.SetInputCell SH_TRADES, SetIndex, TR_NS, "NS" & SetIndex
        Next SetIndex
        CounterpartyRows().ClearContents
        SetCounterparty 1, "CP-B1", "Bank in the group", CP_CATEGORY_BANK, "Y"
        SetCounterparty 2, "CP-B2", "Bank without the flag", CP_CATEGORY_BANK, ""
        SetCounterparty 3, "CP-B3", "Bank outside the group", CP_CATEGORY_BANK, "N"
        SetCounterparty 4, "CP-N", "Fund", "NBFI", "N"
        SetCounterparty 5, "CP-C", "Corporate", "CORPORATE", "N"
        SetCounterparty 6, "CP-U", "Not classified", "", "N"
        CptyIds = Array("CP-B1", "CP-B2", "CP-B3", "CP-N", "CP-C", "", "CP-X", "CP-U", "CP-B1")
        For SetIndex = 1 To 9
            If Len(CptyIds(SetIndex - 1)) > 0 Then
                TEST_CaseRunner.SetInputCell SH_NS, SetIndex, NS_CPTY_ID, CptyIds(SetIndex - 1)
            Else
                TEST_CaseRunner.SetInputCell SH_NS, SetIndex, NS_CPTY_ID, Empty
            End If
        Next SetIndex

End Sub


Private Sub SetCounterparty( _
    ByVal DataRow As Long, _
    ByVal CptyId As String, _
    ByVal CptyName As String, _
    ByVal Category As String, _
    ByVal Intragroup As String)
'
'==============================================================================
' PURPOSE
'   Write the ID, name, report category and intragroup flag of a row of
'   Counterparties (#831); "" leaves a field blank.
'==============================================================================
'
    Dim Fields         As Variant    'The four values
    Dim FieldColumns   As Variant    'Their columns
    Dim Index          As Long       'Field
        Fields = Array(CptyId, CptyName, Category, Intragroup)
        FieldColumns = Array(CP_ID, CP_NAME, CP_CATEGORY, CP_INTRAGROUP)
        For Index = 0 To 3
            If Len(Fields(Index)) = 0 Then
                TEST_CaseRunner.SetInputCell SH_CPTY, DataRow, FieldColumns(Index), Empty
            Else
                TEST_CaseRunner.SetInputCell SH_CPTY, DataRow, FieldColumns(Index), Fields(Index)
            End If
        Next Index

End Sub


Private Function TypedExpected( _
    ByVal Groups As Variant) _
    As Variant
'
'==============================================================================
' PURPOSE
'   The expected RC, PFE and EAD of each row of the Counterparty type
'   table, CT_ROWS x 3: the sums over the CRR netting sets of Results that
'   each item of Groups lists, "NS1|NS2"; "" for none.
'==============================================================================
'
    Dim Expected()  As Variant    'The result
    Dim Place       As Long       'Row of the table
    Dim Ids         As Variant    'The netting sets of a row
    Dim IdIndex     As Long       'One of them
    Dim SetRow      As Variant    'Its row of Results
    Dim Measure     As Long       'RC, PFE or EAD
        ReDim Expected(1 To CT_ROWS, 1 To 3)
        For Place = 1 To CT_ROWS
            For Measure = 1 To 3
                Expected(Place, Measure) = 0#
            Next Measure
            If Len(Groups(Place - 1)) > 0 Then
                Ids = Split(Groups(Place - 1), "|")
                For IdIndex = LBound(Ids) To UBound(Ids)
                    SetRow = ResultRowOf(CStr(Ids(IdIndex)), RG_CRR)
                    If IsEmpty(SetRow) Then
                        Expected(Place, 1) = -1E+300
                    Else
                        Expected(Place, 1) = Expected(Place, 1) + ToDbl(SetRow(1, RS_RC), 0#)
                        Expected(Place, 2) = Expected(Place, 2) + ToDbl(SetRow(1, RS_PFE), 0#)
                        Expected(Place, 3) = Expected(Place, 3) + ToDbl(SetRow(1, RS_EAD), 0#)
                    End If
                Next IdIndex
            End If
        Next Place
        TypedExpected = Expected

End Function


Private Function ResultRowOf( _
    ByVal SetId As String, _
    ByVal Regime As String) _
    As Variant
'
'==============================================================================
' PURPOSE
'   The row of Results of a netting set in a regime, 1 x RS_NCOLS; Empty
'   when it has none.
'==============================================================================
'
    Dim Sheet      As Worksheet    'Results
    Dim FirstRow   As Long         'Its first data row
    Dim RowIndex   As Long         'Row of Results
        Set Sheet = GetSheet(SH_RESULTS)
        FirstRow = OutputFirstRow(SH_RESULTS)
        For RowIndex = FirstRow To LastDataRow(Sheet, FirstRow, RS_ID)
            If UTxt(TableCell(Sheet, RowIndex, RS_ID).Value2) = SetId And _
               UTxt(TableCell(Sheet, RowIndex, RS_REGIME).Value2) = Regime Then
                ResultRowOf = TableRange(Sheet, RowIndex, 1, RowIndex, RS_NCOLS).Value2
                Exit Function
            End If
        Next RowIndex

End Function


Private Sub BuildRankedSets()
'
'==============================================================================
' PURPOSE
'   Sixteen unmargined netting sets NS1 to NS16, each with one EUR swap
'   whose notional grows with its number, NS16 in the BCBS regime and the
'   others in the CRR regime, and their counterparties (#836): CP-A, a
'   bank, has NS1, NS15 and NS16; NS2 to NS10 have CP-02 to CP-10,
'   corporates but CP-10, which has no category; NS11 names an ID that is
'   not on Counterparties and NS12 none; NS13 and NS14 hold the same swap
'   for CP-T2 and CP-T1, two NBFI of equal EAD.
'==============================================================================
'
    Dim FirstSet    As Variant    'The row of NS1
    Dim SetIndex    As Long       'Netting set, 1 to 16
    Dim Column      As Long       'Column of NettingSets
    Dim Size        As Long       'The size of a netting set's swap
    Dim CptyIds     As Variant    'The counterparty ID of each netting set
    Dim PartyIds    As Variant    'The counterparties on Counterparties
    Dim Category    As String     'The category of one of them

        TEST_CaseRunner.AddNettingSet "NS1", "N", "N", "", "N", "N", "", "0", "0", "0", "0", ""
        FirstSet = TableRange(GetSheet(SH_NS), TableFirstRow(SH_NS), 1, TableFirstRow(SH_NS), NS_NCOLS).Value2
        For SetIndex = 2 To 16
            For Column = 1 To NS_NCOLS
                TEST_CaseRunner.SetInputCell SH_NS, SetIndex, Column, FirstSet(1, Column)
            Next Column
            TEST_CaseRunner.SetInputCell SH_NS, SetIndex, NS_ID, "NS" & SetIndex
        Next SetIndex
        TEST_CaseRunner.SetInputCell SH_NS, 16, NS_REGIME, RG_BCBS
        For SetIndex = 1 To 16
            Size = SetIndex
            If SetIndex = 14 Then Size = 13
            TEST_CaseRunner.AddTrade "T" & SetIndex, "IR", "", "EUR", "Linear", "Long", "", "Standard", "", _
                                     CStr(10000 * Size), CStr(100 * Size), "", "2031-09-30", "2031-09-30", _
                                     "", "", "", "", "", ""
            TEST_CaseRunner.SetInputCell SH_TRADES, SetIndex, TR_NS, "NS" & SetIndex
        Next SetIndex
        CounterpartyRows().ClearContents
        PartyIds = Array("CP-A", "CP-T1", "CP-T2", "CP-02", "CP-03", "CP-04", "CP-05", "CP-06", "CP-07", "CP-08", _
                         "CP-09", "CP-10")
        For SetIndex = 0 To UBound(PartyIds)
            Select Case RankedCategory(CStr(PartyIds(SetIndex)))
                Case "Bank"
                    Category = CP_CATEGORY_BANK
                Case "NBFI"
                    Category = "NBFI"
                Case "Corporate"
                    Category = "CORPORATE"
                Case Else
                    Category = vbNullString
            End Select
            SetCounterparty SetIndex + 1, CStr(PartyIds(SetIndex)), "Name of " & PartyIds(SetIndex), Category, "N"
        Next SetIndex
        CptyIds = Array("CP-A", "CP-02", "CP-03", "CP-04", "CP-05", "CP-06", "CP-07", "CP-08", "CP-09", "CP-10", _
                        "CP-X", "", "CP-T2", "CP-T1", "CP-A", "CP-A")
        For SetIndex = 1 To 16
            If Len(CptyIds(SetIndex - 1)) > 0 Then
                TEST_CaseRunner.SetInputCell SH_NS, SetIndex, NS_CPTY_ID, CptyIds(SetIndex - 1)
            Else
                TEST_CaseRunner.SetInputCell SH_NS, SetIndex, NS_CPTY_ID, Empty
            End If
        Next SetIndex

End Sub


Private Function RankedCategory( _
    ByVal CptyId As String) _
    As String
'
'==============================================================================
' PURPOSE
'   The category label the Top 10 shows for a counterparty of
'   BuildRankedSets (#836).
'==============================================================================
'
        Select Case CptyId
            Case "CP-A"
                RankedCategory = "Bank"
            Case "CP-T1", "CP-T2"
                RankedCategory = "NBFI"
            Case "CP-10"
                RankedCategory = "Not classified"
            Case Else
                RankedCategory = "Corporate"
        End Select

End Function


Private Function RankedExpected( _
    ByVal Ids As Variant, _
    ByVal Groups As Variant) _
    As Variant
'
'==============================================================================
' PURPOSE
'   The expected ranking of the Top 10 (#836): the ID and EAD of each
'   counterparty of Ids, the EAD the sum over the CRR netting sets of
'   Results its item of Groups lists, "NS1|NS15"; largest first, ties by
'   ID. A 1-based two-dimensional array.
'==============================================================================
'
    Dim Expected()  As Variant    'The result
    Dim Index       As Long       'Counterparty
    Dim Sets        As Variant    'Its netting sets
    Dim SetIndex    As Long       'One of them
    Dim Slot        As Long       'Place during the insertion
    Dim HeldId      As Variant    'The counterparty moved
    Dim HeldEad     As Variant    'Its EAD
        ReDim Expected(1 To UBound(Ids) + 1, 1 To 2)
        For Index = 1 To UBound(Ids) + 1
            Expected(Index, 1) = Ids(Index - 1)
            Expected(Index, 2) = 0#
            Sets = Split(Groups(Index - 1), "|")
            For SetIndex = LBound(Sets) To UBound(Sets)
                Expected(Index, 2) = Expected(Index, 2) + SetEad(CStr(Sets(SetIndex)))
            Next SetIndex
        Next Index
        For Index = 2 To UBound(Expected, 1)
            HeldId = Expected(Index, 1)
            HeldEad = Expected(Index, 2)
            Slot = Index
            Do While Slot > 1
                If Expected(Slot - 1, 2) > HeldEad Or _
                   (Expected(Slot - 1, 2) = HeldEad And StrComp(Expected(Slot - 1, 1), HeldId, vbBinaryCompare) < 0) Then
                    Exit Do
                End If
                Expected(Slot, 1) = Expected(Slot - 1, 1)
                Expected(Slot, 2) = Expected(Slot - 1, 2)
                Slot = Slot - 1
            Loop
            Expected(Slot, 1) = HeldId
            Expected(Slot, 2) = HeldEad
        Next Index
        RankedExpected = Expected

End Function


Private Function SetEad( _
    ByVal SetId As String) _
    As Double
'
'==============================================================================
' PURPOSE
'   The EAD of a CRR netting set on Results; -1E+300 when it has none, so
'   that a check against it fails.
'==============================================================================
'
    Dim SetRow   As Variant    'Its row of Results
        SetRow = ResultRowOf(SetId, RG_CRR)
        If IsEmpty(SetRow) Then
            SetEad = -1E+300
        Else
            SetEad = ToDbl(SetRow(1, RS_EAD), 0#)
        End If

End Function


Private Function Top10ChartDetail() As String
'
'==============================================================================
' PURPOSE
'   "" when the chart of the Top 10 (#836) has two series, the shares and
'   the cumulative shares of the ranking by rank; else the first
'   difference.
'==============================================================================
'
    Dim Sheet      As Worksheet    'Reports
    Dim Ranking    As Range        'Reports_Top10Ranking
    Dim Target     As Chart        'The chart
    Dim Index      As Long         'Series
    Dim Formula    As String       'Its SERIES formula
    Dim Wanted     As String       'The values expected
    Dim Ranks      As String       'The categories expected
        Set Sheet = GetSheet(SH_REPORTS)
        Set Ranking = Sheet.Range(NM_T10_RANKING)
        Set Target = Sheet.ChartObjects(T10_CHART).Chart
        If Target.SeriesCollection.Count <> 2 Then
            Top10ChartDetail = T10_CHART & ": " & Target.SeriesCollection.Count & " series"
            Exit Function
        End If
        Ranks = SH_REPORTS & "!" & Ranking.Columns(1).Address
        For Index = 1 To 2
            Formula = Target.SeriesCollection(Index).Formula
            Wanted = SH_REPORTS & "!" & Ranking.Columns(5 + Index).Address
            If InStr(1, Formula, Ranks & "," & Wanted, vbBinaryCompare) = 0 Then
                Top10ChartDetail = T10_CHART & " series " & Index & ": " & Formula & ", expected " & Ranks & "," & Wanted
                Exit Function
            End If
        Next Index

End Function


Private Function ChartDetail() As String
'
'==============================================================================
' PURPOSE
'   "" when the chart Share of EAD reads the shares and the Overview's
'   chart EAD by counterparty type the EAD of the rows of the table but
'   the intragroup row and the total, both also from hidden columns;
'   else the first difference.
'==============================================================================
'
    Dim Sheet      As Worksheet    'Reports
    Dim Charts     As Variant      'The two charts
    Dim ReadColumns As Variant     'The column of the table each reads
    Dim Index      As Long         'Chart
    Dim Target     As Chart        'One of them
    Dim Formula    As String       'Its SERIES formula
    Dim Wanted     As String       'The categories and values expected
    Dim Top        As Long         'First row of the table
        Set Sheet = GetSheet(SH_REPORTS)
        Top = Sheet.Range(NM_CT_FIGURES).Row
        Charts = Array(CT_CHART, OV_TYPE_CHART)
        ReadColumns = Array(4, 3)
        For Index = 0 To 1
            Set Target = Sheet.ChartObjects(CStr(Charts(Index))).Chart
            Formula = Target.SeriesCollection(1).Formula
            Wanted = UnionText(Sheet.Range(NM_CT_FIGURES).Columns(1).Offset(0, -1).Cells(1, 1).Column, Top) & "," & _
                     UnionText(Sheet.Range(NM_CT_FIGURES).Columns(ReadColumns(Index)).Column, Top)
            If Target.SeriesCollection.Count <> 1 Or InStr(1, Formula, Wanted, vbBinaryCompare) = 0 Then
                ChartDetail = Charts(Index) & ": " & Formula & ", expected " & Wanted
                Exit Function
            End If
            If Target.PlotVisibleOnly Then
                ChartDetail = Charts(Index) & ": plots visible cells only"
                Exit Function
            End If
        Next Index

End Function


Private Function UnionText( _
    ByVal Column As Long, _
    ByVal Top As Long) _
    As String
'
'==============================================================================
' PURPOSE
'   The cells of a column of the table that a chart reads, as a SERIES
'   formula writes them: "(Reports!$T$25,Reports!$T$27:$T$31)".
'==============================================================================
'
    Dim Sheet   As Worksheet    'Reports
        Set Sheet = GetSheet(SH_REPORTS)
        UnionText = "(" & SH_REPORTS & "!" & Sheet.Cells(Top + CT_ROW_BANK - 1, Column).Address & "," & _
                    SH_REPORTS & "!" & Sheet.Range(Sheet.Cells(Top + CT_ROW_NBFI - 1, Column), _
                    Sheet.Cells(Top + CT_ROW_UNCLASSIFIED - 1, Column)).Address & ")"

End Function


Private Sub AddDetailRow( _
    ByVal Position As Long, _
    ByVal RowDate As Double, _
    ByVal Regime As String, _
    ByVal SetId As String, _
    ByVal Category As String, _
    ByVal Intragroup As String, _
    ByVal Rc As Double, _
    ByVal Pfe As Double, _
    ByVal Ead As Double)
'
'==============================================================================
' PURPOSE
'   Write a row of ResultsHistory directly, at a position from its first
'   data row, as Record run would leave it (#1011).
'==============================================================================
'
    Dim Block   As Variant    'The row
        ReDim Block(1 To 1, 1 To HD_SHEET_COLS)
        SetDetailRow Block, 1, RowDate, Regime, SetId, Category, Intragroup, Rc, Pfe, Ead
        TableRange(GetSheet(SH_RESULTS_HISTORY), OutputFirstRow(SH_RESULTS_HISTORY) + Position - 1, 1, _
                   OutputFirstRow(SH_RESULTS_HISTORY) + Position - 1, HD_SHEET_COLS).Value2 = Block

End Sub


Private Sub SetDetailRow( _
    ByRef Block As Variant, _
    ByVal RowIndex As Long, _
    ByVal RowDate As Double, _
    ByVal Regime As String, _
    ByVal SetId As String, _
    ByVal Category As String, _
    ByVal Intragroup As String, _
    ByVal Rc As Double, _
    ByVal Pfe As Double, _
    ByVal Ead As Double)
'
'==============================================================================
' PURPOSE
'   Fill a row of a ResultsHistory block: an unmargined netting set with
'   no add-on, a fixed fingerprint, recorded; a blank category or flag is
'   left Empty.
'==============================================================================
'
    Dim AssetClass   As Long    'Add-on column
        Block(RowIndex, HD_DATE) = RowDate
        Block(RowIndex, HD_REGIME) = Regime
        Block(RowIndex, HD_SET) = SetId
        Block(RowIndex, HD_CPTY) = "Counterparty of " & SetId
        If Len(Category) > 0 Then Block(RowIndex, HD_CATEGORY) = Category
        If Len(Intragroup) > 0 Then Block(RowIndex, HD_INTRAGROUP) = Intragroup
        Block(RowIndex, HD_MARGINED) = "N"
        Block(RowIndex, HD_RC) = Rc
        Block(RowIndex, HD_PFE) = Pfe
        Block(RowIndex, HD_EAD) = Ead
        For AssetClass = 0 To AC_COUNT - 1
            Block(RowIndex, HD_ADDON_IR + AssetClass) = 0#
        Next AssetClass
        Block(RowIndex, HD_FINGERPRINT) = FINGERPRINT
        Block(RowIndex, HD_SOURCE) = RH_RECORDED_SOURCE

End Sub


Private Function CounterpartyRows() As Range
'
'==============================================================================
' PURPOSE
'   The first CPTY_ROWS data rows of the Counterparties table (#831).
'==============================================================================
'
        Set CounterpartyRows = TableRange(GetSheet(SH_CPTY), TableFirstRow(SH_CPTY), 1, _
                                          TableFirstRow(SH_CPTY) + CPTY_ROWS - 1, CP_NCOLS)

End Function


Private Sub SaveCounterparties()
'
'==============================================================================
' PURPOSE
'   Keep the first CPTY_ROWS rows of Counterparties before a case changes
'   them (#835), for RestoreCounterparties, and switch Excel's events off
'   until then, as TEST_InputValidation does, so that the case's writes
'   raise no Workbook_SheetChange.
'==============================================================================
'
        mSavedCpty = CounterpartyRows().Value2
        mCptyEvents = Application.EnableEvents
        mCptySaved = True
        Application.EnableEvents = False

End Sub


Private Sub RestoreCounterparties()
'
'==============================================================================
' PURPOSE
'   Put back the rows SaveCounterparties kept, and Excel's events as they
'   were, once; without a save it does nothing.
'
' ERROR POLICY
'   Contained: the events are restored whatever happens.
'==============================================================================
'
        If Not mCptySaved Then Exit Sub
        mCptySaved = False
        On Error GoTo Done
        CounterpartyRows().Value2 = mSavedCpty

Done:
        Application.EnableEvents = mCptyEvents

End Sub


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
