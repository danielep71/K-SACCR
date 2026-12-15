Attribute VB_Name = "CORE_Reports"
'==============================================================================
' MODULE: CORE_Reports
'------------------------------------------------------------------------------
' PURPOSE
'   Compute the figures of the views of the Reports sheet (#833) from the
'   values M_Main reads and passes in. The Overview (#834): the run's EAD,
'   RC and PFE against the previous recorded period of the same regime on
'   RunHistory (#832), and the history of the totals by reference date.
'   No SA-CCR figure is calculated here: the totals are those of the TOTAL
'   row of Results, and the history is the rows of RunHistory.
'
'   docs/workbook/REPORTS.md defines every figure.
'
' PUBLIC SURFACE
'   None outside this VBA project. OverviewFigures is Public for
'   CORE_Engine, the facade M_Main calls, and for the tests; Option
'   Private Module keeps it off the supported external surface.
'
' DEPENDENCIES
'   CORE_Config for the RunHistory columns and the OV_ positions of the
'   result; CORE_Util for text, number and
'   date conversion.
'
' STATE OWNERSHIP
'   None: every figure is computed from the arguments of one call.
'
' ERROR POLICY
'   Unexpected errors are raised to the caller, which writes no figure
'   unless every figure was computed.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults.
'
' UPDATED
'   2026-12-15
'
' AUTHOR
'   Daniele Penza
'==============================================================================

'------------------------------------------------------------------------------
' MODULE SETTINGS
'------------------------------------------------------------------------------
    'Require explicit declarations; keep the module inside this project.
    Option Explicit
    Option Private Module


'
'------------------------------------------------------------------------------
'
'                                   OVERVIEW
'
'------------------------------------------------------------------------------
'

Public Function OverviewFigures( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal Current As Variant, _
    ByVal History As Variant, _
    ByVal HistoryCount As Long, _
    ByVal MaxPoints As Long) _
    As Variant
'
'==============================================================================
'                               OverviewFigures
'------------------------------------------------------------------------------
' PURPOSE
'   The figures of the Overview (#834): the change of the run's EAD, RC
'   and PFE against the previous recorded period of its regime, and the
'   totals of the recent periods for the trend.
'
' INPUTS
'   Regime: the regime of the totals, CRR or BCBS.
'   ReferenceDate: the reporting date of the run, a date serial.
'   Current: the run's EAD, RC and PFE, a 1-based array of three numbers.
'   History: the rows of RunHistory, a 1-based two-dimensional array at
'   least RH_SOURCE columns wide; Empty when HistoryCount is 0.
'   HistoryCount: the rows of History to read.
'   MaxPoints: the rows of the history table, 2 or more.
'
' RETURNS
'   A zero-based array of OV_EARLIER + 1 items:
'   - OV_PREVIOUS_DATE: the reference date of the previous period, or
'     Empty when there is none;
'   - OV_FIGURES: a 3 x 4 array (EAD, RC, PFE) of the current total, the
'     previous one, the change and the change as a share of the previous
'     total; the last three Empty without a previous period, the share
'     Empty when the previous total is 0;
'   - OV_POINTS: a MaxPoints x 5 array of the reference date, EAD, RC, PFE
'     and source, oldest first, the run last as OV_THIS_RUN, the rows
'     after OV_POINT_COUNT Empty;
'   - OV_POINT_COUNT: the rows of OV_POINTS filled: 0 without a previous
'     period, so that no trend is drawn, else the earlier periods kept
'     plus the run;
'   - OV_NOTE: the line that says what the change compares;
'   - OV_EARLIER: the earlier periods of the regime on RunHistory.
'
' BEHAVIOR
'   - A row counts when its regime is Regime and its reference date is a
'     date before ReferenceDate; the run stands for its own reference
'     date, and later periods are left out
'   - Two rows of one reference date count once, the first
'   - The previous period is the latest such date; the history keeps the
'     MaxPoints - 1 latest, oldest first
'
' UPDATED
'   2026-12-15
'==============================================================================
'
    Dim Dates()       As Double     'Reference dates of the rows that count
    Dim Rows()        As Long       'Their rows of History
    Dim Earlier       As Long       'Rows that count
    Dim RowIndex      As Long       'Row of History
    Dim Position      As Long       'Place in Dates, sorted
    Dim Slot          As Long       'Place moved up during the insertion
    Dim RowDate       As Double     'Reference date of a row
    Dim Duplicate     As Boolean    'The date is already in Dates
    Dim Figures()     As Variant    'OV_FIGURES
    Dim Points()      As Variant    'OV_POINTS
    Dim PointCount    As Long       'OV_POINT_COUNT
    Dim FirstKept     As Long       'First place in Dates kept for the history
    Dim Measure       As Long       'EAD, RC or PFE
    Dim Previous      As Double     'Previous total of a measure
    Dim Result(0 To 5) As Variant   'The result

    'The earlier periods of the regime, sorted by date as they are found
        If MaxPoints < 2 Then
            Err.Raise vbObjectError + 1, "CORE_Reports.OverviewFigures", _
                "The history needs at least two rows, not " & MaxPoints & "."
        End If
        If HistoryCount > 0 Then
            ReDim Dates(1 To HistoryCount)
            ReDim Rows(1 To HistoryCount)
        End If
        For RowIndex = 1 To HistoryCount
            RowDate = ToSerial(History(RowIndex, RH_DATE))
            If UTxt(History(RowIndex, RH_REGIME)) = Regime And RowDate >= 0# And _
               Int(RowDate) < Int(ReferenceDate) Then
                RowDate = Int(RowDate)
                Duplicate = False
                For Position = 1 To Earlier
                    If Dates(Position) = RowDate Then Duplicate = True
                Next Position
                If Not Duplicate Then
                    Earlier = Earlier + 1
                    Slot = Earlier
                    Do While Slot > 1
                        If Dates(Slot - 1) <= RowDate Then Exit Do
                        Dates(Slot) = Dates(Slot - 1)
                        Rows(Slot) = Rows(Slot - 1)
                        Slot = Slot - 1
                    Loop
                    Dates(Slot) = RowDate
                    Rows(Slot) = RowIndex
                End If
            End If
        Next RowIndex

    'The change against the latest of them
        ReDim Figures(1 To 3, 1 To 4)
        For Measure = 1 To 3
            Figures(Measure, 1) = ToDbl(Current(LBound(Current) + Measure - 1))
            If Earlier > 0 Then
                Previous = ToDbl(History(Rows(Earlier), RH_EAD + Measure - 1))
                Figures(Measure, 2) = Previous
                Figures(Measure, 3) = Figures(Measure, 1) - Previous
                If Previous <> 0# Then
                    Figures(Measure, 4) = Figures(Measure, 3) / Previous
                End If
            End If
        Next Measure

    'The history: the latest earlier periods, then the run
        ReDim Points(1 To MaxPoints, 1 To 5)
        If Earlier > 0 Then
            FirstKept = Earlier - (MaxPoints - 1) + 1
            If FirstKept < 1 Then FirstKept = 1
            For Position = FirstKept To Earlier
                PointCount = PointCount + 1
                Points(PointCount, 1) = Dates(Position)
                For Measure = 1 To 3
                    Points(PointCount, 1 + Measure) = ToDbl(History(Rows(Position), RH_EAD + Measure - 1))
                Next Measure
                Points(PointCount, 5) = UTxt(History(Rows(Position), RH_SOURCE))
            Next Position
            PointCount = PointCount + 1
            Points(PointCount, 1) = Int(ReferenceDate)
            For Measure = 1 To 3
                Points(PointCount, 1 + Measure) = Figures(Measure, 1)
            Next Measure
            Points(PointCount, 5) = OV_THIS_RUN
        End If

    'The result, with the line that says what the change compares
        If Earlier > 0 Then
            Result(OV_PREVIOUS_DATE) = Dates(Earlier)
            Result(OV_NOTE) = "Change against the " & Regime & " run of " & IsoDate(Dates(Earlier)) & _
                              " on RunHistory; " & Earlier & " earlier " & Regime & " period" & _
                              IIf(Earlier = 1, vbNullString, "s") & " recorded."
        Else
            Result(OV_PREVIOUS_DATE) = Empty
            Result(OV_NOTE) = "No earlier " & Regime & " run is recorded on RunHistory: " & _
                              "no change and no trend are shown."
        End If
        Result(OV_FIGURES) = Figures
        Result(OV_POINTS) = Points
        Result(OV_POINT_COUNT) = PointCount
        Result(OV_EARLIER) = Earlier
        OverviewFigures = Result

End Function


Private Function IsoDate( _
    ByVal Serial As Double) _
    As String
'
'==============================================================================
'                                   IsoDate
'------------------------------------------------------------------------------
' PURPOSE
'   A date serial as yyyy-mm-dd, whatever the regional settings.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
        IsoDate = Format$(Year(Serial), "0000") & "-" & Format$(Month(Serial), "00") & "-" & _
                  Format$(Day(Serial), "00")

End Function
