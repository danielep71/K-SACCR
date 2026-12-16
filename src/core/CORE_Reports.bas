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
'   row of Results, and the history is the rows of RunHistory. The
'   netting-set detail of ResultsHistory (#1011) is checked against
'   RunHistory: HistoryDetailCheck.
'
'   docs/workbook/REPORTS.md defines every figure.
'
' PUBLIC SURFACE
'   None outside this VBA project. OverviewFigures, HistoryDetailCheck and
'   HistoryKey are Public for CORE_Engine, the facade M_Main calls, and
'   for the tests; Option Private Module keeps them off the supported
'   external surface.
'
' DEPENDENCIES
'   CORE_Config for the RunHistory and ResultsHistory columns and the OV_
'   positions of the result; CORE_Util for text, number and date
'   conversion and the keys of a Collection.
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
'   2026-12-16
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


'
'------------------------------------------------------------------------------
'
'                               RESULTS HISTORY
'
'------------------------------------------------------------------------------
'

Public Function HistoryDetailCheck( _
    ByVal Totals As Variant, _
    ByVal TotalCount As Long, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long, _
    ByVal EveryTotal As Boolean) _
    As String
'
'==============================================================================
'                             HistoryDetailCheck
'------------------------------------------------------------------------------
' PURPOSE
'   Whether the netting-set rows of ResultsHistory add up to the rows of
'   RunHistory (#1011): for each reference date and regime, the EAD, RC
'   and PFE of its netting sets sum to the totals of its RunHistory row,
'   and their number is the row's count of netting sets.
'
' INPUTS
'   Totals: rows of RunHistory, a 1-based two-dimensional array at least
'   RH_SETS columns wide; Empty when TotalCount is 0.
'   TotalCount: the rows of Totals to read.
'   Detail: rows of ResultsHistory, a 1-based two-dimensional array at
'   least HD_EAD columns wide; Empty when DetailCount is 0.
'   DetailCount: the rows of Detail to read.
'   EveryTotal: True to require that every row of Totals is matched, even
'   by no detail row (Record run); False to check only the reference dates
'   and regimes that Detail holds (an import of a ResultsHistory file).
'
' RETURNS
'   "" when the rows agree; otherwise why they do not, for a message:
'   "no RunHistory row for 2026-12-31 CRR", or "the netting sets of
'   2026-12-31 CRR do not add up to RunHistory: EAD 100.5 against 101",
'   the amounts rounded to the cent and written with a point.
'
' BEHAVIOR
'   - A key is the reference date, whole days, and the regime, without
'     case; two rows of Totals with one key, which an accepted file cannot
'     hold, are compared on the first
'   - An amount agrees when the sum and the total differ by at most 0.01,
'     or by 1E-9 of the total for a total above 10,000,000: the files
'     write 15 significant digits, so the sum of the read values can
'     differ from the total in the last digits
'   - The first problem found is returned: first a detail row without a
'     RunHistory row, then the rows of Totals in their order
'
' ERROR POLICY
'   Unexpected errors are raised to the caller.
'
' DEPENDENCIES
'   CORE_Config (RH_ and HD_ columns), CORE_Util (ToSerial, ToDbl, UTxt,
'   KeyIndex, KeyAdd).
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Lookup        As Collection    'Key to the row of Totals
    Dim Sums()        As Double        'EAD, RC and PFE summed per row of Totals
    Dim Counts()      As Long          'Detail rows per row of Totals
    Dim RowIndex      As Long          'Row of Totals or Detail
    Dim Position      As Long          'Row of Totals of a key
    Dim Measure       As Long          'EAD, RC or PFE
    Dim Columns       As Variant       'The RunHistory column of each measure
    Dim DetailColumns As Variant       'The ResultsHistory column of each measure
    Dim Labels        As Variant       'The name of each measure
    Dim Total         As Double        'A total of RunHistory

    'Nothing to compare
        HistoryDetailCheck = vbNullString
        If TotalCount <= 0 And DetailCount <= 0 Then Exit Function
    'The rows of Totals by key
        Set Lookup = New Collection
        If TotalCount > 0 Then
            ReDim Sums(1 To TotalCount, 1 To 3)
            ReDim Counts(1 To TotalCount)
            For RowIndex = 1 To TotalCount
                If KeyIndex(Lookup, HistoryKey(Totals(RowIndex, RH_DATE), Totals(RowIndex, RH_REGIME))) = 0 Then
                    KeyAdd Lookup, HistoryKey(Totals(RowIndex, RH_DATE), Totals(RowIndex, RH_REGIME)), RowIndex
                End If
            Next RowIndex
        End If
        Columns = Array(RH_EAD, RH_RC, RH_PFE)
        DetailColumns = Array(HD_EAD, HD_RC, HD_PFE)
        Labels = Array("EAD", "RC", "PFE")
    'Every detail row belongs to a row of Totals, and adds to it
        For RowIndex = 1 To DetailCount
            Position = KeyIndex(Lookup, HistoryKey(Detail(RowIndex, HD_DATE), Detail(RowIndex, HD_REGIME)))
            If Position = 0 Then
                HistoryDetailCheck = "no RunHistory row for " & _
                                     KeyLabel(Detail(RowIndex, HD_DATE), Detail(RowIndex, HD_REGIME))
                Exit Function
            End If
            Counts(Position) = Counts(Position) + 1
            For Measure = 0 To 2
                Sums(Position, Measure + 1) = Sums(Position, Measure + 1) + _
                    ToDbl(Detail(RowIndex, DetailColumns(Measure)), 0#)
            Next Measure
        Next RowIndex
    'Each row of Totals that is checked has its sums and its count
        For RowIndex = 1 To TotalCount
            If KeyIndex(Lookup, HistoryKey(Totals(RowIndex, RH_DATE), Totals(RowIndex, RH_REGIME))) = RowIndex And _
               (EveryTotal Or Counts(RowIndex) > 0) Then
                If Counts(RowIndex) <> CLng(ToDbl(Totals(RowIndex, RH_SETS), -1#)) Then
                    HistoryDetailCheck = "the netting sets of " & _
                        KeyLabel(Totals(RowIndex, RH_DATE), Totals(RowIndex, RH_REGIME)) & _
                        " do not add up to RunHistory: " & Counts(RowIndex) & " rows against " & _
                        UTxt(Totals(RowIndex, RH_SETS)) & " netting sets"
                    Exit Function
                End If
                For Measure = 0 To 2
                    Total = ToDbl(Totals(RowIndex, Columns(Measure)), 0#)
                    If Not AmountsAgree(Sums(RowIndex, Measure + 1), Total) Then
                        HistoryDetailCheck = "the netting sets of " & _
                            KeyLabel(Totals(RowIndex, RH_DATE), Totals(RowIndex, RH_REGIME)) & _
                            " do not add up to RunHistory: " & Labels(Measure) & " " & _
                            AmountText(Sums(RowIndex, Measure + 1)) & " against " & AmountText(Total)
                        Exit Function
                    End If
                Next Measure
            End If
        Next RowIndex

End Function


Public Function HistoryKey( _
    ByVal ReferenceDate As Variant, _
    ByVal Regime As Variant) _
    As String
'
'==============================================================================
'                                 HistoryKey
'------------------------------------------------------------------------------
' PURPOSE
'   The key of a row of RunHistory or ResultsHistory (#1011): the
'   reference date in whole days and the regime, "46387|CRR".
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        HistoryKey = CStr(Fix(ToSerial(ReferenceDate))) & "|" & UTxt(Regime)

End Function


Private Function KeyLabel( _
    ByVal ReferenceDate As Variant, _
    ByVal Regime As Variant) _
    As String
'
'==============================================================================
'                                  KeyLabel
'------------------------------------------------------------------------------
' PURPOSE
'   A key for the messages: "2026-12-31 CRR"; a date that is not one is
'   shown as it is.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        If ToSerial(ReferenceDate) >= 61# Then
            KeyLabel = IsoDate(ToSerial(ReferenceDate)) & " " & UTxt(Regime)
        Else
            KeyLabel = UTxt(ReferenceDate) & " " & UTxt(Regime)
        End If

End Function


Private Function AmountsAgree( _
    ByVal Sum As Double, _
    ByVal Total As Double) _
    As Boolean
'
'==============================================================================
'                                AmountsAgree
'------------------------------------------------------------------------------
' PURPOSE
'   True when a sum of netting sets and its total agree: within 0.01, or
'   within 1E-9 of the total when that is larger.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Tolerance   As Double    'The difference allowed

        Tolerance = 0.01
        If Abs(Total) * 0.000000001 > Tolerance Then
            Tolerance = Abs(Total) * 0.000000001
        End If
        AmountsAgree = (Abs(Sum - Total) <= Tolerance)

End Function


Private Function AmountText( _
    ByVal Amount As Double) _
    As String
'
'==============================================================================
'                                 AmountText
'------------------------------------------------------------------------------
' PURPOSE
'   An amount for the messages, rounded to the cent and written with a
'   point whatever the regional settings: "300.02", "300".
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        AmountText = Trim$(Str$(Round(Amount, 2)))

End Function
