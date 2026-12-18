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
'   RunHistory: HistoryDetailCheck. The Counterparty type view (#835):
'   the RC, PFE and EAD of a run's netting sets by the report category of
'   their counterparty, and the change of each category's EAD against the
'   previous period on ResultsHistory. The Top 10 view (#836): the
'   counterparties of a run's netting sets ranked by EAD, by the
'   Counterparty ID NettingSets gives each, with the rows of the
'   Overview's table Exposure concentration, and each one's EAD and rank in
'   the previous period on ResultsHistory. The Limits sheet (#837): each
'   counterparty's EAD against its internal limit and the three levels of
'   Params, with the summary of the statuses: LimitsFigures.
'
'   docs/workbook/REPORTS.md defines every figure.
'
' PUBLIC SURFACE
'   None outside this VBA project. OverviewFigures, CounterpartyTypeFigures,
'   CounterpartyTypeChange, Top10Figures, Top10Change, LimitsFigures,
'   LimitsReportRows, HistoryDetailCheck and HistoryKey are Public for
'   CORE_Engine, the facade M_Main calls, and for the tests; Option
'   Private Module keeps them off the supported external surface.
'
' DEPENDENCIES
'   CORE_Config for the RunHistory, ResultsHistory, NettingSets and
'   Counterparties columns, the report categories and the OV_, CT_, T10_
'   and LM_ positions of the results; CORE_Util for text, number and date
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
'                              COUNTERPARTY TYPE
'
'------------------------------------------------------------------------------
'

Public Function CounterpartyTypeFigures( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long) _
    As Variant
'
'==============================================================================
'                           CounterpartyTypeFigures
'------------------------------------------------------------------------------
' PURPOSE
'   The figures of the Counterparty type view (#835): the RC, PFE and EAD
'   of the netting sets of one run by the report category of their
'   counterparty, and each category's share of the total EAD.
'
' INPUTS
'   Regime: the regime of the run, CRR or BCBS.
'   ReferenceDate: its reporting date, a date serial.
'   Detail: netting-set rows as ResultsHistory holds them (#1011), a
'   1-based two-dimensional array at least HD_EAD columns wide; Empty when
'   DetailCount is 0. The current run's rows or those of the sheet.
'   DetailCount: the rows of Detail to read.
'
' RETURNS
'   A zero-based array of CT_SETS + 1 items:
'   - CT_FIGURES: a CT_ROWS x 4 array of the RC, PFE, EAD and share of the
'     total EAD of each row of the table; the share Empty when the total
'     EAD is 0;
'   - CT_COVERAGE: the closing line, how many netting sets are not
'     classified and for how many of banks the intragroup flag is missing;
'   - CT_SETS: the netting sets counted.
'
' BEHAVIOR
'   - A row counts when its regime is Regime and its reference date is
'     ReferenceDate, in whole days
'   - Its category is the one the row holds: BANK, NBFI, CORPORATE, CCP or
'     CLEARING_BROKER; anything else, blank included, is not classified,
'     and is never spread over the other rows
'   - A bank whose intragroup flag is Y adds to the intragroup row as
'     well, which is part of the banks row and is not added to the total;
'     a bank without the flag is counted for the closing line
'   - The total is every netting set counted, so that it equals the
'     totals of the run
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Figures()     As Variant    'CT_FIGURES
    Dim Sums()        As Double     'RC, PFE and EAD by row of the table
    Dim RowIndex      As Long       'Row of Detail
    Dim Place         As Long       'Row of the table of a netting set
    Dim Measure       As Long       'RC, PFE or EAD
    Dim Columns       As Variant    'The ResultsHistory column of each measure
    Dim Amount        As Double     'A measure of a netting set
    Dim SetCount      As Long       'Netting sets counted
    Dim Unclassified  As Long       'Netting sets not classified
    Dim NoFlag        As Long       'Netting sets of banks without the intragroup flag
    Dim Coverage      As String     'CT_COVERAGE
    Dim Result(0 To 2) As Variant   'The result

    'Each netting set of the run adds to the row of its category and to the total
        ReDim Sums(1 To CT_ROWS, 1 To 3)
        Columns = Array(HD_RC, HD_PFE, HD_EAD)
        For RowIndex = 1 To DetailCount
            If UTxt(Detail(RowIndex, HD_REGIME)) = Regime And _
               Fix(ToSerial(Detail(RowIndex, HD_DATE))) = Fix(ReferenceDate) Then
                SetCount = SetCount + 1
                Place = CategoryRow(UTxt(Detail(RowIndex, HD_CATEGORY)))
                If Place = CT_ROW_UNCLASSIFIED Then Unclassified = Unclassified + 1
                For Measure = 0 To 2
                    Amount = ToDbl(Detail(RowIndex, Columns(Measure)), 0#)
                    Sums(Place, Measure + 1) = Sums(Place, Measure + 1) + Amount
                    Sums(CT_ROW_TOTAL, Measure + 1) = Sums(CT_ROW_TOTAL, Measure + 1) + Amount
                    If Place = CT_ROW_BANK And UTxt(Detail(RowIndex, HD_INTRAGROUP)) = "Y" Then
                        Sums(CT_ROW_INTRAGROUP, Measure + 1) = Sums(CT_ROW_INTRAGROUP, Measure + 1) + Amount
                    End If
                Next Measure
                If Place = CT_ROW_BANK Then
                    If UTxt(Detail(RowIndex, HD_INTRAGROUP)) <> "Y" And UTxt(Detail(RowIndex, HD_INTRAGROUP)) <> "N" Then
                        NoFlag = NoFlag + 1
                    End If
                End If
            End If
        Next RowIndex

    'The figures, with each row's share of the total EAD
        ReDim Figures(1 To CT_ROWS, 1 To 4)
        For Place = 1 To CT_ROWS
            For Measure = 1 To 3
                Figures(Place, Measure) = Sums(Place, Measure)
            Next Measure
            If Sums(CT_ROW_TOTAL, 3) <> 0# Then
                Figures(Place, 4) = Sums(Place, 3) / Sums(CT_ROW_TOTAL, 3)
            End If
        Next Place

    'The closing line
        If SetCount = 0 Then
            Coverage = "No VALID " & Regime & " netting set is counted."
        ElseIf Unclassified = 0 Then
            Coverage = "Every netting set is classified by the category of its counterparty on Counterparties."
        Else
            Coverage = Unclassified & " netting set" & IIf(Unclassified = 1, " is", "s are") & _
                       " not classified: no counterparty ID, an ID that is not on Counterparties, " & _
                       "or a counterparty without a category."
        End If
        If NoFlag > 0 Then
            Coverage = Coverage & " The intragroup flag is missing for " & NoFlag & " netting set" & _
                       IIf(NoFlag = 1, vbNullString, "s") & " of banks."
        End If
        Result(CT_FIGURES) = Figures
        Result(CT_COVERAGE) = Coverage
        Result(CT_SETS) = SetCount
        CounterpartyTypeFigures = Result

End Function


Public Function CounterpartyTypeChange( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal Current As Variant, _
    ByVal Totals As Variant, _
    ByVal TotalCount As Long, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long) _
    As Variant
'
'==============================================================================
'                           CounterpartyTypeChange
'------------------------------------------------------------------------------
' PURPOSE
'   The change of the Counterparty type view (#835): each row's EAD in the
'   previous recorded period of the regime, from ResultsHistory (#1011),
'   and its change since.
'
' INPUTS
'   Regime: the regime of the run, CRR or BCBS.
'   ReferenceDate: its reporting date, a date serial.
'   Current: the EAD of each row of the table, a 1-based array of CT_ROWS
'   numbers.
'   Totals: the rows of RunHistory, a 1-based two-dimensional array at
'   least RH_SOURCE columns wide; Empty when TotalCount is 0.
'   TotalCount: the rows of Totals to read.
'   Detail: the rows of ResultsHistory, a 1-based two-dimensional array at
'   least HD_EAD columns wide; Empty when DetailCount is 0.
'   DetailCount: the rows of Detail to read.
'
' RETURNS
'   A zero-based array of CT_NOTE + 1 items:
'   - CT_PREVIOUS_DATE: the reference date of the previous period, or
'     Empty when there is none or ResultsHistory holds none of its netting
'     sets;
'   - CT_CHANGES: a CT_ROWS x 3 array of the previous EAD, the change and
'     the change as a share of the previous EAD, the share Empty when that
'     EAD is 0; Empty without a previous period;
'   - CT_NOTE: the line that says what the change compares, or why there
'     is none.
'
' BEHAVIOR
'   - The previous period is the one of the Overview (#834): the latest
'     reference date of the regime on RunHistory before ReferenceDate
'   - Its netting sets are the rows of ResultsHistory of that date and
'     regime, each in the category recorded with it, not today's
'   - A period whose RunHistory row counts netting sets that ResultsHistory
'     does not hold, as one recorded before #1011 or imported without its
'     detail, gives no change
'   - So does a period whose netting sets on ResultsHistory differ from its
'     RunHistory row in number or in EAD, as when an imported RunHistory
'     file replaced the totals and left the detail of other figures
'
' UPDATED
'   2026-12-18
'==============================================================================
'
    Dim Previous      As Long       'Row of Totals of the previous period; 0 for none
    Dim PreviousDate  As Double     'Its reference date
    Dim Before        As Variant    'Its figures, as CounterpartyTypeFigures gives them
    Dim BeforeRows    As Variant    'Their CT_FIGURES
    Dim Changes()     As Variant    'CT_CHANGES
    Dim Place         As Long       'Row of the table
    Dim Earlier       As Double     'Previous EAD of a row
    Dim Result(0 To 2) As Variant   'The result

    'The previous period of the regime, as the Overview chooses it
        Result(CT_PREVIOUS_DATE) = Empty
        Result(CT_CHANGES) = Empty
        Previous = PreviousPeriodRow(Regime, ReferenceDate, Totals, TotalCount)
        If Previous = 0 Then
            Result(CT_NOTE) = "No earlier " & Regime & " run is recorded on RunHistory: no change is shown."
            CounterpartyTypeChange = Result
            Exit Function
        End If
        PreviousDate = Fix(ToSerial(Totals(Previous, RH_DATE)))

    'Its netting sets on ResultsHistory
        Before = CounterpartyTypeFigures(Regime, PreviousDate, Detail, DetailCount)
        BeforeRows = Before(CT_FIGURES)
        If CLng(Before(CT_SETS)) = 0 And ToDbl(Totals(Previous, RH_SETS), 0#) > 0# Then
            Result(CT_NOTE) = "The " & Regime & " run of " & IsoDate(PreviousDate) & _
                              " on RunHistory has no netting sets on ResultsHistory: no change is shown."
            CounterpartyTypeChange = Result
            Exit Function
        End If

    'Netting sets that do not add up to the totals of the period, as after an import that replaced them
        If Not DetailAgrees(CLng(Before(CT_SETS)), ToDbl(BeforeRows(CT_ROW_TOTAL, 3), 0#), Totals, Previous) Then
            Result(CT_NOTE) = DisagreeNote(Regime, PreviousDate) & "no change is shown."
            CounterpartyTypeChange = Result
            Exit Function
        End If

    'The change of each row
        ReDim Changes(1 To CT_ROWS, 1 To 3)
        For Place = 1 To CT_ROWS
            Earlier = BeforeRows(Place, 3)
            Changes(Place, 1) = Earlier
            Changes(Place, 2) = ToDbl(Current(LBound(Current) + Place - 1), 0#) - Earlier
            If Earlier <> 0# Then
                Changes(Place, 3) = Changes(Place, 2) / Earlier
            End If
        Next Place
        Result(CT_PREVIOUS_DATE) = PreviousDate
        Result(CT_CHANGES) = Changes
        Result(CT_NOTE) = "Change against the " & Regime & " run of " & IsoDate(PreviousDate) & _
                          " on ResultsHistory, each netting set in the category recorded then."
        CounterpartyTypeChange = Result

End Function


Private Function CategoryRow( _
    ByVal Category As String) _
    As Long
'
'==============================================================================
'                                 CategoryRow
'------------------------------------------------------------------------------
' PURPOSE
'   The row of the Counterparty type table (#835) of a report category:
'   CT_ROW_UNCLASSIFIED for blank or any value the contract does not allow.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        Select Case Category
            Case CP_CATEGORY_BANK
                CategoryRow = CT_ROW_BANK
            Case "NBFI"
                CategoryRow = CT_ROW_NBFI
            Case "CORPORATE"
                CategoryRow = CT_ROW_CORPORATE
            Case "CCP"
                CategoryRow = CT_ROW_CCP
            Case "CLEARING_BROKER"
                CategoryRow = CT_ROW_BROKER
            Case Else
                CategoryRow = CT_ROW_UNCLASSIFIED
        End Select

End Function


Private Function DetailAgrees( _
    ByVal SetCount As Long, _
    ByVal Ead As Double, _
    ByVal Totals As Variant, _
    ByVal Previous As Long) _
    As Boolean
'
'==============================================================================
'                                DetailAgrees
'------------------------------------------------------------------------------
' PURPOSE
'   True when the netting sets of a period on ResultsHistory are those its
'   RunHistory row totals: as many as it counts, and an EAD that agrees
'   with its EAD as AmountsAgree compares them (#1035).
'
' UPDATED
'   2026-12-18
'==============================================================================
'
        DetailAgrees = (SetCount = CLng(ToDbl(Totals(Previous, RH_SETS), 0#))) And _
                       AmountsAgree(Ead, ToDbl(Totals(Previous, RH_EAD), 0#))

End Function


Private Function DisagreeNote( _
    ByVal Regime As String, _
    ByVal PreviousDate As Double) _
    As String
'
'==============================================================================
'                                DisagreeNote
'------------------------------------------------------------------------------
' PURPOSE
'   The start of the line that says the netting sets of a period on
'   ResultsHistory do not add up to its RunHistory row; the caller ends
'   it with what is not shown.
'
' UPDATED
'   2026-12-18
'==============================================================================
'
        DisagreeNote = "The netting sets of the " & Regime & " run of " & IsoDate(PreviousDate) & _
                       " on ResultsHistory do not add up to its totals on RunHistory: "

End Function


Private Function PreviousPeriodRow( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal History As Variant, _
    ByVal HistoryCount As Long) _
    As Long
'
'==============================================================================
'                              PreviousPeriodRow
'------------------------------------------------------------------------------
' PURPOSE
'   The row of RunHistory of the previous period of a regime, as
'   OverviewFigures chooses it: the latest reference date before
'   ReferenceDate, in whole days, and of two rows of one date the first;
'   0 when there is none.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim RowIndex    As Long      'Row of History
    Dim RowDate     As Double    'Its reference date
    Dim Latest      As Double    'The latest date found
        Latest = -1#
        For RowIndex = 1 To HistoryCount
            RowDate = ToSerial(History(RowIndex, RH_DATE))
            If UTxt(History(RowIndex, RH_REGIME)) = Regime And RowDate >= 0# And _
               Int(RowDate) < Int(ReferenceDate) Then
                If Int(RowDate) > Latest Then
                    Latest = Int(RowDate)
                    PreviousPeriodRow = RowIndex
                End If
            End If
        Next RowIndex

End Function


'
'------------------------------------------------------------------------------
'
'                                    TOP 10
'
'------------------------------------------------------------------------------
'

Public Function Top10Figures( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long, _
    ByVal Sets As Variant, _
    ByVal Parties As Variant) _
    As Variant
'
'==============================================================================
'                                Top10Figures
'------------------------------------------------------------------------------
' PURPOSE
'   The figures of the Top 10 view (#836): the counterparties of the
'   netting sets of one run ranked by EAD, the ten largest with their
'   share and cumulative share of the total EAD, the summary under them,
'   and the rows of the Overview's table Exposure concentration.
'
' INPUTS
'   Regime: the regime of the run, CRR or BCBS.
'   ReferenceDate: its reporting date, a date serial.
'   Detail: netting-set rows as ResultsHistory holds them (#1011), a
'   1-based two-dimensional array at least HD_EAD columns wide; Empty when
'   DetailCount is 0. The current run's rows or those of the sheet.
'   DetailCount: the rows of Detail to read.
'   Sets: the rows of NettingSets, a 1-based two-dimensional array at
'   least NS_CPTY_ID columns wide, or Empty.
'   Parties: the rows of Counterparties, a 1-based two-dimensional array at
'   least CP_CATEGORY columns wide, or Empty.
'
' RETURNS
'   A zero-based array of T10_SETS + 1 items:
'   - T10_RANKING: a T10_ROWS x T10_COLUMNS array of the rank, name, ID,
'     category, EAD, share and cumulative share of the total EAD of each
'     counterparty ranked; the rows after T10_RANKED Empty, the shares
'     Empty when the total EAD is 0;
'   - T10_SUMMARY: a T10_SUMMARY_ROWS x 2 array of the EAD and share of
'     the counterparties ranked, the other counterparties, the netting
'     sets not ranked and the total;
'   - T10_CONCENTRATION: a row per level of T10_LEVELS of the number of
'     counterparties, their EAD and their share;
'   - T10_COVERAGE: the closing line;
'   - T10_RANKED: the rows of T10_RANKING filled;
'   - T10_PARTIES: the counterparties of the run;
'   - T10_SETS: the netting sets counted.
'
' BEHAVIOR
'   - A row counts when its regime is Regime and its reference date is
'     ReferenceDate, in whole days
'   - Its counterparty is the Counterparty ID that NettingSets gives its
'     netting set today (RunParties); a netting set without one, or
'     naming an ID that is not on Counterparties, is not ranked and is
'     never grouped by name
'   - The counterparties are ranked by decreasing EAD, ties by identifier
'   - The counterparties ranked, the others and the netting sets not
'     ranked add up to the total, every netting set counted
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Keys()        As String     'Key of each counterparty of the run
    Dim Amounts()     As Double     'Its EAD
    Dim Places()      As Long       'Its row of Parties
    Dim PartyCount    As Long       'Counterparties of the run
    Dim NoId          As Long       'Netting sets without a counterparty ID
    Dim Unknown       As Long       'Netting sets naming an ID that is not on Counterparties
    Dim Unranked      As Double     'The EAD of both
    Dim SetCount      As Long       'Netting sets counted
    Dim Total         As Double     'Their EAD
    Dim Order         As Variant    'The counterparties ranked, by their place in Keys
    Dim Ranked        As Long       'Rows of the ranking filled
    Dim Ranking()     As Variant    'T10_RANKING
    Dim Summary()     As Variant    'T10_SUMMARY
    Dim Concentration() As Variant  'T10_CONCENTRATION
    Dim Levels        As Variant    'The levels of the concentration table
    Dim Level         As Long       'Row of the concentration table
    Dim Counted       As Long       'Counterparties of a level
    Dim Rank          As Long       'Rank of a counterparty
    Dim Place         As Long       'Its place in Keys
    Dim Cumulative    As Double     'EAD of the counterparties ranked so far
    Dim OtherTotal    As Double     'EAD of the counterparties after the tenth
    Dim IsRanked()    As Boolean    'Whether each counterparty of Keys is ranked
    Dim Coverage      As String     'T10_COVERAGE
    Dim Others        As Long       'Counterparties after the tenth
    Dim Result(0 To 6) As Variant   'The result

    'The counterparties of the run and the ten largest
        PartyCount = RunParties(Regime, ReferenceDate, Detail, DetailCount, Sets, Parties, Keys, Amounts, Places, _
                                NoId, Unknown, Unranked, SetCount, Total)
        Ranked = PartyCount
        If Ranked > T10_ROWS Then Ranked = T10_ROWS
        Order = TopParties(Keys, Amounts, PartyCount, Ranked)

    'The ranking, with each counterparty's share and the cumulative share
        ReDim Ranking(1 To T10_ROWS, 1 To T10_COLUMNS)
        For Rank = 1 To Ranked
            Place = Order(Rank)
            Cumulative = Cumulative + Amounts(Place)
            Ranking(Rank, 1) = Rank
            Ranking(Rank, 2) = SafeStr(Parties(Places(Place), CP_NAME))
            Ranking(Rank, 3) = SafeStr(Parties(Places(Place), CP_ID))
            Ranking(Rank, 4) = CategoryLabel(UTxt(Parties(Places(Place), CP_CATEGORY)))
            Ranking(Rank, 5) = Amounts(Place)
            If Total <> 0# Then
                Ranking(Rank, 6) = Amounts(Place) / Total
                Ranking(Rank, 7) = Cumulative / Total
            End If
        Next Rank

    'The summary: the ten, the others, the netting sets not ranked, the total
        If PartyCount > Ranked Then
            ReDim IsRanked(1 To PartyCount)
            For Rank = 1 To Ranked
                IsRanked(Order(Rank)) = True
            Next Rank
            For Place = 1 To PartyCount
                If Not IsRanked(Place) Then OtherTotal = OtherTotal + Amounts(Place)
            Next Place
        End If
        ReDim Summary(1 To T10_SUMMARY_ROWS, 1 To 2)
        Summary(T10_SUM_TOP, 1) = Cumulative
        Summary(T10_SUM_OTHERS, 1) = OtherTotal
        Summary(T10_SUM_UNRANKED, 1) = Unranked
        Summary(T10_SUM_TOTAL, 1) = Total
        If Total <> 0# Then
            For Place = 1 To T10_SUMMARY_ROWS
                Summary(Place, 2) = Summary(Place, 1) / Total
            Next Place
        End If

    'The Overview's table Exposure concentration: the largest, the top 3, 5 and 10
        Levels = Split(T10_LEVELS, "|")
        ReDim Concentration(1 To UBound(Levels) + 1, 1 To 3)
        For Level = 1 To UBound(Levels) + 1
            Counted = CLng(Levels(Level - 1))
            If Counted > Ranked Then Counted = Ranked
            Concentration(Level, 1) = Counted
            Concentration(Level, 2) = 0#
            For Rank = 1 To Counted
                Concentration(Level, 2) = Concentration(Level, 2) + Amounts(Order(Rank))
            Next Rank
            If Total <> 0# Then
                Concentration(Level, 3) = Concentration(Level, 2) / Total
            End If
        Next Level

    'The closing line: the counterparties of the run and the netting sets not ranked
        If SetCount = 0 Then
            Coverage = "No VALID " & Regime & " netting set is counted."
        Else
            If PartyCount = 0 Then
                Coverage = "No netting set names a counterparty on Counterparties: none is ranked."
            ElseIf PartyCount <= T10_ROWS Then
                Coverage = "The run has " & PartyCount & " counterpart" & IIf(PartyCount = 1, "y", "ies") & _
                           " on Counterparties: all are ranked."
            Else
                Others = PartyCount - T10_ROWS
                Coverage = "The run has " & PartyCount & " counterparties on Counterparties: the ten largest are " & _
                           "ranked, " & Others & IIf(Others = 1, " is", " are") & " in Other counterparties."
            End If
            If NoId + Unknown = 0 Then
                Coverage = Coverage & " Every netting set names a counterparty on Counterparties."
            Else
                Coverage = Coverage & " Not ranked: " & NoId & " netting set" & IIf(NoId = 1, vbNullString, "s") & _
                           " without a counterparty ID and " & Unknown & " naming an ID that is not on Counterparties."
            End If
        End If
        Result(T10_RANKING) = Ranking
        Result(T10_SUMMARY) = Summary
        Result(T10_CONCENTRATION) = Concentration
        Result(T10_COVERAGE) = Coverage
        Result(T10_RANKED) = Ranked
        Result(T10_PARTIES) = PartyCount
        Result(T10_SETS) = SetCount
        Top10Figures = Result

End Function


Public Function Top10Change( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal CurrentIds As Variant, _
    ByVal CurrentEad As Variant, _
    ByVal Totals As Variant, _
    ByVal TotalCount As Long, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long, _
    ByVal Sets As Variant, _
    ByVal Parties As Variant) _
    As Variant
'
'==============================================================================
'                                 Top10Change
'------------------------------------------------------------------------------
' PURPOSE
'   The previous period of the Top 10 view (#836): the EAD and the rank of
'   each counterparty ranked in the previous recorded period of the
'   regime, from ResultsHistory (#1011), and the change of its EAD since.
'
' INPUTS
'   Regime: the regime of the run, CRR or BCBS.
'   ReferenceDate: its reporting date, a date serial.
'   CurrentIds: the Counterparty ID of each row of the ranking, a 1-based
'   array of T10_ROWS values, blank for a row not filled.
'   CurrentEad: the EAD of each row, a 1-based array of T10_ROWS values.
'   Totals: the rows of RunHistory, a 1-based two-dimensional array at
'   least RH_SOURCE columns wide; Empty when TotalCount is 0.
'   TotalCount: the rows of Totals to read.
'   Detail: the rows of ResultsHistory, a 1-based two-dimensional array at
'   least HD_EAD columns wide; Empty when DetailCount is 0.
'   DetailCount: the rows of Detail to read.
'   Sets: the rows of NettingSets, as for Top10Figures.
'   Parties: the rows of Counterparties, as for Top10Figures.
'
' RETURNS
'   A zero-based array of T10_NOTE + 1 items:
'   - T10_PREVIOUS_DATE: the reference date of the previous period, or
'     Empty when there is none or ResultsHistory holds none of its netting
'     sets;
'   - T10_CHANGES: a T10_ROWS x 3 array of the previous EAD, the previous
'     rank and the change of the EAD, Empty for a counterparty that had no
'     netting set then; Empty without a previous period;
'   - T10_NOTE: the line that says what the previous figures are, or why
'     there are none.
'
' BEHAVIOR
'   - The previous period is the one of the Overview (#834): the latest
'     reference date of the regime on RunHistory before ReferenceDate
'   - Its netting sets are the rows of ResultsHistory of that date and
'     regime, each under the counterparty NettingSets gives it today, and
'     they are ranked as the run's are, every counterparty of the period
'   - A period whose RunHistory row counts netting sets that ResultsHistory
'     does not hold, as one recorded before #1011 or imported without its
'     detail, gives no previous figures
'   - So does a period whose netting sets on ResultsHistory differ from its
'     RunHistory row in number or in EAD, as when an imported RunHistory
'     file replaced the totals and left the detail of other figures
'
' UPDATED
'   2026-12-18
'==============================================================================
'
    Dim Previous      As Long       'Row of Totals of the previous period; 0 for none
    Dim PreviousDate  As Double     'Its reference date
    Dim Keys()        As String     'Key of each counterparty of the period
    Dim Amounts()     As Double     'Its EAD
    Dim Places()      As Long       'Its row of Parties
    Dim PartyCount    As Long       'Counterparties of the period
    Dim NoId          As Long       'Netting sets without a counterparty ID
    Dim Unknown       As Long       'Netting sets naming an ID that is not on Counterparties
    Dim Unranked      As Double     'The EAD of both
    Dim SetCount      As Long       'Netting sets of the period
    Dim Total         As Double     'Their EAD
    Dim Changes()     As Variant    'T10_CHANGES
    Dim Row           As Long       'Row of the ranking
    Dim Key           As String     'Key of its counterparty
    Dim Place         As Long       'Its place in Keys; 0 when it had no netting set then
    Dim Candidate     As Long       'A place in Keys
    Dim Result(0 To 2) As Variant   'The result

    'The previous period of the regime, as the Overview chooses it
        Result(T10_PREVIOUS_DATE) = Empty
        Result(T10_CHANGES) = Empty
        Previous = PreviousPeriodRow(Regime, ReferenceDate, Totals, TotalCount)
        If Previous = 0 Then
            Result(T10_NOTE) = "No earlier " & Regime & " run is recorded on RunHistory: " & _
                               "no previous EAD and rank are shown."
            Top10Change = Result
            Exit Function
        End If
        PreviousDate = Fix(ToSerial(Totals(Previous, RH_DATE)))

    'Its netting sets on ResultsHistory, ranked by counterparty
        PartyCount = RunParties(Regime, PreviousDate, Detail, DetailCount, Sets, Parties, Keys, Amounts, Places, _
                                NoId, Unknown, Unranked, SetCount, Total)
        If SetCount = 0 And ToDbl(Totals(Previous, RH_SETS), 0#) > 0# Then
            Result(T10_NOTE) = "The " & Regime & " run of " & IsoDate(PreviousDate) & _
                               " on RunHistory has no netting sets on ResultsHistory: " & _
                               "no previous EAD and rank are shown."
            Top10Change = Result
            Exit Function
        End If

    'Netting sets that do not add up to the totals of the period, as after an import that replaced them
        If Not DetailAgrees(SetCount, Total, Totals, Previous) Then
            Result(T10_NOTE) = DisagreeNote(Regime, PreviousDate) & "no previous EAD and rank are shown."
            Top10Change = Result
            Exit Function
        End If

    'The previous EAD and rank of each counterparty ranked now
        ReDim Changes(1 To T10_ROWS, 1 To 3)
        For Row = 1 To T10_ROWS
            Key = UTxt(CurrentIds(LBound(CurrentIds) + Row - 1))
            If Len(Key) > 0 Then
                Place = 0
                For Candidate = 1 To PartyCount
                    If Keys(Candidate) = Key Then
                        Place = Candidate
                        Exit For
                    End If
                Next Candidate
                If Place > 0 Then
                    Changes(Row, 1) = Amounts(Place)
                    Changes(Row, 2) = PartyRank(Keys, Amounts, PartyCount, Place)
                    Changes(Row, 3) = ToDbl(CurrentEad(LBound(CurrentEad) + Row - 1), 0#) - Amounts(Place)
                End If
            End If
        Next Row
        Result(T10_PREVIOUS_DATE) = PreviousDate
        Result(T10_CHANGES) = Changes
        Result(T10_NOTE) = "Previous EAD and rank: the " & Regime & " run of " & IsoDate(PreviousDate) & _
                           " on ResultsHistory, each netting set under the counterparty NettingSets gives it today."
        Top10Change = Result

End Function


Private Function RunParties( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long, _
    ByVal Sets As Variant, _
    ByVal Parties As Variant, _
    ByRef Keys() As String, _
    ByRef Amounts() As Double, _
    ByRef Places() As Long, _
    ByRef NoId As Long, _
    ByRef Unknown As Long, _
    ByRef Unranked As Double, _
    ByRef SetCount As Long, _
    ByRef Total As Double) _
    As Long
'
'==============================================================================
'                                 RunParties
'------------------------------------------------------------------------------
' PURPOSE
'   The counterparties of the netting sets of one run (#836): for each,
'   its key, the upper-case Counterparty ID, its EAD and its row of
'   Parties, in Keys, Amounts and Places from 1; returns their number.
'
' BEHAVIOR
'   - A row of Detail counts when its regime is Regime and its reference
'     date is ReferenceDate, in whole days: SetCount and Total
'   - Its counterparty is the Counterparty ID of its netting set on Sets,
'     the first row of that ID; a netting set that is not on Sets or has
'     no ID adds to NoId, one whose ID is not on Parties to Unknown, both
'     to Unranked
'   - IDs and netting-set IDs compare trimmed and case-insensitively, as
'     the input checks of #864 do
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim SetIndex      As Collection    'Row of Sets by netting-set ID
    Dim PartyIndex    As Collection    'Row of Parties by Counterparty ID
    Dim Found         As Collection    'Place in Keys by Counterparty ID
    Dim RowIndex      As Long          'Row of Sets, Parties or Detail
    Dim SetRow        As Long          'Row of Sets of a netting set
    Dim PartyRow      As Long          'Row of Parties of its counterparty
    Dim Place         As Long          'Place of its counterparty in Keys
    Dim CounterpartyId As String       'Its Counterparty ID, upper case
    Dim Amount        As Double        'Its EAD
    Dim PartyCount    As Long          'Counterparties found

    'The netting sets and the counterparties by their IDs, the first row of each
        Set SetIndex = New Collection
        If IsArray(Sets) Then
            For RowIndex = 1 To UBound(Sets, 1)
                If Len(UTxt(Sets(RowIndex, NS_ID))) > 0 Then
                    If KeyIndex(SetIndex, UTxt(Sets(RowIndex, NS_ID))) = 0 Then
                        KeyAdd SetIndex, UTxt(Sets(RowIndex, NS_ID)), RowIndex
                    End If
                End If
            Next RowIndex
        End If
        Set PartyIndex = New Collection
        If IsArray(Parties) Then
            For RowIndex = 1 To UBound(Parties, 1)
                If Len(UTxt(Parties(RowIndex, CP_ID))) > 0 Then
                    If KeyIndex(PartyIndex, UTxt(Parties(RowIndex, CP_ID))) = 0 Then
                        KeyAdd PartyIndex, UTxt(Parties(RowIndex, CP_ID)), RowIndex
                    End If
                End If
            Next RowIndex
        End If

    'Each netting set of the run adds to its counterparty, or to those not ranked
        ReDim Keys(1 To DetailCount + 1)
        ReDim Amounts(1 To DetailCount + 1)
        ReDim Places(1 To DetailCount + 1)
        Set Found = New Collection
        For RowIndex = 1 To DetailCount
            If UTxt(Detail(RowIndex, HD_REGIME)) = Regime And _
               Fix(ToSerial(Detail(RowIndex, HD_DATE))) = Fix(ReferenceDate) Then
                SetCount = SetCount + 1
                Amount = ToDbl(Detail(RowIndex, HD_EAD), 0#)
                Total = Total + Amount
                CounterpartyId = vbNullString
                SetRow = KeyIndex(SetIndex, UTxt(Detail(RowIndex, HD_SET)))
                If SetRow > 0 Then CounterpartyId = UTxt(Sets(SetRow, NS_CPTY_ID))
                PartyRow = 0
                If Len(CounterpartyId) > 0 Then PartyRow = KeyIndex(PartyIndex, CounterpartyId)
                If Len(CounterpartyId) = 0 Then
                    NoId = NoId + 1
                    Unranked = Unranked + Amount
                ElseIf PartyRow = 0 Then
                    Unknown = Unknown + 1
                    Unranked = Unranked + Amount
                Else
                    Place = KeyIndex(Found, CounterpartyId)
                    If Place = 0 Then
                        PartyCount = PartyCount + 1
                        Place = PartyCount
                        KeyAdd Found, CounterpartyId, Place
                        Keys(Place) = CounterpartyId
                        Places(Place) = PartyRow
                    End If
                    Amounts(Place) = Amounts(Place) + Amount
                End If
            End If
        Next RowIndex
        RunParties = PartyCount

End Function


Private Function TopParties( _
    ByRef Keys() As String, _
    ByRef Amounts() As Double, _
    ByVal PartyCount As Long, _
    ByVal Ranked As Long) _
    As Variant
'
'==============================================================================
'                                 TopParties
'------------------------------------------------------------------------------
' PURPOSE
'   The places in Keys of the Ranked largest counterparties, first to
'   last, as a 1-based array of Ranked + 1 items: by decreasing EAD, ties
'   by identifier (PartyBefore). A selection, not a sort, as only the
'   first ten are needed.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Order()       As Variant    'The result
    Dim Chosen()      As Boolean    'A counterparty already ranked
    Dim Rank          As Long       'Rank filled
    Dim Place         As Long       'Place in Keys
    Dim Best          As Long       'The first counterparty not ranked yet
        ReDim Order(1 To Ranked + 1)
        ReDim Chosen(1 To PartyCount + 1)
        For Rank = 1 To Ranked
            Best = 0
            For Place = 1 To PartyCount
                If Not Chosen(Place) Then
                    If Best = 0 Then
                        Best = Place
                    ElseIf PartyBefore(Keys, Amounts, Place, Best) Then
                        Best = Place
                    End If
                End If
            Next Place
            Chosen(Best) = True
            Order(Rank) = Best
        Next Rank
        TopParties = Order

End Function


Private Function PartyRank( _
    ByRef Keys() As String, _
    ByRef Amounts() As Double, _
    ByVal PartyCount As Long, _
    ByVal Place As Long) _
    As Long
'
'==============================================================================
'                                  PartyRank
'------------------------------------------------------------------------------
' PURPOSE
'   The rank of the counterparty at Place in Keys among PartyCount: one
'   more than the counterparties that come before it (PartyBefore).
'
' UPDATED
'   2026-12-16
'==============================================================================
'
    Dim Other   As Long    'Place of another counterparty
        PartyRank = 1
        For Other = 1 To PartyCount
            If Other <> Place Then
                If PartyBefore(Keys, Amounts, Other, Place) Then PartyRank = PartyRank + 1
            End If
        Next Other

End Function


Private Function PartyBefore( _
    ByRef Keys() As String, _
    ByRef Amounts() As Double, _
    ByVal First As Long, _
    ByVal Second As Long) _
    As Boolean
'
'==============================================================================
'                                 PartyBefore
'------------------------------------------------------------------------------
' PURPOSE
'   True when the counterparty at First ranks before the one at Second: a
'   larger EAD, or the same EAD and an identifier that sorts first, as
'   text.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        If Amounts(First) <> Amounts(Second) Then
            PartyBefore = Amounts(First) > Amounts(Second)
        Else
            PartyBefore = StrComp(Keys(First), Keys(Second), vbBinaryCompare) < 0
        End If

End Function


Private Function CategoryLabel( _
    ByVal Category As String) _
    As String
'
'==============================================================================
'                                CategoryLabel
'------------------------------------------------------------------------------
' PURPOSE
'   The label of a report category in the Top 10 table (#836): Not
'   classified for blank or any value the contract does not allow.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        Select Case Category
            Case CP_CATEGORY_BANK
                CategoryLabel = "Bank"
            Case "NBFI"
                CategoryLabel = "NBFI"
            Case "CORPORATE"
                CategoryLabel = "Corporate"
            Case "CCP"
                CategoryLabel = "CCP"
            Case "CLEARING_BROKER"
                CategoryLabel = "Clearing broker"
            Case Else
                CategoryLabel = "Not classified"
        End Select

End Function



'
'------------------------------------------------------------------------------
'
'                                    LIMITS
'
'------------------------------------------------------------------------------
'

Public Function LimitsFigures( _
    ByVal LevelsOk As Boolean, _
    ByVal EarlyLevel As Double, _
    ByVal BreachLevel As Double, _
    ByVal EscalationLevel As Double, _
    ByVal PartyCount As Long, _
    ByRef Ids() As String, _
    ByRef Names() As String, _
    ByRef Categories() As String, _
    ByRef Intragroups() As String, _
    ByRef Limits() As Double, _
    ByRef LimitKinds() As Long, _
    ByVal SetCount As Long, _
    ByRef SetKeys() As String, _
    ByRef SetValid() As Boolean, _
    ByRef SetEad() As Double) _
    As Variant
'
'==============================================================================
'                                LimitsFigures
'------------------------------------------------------------------------------
' PURPOSE
'   The figures of the Limits sheet (#837): each counterparty's EAD, limit,
'   utilisation, headroom and status, ordered from the most critical, and
'   the summary of the statuses.
'
' WHY THIS EXISTS
'   The limits are an input of the run. Comparing each counterparty's EAD
'   with its limit and with the three levels of Params is a calculation on
'   figures the run already has; it reads no sheet, so the tests reach
'   every threshold without a workbook.
'
' INPUTS
'   LevelsOk: the three levels are numbers above zero that increase.
'   EarlyLevel, BreachLevel, EscalationLevel: the levels, as a fraction of
'   the limit.
'   PartyCount: the counterparties of Counterparties that the run accepted.
'   Ids, Names, Categories, Intragroups, Limits, LimitKinds: one entry per
'   counterparty from 1; Ids as entered, matched trimmed and without
'   regard to case, Categories an upper-case report category code or
'   blank, Intragroups Y, N or blank, LimitKinds LIMIT_NONE, LIMIT_VALID
'   or LIMIT_BAD.
'   SetCount: the netting sets of the regime shown.
'   SetKeys, SetValid, SetEad: one entry per netting set from 1: its
'   upper-case Counterparty ID (blank for none, # for an error value),
'   whether its EAD was calculated, and that EAD.
'
' RETURNS
'   A zero-based array of LM_FIG_SETS + 1 items: LM_FIG_ROWS, a
'   PartyCount x LM_NCOLS array; LM_FIG_COUNTS and LM_FIG_AMOUNTS, arrays
'   of LM_SUMMARY_ITEMS from 1; LM_FIG_ROWCOUNT and LM_FIG_SETS.
'
' BEHAVIOR
'   - A counterparty without a usable limit is NO LIMIT; with levels that
'     are not valid its status is blank
'   - A limit of zero is EARLY WARNING while the EAD is above zero, with no
'     utilisation, and OK otherwise
'   - Otherwise the utilisation is EAD / limit: above the escalation level
'     ESCALATION, above the breach level BREACH, from the early-warning
'     level EARLY WARNING, else OK
'   - Netting sets that are not VALID add no EAD: the counterparty's EAD is
'     a lower bound, said in its note, and INCOMPLETE replaces OK only
'   - The rows run from ESCALATION down to NO LIMIT, by decreasing
'     utilisation, then EAD, then ID
'   - The last two items of the summary count the netting sets with no
'     Counterparty ID and those naming an ID that is not accepted
'
' ERROR POLICY
'   None of its own.
'
' DEPENDENCIES
'   CORE_Config for the columns and statuses; CORE_Util for the keys.
'
' NOTES
'   docs/workbook/REPORTS.md and the Limits sheet help define every figure.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
    Dim Index         As Collection    'Position of each counterparty by upper-case ID
    Dim Sets()        As Long          'Netting sets of each counterparty
    Dim Valids()      As Long          'Of which VALID
    Dim Ead()         As Double        'Their EAD
    Dim Utilisation() As Double        'Sort key: EAD / limit; huge for a limit of zero, -1 for none
    Dim Status()      As String        'Status of each counterparty
    Dim Notes()       As String        'Its note
    Dim Position      As Long          'Counterparty, from 1
    Dim SetIndex      As Long          'Netting set, from 1
    Dim SetKey        As String        'Its counterparty key
    Dim Rate          As Double        'EAD / limit
    Dim Missing       As Long          'Netting sets of a counterparty that are not VALID
    Dim Order         As Variant       'Positions, most critical first
    Dim Rank          As Long          'Row of the result
    Dim Item          As Long          'Item of the summary
    Dim Table()        As Variant       'LM_FIG_ROWS
    Dim Counts()      As Long          'LM_FIG_COUNTS
    Dim Amounts()     As Double        'LM_FIG_AMOUNTS
    Dim Result(0 To 4) As Variant      'The result

    'The counterparties by their IDs and the sums of their netting sets
        Set Index = New Collection
        If PartyCount > 0 Then
            ReDim Sets(1 To PartyCount)
            ReDim Valids(1 To PartyCount)
            ReDim Ead(1 To PartyCount)
            ReDim Utilisation(1 To PartyCount)
            ReDim Status(1 To PartyCount)
            ReDim Notes(1 To PartyCount)
            For Position = 1 To PartyCount
                KeyAdd Index, UTxt(Ids(Position)), Position
            Next Position
        End If
        ReDim Counts(1 To LM_SUMMARY_ITEMS)
        ReDim Amounts(1 To LM_SUMMARY_ITEMS)
        For SetIndex = 1 To SetCount
            SetKey = SetKeys(SetIndex)
            Position = 0
            If Len(SetKey) > 0 And SetKey <> "#" Then Position = KeyIndex(Index, SetKey)
            If Position > 0 Then
                Sets(Position) = Sets(Position) + 1
                If SetValid(SetIndex) Then
                    Valids(Position) = Valids(Position) + 1
                    Ead(Position) = Ead(Position) + SetEad(SetIndex)
                End If
            Else
                Item = LM_SUM_UNKNOWN
                If Len(SetKey) = 0 Or SetKey = "#" Then Item = LM_SUM_NO_ID
                Counts(Item) = Counts(Item) + 1
                If SetValid(SetIndex) Then Amounts(Item) = Amounts(Item) + SetEad(SetIndex)
            End If
        Next SetIndex

    'The status, utilisation and note of each counterparty
        For Position = 1 To PartyCount
            Utilisation(Position) = -1#
            Missing = Sets(Position) - Valids(Position)
            If LimitKinds(Position) <> LIMIT_VALID Then
                Status(Position) = LS_NO_LIMIT
                If LimitKinds(Position) = LIMIT_BAD Then
                    Notes(Position) = "The limit is not a number from 0 up: see CP-LIMIT on Checks."
                End If
            ElseIf Not LevelsOk Then
                Notes(Position) = "The limit levels on Params are not valid: see PRM-LIMITS on Checks."
            ElseIf Limits(Position) = 0# Then
                If Ead(Position) > 0# Then
                    Status(Position) = LS_EARLY
                    Utilisation(Position) = 1E+300
                    Notes(Position) = "The limit is zero and the EAD is above zero."
                Else
                    Status(Position) = LS_OK
                    Utilisation(Position) = 0#
                End If
            Else
                Rate = Ead(Position) / Limits(Position)
                Utilisation(Position) = Rate
                If Rate > EscalationLevel Then
                    Status(Position) = LS_ESCALATION
                ElseIf Rate > BreachLevel Then
                    Status(Position) = LS_BREACH
                ElseIf Rate >= EarlyLevel Then
                    Status(Position) = LS_EARLY
                Else
                    Status(Position) = LS_OK
                End If
            End If
            If Sets(Position) = 0 And Len(Notes(Position)) = 0 Then
                Notes(Position) = "No netting set names this counterparty."
            End If
            If Missing > 0 Then
                If Status(Position) = LS_OK Then Status(Position) = LS_INCOMPLETE
                If Len(Notes(Position)) > 0 Then Notes(Position) = Notes(Position) & " "
                Notes(Position) = Notes(Position) & "The EAD is a lower bound: " & Missing & " of " & _
                                  Sets(Position) & " netting set" & IIf(Sets(Position) = 1, vbNullString, "s") & _
                                  " not VALID."
            End If
        Next Position

    'The rows, most critical first
        Order = LimitOrder(PartyCount, Ids, Status, Utilisation, Ead)
        If PartyCount > 0 Then ReDim Table(1 To PartyCount, 1 To LM_NCOLS)
        For Rank = 1 To PartyCount
            Position = Order(Rank)
            Table(Rank, LM_ID) = Ids(Position)
            Table(Rank, LM_NAME) = Names(Position)
            If Len(Categories(Position)) > 0 Then Table(Rank, LM_CATEGORY) = CategoryLabel(Categories(Position))
            Table(Rank, LM_INTRAGROUP) = Intragroups(Position)
            Table(Rank, LM_SETS) = Sets(Position)
            Table(Rank, LM_VALID) = Valids(Position)
            Table(Rank, LM_EAD) = Ead(Position)
            If LimitKinds(Position) = LIMIT_VALID Then
                Table(Rank, LM_LIMIT) = Limits(Position)
                Table(Rank, LM_HEADROOM) = Limits(Position) - Ead(Position)
                'No utilisation without valid levels: -1 only places the row in the sort
                If Limits(Position) > 0# And Utilisation(Position) >= 0# Then Table(Rank, LM_UTILISATION) = Utilisation(Position)
            End If
            Table(Rank, LM_STATUS) = Status(Position)
            Table(Rank, LM_NOTE) = Notes(Position)
            Item = StatusItem(Status(Position))
            If Item > 0 Then
                Counts(Item) = Counts(Item) + 1
                Amounts(Item) = Amounts(Item) + Ead(Position)
            End If
        Next Rank

    'The result
        If PartyCount > 0 Then Result(LM_FIG_ROWS) = Table
        Result(LM_FIG_COUNTS) = Counts
        Result(LM_FIG_AMOUNTS) = Amounts
        Result(LM_FIG_ROWCOUNT) = PartyCount
        Result(LM_FIG_SETS) = SetCount
        LimitsFigures = Result

End Function


Public Function LimitsReportRows( _
    ByVal Table As Variant, _
    ByVal RowCount As Long) _
    As Variant
'
'==============================================================================
'                              LimitsReportRows
'------------------------------------------------------------------------------
' PURPOSE
'   The table of the Limits view of the Reports sheet (#837): the most
'   critical counterparties with a limit, from the rows of the Limits sheet.
'
' INPUTS
'   Table: the rows LimitsFigures returned, LM_NCOLS wide, most critical
'   first; Empty when RowCount is 0.
'   RowCount: the rows of Table.
'
' RETURNS
'   A zero-based array of 3 items: the ranking, LMR_ROWS x LMR_COLUMNS
'   (rank, name, ID, category, EAD, limit, utilisation, headroom, status),
'   the rows after the last one shown Empty; the number of rows shown; and
'   the number of counterparties with a limit and a status.
'
' BEHAVIOR
'   - A counterparty counts when its status is neither NO LIMIT nor blank
'   - The first LMR_ROWS of them, in the order of Table, are shown
'
' UPDATED
'   2026-12-17
'==============================================================================
'
    Dim Ranking()     As Variant    'The table
    Dim Shown         As Long       'Rows filled
    Dim WithLimit     As Long       'Counterparties with a limit and a status
    Dim RowIndex      As Long       'Row of Table
    Dim StatusText    As String     'Its status
    Dim Result(0 To 2) As Variant   'The result

        ReDim Ranking(1 To LMR_ROWS, 1 To LMR_COLUMNS)
        For RowIndex = 1 To RowCount
            StatusText = SafeStr(Table(RowIndex, LM_STATUS))
            If Len(StatusText) > 0 And StatusText <> LS_NO_LIMIT Then
                WithLimit = WithLimit + 1
                If Shown < LMR_ROWS Then
                    Shown = Shown + 1
                    Ranking(Shown, 1) = Shown
                    Ranking(Shown, 2) = Table(RowIndex, LM_NAME)
                    Ranking(Shown, 3) = Table(RowIndex, LM_ID)
                    Ranking(Shown, 4) = Table(RowIndex, LM_CATEGORY)
                    Ranking(Shown, 5) = Table(RowIndex, LM_EAD)
                    Ranking(Shown, 6) = Table(RowIndex, LM_LIMIT)
                    Ranking(Shown, 7) = Table(RowIndex, LM_UTILISATION)
                    Ranking(Shown, 8) = Table(RowIndex, LM_HEADROOM)
                    Ranking(Shown, 9) = StatusText
                End If
            End If
        Next RowIndex
        Result(0) = Ranking
        Result(1) = Shown
        Result(2) = WithLimit
        LimitsReportRows = Result

End Function


Private Function StatusItem( _
    ByVal Status As String) _
    As Long
'
'------------------------------------------------------------------------------
'                         FIND THE ITEM OF A STATUS
'------------------------------------------------------------------------------
' PURPOSE
'   The item of the Limits summary that counts a status (#837); 0 for a
'   blank status, which the summary does not count.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------
'
        Select Case Status
            Case LS_OK
                StatusItem = LM_SUM_OK
            Case LS_EARLY
                StatusItem = LM_SUM_EARLY
            Case LS_BREACH
                StatusItem = LM_SUM_BREACH
            Case LS_ESCALATION
                StatusItem = LM_SUM_ESCAL
            Case LS_NO_LIMIT
                StatusItem = LM_SUM_NO_LIMIT
            Case LS_INCOMPLETE
                StatusItem = LM_SUM_INCOMPLETE
            Case Else
                StatusItem = 0
        End Select

End Function


Private Function LimitOrder( _
    ByVal PartyCount As Long, _
    ByRef Ids() As String, _
    ByRef Status() As String, _
    ByRef Utilisation() As Double, _
    ByRef Ead() As Double) _
    As Variant
'
'------------------------------------------------------------------------------
'                    ORDER THE COUNTERPARTIES BY SEVERITY
'------------------------------------------------------------------------------
' PURPOSE
'   The positions 1 to PartyCount of the Limits rows ordered by severity
'   of their status, then decreasing utilisation, EAD and increasing ID
'   (#837), by a stable merge sort. The result is 1-based.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------
'
    Dim Source()      As Long       'The order being merged
    Dim Target()      As Long       'The order built
    Dim Width         As Long       'Length of the runs merged
    Dim Start         As Long       'First position of a pair of runs
    Dim Middle        As Long       'End of the first run
    Dim Finish        As Long       'End of the second run
    Dim LeftPos          As Long       'Next of the first run
    Dim RightPos         As Long       'Next of the second run
    Dim Place         As Long       'Next place of Target
    Dim Position      As Long       'Counterparty

    'Nothing to order
        If PartyCount = 0 Then
            LimitOrder = Array()
            Exit Function
        End If

    'Start from the order of the rows and merge runs of doubling width
        ReDim Source(1 To PartyCount)
        ReDim Target(1 To PartyCount)
        For Position = 1 To PartyCount
            Source(Position) = Position
        Next Position
        Width = 1
        Do While Width < PartyCount
            Place = 1
            Start = 1
            Do While Start <= PartyCount
                Middle = Start + Width - 1
                If Middle > PartyCount Then Middle = PartyCount
                Finish = Start + 2 * Width - 1
                If Finish > PartyCount Then Finish = PartyCount
                LeftPos = Start
                RightPos = Middle + 1
                Do While LeftPos <= Middle Or RightPos <= Finish
                    If RightPos > Finish Then
                        Target(Place) = Source(LeftPos)
                        LeftPos = LeftPos + 1
                    ElseIf LeftPos > Middle Then
                        Target(Place) = Source(RightPos)
                        RightPos = RightPos + 1
                    ElseIf LimitBefore(Source(RightPos), Source(LeftPos), Ids, Status, Utilisation, Ead) Then
                        Target(Place) = Source(RightPos)
                        RightPos = RightPos + 1
                    Else
                        Target(Place) = Source(LeftPos)
                        LeftPos = LeftPos + 1
                    End If
                    Place = Place + 1
                Loop
                Start = Start + 2 * Width
            Loop
            For Position = 1 To PartyCount
                Source(Position) = Target(Position)
            Next Position
            Width = 2 * Width
        Loop
        LimitOrder = Source

End Function


Private Function LimitBefore( _
    ByVal First As Long, _
    ByVal Second As Long, _
    ByRef Ids() As String, _
    ByRef Status() As String, _
    ByRef Utilisation() As Double, _
    ByRef Ead() As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                      COMPARE TWO LIMITS ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Whether counterparty First comes strictly before Second on Limits
'   (#837): the more severe status, then the higher utilisation, the
'   higher EAD, the lower ID.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------
'
    Dim FirstRank     As Long       'Severity of First, 1 the most severe
    Dim SecondRank    As Long       'Severity of Second

    'The severity of the status
        FirstRank = StatusSeverity(Status(First))
        SecondRank = StatusSeverity(Status(Second))
        If FirstRank <> SecondRank Then
            LimitBefore = (FirstRank < SecondRank)
        ElseIf Utilisation(First) <> Utilisation(Second) Then
            LimitBefore = (Utilisation(First) > Utilisation(Second))
        ElseIf Ead(First) <> Ead(Second) Then
            LimitBefore = (Ead(First) > Ead(Second))
        Else
            LimitBefore = (StrComp(UTxt(Ids(First)), UTxt(Ids(Second)), vbBinaryCompare) < 0)
        End If

End Function


Private Function StatusSeverity( _
    ByVal Status As String) _
    As Long
'
'------------------------------------------------------------------------------
'                       RANK A STATUS BY SEVERITY
'------------------------------------------------------------------------------
' PURPOSE
'   1 for ESCALATION down to 6 for NO LIMIT, 7 for a blank status (#837).
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------
'
        Select Case Status
            Case LS_ESCALATION
                StatusSeverity = 1
            Case LS_BREACH
                StatusSeverity = 2
            Case LS_EARLY
                StatusSeverity = 3
            Case LS_INCOMPLETE
                StatusSeverity = 4
            Case LS_OK
                StatusSeverity = 5
            Case LS_NO_LIMIT
                StatusSeverity = 6
            Case Else
                StatusSeverity = 7
        End Select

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
