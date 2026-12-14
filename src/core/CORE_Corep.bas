Attribute VB_Name = "CORE_Corep"
'==============================================================================
' MODULE: CORE_Corep
'------------------------------------------------------------------------------
' PURPOSE
'   Compute the cells of the COREP C 34 sheets that K-SACCR fills (#666):
'   C 34.02.a on both z-axes, C 34.03(0001) and C 34.06, from the rows of a
'   run's output and input sheets. Every cell is a count, a sum, a split by
'   sign or a ranking of what the run wrote on Results, TradeCalc and
'   HedgingSets and of the inputs of NettingSets, Trades and Counterparties.
'   No SA-CCR figure is calculated here.
'
'   docs/corep/C34.md defines every cell and tools/corep.py is its Python
'   reference. Only the CRR netting sets whose Status is VALID are read,
'   with the TradeCalc legs that are OK in them. The cells and their
'   measures are those of docs/corep/c34-mapping.json, in the generated
'   block of CellList that tools/corep.py --vba writes and --check checks.
'
' PUBLIC SURFACE
'   None outside this VBA project. CorepValues, CorepTargets,
'   CorepCompleteness and CorepSheetNames are Public for CORE_Engine and
'   the tests; Option Private Module keeps them off the supported external
'   surface.
'
' DEPENDENCIES
'   CORE_Config for the columns, regimes and C34_TOP_COUNTERPARTIES;
'   CORE_Util for text and number conversion and the Collection index
'   (KeyIndex, KeyAdd).
'
' STATE OWNERSHIP
'   None in the workbook: M_Main reads the sheets, passes their rows and
'   writes the cells. The rows are kept in module arrays for one call of
'   CorepValues and released after it.
'
' ERROR POLICY
'   Unexpected errors are raised to the caller, which writes no cell
'   unless every cell was computed.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults.
'
' UPDATED
'   2026-12-14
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

'------------------------------------------------------------------------------
' SHEETS AND COLUMNS
'------------------------------------------------------------------------------
    'The eight sheets and the workbook names over their value cells.
        Private Const SHEET_LIST As String = "C_34.02.a(0001)=Corep_C3402aAll|C_34.02.a(0002)=Corep_C3402aNoCCP|" & _
            "C_34.02.b(0001)=Corep_C3402bAll|C_34.02.b(0002)=Corep_C3402bNoCCP|C_34.03(0001)=Corep_C3403SACCR|" & _
            "C_34.03(0002)=Corep_C3403Simple|C_34.06=Corep_C3406|C_34.10=Corep_C3410"
        Private Const SHEET_ALL     As String = "C_34.02.a(0001)"    'C 34.02.a, all CCR exposures
        Private Const SHEET_NO_CCP  As String = "C_34.02.a(0002)"    'C 34.02.a, without exposures to CCPs
        Private Const SHEET_RISK    As String = "C_34.03(0001)"      'C 34.03, SA-CCR by risk category
        Private Const SHEET_TOP     As String = "C_34.06"            'C 34.06, top twenty counterparties
        Private Const OPEN_ROW      As String = "open"               'The open row of C 34.06 in the mapping
    'Columns read here besides those of CORE_Config.
        Private Const TC_HEDGING_SET As Long = 5     'TradeCalc: hedging-set key, such as IR|EUR|STD
        Private Const HS_NS          As Long = 1     'HedgingSets: NettingSetID
        Private Const HS_AC          As Long = 2     'HedgingSets: asset class
        Private Const HS_KEY         As Long = 3     'HedgingSets: hedging-set key
        Private Const HS_ADDON       As Long = 11    'HedgingSets: add-on of the netting set's EAD calculation
    'The asset classes, in the order of the add-on columns of Results.
        Private Const AC_LIST        As String = "IR|FX|CR|EQ|CO|OT"
        Private Const AC_COUNT       As Long = 6
    'C 34.03: the rows read by class, by commodity group and by rank.
        Private Const CLASS_ROWS     As String = "0050=IR|0120=FX|0190=CR|0230=EQ|0270=CO|0340=OT"
        Private Const EXCLUSIVE_ROWS As String = "0060=IR|0130=FX|0200=CR|0240=EQ|0280=CO"
        Private Const NAME_ROWS      As String = "0210=CR:N|0220=CR:Y|0250=EQ:N|0260=EQ:Y"
        Private Const GROUP_ROWS     As String = "0290=ENERGY|0300=METALS|0310=AGRICULTURAL|0320=CLIMATIC|0330=OTHER"
        Private Const CURRENCY_ROWS  As String = "0070=1|0080=2|0090=3|0100=4|0110=5"
        Private Const PAIR_ROWS      As String = "0140=1|0150=2|0160=3|0170=4|0180=5"
        Private Const INDEX_SUBS     As String = "|IG_INDEX|SG_INDEX|INDEX|"    'Multi-name sub-classes
        Private Const CDO            As String = "CDO"                        'Multi-name whatever its sub-class
    'C 34.03: the measure of each column, as the mapping names them.
        Private Const RISK_MEASURES  As String = "currency|second_currency|transactions|notional|" & _
            "cmv_positive|cmv_negative|add_on"
    'C 34.06: the EBA DPM 4.2 members written (docs/corep/C34.md).
        Private Const CODE_TYPE_LEI      As String = "eba_qCO:qx2000"    'Legal Entity Identifier
        Private Const CODE_TYPE_NATIONAL As String = "eba_qCO:qx2001"    'National code
        Private Const SECTOR_CODES       As String = "CB|GG|CI|NFC|HH"
        Private Const SECTOR_MEMBERS     As String = "eba_qSR:qx2012|eba_qSR:qx2001|eba_qSR:qx2023|" & _
            "eba_qSR:qx2040|eba_qSR:qx2043"
    'OFC is reported by its detailed member, from the investment-firm flag
    'of Counterparties (#873); a blank flag leaves the sector empty.
        Private Const SECTOR_OFC         As String = "OFC"               'Other financial corporations
        Private Const SECTOR_INV_FIRM    As String = "eba_qTE:qx2024"    'Investment firms
        Private Const SECTOR_OTHER_FIN   As String = "eba_qES:qx2009"    'Other than CIs and investment firms
        Private Const CCP_QUALIFYING     As String = "eba_qTE:qx2057"    'QCCP
        Private Const CCP_NON_QUALIFYING As String = "eba_qTE:qx2058"    'Non-QCCP
        Private Const CCP_NONE           As String = "eba_qTE:qx2059"    'No CCP
        Private Const RESIDENCY_PREFIX   As String = "eba_GA:"           'Before the ISO 3166-1 country
        Private Const TOP_MEASURES       As String = "name|code|code_type|national_code|sector|ccp_type|" & _
            "residency|transactions|notional|cmv_positive|cmv_negative|ead"
        Private Const TOP_ROLE_CCP       As String = "CCP"               'Clearing role of a CCP netting set

'------------------------------------------------------------------------------
' RUN RECORDS
'------------------------------------------------------------------------------
    'Netting sets: the CRR rows of Results whose Status is VALID, with the
    'NettingSets inputs C 34 reads.
        Private mNsCount       As Long          'Netting sets read
        Private mNsV()         As Double        'V, the sum of the trades' MtM
        Private mNsRC()        As Double        'RC
        Private mNsPFE()       As Double        'PFE
        Private mNsEAD()       As Double        'EAD
        Private mNsPre()       As Double        'EAD pre-CRM (#903)
        Private mNsAddOn()     As Double        'Add-on per asset class, (set, 1 To AC_COUNT)
        Private mNsVM()        As Double        'Net VM held (+) or posted (-)
        Private mNsNica()      As Double        'NICA
        Private mNsRole()      As String        'Clearing role, upper case
        Private mNsQccp()      As String        'QCCP flag, Y, N or blank
        Private mNsSector()    As String        'Counterparty sector, upper case
        Private mNsCpty()      As String        'Counterparty ID, as entered and trimmed
        Private mNsIndex       As Collection    'Position of each netting set by ID
    'Legs: the TradeCalc rows that are OK in those netting sets, with the
    'Trades inputs C 34.03 reads.
        Private mLegCount      As Long          'Legs read
        Private mLegSet()      As Long          'Position of its netting set
        Private mLegAC()       As String        'Asset class
        Private mLegSub()      As String        'Sub-class, upper case
        Private mLegFactor()   As String        'Risk factor, upper case
        Private mLegInstr()    As String        'Instrument, upper case
        Private mLegHs()       As String        'Hedging-set key, upper case
        Private mLegNotional() As Double        'Notional, reporting currency
        Private mLegMtm()      As Double        'MtM, reporting currency
        Private mLegTrade()    As Long          'Position of its transaction
    'Transactions: an economic trade, or a leg without an Economic trade ID.
        Private mTradeCount    As Long          'Transactions
        Private mTradeClasses() As String       'Its distinct asset classes, as |IR|FX|
        Private mTradeClassCount() As Long      'Their number
        Private mTradeHomeIR() As String        'Currency row that counts it (#922, decision 20)
        Private mTradeHomeFX() As String        'Pair row that counts it (#922, decision 20)
    'Hedging sets of the netting sets read.
        Private mHsCount       As Long          'Hedging sets read
        Private mHsAC()        As String        'Asset class
        Private mHsKey()       As String        'Hedging-set key, upper case
        Private mHsAddOn()     As Double        'Add-on
    'Counterparties, the first row of each ID.
        Private mCpCount       As Long          'Counterparties read
        Private mCpId()        As String        'Counterparty ID, trimmed
        Private mCpName()      As String        'Name
        Private mCpLei()       As String        'LEI
        Private mCpNational()  As String        'National code
        Private mCpCountry()   As String        'Country, upper case
        Private mCpFirm()      As String        'Investment firm: "Y", "N", or "" when blank or not a flag (#873)
        Private mCpIndex       As Collection    'Position of each counterparty by ID
    'The largest currencies (IR) and currency pairs (FX), ranked once.
        Private mRankIR        As Variant       'Currencies, largest first; Empty when none
        Private mRankFX        As Variant       'Pairs, largest first; Empty when none


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Function CorepValues( _
    ByVal ResultsRows As Variant, _
    ByVal LegRows As Variant, _
    ByVal HedgingRows As Variant, _
    ByVal NettingSetRows As Variant, _
    ByVal TradeRows As Variant, _
    ByVal CounterpartyRows As Variant) _
    As Variant
'
'==============================================================================
'                                 CorepValues
'------------------------------------------------------------------------------
' PURPOSE
'   Compute every cell of the COREP C 34 sheets that a run fills.
'
' INPUTS
'   ResultsRows, LegRows, HedgingRows: the rows of Results, TradeCalc and
'   HedgingSets; NettingSetRows, TradeRows, CounterpartyRows: the rows of
'   the NettingSets, Trades and Counterparties inputs. Each a 1-based
'   two-dimensional array from table column 1; Empty for a table without
'   rows.
'
' RETURNS
'   The targets of CorepTargets, (1 To n, 1 To 4): sheet, row code, column
'   code and value. A count is a Long, an amount a Double, a code or a name
'   a String; a cell left empty (a rank beyond the currencies, pairs or
'   counterparties, or a code the inputs do not give) is Empty.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Targets    As Variant      'Sheet, row, column, value
    Dim Specs      As Variant      'Sheet, row, column, measure, sign
    Dim RowCache   As Collection   'C 34.03 figures of each row, computed once
    Dim TopRows    As Variant      'C 34.06 figures, (rank, measure)
    Dim Figures    As Variant      'The figures of a C 34.03 row
    Dim Index      As Long         'Target
        On Error GoTo Failed
        LoadRun ResultsRows, LegRows, HedgingRows, NettingSetRows, TradeRows, CounterpartyRows
        Specs = CellSpecs()
        Targets = CorepTargets()
        Set RowCache = New Collection
        TopRows = CounterpartyFigures()
        For Index = 1 To UBound(Specs, 1)
            Select Case CStr(Specs(Index, 1))
                Case SHEET_ALL, SHEET_NO_CCP
                    Targets(Index, 4) = NettingSetFigure(CStr(Specs(Index, 4)), CStr(Specs(Index, 1)) = SHEET_NO_CCP, _
                                                         CStr(Specs(Index, 5)))
                Case SHEET_RISK
                    Figures = RowFiguresOf(RowCache, CStr(Specs(Index, 2)))
                    Targets(Index, 4) = Signed(Figures(MeasurePosition(RISK_MEASURES, CStr(Specs(Index, 4)))), _
                                               CStr(Specs(Index, 5)))
                Case SHEET_TOP
                    Targets(Index, 4) = TopRows(CLng(Specs(Index, 2)), MeasurePosition(TOP_MEASURES, CStr(Specs(Index, 4))))
                Case Else
                    Err.Raise ERR_OUTPUT_LAYOUT, "CORE_Corep.CorepValues", _
                              "No figure is defined for the sheet " & CStr(Specs(Index, 1))
            End Select
        Next Index
        ReleaseRun
        CorepValues = Targets
        Exit Function
Failed:
        ReleaseRun
        Err.Raise Err.Number, Err.Source, Err.Description

End Function


Public Function CorepTargets() As Variant
'
'==============================================================================
'                                 CorepTargets
'------------------------------------------------------------------------------
' PURPOSE
'   The cells a run fills, each with an Empty value: what Clear outputs
'   empties, and the order of CorepValues.
'
' RETURNS
'   (1 To n, 1 To 4): sheet, row code, column code, Empty. The open row of
'   C 34.06 is one row per rank, its row code the rank ("1" to "20"), as
'   column C of the sheet shows it.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Specs     As Variant    'Sheet, row, column, measure, sign
    Dim Targets   As Variant    'The result
    Dim Index     As Long       'Cell
    Dim Column    As Long       'Field
        Specs = CellSpecs()
        ReDim Targets(1 To UBound(Specs, 1), 1 To 4)
        For Index = 1 To UBound(Specs, 1)
            For Column = 1 To 3
                Targets(Index, Column) = Specs(Index, Column)
            Next Column
        Next Index
        CorepTargets = Targets

End Function


Public Function CorepCompleteness( _
    ByVal ResultsRows As Variant) _
    As String
'
'==============================================================================
'                              CorepCompleteness
'------------------------------------------------------------------------------
' PURPOSE
'   The completeness indicator each COREP sheet shows (#903, decision 16):
'   the CRR netting sets read and those whose EAD is withheld, which are in
'   no template.
'
' INPUTS
'   ResultsRows: the rows of Results, as for CorepValues.
'
' RETURNS
'   For example "12 CRR netting set(s) read; 2 withheld (INCOMPLETE or
'   INVALID), in no template."
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim RowIndex   As Long      'Row of Results
    Dim Status     As String    'Its Status, upper case
    Dim Valid      As Long      'CRR netting sets VALID
    Dim Withheld   As Long      'CRR netting sets INCOMPLETE or INVALID
        For RowIndex = 1 To RowCount(ResultsRows)
            If Not IsTotalRow(UTxt(ResultsRows(RowIndex, RS_ID))) And _
               UTxt(ResultsRows(RowIndex, RS_REGIME)) = RG_CRR Then
                Status = UCase$(Trim$(SafeStr(ResultsRows(RowIndex, RS_STATUS_COL))))
                If Status = "VALID" Then
                    Valid = Valid + 1
                ElseIf Left$(Status, 10) = "INCOMPLETE" Or Left$(Status, 7) = "INVALID" Then
                    Withheld = Withheld + 1
                End If
            End If
        Next RowIndex
        CorepCompleteness = Valid & " CRR netting set(s) read; " & Withheld & _
                            " withheld (INCOMPLETE or INVALID), in no template."

End Function


Public Function CorepSheetNames() As Variant
'
'==============================================================================
'                               CorepSheetNames
'------------------------------------------------------------------------------
' PURPOSE
'   The eight COREP sheets and the workbook name over the value cells of
'   each, as docs/corep/C34.md lists them.
'
' RETURNS
'   (1 To 8, 1 To 2): sheet name, workbook name.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Pairs        As Variant    'sheet=name
    Dim SheetPairs   As Variant    'The result
    Dim Index        As Long       'Pair
        Pairs = Split(SHEET_LIST, "|")
        ReDim SheetPairs(1 To UBound(Pairs) + 1, 1 To 2)
        For Index = 0 To UBound(Pairs)
            SheetPairs(Index + 1, 1) = Split(Pairs(Index), "=")(0)
            SheetPairs(Index + 1, 2) = Split(Pairs(Index), "=")(1)
        Next Index
        CorepSheetNames = SheetPairs

End Function


'
'------------------------------------------------------------------------------
'
'                                 READ THE RUN
'
'------------------------------------------------------------------------------
'

Private Sub LoadRun( _
    ByVal ResultsRows As Variant, _
    ByVal LegRows As Variant, _
    ByVal HedgingRows As Variant, _
    ByVal NettingSetRows As Variant, _
    ByVal TradeRows As Variant, _
    ByVal CounterpartyRows As Variant)
'
'==============================================================================
'                                   LoadRun
'------------------------------------------------------------------------------
' PURPOSE
'   Keep the CRR VALID netting sets with their inputs, the legs that are OK
'   in them with their Trades inputs and transactions, their hedging sets,
'   the counterparties, the ranking of currencies and pairs, and the
'   currency and pair row of each transaction (#922). The QCCP flag is read
'   as the run reads it, so TRUE or YES counts as Y (#933).
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Inputs       As Collection   'NettingSets row of each ID, first one kept
    Dim Trades       As Collection   'Trades row of each ID, first one kept
    Dim LegCapacity  As Long         'Maximum legs and distinct transactions
    Dim TradeKeys    As Collection   'Position of each transaction by key
    Dim RowIndex     As Long         'Row in a block
    Dim ClassIndex   As Long         'Asset class
    Dim Position     As Long         'A lookup's result
    Dim Status       As String       'Status of a Results row, upper case
    Dim Key          As String       'An ID or a transaction key
    Dim Economic     As String       'Economic trade ID of a leg
        ReleaseRun
        Set mNsIndex = New Collection
        Set mCpIndex = New Collection
        Set Inputs = FirstRowIndex(NettingSetRows, NS_ID)
        Set Trades = FirstRowIndex(TradeRows, TR_ID)
        Set TradeKeys = New Collection

    'Results: the CRR netting sets whose Status is VALID.
        For RowIndex = 1 To RowCount(ResultsRows)
            Key = Trim$(SafeStr(ResultsRows(RowIndex, RS_ID)))
            If Not IsTotalRow(UCase$(Key)) And UTxt(ResultsRows(RowIndex, RS_REGIME)) = RG_CRR Then
                Status = UCase$(Trim$(SafeStr(ResultsRows(RowIndex, RS_STATUS_COL))))
                If Status = "VALID" And KeyIndex(mNsIndex, Key) = 0 Then
                    mNsCount = mNsCount + 1
                    ReDim Preserve mNsV(1 To mNsCount)
                    ReDim Preserve mNsRC(1 To mNsCount)
                    ReDim Preserve mNsPFE(1 To mNsCount)
                    ReDim Preserve mNsEAD(1 To mNsCount)
                    ReDim Preserve mNsPre(1 To mNsCount)
                    ReDim Preserve mNsVM(1 To mNsCount)
                    ReDim Preserve mNsNica(1 To mNsCount)
                    ReDim Preserve mNsRole(1 To mNsCount)
                    ReDim Preserve mNsQccp(1 To mNsCount)
                    ReDim Preserve mNsSector(1 To mNsCount)
                    ReDim Preserve mNsCpty(1 To mNsCount)
                    KeyAdd mNsIndex, Key, mNsCount
                    mNsV(mNsCount) = ToDbl(ResultsRows(RowIndex, RS_V), 0#)
                    mNsRC(mNsCount) = ToDbl(ResultsRows(RowIndex, RS_RC), 0#)
                    mNsPFE(mNsCount) = ToDbl(ResultsRows(RowIndex, RS_PFE), 0#)
                    mNsEAD(mNsCount) = ToDbl(ResultsRows(RowIndex, RS_EAD), 0#)
                    mNsPre(mNsCount) = ToDbl(ResultsRows(RowIndex, RS_EAD_PRE_CRM), 0#)
                    Position = KeyIndex(Inputs, Key)
                    If Position > 0 Then
                        mNsVM(mNsCount) = ToDbl(NettingSetRows(Position, NS_VM), 0#)
                        mNsNica(mNsCount) = ToDbl(NettingSetRows(Position, NS_NICA), 0#)
                        mNsRole(mNsCount) = UCase$(Trim$(SafeStr(NettingSetRows(Position, NS_CLEARED))))
                        mNsQccp(mNsCount) = YesNoFlag(NettingSetRows(Position, NS_QCCP))
                        mNsSector(mNsCount) = UCase$(Trim$(SafeStr(NettingSetRows(Position, NS_SECTOR))))
                        mNsCpty(mNsCount) = Trim$(SafeStr(NettingSetRows(Position, NS_CPTY_ID)))
                    End If
                End If
            End If
        Next RowIndex
        If mNsCount > 0 Then
            ReDim mNsAddOn(1 To mNsCount, 1 To AC_COUNT)
            For RowIndex = 1 To RowCount(ResultsRows)
                Position = KeyIndex(mNsIndex, Trim$(SafeStr(ResultsRows(RowIndex, RS_ID))))
                If Position > 0 And UTxt(ResultsRows(RowIndex, RS_REGIME)) = RG_CRR Then
                    For ClassIndex = 1 To AC_COUNT
                        mNsAddOn(Position, ClassIndex) = ToDbl(ResultsRows(RowIndex, RS_ADDON_IR + ClassIndex - 1), 0#)
                    Next ClassIndex
                End If
            Next RowIndex
        End If

    'TradeCalc: the legs that are OK in a netting set read, with their
    'transaction: the economic trade, or the leg itself without one.
        LegCapacity = RowCount(LegRows)
        If LegCapacity > 0 Then
            ReDim mLegSet(1 To LegCapacity)
            ReDim mLegAC(1 To LegCapacity)
            ReDim mLegSub(1 To LegCapacity)
            ReDim mLegFactor(1 To LegCapacity)
            ReDim mLegInstr(1 To LegCapacity)
            ReDim mLegHs(1 To LegCapacity)
            ReDim mLegNotional(1 To LegCapacity)
            ReDim mLegMtm(1 To LegCapacity)
            ReDim mLegTrade(1 To LegCapacity)
            ReDim mTradeClasses(1 To LegCapacity)
            ReDim mTradeClassCount(1 To LegCapacity)
        End If
        For RowIndex = 1 To LegCapacity
            Position = KeyIndex(mNsIndex, Trim$(SafeStr(LegRows(RowIndex, TC_NS))))
            If Position > 0 And UTxt(LegRows(RowIndex, TC_STATUS)) = "OK" Then
                mLegCount = mLegCount + 1
                mLegSet(mLegCount) = Position
                mLegAC(mLegCount) = UCase$(Trim$(SafeStr(LegRows(RowIndex, TC_AC))))
                mLegNotional(mLegCount) = ToDbl(LegRows(RowIndex, TC_NOTIONAL), 0#)
                mLegMtm(mLegCount) = ToDbl(LegRows(RowIndex, TC_MTM), 0#)
                Key = Trim$(SafeStr(LegRows(RowIndex, TC_ID)))
                Economic = vbNullString
                Position = KeyIndex(Trades, Key)
                If Position > 0 Then
                    mLegSub(mLegCount) = UCase$(Trim$(SafeStr(TradeRows(Position, TR_SUB))))
                    mLegFactor(mLegCount) = UCase$(Trim$(SafeStr(TradeRows(Position, TR_RF))))
                    mLegInstr(mLegCount) = UCase$(Trim$(SafeStr(TradeRows(Position, TR_INSTR))))
                    Economic = Trim$(SafeStr(TradeRows(Position, TR_ECON)))
                End If
                mLegHs(mLegCount) = UCase$(Trim$(SafeStr(LegRows(RowIndex, TC_HEDGING_SET))))
                If Len(mLegHs(mLegCount)) = 0 Then mLegHs(mLegCount) = LegHedgingSet(mLegCount)
                If Len(Economic) > 0 Then
                    Key = "E|" & UCase$(Economic)
                Else
                    Key = "L|" & UCase$(Key)
                End If
                Position = KeyIndex(TradeKeys, Key)
                If Position = 0 Then
                    mTradeCount = mTradeCount + 1
                    mTradeClasses(mTradeCount) = "|"
                    KeyAdd TradeKeys, Key, mTradeCount
                    Position = mTradeCount
                End If
                mLegTrade(mLegCount) = Position
                If InStr(1, mTradeClasses(Position), "|" & mLegAC(mLegCount) & "|", vbBinaryCompare) = 0 Then
                    mTradeClasses(Position) = mTradeClasses(Position) & mLegAC(mLegCount) & "|"
                    mTradeClassCount(Position) = mTradeClassCount(Position) + 1
                End If
            End If
        Next RowIndex

    'HedgingSets: the hedging sets of the netting sets read.
        For RowIndex = 1 To RowCount(HedgingRows)
            If KeyIndex(mNsIndex, Trim$(SafeStr(HedgingRows(RowIndex, HS_NS)))) > 0 Then
                mHsCount = mHsCount + 1
                ReDim Preserve mHsAC(1 To mHsCount)
                ReDim Preserve mHsKey(1 To mHsCount)
                ReDim Preserve mHsAddOn(1 To mHsCount)
                mHsAC(mHsCount) = UCase$(Trim$(SafeStr(HedgingRows(RowIndex, HS_AC))))
                mHsKey(mHsCount) = UCase$(Trim$(SafeStr(HedgingRows(RowIndex, HS_KEY))))
                mHsAddOn(mHsCount) = ToDbl(HedgingRows(RowIndex, HS_ADDON), 0#)
            End If
        Next RowIndex

    'Counterparties: the first row of each ID.
        For RowIndex = 1 To RowCount(CounterpartyRows)
            Key = Trim$(SafeStr(CounterpartyRows(RowIndex, CP_ID)))
            If Len(Key) > 0 And KeyIndex(mCpIndex, Key) = 0 Then
                mCpCount = mCpCount + 1
                ReDim Preserve mCpId(1 To mCpCount)
                ReDim Preserve mCpName(1 To mCpCount)
                ReDim Preserve mCpLei(1 To mCpCount)
                ReDim Preserve mCpNational(1 To mCpCount)
                ReDim Preserve mCpCountry(1 To mCpCount)
                ReDim Preserve mCpFirm(1 To mCpCount)
                KeyAdd mCpIndex, Key, mCpCount
                mCpId(mCpCount) = Key
                mCpName(mCpCount) = Trim$(SafeStr(CounterpartyRows(RowIndex, CP_NAME)))
                mCpLei(mCpCount) = Trim$(SafeStr(CounterpartyRows(RowIndex, CP_LEI)))
                mCpNational(mCpCount) = Trim$(SafeStr(CounterpartyRows(RowIndex, CP_NATIONAL)))
                mCpCountry(mCpCount) = UCase$(Trim$(SafeStr(CounterpartyRows(RowIndex, CP_COUNTRY))))
                mCpFirm(mCpCount) = YesNoFlag(CounterpartyRows(RowIndex, CP_INV_FIRM))
            End If
        Next RowIndex

    'The largest currencies and pairs, and the row that counts each
    'transaction among them.
        mRankIR = RankedKeys("IR")
        mRankFX = RankedKeys("FX")
        mTradeHomeIR = HomeBuckets("IR")
        mTradeHomeFX = HomeBuckets("FX")

End Sub


Private Sub ReleaseRun()
'
'==============================================================================
'                                  ReleaseRun
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the module arrays.
'
' UPDATED
'   2026-12-14
'==============================================================================
'
        mNsCount = 0
        Erase mNsV, mNsRC, mNsPFE, mNsEAD, mNsPre, mNsAddOn, mNsVM, mNsNica, mNsRole, mNsQccp, mNsSector, mNsCpty
        Set mNsIndex = Nothing
        mLegCount = 0
        Erase mLegSet, mLegAC, mLegSub, mLegFactor, mLegInstr, mLegHs, mLegNotional, mLegMtm, mLegTrade
        mTradeCount = 0
        Erase mTradeClasses, mTradeClassCount, mTradeHomeIR, mTradeHomeFX
        mHsCount = 0
        Erase mHsAC, mHsKey, mHsAddOn
        mCpCount = 0
        Erase mCpId, mCpName, mCpLei, mCpNational, mCpCountry, mCpFirm
        Set mCpIndex = Nothing
        mRankIR = Empty
        mRankFX = Empty

End Sub


Private Function FirstRowIndex( _
    ByVal Block As Variant, _
    ByVal IdColumn As Long) _
    As Collection
'
'==============================================================================
'                                FirstRowIndex
'------------------------------------------------------------------------------
' PURPOSE
'   The row of each ID of an input table, the first one where an ID is
'   repeated (the engine refuses a repeated ID).
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Lookup     As Collection   'Row by ID
    Dim RowIndex   As Long         'Row in the block
    Dim Key        As String       'Its ID, trimmed
        Set Lookup = New Collection
        For RowIndex = 1 To RowCount(Block)
            Key = Trim$(SafeStr(Block(RowIndex, IdColumn)))
            If Len(Key) > 0 Then
                If KeyIndex(Lookup, Key) = 0 Then KeyAdd Lookup, Key, RowIndex
            End If
        Next RowIndex
        Set FirstRowIndex = Lookup

End Function


Private Function RowCount( _
    ByVal Block As Variant) _
    As Long
'
'==============================================================================
'                                   RowCount
'------------------------------------------------------------------------------
' PURPOSE
'   Rows of a table passed in; 0 for Empty.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        If IsArray(Block) Then RowCount = UBound(Block, 1)

End Function


Private Function IsTotalRow( _
    ByVal RowId As String) _
    As Boolean
'
'==============================================================================
'                                  IsTotalRow
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether an upper-case Results ID is one of the TOTAL rows the
'   engine reserves (#198), which are not netting sets.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        IsTotalRow = (RowId = "TOTAL" Or RowId = "TOTAL " & RG_CRR Or RowId = "TOTAL " & RG_BCBS)

End Function


'
'------------------------------------------------------------------------------
'
'                                  THE CELLS
'
'------------------------------------------------------------------------------
'

Private Function CellSpecs() As Variant
'
'==============================================================================
'                                  CellSpecs
'------------------------------------------------------------------------------
' PURPOSE
'   The cells a run fills, from CellList, with the open row of C 34.06
'   repeated for each of the C34_TOP_COUNTERPARTIES ranks.
'
' RETURNS
'   (1 To n, 1 To 5): sheet, row code, column code, measure, sign ("+" a
'   positive datapoint, "-" a negative one, "" none).
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Entries   As Variant    'sheet|row|column|measure|sign
    Dim Fields    As Variant    'The fields of an entry
    Dim Specs     As Variant    'The result
    Dim Count     As Long       'Cells
    Dim Index     As Long       'Entry
    Dim Rank      As Long       'Rank of a C 34.06 row
    Dim Field     As Long       'Field of a spec
        Entries = Split(CellList(), ";")
        For Index = 0 To UBound(Entries)
            If Split(Entries(Index), "|")(1) = OPEN_ROW Then
                Count = Count + C34_TOP_COUNTERPARTIES
            Else
                Count = Count + 1
            End If
        Next Index
        ReDim Specs(1 To Count, 1 To 5)
        Count = 0
        For Rank = 0 To C34_TOP_COUNTERPARTIES
            For Index = 0 To UBound(Entries)
                Fields = Split(Entries(Index), "|")
                If (Rank = 0) <> (Fields(1) = OPEN_ROW) Then
                    Count = Count + 1
                    For Field = 0 To 4
                        Specs(Count, Field + 1) = Fields(Field)
                    Next Field
                    If Rank > 0 Then Specs(Count, 2) = CStr(Rank)
                End If
            Next Index
        Next Rank
        CellSpecs = Specs

End Function


Private Function MeasurePosition( _
    ByVal MeasureList As String, _
    ByVal Measure As String) _
    As Long
'
'==============================================================================
'                               MeasurePosition
'------------------------------------------------------------------------------
' PURPOSE
'   The 1-based position of a measure in a list; an error for a measure
'   the list does not hold, so that a new mapping cannot go unnoticed.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Measures   As Variant    'The list
    Dim Index      As Long       'Position
        Measures = Split(MeasureList, "|")
        For Index = 0 To UBound(Measures)
            If Measures(Index) = Measure Then
                MeasurePosition = Index + 1
                Exit Function
            End If
        Next Index
        Err.Raise ERR_OUTPUT_LAYOUT, "CORE_Corep.MeasurePosition", "Unknown COREP measure " & Measure

End Function


Private Function Signed( _
    ByVal Value As Variant, _
    ByVal Sign As String) _
    As Variant
'
'==============================================================================
'                                    Signed
'------------------------------------------------------------------------------
' PURPOSE
'   A figure in the sign its datapoint requires: the absolute value where
'   it must be positive; Empty and text unchanged.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        If Sign = "+" And (VarType(Value) = vbDouble Or VarType(Value) = vbLong) Then
            Signed = Abs(Value)
        Else
            Signed = Value
        End If

End Function


'
'------------------------------------------------------------------------------
'
'                              C 34.02.a FIGURES
'
'------------------------------------------------------------------------------
'

Private Function NettingSetFigure( _
    ByVal Measure As String, _
    ByVal WithoutCcp As Boolean, _
    ByVal Sign As String) _
    As Variant
'
'==============================================================================
'                               NettingSetFigure
'------------------------------------------------------------------------------
' PURPOSE
'   One cell of row 0030 of C 34.02.a: a figure of the netting sets read,
'   all of them (z-axis 0001) or those whose clearing role is not CCP
'   (0002). The CMV, VM and NICA are split by netting set.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Sets()   As Boolean    'The netting sets of the z-axis
    Dim Legs()   As Boolean    'Their legs
    Dim Total    As Double     'A sum over the netting sets
    Dim SetIndex     As Long       'Netting set
    Dim Leg      As Long       'Leg
        If mNsCount > 0 Then ReDim Sets(1 To mNsCount)
        For SetIndex = 1 To mNsCount
            Sets(SetIndex) = Not (WithoutCcp And mNsRole(SetIndex) = TOP_ROLE_CCP)
        Next SetIndex
        If mLegCount > 0 Then ReDim Legs(1 To mLegCount)
        For Leg = 1 To mLegCount
            Legs(Leg) = Sets(mLegSet(Leg))
        Next Leg
        Select Case Measure
            Case "transactions"
                NettingSetFigure = Transactions(Legs)
                Exit Function
            Case "notional"
                NettingSetFigure = Signed(NotionalOf(Legs), Sign)
                Exit Function
            Case Else
        End Select
        For SetIndex = 1 To mNsCount
            If Sets(SetIndex) Then Total = Total + SetFigure(SetIndex, Measure)
        Next SetIndex
        NettingSetFigure = Signed(Total, Sign)

End Function


Private Function SetFigure( _
    ByVal SetIndex As Long, _
    ByVal Measure As String) _
    As Double
'
'==============================================================================
'                                  SetFigure
'------------------------------------------------------------------------------
' PURPOSE
'   The figure of one netting set that C 34.02.a sums.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        Select Case Measure
            Case "cmv_positive"
                SetFigure = Max2(mNsV(SetIndex), 0#)
            Case "cmv_negative"
                SetFigure = Min2(mNsV(SetIndex), 0#)
            Case "vm_received"
                SetFigure = Max2(mNsVM(SetIndex), 0#)
            Case "vm_posted"
                SetFigure = Min2(mNsVM(SetIndex), 0#)
            Case "nica_received"
                SetFigure = Max2(mNsNica(SetIndex), 0#)
            Case "nica_posted"
                SetFigure = Min2(mNsNica(SetIndex), 0#)
            Case "rc"
                SetFigure = mNsRC(SetIndex)
            Case "pfe"
                SetFigure = mNsPFE(SetIndex)
            Case "ead_pre_crm"
                SetFigure = mNsPre(SetIndex)
            Case "ead"
                SetFigure = mNsEAD(SetIndex)
            Case Else
                Err.Raise ERR_OUTPUT_LAYOUT, "CORE_Corep.SetFigure", "Unknown COREP measure " & Measure
        End Select

End Function


Private Function Transactions( _
    ByRef Legs() As Boolean) _
    As Long
'
'==============================================================================
'                                 Transactions
'------------------------------------------------------------------------------
' PURPOSE
'   The transactions of the chosen legs: an economic trade counts once.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Seen()   As Boolean    'Transactions counted
    Dim Leg      As Long       'Leg
        If mTradeCount = 0 Then Exit Function
        ReDim Seen(1 To mTradeCount)
        For Leg = 1 To mLegCount
            If Legs(Leg) And Not Seen(mLegTrade(Leg)) Then
                Seen(mLegTrade(Leg)) = True
                Transactions = Transactions + 1
            End If
        Next Leg

End Function


Private Function NotionalOf( _
    ByRef Legs() As Boolean) _
    As Double
'
'==============================================================================
'                                  NotionalOf
'------------------------------------------------------------------------------
' PURPOSE
'   The notional of the transactions of the chosen legs, each counted once
'   (#903, decision 2): the largest absolute notional of its chosen legs.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Largest()   As Double    'Largest notional of each transaction
    Dim Leg         As Long      'Leg
    Dim Trade       As Long      'Transaction
        If mTradeCount = 0 Then Exit Function
        ReDim Largest(1 To mTradeCount)
        For Leg = 1 To mLegCount
            If Legs(Leg) Then
                If Abs(mLegNotional(Leg)) > Largest(mLegTrade(Leg)) Then
                    Largest(mLegTrade(Leg)) = Abs(mLegNotional(Leg))
                End If
            End If
        Next Leg
        For Trade = 1 To mTradeCount
            NotionalOf = NotionalOf + Largest(Trade)
        Next Trade

End Function


'
'------------------------------------------------------------------------------
'
'                               C 34.03 FIGURES
'
'------------------------------------------------------------------------------
'

Private Function RowFiguresOf( _
    ByVal Figures As Collection, _
    ByVal RowCode As String) _
    As Variant
'
'==============================================================================
'                                 RowFiguresOf
'------------------------------------------------------------------------------
' PURPOSE
'   The figures of a row of C 34.03(0001), computed once and kept in
'   Figures under the row code.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Values   As Variant    'The row's figures
        On Error Resume Next
        Values = Figures.Item(RowCode)
        If Err.Number = 0 Then
            On Error GoTo 0
            RowFiguresOf = Values
            Exit Function
        End If
        On Error GoTo 0
        Values = RowFigures(RowCode)
        Figures.Add Values, RowCode
        RowFiguresOf = Values

End Function


Private Function RowFigures( _
    ByVal RowCode As String) _
    As Variant
'
'==============================================================================
'                                  RowFigures
'------------------------------------------------------------------------------
' PURPOSE
'   The figures of one row of C 34.03(0001), in the order of RISK_MEASURES:
'   currency, second currency, transactions, notional, CMV of the positive
'   hedging sets, CMV of the negative ones, and the add-on.
'
' WHY THIS EXISTS
'   docs/corep/C34.md defines the legs of each row; tools/corep.py
'   (category_row) is the reference this follows.
'
' RETURNS
'   A 1-based array of seven values. A row ranked beyond the number of
'   currencies or pairs is all Empty; the currencies of a row that has none
'   and the add-on of a row without one are Empty.
'
' NOTES
'   A currency or pair row counts the transactions, and their notional,
'   whose largest leg of the asset class is in its currency or pair
'   (#922, decision 20); its CMV and add-on stay on its hedging sets.
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Values(1 To 7)   As Variant    'The result
    Dim Legs()           As Boolean    'The legs of the row
    Dim Counted()        As Boolean    'The legs whose transactions it counts, when fewer
    Dim HasCounted       As Boolean    'Counted holds the legs counted
    Dim AddOn            As Variant    'Its add-on; Empty when it has none
    Dim First            As String     'Its currency, or first currency of the pair
    Dim SecondCcy        As String     'Second currency of the pair
    Dim AssetClass           As String     'An asset class
    Dim Rank             As Long       'A currency's or pair's rank
    Dim Ranked           As Variant    'The ranked currencies or pairs
    Dim Group            As String     'A commodity group
    Dim Multi            As Boolean    'The multi-name row
    Dim Leg              As Long       'Leg
    Dim SetIndex             As Long       'Netting set
    Dim Hs               As Long       'Hedging set
    Dim Cmv              As Variant    'Positive and negative CMV
    Dim Parts            As Variant    'The two currencies of a pair
        If mLegCount > 0 Then ReDim Legs(1 To mLegCount)
        AddOn = Empty
        Select Case True
            Case RowCode = "0010"
                For Leg = 1 To mLegCount
                    Legs(Leg) = True
                Next Leg
                AddOn = 0#
                For SetIndex = 1 To mNsCount
                    For Rank = 1 To AC_COUNT
                        AddOn = AddOn + mNsAddOn(SetIndex, Rank)
                    Next Rank
                Next SetIndex
            Case RowCode = "0020" Or RowCode = "0030" Or RowCode = "0040"
                Rank = CLng(Mid$(RowCode, 3, 1))
                For Leg = 1 To mLegCount
                    If RowCode = "0040" Then
                        Legs(Leg) = (mTradeClassCount(mLegTrade(Leg)) >= 4)
                    Else
                        Legs(Leg) = (mTradeClassCount(mLegTrade(Leg)) = Rank)
                    End If
                Next Leg
            Case Len(PairValue(CLASS_ROWS, RowCode)) > 0
                AssetClass = PairValue(CLASS_ROWS, RowCode)
                For Leg = 1 To mLegCount
                    Legs(Leg) = (mLegAC(Leg) = AssetClass)
                Next Leg
                AddOn = 0#
                Rank = ClassPosition(AssetClass)
                For SetIndex = 1 To mNsCount
                    AddOn = AddOn + mNsAddOn(SetIndex, Rank)
                Next SetIndex
            Case Len(PairValue(EXCLUSIVE_ROWS, RowCode)) > 0
                AssetClass = PairValue(EXCLUSIVE_ROWS, RowCode)
                For Leg = 1 To mLegCount
                    Legs(Leg) = (mTradeClasses(mLegTrade(Leg)) = "|" & AssetClass & "|")
                Next Leg
            Case Len(PairValue(CURRENCY_ROWS, RowCode)) > 0 Or Len(PairValue(PAIR_ROWS, RowCode)) > 0
                If Len(PairValue(CURRENCY_ROWS, RowCode)) > 0 Then
                    AssetClass = "IR"
                    Rank = CLng(PairValue(CURRENCY_ROWS, RowCode))
                    Ranked = mRankIR
                Else
                    AssetClass = "FX"
                    Rank = CLng(PairValue(PAIR_ROWS, RowCode))
                    Ranked = mRankFX
                End If
                If Not IsArray(Ranked) Then
                    RowFigures = Values
                    Exit Function
                End If
                If Rank > UBound(Ranked) + 1 Then
                    RowFigures = Values
                    Exit Function
                End If
                First = CStr(Ranked(Rank - 1))
                For Leg = 1 To mLegCount
                    Legs(Leg) = (mLegAC(Leg) = AssetClass And Bucket(AssetClass, mLegFactor(Leg)) = First)
                Next Leg
                If mLegCount > 0 Then
                    ReDim Counted(1 To mLegCount)
                    HasCounted = True
                    For Leg = 1 To mLegCount
                        If Legs(Leg) Then
                            If AssetClass = "IR" Then
                                Counted(Leg) = (mTradeHomeIR(mLegTrade(Leg)) = First)
                            Else
                                Counted(Leg) = (mTradeHomeFX(mLegTrade(Leg)) = First)
                            End If
                        End If
                    Next Leg
                End If
                AddOn = 0#
                For Hs = 1 To mHsCount
                    If mHsAC(Hs) = AssetClass And Bucket(AssetClass, mHsKey(Hs)) = First Then AddOn = AddOn + mHsAddOn(Hs)
                Next Hs
                If AssetClass = "FX" Then
                    Parts = Split(Replace(Replace(Replace(First, "-", "/"), "_", "/"), " ", "/"), "/")
                    If UBound(Parts) = 1 Then
                        First = CStr(Parts(0))
                        SecondCcy = CStr(Parts(1))
                    End If
                End If
            Case Len(PairValue(NAME_ROWS, RowCode)) > 0
                AssetClass = Split(PairValue(NAME_ROWS, RowCode), ":")(0)
                Multi = (Split(PairValue(NAME_ROWS, RowCode), ":")(1) = "Y")
                For Leg = 1 To mLegCount
                    Legs(Leg) = (mLegAC(Leg) = AssetClass And IsMultiName(Leg) = Multi)
                Next Leg
            Case Len(PairValue(GROUP_ROWS, RowCode)) > 0
                Group = PairValue(GROUP_ROWS, RowCode)
                For Leg = 1 To mLegCount
                    Legs(Leg) = (mLegAC(Leg) = "CO" And CommodityGroup(mLegSub(Leg)) = Group)
                Next Leg
                AddOn = 0#
                For Hs = 1 To mHsCount
                    If mHsAC(Hs) = "CO" And HedgingFactor(mHsKey(Hs)) = Group Then AddOn = AddOn + mHsAddOn(Hs)
                Next Hs
            Case Else
                Err.Raise ERR_OUTPUT_LAYOUT, "CORE_Corep.RowFigures", "C_34.03 row " & RowCode & " has no definition"
        End Select
        If Len(First) > 0 Then Values(1) = First
        If Len(SecondCcy) > 0 Then Values(2) = SecondCcy
        If mLegCount > 0 Then
            If HasCounted Then
                Values(3) = Transactions(Counted)
                Values(4) = NotionalOf(Counted)
            Else
                Values(3) = Transactions(Legs)
                Values(4) = NotionalOf(Legs)
            End If
            Cmv = HedgingSetCmv(Legs)
            Values(5) = Cmv(0)
            Values(6) = Cmv(1)
        Else
            Values(3) = 0&
            Values(4) = 0#
            Values(5) = 0#
            Values(6) = 0#
        End If
        Values(7) = AddOn
        RowFigures = Values

End Function


Private Function HedgingSetCmv( _
    ByRef Legs() As Boolean) _
    As Variant
'
'==============================================================================
'                                HedgingSetCmv
'------------------------------------------------------------------------------
' PURPOSE
'   The CMV of the hedging sets of the chosen legs (#903, decision 3): the
'   MtM netted per netting set and hedging set, per single-name or
'   multi-name sub-set for credit and equity (#912, decision 18), and per
'   category sub-set, the number of risk categories of the leg's
'   transaction, 1, 2, 3 or more (#922, decision 19); gross of collateral.
'   No row of trades in one category, or in two, three or more, nets legs
'   that its total row nets apart, and rows 0190 and 0230 equal the sums
'   of their sub-rows.
'
' RETURNS
'   Array(sum of the positive nets, sum of the negative ones).
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Lookup       As Collection   'Position of each (netting set, hedging set, sub-set)
    Dim Net()        As Double       'Net MtM of each
    Dim Count        As Long         'Hedging sets met
    Dim Leg          As Long         'Leg
    Dim Position     As Long         'A lookup's result
    Dim Key          As String       'netting set|hedging set|sub-set|category sub-set
    Dim Subset       As Long         'Risk categories of the transaction, 4 for more than three
    Dim Positive     As Double       'Sum of the positive ones
    Dim Negative     As Double       'Sum of the negative ones
        Set Lookup = New Collection
        ReDim Net(1 To mLegCount)
        For Leg = 1 To mLegCount
            If Legs(Leg) Then
                Subset = mTradeClassCount(mLegTrade(Leg))
                If Subset > 4 Then Subset = 4
                Key = mLegSet(Leg) & "|" & mLegHs(Leg) & "|" & NameSubset(Leg) & "|" & Subset
                Position = KeyIndex(Lookup, Key)
                If Position = 0 Then
                    Count = Count + 1
                    KeyAdd Lookup, Key, Count
                    Position = Count
                End If
                Net(Position) = Net(Position) + mLegMtm(Leg)
            End If
        Next Leg
        For Position = 1 To Count
            If Net(Position) > 0# Then
                Positive = Positive + Net(Position)
            ElseIf Net(Position) < 0# Then
                Negative = Negative + Net(Position)
            End If
        Next Position
        HedgingSetCmv = Array(Positive, Negative)

End Function


Private Function HomeBuckets( _
    ByVal AssetClass As String) _
    As String()
'
'==============================================================================
'                                 HomeBuckets
'------------------------------------------------------------------------------
' PURPOSE
'   The currency (IR) or pair (FX) row of each transaction (#922, decision
'   20): the bucket of its leg of that asset class with the largest
'   absolute notional, ties by the bucket's code. A cross-currency swap
'   with IR legs in EUR and USD is counted in the row of its larger leg.
'
' RETURNS
'   A String array (1 To transactions), vbNullString for a transaction
'   without a leg of the class; an unallocated array when there is no
'   transaction, so that the module arrays can take it in every case.
'
' NOTES
'   tools/corep.py (home_buckets) is the reference.
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Home()   As String     'The bucket of each transaction
    Dim Best()   As Double     'Its largest notional so far
    Dim Seen()   As Boolean    'A leg of the class was met
    Dim Leg      As Long       'Leg
    Dim Trade    As Long       'Its transaction
    Dim Code     As String     'Its bucket
    Dim Size     As Double     'Its absolute notional
        If mTradeCount = 0 Then Exit Function
        ReDim Home(1 To mTradeCount)
        ReDim Best(1 To mTradeCount)
        ReDim Seen(1 To mTradeCount)
        For Leg = 1 To mLegCount
            If mLegAC(Leg) = AssetClass Then
                Trade = mLegTrade(Leg)
                Code = Bucket(AssetClass, mLegFactor(Leg))
                Size = Abs(mLegNotional(Leg))
                If Not Seen(Trade) Then
                    Seen(Trade) = True
                    Best(Trade) = Size
                    Home(Trade) = Code
                ElseIf Size > Best(Trade) Then
                    Best(Trade) = Size
                    Home(Trade) = Code
                ElseIf Size = Best(Trade) And StrComp(Code, Home(Trade), vbBinaryCompare) < 0 Then
                    Home(Trade) = Code
                End If
            End If
        Next Leg
        HomeBuckets = Home

End Function


Private Function RankedKeys( _
    ByVal AssetClass As String) _
    As Variant
'
'==============================================================================
'                                  RankedKeys
'------------------------------------------------------------------------------
' PURPOSE
'   The currencies (IR) or currency pairs (FX) of the run, largest first
'   by the sum of the absolute MtM of their legs, ties by code (#903,
'   decision 4). A currency or pair with a hedging set but no leg ranks
'   with zero.
'
' RETURNS
'   A zero-based array of codes; Empty when there is none.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Lookup     As Collection   'Position of each code
    Dim Codes()    As String       'The codes
    Dim Sizes()    As Double       'Their sums of absolute MtM
    Dim Count      As Long         'Codes met
    Dim Index      As Long         'Leg or hedging set
    Dim Position   As Long         'A lookup's result
    Dim Code       As String       'A code
    Dim Moved      As Long         'Insertion sort: the element moved
    Dim HeldCode   As String       'Its code
    Dim HeldSize   As Double       'Its size
        Set Lookup = New Collection
        ReDim Codes(1 To mHsCount + mLegCount + 1)
        ReDim Sizes(1 To mHsCount + mLegCount + 1)
        For Index = 1 To mHsCount
            If mHsAC(Index) = AssetClass Then
                Code = Bucket(AssetClass, mHsKey(Index))
                If KeyIndex(Lookup, Code) = 0 Then
                    Count = Count + 1
                    Codes(Count) = Code
                    KeyAdd Lookup, Code, Count
                End If
            End If
        Next Index
        For Index = 1 To mLegCount
            If mLegAC(Index) = AssetClass Then
                Code = Bucket(AssetClass, mLegFactor(Index))
                Position = KeyIndex(Lookup, Code)
                If Position = 0 Then
                    Count = Count + 1
                    Codes(Count) = Code
                    KeyAdd Lookup, Code, Count
                    Position = Count
                End If
                Sizes(Position) = Sizes(Position) + Abs(mLegMtm(Index))
            End If
        Next Index
        If Count = 0 Then
            RankedKeys = Empty
            Exit Function
        End If
        For Index = 2 To Count
            HeldCode = Codes(Index)
            HeldSize = Sizes(Index)
            Moved = Index - 1
            Do While Moved >= 1
                If Not RanksBefore(HeldSize, HeldCode, Sizes(Moved), Codes(Moved)) Then Exit Do
                Codes(Moved + 1) = Codes(Moved)
                Sizes(Moved + 1) = Sizes(Moved)
                Moved = Moved - 1
            Loop
            Codes(Moved + 1) = HeldCode
            Sizes(Moved + 1) = HeldSize
        Next Index
        ReDim Preserve Codes(1 To Count)
        RankedKeys = Split(Join(Codes, Chr$(31)), Chr$(31))

End Function


Private Function RanksBefore( _
    ByVal SizeA As Double, _
    ByVal CodeA As String, _
    ByVal SizeB As Double, _
    ByVal CodeB As String) _
    As Boolean
'
'==============================================================================
'                                 RanksBefore
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether A ranks before B: larger first, then the code in binary
'   order.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        If SizeA <> SizeB Then
            RanksBefore = (SizeA > SizeB)
        Else
            RanksBefore = (StrComp(CodeA, CodeB, vbBinaryCompare) < 0)
        End If

End Function


Private Function Bucket( _
    ByVal AssetClass As String, _
    ByVal Text As String) _
    As String
'
'==============================================================================
'                                    Bucket
'------------------------------------------------------------------------------
' PURPOSE
'   The currency (IR, inflation in its currency) or the currency pair (FX)
'   of a leg's risk factor or of a hedging-set key.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Factor   As String    'The risk factor
        Factor = HedgingFactor(Text)
        If AssetClass = "IR" Then
            Factor = UCase$(Trim$(Factor))
            If Right$(Factor, 5) = "-INFL" Then Factor = Left$(Factor, Len(Factor) - 5)
            Bucket = Factor
        Else
            Bucket = FxPair(Factor)
        End If

End Function


Private Function HedgingFactor( _
    ByVal Key As String) _
    As String
'
'==============================================================================
'                                HedgingFactor
'------------------------------------------------------------------------------
' PURPOSE
'   The currency, pair or commodity group of a hedging-set key: EUR of
'   IR|EUR|STD; a text without two bars as it is.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Parts   As Variant    'The key's parts
        Parts = Split(Key, "|")
        If UBound(Parts) >= 2 Then
            HedgingFactor = CStr(Parts(1))
        Else
            HedgingFactor = Key
        End If

End Function


Private Function FxPair( _
    ByVal Text As String) _
    As String
'
'==============================================================================
'                                    FxPair
'------------------------------------------------------------------------------
' PURPOSE
'   An FX pair as the engine keys it, its two currencies in alphabetical
'   order: USD/EUR, EURUSD and EUR-USD are all EUR/USD; a text that is no
'   pair is kept in upper case.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Letters   As String    'The text without separators
    Dim First     As String    'First currency
    Dim SecondCcy As String    'Second currency
        Letters = UCase$(Text)
        Letters = Replace(Replace(Replace(Replace(Letters, "/", vbNullString), "-", vbNullString), ".", _
                  vbNullString), " ", vbNullString)
        If Len(Letters) <> 6 Then
            FxPair = UCase$(Trim$(Text))
            Exit Function
        End If
        First = Left$(Letters, 3)
        SecondCcy = Right$(Letters, 3)
        If First = SecondCcy Then
            FxPair = UCase$(Trim$(Text))
        ElseIf StrComp(First, SecondCcy, vbBinaryCompare) < 0 Then
            FxPair = First & "/" & SecondCcy
        Else
            FxPair = SecondCcy & "/" & First
        End If

End Function


Private Function CommodityGroup( _
    ByVal SubClass As String) _
    As String
'
'==============================================================================
'                                CommodityGroup
'------------------------------------------------------------------------------
' PURPOSE
'   The commodity group of a sub-class, as C 34.03 rows 0290 to 0330 read
'   it: ELECTRICITY and OIL_GAS are energy; "" for an unknown sub-class.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        Select Case SubClass
            Case "ELECTRICITY", "OIL_GAS"
                CommodityGroup = "ENERGY"
            Case "METALS", "AGRICULTURAL", "CLIMATIC", "OTHER"
                CommodityGroup = SubClass
            Case Else
                CommodityGroup = vbNullString
        End Select

End Function


Private Function NameSubset( _
    ByVal Leg As Long) _
    As String
'
'==============================================================================
'                                  NameSubset
'------------------------------------------------------------------------------
' PURPOSE
'   The single-name or multi-name sub-set of a credit or equity leg, in which
'   its CMV is netted (#912, decision 18); empty for the other classes.
'
' UPDATED
'   2026-12-05
'==============================================================================
'
        If mLegAC(Leg) <> "CR" And mLegAC(Leg) <> "EQ" Then
            NameSubset = vbNullString
        ElseIf IsMultiName(Leg) Then
            NameSubset = "MULTI"
        Else
            NameSubset = "SINGLE"
        End If

End Function


Private Function IsMultiName( _
    ByVal Leg As Long) _
    As Boolean
'
'==============================================================================
'                                 IsMultiName
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a leg is multi-name: an index sub-class, or a CDO tranche
'   whatever its sub-class (#903, decision 15).
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        IsMultiName = (InStr(1, INDEX_SUBS, "|" & mLegSub(Leg) & "|", vbBinaryCompare) > 0 And _
                       Len(mLegSub(Leg)) > 0) Or mLegInstr(Leg) = CDO

End Function


Private Function LegHedgingSet( _
    ByVal Leg As Long) _
    As String
'
'==============================================================================
'                                LegHedgingSet
'------------------------------------------------------------------------------
' PURPOSE
'   The hedging set of a leg whose TradeCalc key is blank, keyed as the
'   engine keys the standard tag: IR by currency, FX by pair, one for CR
'   and for EQ, CO by commodity group, OT by risk factor.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Factor   As String    'The middle part of the key
        Select Case mLegAC(Leg)
            Case "FX"
                Factor = FxPair(mLegFactor(Leg))
            Case "CR", "EQ"
                Factor = vbNullString
            Case "CO"
                Factor = CommodityGroup(mLegSub(Leg))
                If Len(Factor) = 0 Then Factor = mLegSub(Leg)
            Case Else
                Factor = mLegFactor(Leg)
        End Select
        If Len(Factor) > 0 Then
            LegHedgingSet = mLegAC(Leg) & "|" & Factor & "|STD"
        Else
            LegHedgingSet = mLegAC(Leg) & "|STD"
        End If

End Function


Private Function ClassPosition( _
    ByVal AssetClass As String) _
    As Long
'
'==============================================================================
'                                ClassPosition
'------------------------------------------------------------------------------
' PURPOSE
'   The position of an asset class among the add-on columns of Results.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        ClassPosition = MeasurePosition(AC_LIST, AssetClass)

End Function


Private Function PairValue( _
    ByVal Pairs As String, _
    ByVal Key As String) _
    As String
'
'==============================================================================
'                                  PairValue
'------------------------------------------------------------------------------
' PURPOSE
'   The value of a key in a list of key=value pairs separated by bars; ""
'   when the key is not in it.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Items   As Variant    'The pairs
    Dim Index   As Long       'Pair
        Items = Split(Pairs, "|")
        For Index = 0 To UBound(Items)
            If Split(Items(Index), "=")(0) = Key Then
                PairValue = Split(Items(Index), "=")(1)
                Exit Function
            End If
        Next Index

End Function


'
'------------------------------------------------------------------------------
'
'                               C 34.06 FIGURES
'
'------------------------------------------------------------------------------
'

Private Function CounterpartyFigures() As Variant
'
'==============================================================================
'                             CounterpartyFigures
'------------------------------------------------------------------------------
' PURPOSE
'   The figures of the twenty largest counterparties by exposure value, in
'   the order of TOP_MEASURES, ties by Counterparty ID (C 34.06). A netting
'   set without a Counterparty ID, or with one that is not on
'   Counterparties, is not ranked.
'
' RETURNS
'   (1 To C34_TOP_COUNTERPARTIES, 1 To 12); a rank without a counterparty
'   and a value the inputs do not give are Empty.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Figures()    As Variant      'The result
    Dim Groups       As Collection   'Position of each counterparty ranked
    Dim GroupCp()    As Long         'Its row on Counterparties
    Dim GroupEad()   As Double       'Its exposure value
    Dim Order()      As Long         'The groups, largest first
    Dim Count        As Long         'Counterparties ranked
    Dim SetIndex         As Long         'Netting set
    Dim Position     As Long         'A lookup's result
    Dim Index        As Long         'Rank
    Dim Moved        As Long         'Insertion sort: the element moved
    Dim Held         As Long         'Its group
    Dim SetGroup()   As Long         'Group of each netting set; 0 when not ranked
        ReDim Figures(1 To C34_TOP_COUNTERPARTIES, 1 To 12)
        If mNsCount = 0 Then
            CounterpartyFigures = Figures
            Exit Function
        End If
        Set Groups = New Collection
        ReDim GroupCp(1 To mNsCount)
        ReDim GroupEad(1 To mNsCount)
        ReDim SetGroup(1 To mNsCount)
        For SetIndex = 1 To mNsCount
            If Len(mNsCpty(SetIndex)) > 0 Then
                Position = KeyIndex(mCpIndex, mNsCpty(SetIndex))
                If Position > 0 Then
                    Held = KeyIndex(Groups, mNsCpty(SetIndex))
                    If Held = 0 Then
                        Count = Count + 1
                        KeyAdd Groups, mNsCpty(SetIndex), Count
                        GroupCp(Count) = Position
                        Held = Count
                    End If
                    SetGroup(SetIndex) = Held
                    GroupEad(Held) = GroupEad(Held) + mNsEAD(SetIndex)
                End If
            End If
        Next SetIndex
        If Count = 0 Then
            CounterpartyFigures = Figures
            Exit Function
        End If
        ReDim Order(1 To Count)
        For Index = 1 To Count
            Held = Index
            Moved = Index - 1
            Do While Moved >= 1
                If Not RanksBefore(GroupEad(Held), UCase$(mCpId(GroupCp(Held))), _
                                   GroupEad(Order(Moved)), UCase$(mCpId(GroupCp(Order(Moved))))) Then Exit Do
                Order(Moved + 1) = Order(Moved)
                Moved = Moved - 1
            Loop
            Order(Moved + 1) = Held
        Next Index
        For Index = 1 To Count
            If Index > C34_TOP_COUNTERPARTIES Then Exit For
            FillCounterparty Figures, Index, Order(Index), GroupCp(Order(Index)), GroupEad(Order(Index)), SetGroup
        Next Index
        CounterpartyFigures = Figures

End Function


Private Sub FillCounterparty( _
    ByRef Figures() As Variant, _
    ByVal Rank As Long, _
    ByVal Group As Long, _
    ByVal Cp As Long, _
    ByVal Ead As Double, _
    ByRef SetGroup() As Long)
'
'==============================================================================
'                               FillCounterparty
'------------------------------------------------------------------------------
' PURPOSE
'   The row of one ranked counterparty: its name and codes from
'   Counterparties, its sector and counterparty type from its netting sets
'   when they agree, and the transactions, notional, CMV and exposure value
'   of its netting sets. The sector OFC is reported as investment firms or
'   as other financial corporations, by the counterparty's investment-firm
'   flag, and left empty without one (#873).
'
' UPDATED
'   2026-12-05
'==============================================================================
'
    Dim Legs()      As Boolean    'Legs of its netting sets
    Dim SetIndex        As Long       'Netting set
    Dim Leg         As Long       'Leg
    Dim Sector      As String     'The sector of its netting sets
    Dim OneSector   As Boolean    'They all give the same, non-blank one
    Dim Members     As Long       'Its netting sets
    Dim Ccp         As Long       'Those with clearing role CCP
    Dim CcpQ        As Long       'Those of them with QCCP Y
    Dim CcpN        As Long       'Those of them with QCCP N
    Dim Positive    As Double     'Sum of the positive V
    Dim Negative    As Double     'Sum of the negative V
        OneSector = True
        For SetIndex = 1 To mNsCount
            If SetGroup(SetIndex) = Group Then
                Members = Members + 1
                If Members = 1 Then
                    Sector = mNsSector(SetIndex)
                ElseIf mNsSector(SetIndex) <> Sector Then
                    OneSector = False
                End If
                If mNsRole(SetIndex) = TOP_ROLE_CCP Then
                    Ccp = Ccp + 1
                    If mNsQccp(SetIndex) = "Y" Then CcpQ = CcpQ + 1
                    If mNsQccp(SetIndex) = "N" Then CcpN = CcpN + 1
                End If
                If mNsV(SetIndex) > 0# Then Positive = Positive + mNsV(SetIndex)
                If mNsV(SetIndex) < 0# Then Negative = Negative + mNsV(SetIndex)
            End If
        Next SetIndex
        Figures(Rank, 1) = mCpName(Cp)
        If Len(mCpLei(Cp)) > 0 Then
            Figures(Rank, 2) = mCpLei(Cp)
            Figures(Rank, 3) = CODE_TYPE_LEI
            If Len(mCpNational(Cp)) > 0 Then Figures(Rank, 4) = mCpNational(Cp)
        ElseIf Len(mCpNational(Cp)) > 0 Then
            Figures(Rank, 2) = mCpNational(Cp)
            Figures(Rank, 3) = CODE_TYPE_NATIONAL
        End If
        If OneSector And Sector = SECTOR_OFC Then
            If mCpFirm(Cp) = "Y" Then Figures(Rank, 5) = SECTOR_INV_FIRM
            If mCpFirm(Cp) = "N" Then Figures(Rank, 5) = SECTOR_OTHER_FIN
        ElseIf OneSector And Len(Sector) > 0 Then
            If Len(PairValue(SectorPairs(), Sector)) > 0 Then Figures(Rank, 5) = PairValue(SectorPairs(), Sector)
        End If
        If Ccp = 0 Then
            Figures(Rank, 6) = CCP_NONE
        ElseIf CcpQ = Members Then
            Figures(Rank, 6) = CCP_QUALIFYING
        ElseIf CcpN = Members Then
            Figures(Rank, 6) = CCP_NON_QUALIFYING
        End If
        If Len(mCpCountry(Cp)) > 0 Then Figures(Rank, 7) = RESIDENCY_PREFIX & mCpCountry(Cp)
        If mLegCount > 0 Then
            ReDim Legs(1 To mLegCount)
            For Leg = 1 To mLegCount
                Legs(Leg) = (SetGroup(mLegSet(Leg)) = Group)
            Next Leg
            Figures(Rank, 8) = Transactions(Legs)
            Figures(Rank, 9) = NotionalOf(Legs)
        Else
            Figures(Rank, 8) = 0&
            Figures(Rank, 9) = 0#
        End If
        Figures(Rank, 10) = Positive
        Figures(Rank, 11) = Abs(Negative)
        Figures(Rank, 12) = Ead

End Sub


Private Function SectorPairs() As String
'
'==============================================================================
'                                 SectorPairs
'------------------------------------------------------------------------------
' PURPOSE
'   The FINREP sectors and their EBA DPM members, as key=value pairs.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Codes     As Variant    'CB, GG, ...
    Dim Members   As Variant    'Their members
    Dim Index     As Long       'Sector
    Dim Text      As String     'The pairs
        Codes = Split(SECTOR_CODES, "|")
        Members = Split(SECTOR_MEMBERS, "|")
        For Index = 0 To UBound(Codes)
            If Index > 0 Then Text = Text & "|"
            Text = Text & Codes(Index) & "=" & Members(Index)
        Next Index
        SectorPairs = Text

End Function


Private Function YesNoFlag(ByVal Content As Variant) As String
'
'==============================================================================
'                                  YesNoFlag
'------------------------------------------------------------------------------
' PURPOSE
'   A Y/N input as "Y" or "N", read as the run reads it (TryBool), so TRUE,
'   YES, 1 and the Italian words count too; "" when it is blank, an error
'   value or not a flag. Used for the investment-firm flag of a
'   counterparty, where "" leaves the detailed OFC sector empty (#873),
'   and for the QCCP flag of a netting set (#933).
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Value     As Boolean    'The flag as read
        If IsError(Content) Then Exit Function
        If IsBlankCell(Content) Then Exit Function
        If Not TryBool(Content, False, Value) Then Exit Function
        YesNoFlag = IIf(Value, "Y", "N")

End Function


'
'------------------------------------------------------------------------------
'
'                                 CELL LIST
'
'------------------------------------------------------------------------------
'

Private Function CellList() As String
'
'==============================================================================
'                                   CellList
'------------------------------------------------------------------------------
' PURPOSE
'   The FILLED cells of docs/corep/c34-mapping.json: sheet, row code,
'   column code, measure and sign, separated by bars, one entry per cell,
'   entries separated by semicolons. Generated: run
'   python tools/corep.py --vba after a change of the mapping.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Text   As String    'The entries
'BEGIN GENERATED CELL LIST
        Text = Text & "C_34.02.a(0001)|0030|0020|transactions|+;"
        Text = Text & "C_34.02.a(0001)|0030|0030|notional|+;"
        Text = Text & "C_34.02.a(0001)|0030|0040|cmv_positive|+;"
        Text = Text & "C_34.02.a(0001)|0030|0050|cmv_negative|+;"
        Text = Text & "C_34.02.a(0001)|0030|0060|vm_received|+;"
        Text = Text & "C_34.02.a(0001)|0030|0070|vm_posted|+;"
        Text = Text & "C_34.02.a(0001)|0030|0080|nica_received|+;"
        Text = Text & "C_34.02.a(0001)|0030|0090|nica_posted|+;"
        Text = Text & "C_34.02.a(0001)|0030|0100|rc|+;"
        Text = Text & "C_34.02.a(0001)|0030|0110|pfe|+;"
        Text = Text & "C_34.02.a(0001)|0030|0150|ead_pre_crm|+;"
        Text = Text & "C_34.02.a(0001)|0030|0160|ead|+;"
        Text = Text & "C_34.02.a(0001)|0030|0170|ead|+;"
        Text = Text & "C_34.02.a(0002)|0030|0020|transactions|+;"
        Text = Text & "C_34.02.a(0002)|0030|0030|notional|+;"
        Text = Text & "C_34.02.a(0002)|0030|0040|cmv_positive|+;"
        Text = Text & "C_34.02.a(0002)|0030|0050|cmv_negative|+;"
        Text = Text & "C_34.02.a(0002)|0030|0060|vm_received|+;"
        Text = Text & "C_34.02.a(0002)|0030|0070|vm_posted|+;"
        Text = Text & "C_34.02.a(0002)|0030|0080|nica_received|+;"
        Text = Text & "C_34.02.a(0002)|0030|0090|nica_posted|+;"
        Text = Text & "C_34.02.a(0002)|0030|0100|rc|+;"
        Text = Text & "C_34.02.a(0002)|0030|0110|pfe|+;"
        Text = Text & "C_34.02.a(0002)|0030|0150|ead_pre_crm|+;"
        Text = Text & "C_34.02.a(0002)|0030|0160|ead|+;"
        Text = Text & "C_34.02.a(0002)|0030|0170|ead|+;"
        Text = Text & "C_34.03(0001)|0010|0030|transactions|;"
        Text = Text & "C_34.03(0001)|0010|0040|notional|;"
        Text = Text & "C_34.03(0001)|0010|0050|cmv_positive|;"
        Text = Text & "C_34.03(0001)|0010|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0010|0070|add_on|;"
        Text = Text & "C_34.03(0001)|0020|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0020|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0020|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0020|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0030|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0030|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0030|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0030|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0040|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0040|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0040|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0040|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0050|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0050|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0050|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0050|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0050|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0060|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0060|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0060|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0060|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0070|0010|currency|;"
        Text = Text & "C_34.03(0001)|0070|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0070|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0070|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0070|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0070|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0080|0010|currency|;"
        Text = Text & "C_34.03(0001)|0080|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0080|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0080|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0080|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0080|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0090|0010|currency|;"
        Text = Text & "C_34.03(0001)|0090|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0090|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0090|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0090|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0090|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0100|0010|currency|;"
        Text = Text & "C_34.03(0001)|0100|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0100|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0100|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0100|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0100|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0110|0010|currency|;"
        Text = Text & "C_34.03(0001)|0110|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0110|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0110|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0110|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0110|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0120|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0120|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0120|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0120|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0120|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0130|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0130|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0130|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0130|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0140|0010|currency|;"
        Text = Text & "C_34.03(0001)|0140|0020|second_currency|;"
        Text = Text & "C_34.03(0001)|0140|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0140|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0140|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0140|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0140|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0150|0010|currency|;"
        Text = Text & "C_34.03(0001)|0150|0020|second_currency|;"
        Text = Text & "C_34.03(0001)|0150|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0150|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0150|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0150|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0150|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0160|0010|currency|;"
        Text = Text & "C_34.03(0001)|0160|0020|second_currency|;"
        Text = Text & "C_34.03(0001)|0160|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0160|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0160|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0160|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0160|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0170|0010|currency|;"
        Text = Text & "C_34.03(0001)|0170|0020|second_currency|;"
        Text = Text & "C_34.03(0001)|0170|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0170|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0170|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0170|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0170|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0180|0010|currency|;"
        Text = Text & "C_34.03(0001)|0180|0020|second_currency|;"
        Text = Text & "C_34.03(0001)|0180|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0180|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0180|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0180|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0180|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0190|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0190|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0190|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0190|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0190|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0200|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0200|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0200|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0200|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0210|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0210|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0210|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0210|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0220|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0220|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0220|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0220|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0230|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0230|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0230|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0230|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0230|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0240|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0240|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0240|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0240|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0250|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0250|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0250|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0250|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0260|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0260|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0260|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0260|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0270|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0270|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0270|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0270|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0270|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0280|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0280|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0280|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0280|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0290|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0290|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0290|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0290|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0290|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0300|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0300|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0300|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0300|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0300|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0310|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0310|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0310|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0310|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0310|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0320|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0320|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0320|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0320|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0320|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0330|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0330|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0330|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0330|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0330|0070|add_on|+;"
        Text = Text & "C_34.03(0001)|0340|0030|transactions|+;"
        Text = Text & "C_34.03(0001)|0340|0040|notional|+;"
        Text = Text & "C_34.03(0001)|0340|0050|cmv_positive|+;"
        Text = Text & "C_34.03(0001)|0340|0060|cmv_negative|-;"
        Text = Text & "C_34.03(0001)|0340|0070|add_on|+;"
        Text = Text & "C_34.06|open|0010|name|;"
        Text = Text & "C_34.06|open|0020|code|;"
        Text = Text & "C_34.06|open|0030|code_type|;"
        Text = Text & "C_34.06|open|0035|national_code|;"
        Text = Text & "C_34.06|open|0040|sector|;"
        Text = Text & "C_34.06|open|0050|ccp_type|;"
        Text = Text & "C_34.06|open|0060|residency|;"
        Text = Text & "C_34.06|open|0070|transactions|+;"
        Text = Text & "C_34.06|open|0080|notional|+;"
        Text = Text & "C_34.06|open|0090|cmv_positive|+;"
        Text = Text & "C_34.06|open|0100|cmv_negative|+;"
        Text = Text & "C_34.06|open|0110|ead|+;"
        Text = Text & "C_34.06|open|0120|ead|+"
'END GENERATED CELL LIST
        CellList = Text

End Function
