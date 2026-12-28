Attribute VB_Name = "TEST_Calculator"
'==============================================================================
' MODULE: TEST_Calculator
'------------------------------------------------------------------------------
' PURPOSE
'   Check the Calculator sheet against the engine (#848): each case enters
'   one trade and its netting set on the Calculator and, as the only trade
'   of a netting set, on NettingSets and Trades, runs the engine under one
'   regime and compares the Calculator's column of that regime with the
'   Results row: the status, then RC, the add-on, the multiplier, PFE and
'   EAD within a relative 1e-9. The cases cover every asset class, options,
'   a CDO tranche, basis and volatility trades, a trade settled to market,
'   margined and unmargined netting sets with each clearing role, the MPOR
'   floors and the unmargined cap, closing days of the Params table, and a
'   trade each regime rejects.
'
' PUBLIC SURFACE
'   RunCalculatorTests is the entry point. Option Private Module keeps it
'   out of the external workbook automation API.
'
' DEPENDENCIES
'   TEST_CaseRunner, which writes the inputs, runs the engine, records the
'   checks and restores the workbook; CORE_Util and CORE_Config for the
'   sheets, the Results columns and the input columns. The Calculator's
'   cells are reached through their workbook names (Calc_*), so the sheet
'   must come from the template.
'
' WORKSHEET SAFETY
'   As TEST_CaseRunner for the inputs and outputs. The Calculator's two
'   input blocks are saved before the first case and written back at the
'   end, also after an error. Use a development workbook.
'
' USAGE
'   Run TEST_Calculator.RunCalculatorTests from the Immediate window.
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
        Private Const VALUATION     As String = "2026-09-30"    'Valuation date of every case
        Private Const CASES         As Long = 30                'Cases in a complete run
        Private Const CHECKS        As Long = 170               'Checks in a complete run
        Private Const REL_TOL       As Double = 0.000000001     'Relative tolerance of a figure
        Private Const NS_KEY        As String = "CALC"          'The netting set of every case
        Private Const TRADE_KEY     As String = "CALC-1"        'Its trade
        Private Const TRADE_INPUTS  As String = "Calc_TradeInputs"
        Private Const SET_INPUTS    As String = "Calc_NettingSetInputs"

'------------------------------------------------------------------------------
' MODULE STATE
'------------------------------------------------------------------------------
        Private mSavedTrade      As Variant    'Formulas of the Calculator's trade block
        Private mSavedSet        As Variant    'Formulas of its netting-set block
        Private mSaved           As Boolean    'The two blocks are saved


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub RunCalculatorTests()
'
'==============================================================================
'                              RunCalculatorTests
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case and print the TEST_CaseRunner report.
'
' NOTES
'   A trade is given as the fields of TEST_CaseRunner.AddTrade from the
'   asset class to the next reset date, then the notional and MtM
'   currencies (blank: the case's EUR); a netting set as those of
'   AddNettingSet from Margined to the alpha override. Unmargined sets hold
'   NICA only; the margined ones vary the clearing role, the remargin
'   frequency, the large or illiquid flag, disputes and the MPOR override.
'
' UPDATED
'   2026-12-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Unmargined     As Variant    'An unmargined netting set with NICA held
    Dim Margined       As Variant    'A margined netting set, bilateral, daily
    Dim IrSwap         As Variant    'Five-year EUR swap, long
    Dim CreditSwap     As Variant    'Four-year credit default swap, protection sold
    Dim FailureText    As String     'The error that stopped the suite, kept before the restore

'------------------------------------------------------------------------------
' START
'------------------------------------------------------------------------------
        If Not TEST_CaseRunner.BeginSuite("TEST_Calculator", CASES, CHECKS) Then Exit Sub
        On Error GoTo Failed
        SaveCalculator
        Unmargined = Array("N", "N", "", "N", "N", "", "0", "100000", "", "", "")
        Margined = Array("Y", "N", "1", "N", "N", "", "300000", "-50000", "100000", "50000", "")
        IrSwap = Array("IR", "", "EUR", "Linear", "Long", "", "Standard", "10000000", "50000", _
                       "", "2031-09-30", "", "", "", "", "", "", "", "", "", "", "")
        CreditSwap = Array("CR", "", "NAME A", "Linear", "Short", "", "Standard", "8000000", "-40000", _
                           "", "2030-09-30", "", "", "", "", "", "", "", "", "", "", "")

'------------------------------------------------------------------------------
' INTEREST RATE
'------------------------------------------------------------------------------
        RunBoth "calculator-ir-swap-unmargined", IrSwap, Unmargined
        RunBoth "calculator-ir-swap-margined", IrSwap, Margined
    'A swaption on a forward swap; under the CRR the lambda of the RTS is 0
    'for these positive rates
        RunBoth "calculator-ir-swaption", Array("IR", "", "EUR", "Option", "Long", "Call", "Standard", _
                "10000000", "30000", "2027-09-30", "2032-09-30", "", "2027-09-30", "0.02", "0.025", "", _
                "", "", "", "", "", ""), Unmargined
    'Posted variation margin far above V: the unmargined cap applies
        RunBoth "calculator-ir-posted-vm-cap", Array("IR", "", "EUR", "Linear", "Long", "", "Standard", _
                "1000000", "-50000", "", "2027-03-31", "", "", "", "", "", "", "", "", "", "", ""), _
                Array("Y", "N", "20", "N", "Y", "", "-3000000", "0", "0", "0", "")
    'Settled to market: M runs to the next reset
        RunBoth "calculator-ir-settled-to-market", Array("IR", "", "EUR", "Linear", "Short", "", "Standard", _
                "10000000", "0", "", "2030-09-30", "", "", "", "", "", "", "", "STM", "2026-10-30", "", ""), _
                Unmargined

'------------------------------------------------------------------------------
' FOREIGN EXCHANGE
'------------------------------------------------------------------------------
        RunBoth "calculator-fx-forward", Array("FX", "", "EURUSD", "Linear", "Long", "", "Standard", _
                "11600000", "20000", "", "", "2027-06-30", "", "", "", "", "", "", "", "", "USD", ""), _
                Unmargined
        RunBoth "calculator-fx-option-mpor-override", Array("FX", "", "USDJPY", "Option", "Short", "Put", _
                "Standard", "5000000", "-25000", "", "", "", "2027-03-31", "150", "145", "", "", "", "", "", _
                "USD", "JPY"), Array("Y", "N", "1", "N", "N", "30", "0", "0", "0", "0", "")

'------------------------------------------------------------------------------
' CREDIT
'------------------------------------------------------------------------------
    'Each regime's own scale on Trades; the Calculator reads one as the other
        CreditSwap(1) = "CQS3"
        RunCase "calculator-cr-swap-unmargined", "CRR", CreditSwap, Unmargined
        CreditSwap(1) = "BBB"
        RunCase "calculator-cr-swap-unmargined", "BCBS", CreditSwap, Unmargined
        RunBoth "calculator-cr-tranche-large", Array("CR", "IG_INDEX", "INDEX A", "CDO", "Long", "", _
                "Standard", "5000000", "1000", "", "2031-06-20", "", "", "", "", "", "0.03", "0.07", "", "", _
                "", ""), Array("Y", "N", "1", "Y", "N", "", "0", "0", "0", "0", "")

'------------------------------------------------------------------------------
' EQUITY
'------------------------------------------------------------------------------
        RunBoth "calculator-eq-index-option-disputes", Array("EQ", "INDEX", "INDEX B", "Option", "Short", _
                "Call", "Standard", "4000000", "-80000", "", "", "", "2027-12-17", "5000", "5200", "", "", _
                "", "", "", "", ""), Array("Y", "N", "3", "N", "Y", "", "-100000", "50000", "0", "0", "")
    'A volatility trade, with two closing days of the Params table before
    'its maturity
        RunBoth "calculator-eq-volatility-closing-days", Array("EQ", "SINGLE", "FIRM C", "Linear", "Long", _
                "", "Volatility", "2000000", "1000", "", "", "2027-01-15", "", "", "", "", "", "", "", "", _
                "", ""), Unmargined

'------------------------------------------------------------------------------
' COMMODITY
'------------------------------------------------------------------------------
    'A client of a clearing member: 5 business days under the CRR, 10 under
    'Basel
        RunBoth "calculator-co-forward-client", Array("CO", "OIL_GAS", "BRENT", "Linear", "Long", "", _
                "Basis", "3000000", "250000", "", "", "2027-12-31", "", "", "", "", "", "", "", "", "", ""), _
                Array("Y", "CLIENT", "1", "N", "N", "", "200000", "100000", "0", "0", "")
    'A negative price: the RTS lambda under the CRR, the lambda entered
    'under Basel
        RunBoth "calculator-co-option-negative-price", Array("CO", "OIL_GAS", "WTI", "Option", "Long", _
                "Call", "Standard", "1000000", "1000", "", "", "", "2027-06-30", "-5", "10", "20", "", "", _
                "", "", "", ""), Unmargined

'------------------------------------------------------------------------------
' OTHER RISKS AND REJECTIONS
'------------------------------------------------------------------------------
    'Other risks are a CRR class: Basel rejects the trade and the netting set
    'is INCOMPLETE
        RunCase "calculator-ot", "CRR", Array("OT", "", "LONGEVITY", "Linear", "Long", "", "Standard", _
                "1000000", "1000", "", "", "2028-12-31", "", "", "", "", "", "", "", "", "", ""), Unmargined
        RunRejected "calculator-ot", "BCBS", Array("OT", "", "LONGEVITY", "Linear", "Long", "", "Standard", _
                    "1000000", "1000", "", "", "2028-12-31", "", "", "", "", "", "", "", "", "", ""), Unmargined, _
                    "INCOMPLETE"
    'Variation margin posted on an unmargined netting set: rejected under
    'the CRR only (Art. 272(7a)), a netting-set rule that makes it INVALID
        RunRejected "calculator-posted-vm-unmargined", "CRR", IrSwap, _
                    Array("N", "N", "", "N", "N", "", "-100000", "0", "", "", ""), "INVALID"
        RunCase "calculator-posted-vm-unmargined", "BCBS", IrSwap, _
                Array("N", "N", "", "N", "N", "", "-100000", "0", "", "", "")

'------------------------------------------------------------------------------
' END
'------------------------------------------------------------------------------
        RestoreCalculator
        TEST_CaseRunner.EndSuite ""
        Exit Sub

Failed:
        FailureText = "unexpected error " & Err.Number & ": " & Err.Description
        RestoreCalculator
        TEST_CaseRunner.EndSuite FailureText

End Sub


'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Private Sub RunBoth( _
    ByVal CaseId As String, _
    ByVal TradeFields As Variant, _
    ByVal SetFields As Variant)
'
'==============================================================================
'                                   RunBoth
'------------------------------------------------------------------------------
' PURPOSE
'   Run the same trade and netting set as a CRR case and as a BCBS case.
'
' UPDATED
'   2026-12-28
'==============================================================================
'
        RunCase CaseId, "CRR", TradeFields, SetFields
        RunCase CaseId, "BCBS", TradeFields, SetFields

End Sub


Private Sub RunCase( _
    ByVal CaseId As String, _
    ByVal RegimeCode As String, _
    ByVal TradeFields As Variant, _
    ByVal SetFields As Variant)
'
'==============================================================================
'                                   RunCase
'------------------------------------------------------------------------------
' PURPOSE
'   Enter the case on both sides, run the engine, and check that both give
'   the netting set a figure, and the same RC, add-on, multiplier, PFE and
'   EAD: six checks.
'
' UPDATED
'   2026-12-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RegimeColumn   As Long      'Column of the regime in the Calculator's outputs
    Dim CalcStatus     As String    'Status the Calculator shows
    Dim EngineStatus   As String    'Status of the netting set on Results

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
        RegimeColumn = Prepare(CaseId, RegimeCode, TradeFields, SetFields)
        CalcStatus = SafeStr(CalcValue("Calc_Status", RegimeColumn))
        EngineStatus = StatusOf(NS_KEY)

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        TEST_CaseRunner.ExpectTrue "status", CalcStatus = "OK" And EngineStatus = "VALID", _
                                   "Calculator '" & CalcStatus & "', Results '" & EngineStatus & "'", "illustrative"
    'Results has no figure for a netting set that is not VALID: each
    'comparison fails without reading one
        If EngineStatus <> "VALID" Then
            TEST_CaseRunner.ExpectTrue "rc", False, "not compared: Results '" & EngineStatus & "'", "illustrative"
            TEST_CaseRunner.ExpectTrue "add-on", False, "not compared", "illustrative"
            TEST_CaseRunner.ExpectTrue "multiplier", False, "not compared", "illustrative"
            TEST_CaseRunner.ExpectTrue "pfe", False, "not compared", "illustrative"
            TEST_CaseRunner.ExpectTrue "ead", False, "not compared", "illustrative"
            Exit Sub
        End If
        ExpectSame "rc", "Calc_RC", RegimeColumn, "replacement_cost"
        ExpectSame "add-on", "Calc_AddOn", RegimeColumn, "aggregate_add_on"
        ExpectSame "multiplier", "Calc_Multiplier", RegimeColumn, "multiplier"
        ExpectSame "pfe", "Calc_PFE", RegimeColumn, "potential_future_exposure"
        ExpectSame "ead", "Calc_EAD", RegimeColumn, "exposure_value"

End Sub


Private Sub RunRejected( _
    ByVal CaseId As String, _
    ByVal RegimeCode As String, _
    ByVal TradeFields As Variant, _
    ByVal SetFields As Variant, _
    ByVal ExpectedStatus As String)
'
'==============================================================================
'                                 RunRejected
'------------------------------------------------------------------------------
' PURPOSE
'   Enter a case the regime rejects and check, as one result, that the
'   Calculator gives no EAD and says why while the engine gives the netting
'   set the status expected: INCOMPLETE when it rejects the trade, INVALID
'   when a rule of the netting set fails.
'
' UPDATED
'   2026-12-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RegimeColumn   As Long      'Column of the regime in the Calculator's outputs
    Dim CalcStatus     As String    'Status the Calculator shows
    Dim EngineStatus   As String    'Status of the netting set on Results

'------------------------------------------------------------------------------
' RUN AND COMPARE
'------------------------------------------------------------------------------
        RegimeColumn = Prepare(CaseId, RegimeCode, TradeFields, SetFields)
        CalcStatus = SafeStr(CalcValue("Calc_Status", RegimeColumn))
        EngineStatus = StatusOf(NS_KEY)
        TEST_CaseRunner.ExpectTrue "rejected", Len(CalcStatus) > 0 And CalcStatus <> "OK" And _
                                   Len(SafeStr(CalcValue("Calc_EAD", RegimeColumn))) = 0 And _
                                   Left$(EngineStatus, Len(ExpectedStatus)) = ExpectedStatus, _
                                   "Calculator '" & CalcStatus & "', Results '" & EngineStatus & "'", "illustrative"

End Sub


Private Function Prepare( _
    ByVal CaseId As String, _
    ByVal RegimeCode As String, _
    ByVal TradeFields As Variant, _
    ByVal SetFields As Variant) _
    As Long
'
'==============================================================================
'                                   Prepare
'------------------------------------------------------------------------------
' PURPOSE
'   Start the case, write the netting set and its trade to the input sheets
'   and to the Calculator, run the engine and calculate the Calculator;
'   return the column of the regime in the Calculator's outputs, 1 for the
'   CRR and 2 for Basel.
'
' NOTES
'   The case named calculator-eq-volatility-closing-days adds two closing
'   days to the Params table; TEST_CaseRunner restores them at the next
'   case.
'
' UPDATED
'   2026-12-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ClosingDays       As Range     'First data row of the closing-day table
    Dim HedgingSetLabel   As String    'Label of a basis or volatility hedging set

'------------------------------------------------------------------------------
' INPUT SHEETS
'------------------------------------------------------------------------------
        TEST_CaseRunner.BeginCase CaseId, RegimeCode, VALUATION, "EUR"
    'The engine needs a label for a basis or volatility hedging set; the
    'Calculator, with one trade, needs none
        If TradeFields(6) <> "Standard" Then HedgingSetLabel = "CALCULATOR"
        TEST_CaseRunner.AddNettingSet NS_KEY, SetFields(0), SetFields(1), SetFields(2), SetFields(3), _
                                      SetFields(4), SetFields(5), SetFields(6), SetFields(7), SetFields(8), _
                                      SetFields(9), SetFields(10)
        TEST_CaseRunner.AddTrade TRADE_KEY, TradeFields(0), TradeFields(1), TradeFields(2), TradeFields(3), _
                                 TradeFields(4), TradeFields(5), TradeFields(6), HedgingSetLabel, TradeFields(7), _
                                 TradeFields(8), TradeFields(9), TradeFields(10), TradeFields(11), _
                                 TradeFields(12), TradeFields(13), TradeFields(14), TradeFields(15), _
                                 TradeFields(16), TradeFields(17), TradeFields(18), TradeFields(19)
        If Len(TradeFields(20)) > 0 Then
            TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_NCCY, TradeFields(20)
            TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MCCY, TradeFields(20)
        End If
        If Len(TradeFields(21)) > 0 Then
            TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MCCY, TradeFields(21)
        End If
        If CaseId = "calculator-eq-volatility-closing-days" Then
            Set ClosingDays = ThisWorkbook.Names(NM_HOLIDAY_TABLE).RefersToRange.Cells(2, 1)
            TEST_CaseRunner.PatchCell SH_PARAMS, ClosingDays.Row, ClosingDays.Column - COL_OFFSET, _
                                      DateSerial(2026, 12, 24)
            TEST_CaseRunner.PatchCell SH_PARAMS, ClosingDays.Row + 1, ClosingDays.Column - COL_OFFSET, _
                                      DateSerial(2026, 12, 25)
        End If

'------------------------------------------------------------------------------
' CALCULATOR
'------------------------------------------------------------------------------
        WriteCalculator TradeFields, SetFields

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
        TEST_CaseRunner.RunCase
        shCalculator.Calculate
        Prepare = IIf(RegimeCode = RG_CRR, 1, 2)

End Function


'
'------------------------------------------------------------------------------
'
'                                 CALCULATOR
'
'------------------------------------------------------------------------------
'

Private Sub WriteCalculator( _
    ByVal TradeFields As Variant, _
    ByVal SetFields As Variant)
'
'==============================================================================
'                               WriteCalculator
'------------------------------------------------------------------------------
' PURPOSE
'   Write the case to the Calculator's inputs, field by field, as the input
'   sheets hold it: texts, numbers and dates, blank for an empty field.
'
' UPDATED
'   2026-12-28
'==============================================================================
'
        PutInput "Calc_AssetClass", TradeFields(0), False
        PutInput "Calc_SubClass", TradeFields(1), False
        PutInput "Calc_RiskFactor", TradeFields(2), False
        PutInput "Calc_Instrument", TradeFields(3), False
        PutInput "Calc_Direction", TradeFields(4), False
        PutInput "Calc_OptionType", TradeFields(5), False
        PutInput "Calc_Nature", TradeFields(6), False
        PutNumber "Calc_Notional", TradeFields(7)
        PutInput "Calc_NotionalCcy", TradeFields(20), False
        PutNumber "Calc_MtM", TradeFields(8)
        PutInput "Calc_MtMCcy", IIf(Len(TradeFields(21)) > 0, TradeFields(21), TradeFields(20)), False
        PutInput "Calc_StartDate", TradeFields(9), True
        PutInput "Calc_EndDate", TradeFields(10), True
        PutInput "Calc_MaturityDate", TradeFields(11), True
        PutInput "Calc_ExpiryDate", TradeFields(12), True
        PutNumber "Calc_Price", TradeFields(13)
        PutNumber "Calc_Strike", TradeFields(14)
        PutNumber "Calc_Lambda", TradeFields(15)
        PutNumber "Calc_Attachment", TradeFields(16)
        PutNumber "Calc_Detachment", TradeFields(17)
        PutInput "Calc_Settlement", TradeFields(18), False
        PutInput "Calc_NextReset", TradeFields(19), True
        PutInput "Calc_Margined", SetFields(0), False
        PutInput "Calc_ClearingRole", SetFields(1), False
        PutNumber "Calc_RemarginBD", SetFields(2)
        PutInput "Calc_LargeIlliquid", SetFields(3), False
        PutInput "Calc_Disputes", SetFields(4), False
        PutNumber "Calc_MPOROverride", SetFields(5)
        PutNumber "Calc_VM", SetFields(6)
        PutNumber "Calc_NICA", SetFields(7)
        PutNumber "Calc_TH", SetFields(8)
        PutNumber "Calc_MTA", SetFields(9)
        PutNumber "Calc_AlphaOverride", SetFields(10)

End Sub


Private Sub PutInput( _
    ByVal InputName As String, _
    ByVal FieldText As String, _
    ByVal IsDate As Boolean)
'
'==============================================================================
'                                   PutInput
'------------------------------------------------------------------------------
' PURPOSE
'   Write one text or date input of the Calculator; an empty field clears
'   the cell. A date is given as YYYY-MM-DD.
'
' UPDATED
'   2026-12-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target   As Range    'The input cell

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
        Set Target = ThisWorkbook.Names(InputName).RefersToRange
        If Len(FieldText) = 0 Then
            Target.ClearContents
        ElseIf IsDate Then
            Target.Value = DateSerial(CInt(Left$(FieldText, 4)), CInt(Mid$(FieldText, 6, 2)), _
                                      CInt(Right$(FieldText, 2)))
        Else
            Target.Value = FieldText
        End If

End Sub


Private Sub PutNumber( _
    ByVal InputName As String, _
    ByVal FieldText As String)
'
'==============================================================================
'                                  PutNumber
'------------------------------------------------------------------------------
' PURPOSE
'   Write one numeric input of the Calculator, read with a "." decimal
'   point whatever the locale; an empty field clears the cell.
'
' UPDATED
'   2026-12-28
'==============================================================================
'
        If Len(FieldText) = 0 Then
            ThisWorkbook.Names(InputName).RefersToRange.ClearContents
        Else
            ThisWorkbook.Names(InputName).RefersToRange.Value = Val(FieldText)
        End If

End Sub


Private Function CalcValue( _
    ByVal OutputName As String, _
    ByVal RegimeColumn As Long) _
    As Variant
'
'==============================================================================
'                                  CalcValue
'------------------------------------------------------------------------------
' PURPOSE
'   Read one output of the Calculator in the column of a regime.
'
' UPDATED
'   2026-12-28
'==============================================================================
'
        CalcValue = ThisWorkbook.Names(OutputName).RefersToRange.Cells(1, RegimeColumn).Value

End Function


Private Sub ExpectSame( _
    ByVal Label As String, _
    ByVal OutputName As String, _
    ByVal RegimeColumn As Long, _
    ByVal Quantity As String)
'
'==============================================================================
'                                  ExpectSame
'------------------------------------------------------------------------------
' PURPOSE
'   Record that a figure of the Calculator equals the engine's on Results
'   within REL_TOL of the larger of the two, and of 1 for figures near
'   zero.
'
' UPDATED
'   2026-12-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Shown       As Variant    'The Calculator's figure
    Dim Engine      As Double     'The engine's figure
    Dim Magnitude   As Double     'Size of the figures compared

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        Shown = CalcValue(OutputName, RegimeColumn)
        Engine = TEST_CaseRunner.OutputNumber(NS_KEY, Quantity)
        If IsError(Shown) Or Not IsNumeric(Shown) Or VarType(Shown) = vbString Then
            TEST_CaseRunner.ExpectTrue Label, False, OutputName & " is not a number, engine " & Engine, "illustrative"
            Exit Sub
        End If
        Magnitude = 1#
        If Abs(Engine) > Magnitude Then Magnitude = Abs(Engine)
        If Abs(CDbl(Shown)) > Magnitude Then Magnitude = Abs(CDbl(Shown))
        TEST_CaseRunner.ExpectTrue Label, Abs(CDbl(Shown) - Engine) <= REL_TOL * Magnitude, _
                                   OutputName & " " & CDbl(Shown) & ", engine " & Engine, "illustrative"

End Sub


Private Function StatusOf( _
    ByVal RowKey As String) _
    As String
'
'==============================================================================
'                                   StatusOf
'------------------------------------------------------------------------------
' PURPOSE
'   Return the status text of a Results row, found by its netting-set ID in
'   the first table column; empty when there is no such row.
'
' UPDATED
'   2026-12-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ResultsSheet   As Worksheet    'Results sheet
    Dim ResultRow      As Long         'Row of RowKey; 0 when not found

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        Set ResultsSheet = GetSheet(SH_RESULTS)
        ResultRow = FindHeaderRow(ResultsSheet, 1, RowKey)
        If ResultRow >= OutputFirstRow(SH_RESULTS) Then
            StatusOf = SafeStr(TableCell(ResultsSheet, ResultRow, RS_STATUS_COL).Value)
        End If

End Function


Private Sub SaveCalculator()
'
'==============================================================================
'                                SaveCalculator
'------------------------------------------------------------------------------
' PURPOSE
'   Save the formulas of the Calculator's two input blocks.
'
' UPDATED
'   2026-12-28
'==============================================================================
'
        mSavedTrade = ThisWorkbook.Names(TRADE_INPUTS).RefersToRange.Formula
        mSavedSet = ThisWorkbook.Names(SET_INPUTS).RefersToRange.Formula
        mSaved = True

End Sub


Private Sub RestoreCalculator()
'
'==============================================================================
'                              RestoreCalculator
'------------------------------------------------------------------------------
' PURPOSE
'   Write the saved input blocks back and calculate the sheet; nothing when
'   they were not saved. An error here is printed and fails the suite
'   through TEST_Kit.
'
' UPDATED
'   2026-12-28
'==============================================================================
'
        If Not mSaved Then Exit Sub
        On Error GoTo Failed
        ThisWorkbook.Names(TRADE_INPUTS).RefersToRange.Formula = mSavedTrade
        ThisWorkbook.Names(SET_INPUTS).RefersToRange.Formula = mSavedSet
        shCalculator.Calculate
        mSaved = False
        Exit Sub

Failed:
        mSaved = False
        TEST_Kit.Fail "suite", "Calculator inputs not restored: " & Err.Description

End Sub
