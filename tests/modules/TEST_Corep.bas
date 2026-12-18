Attribute VB_Name = "TEST_Corep"
'==============================================================================
' MODULE: TEST_Corep
'------------------------------------------------------------------------------
' PURPOSE
'   Check the COREP C 34 sheets (#666). CORE_Corep, given the rows of the
'   portfolios of tools/test_corep.py, returns the figures that the Python
'   reference expects there: C 34.02.a on both z-axes, the rows of
'   C 34.03 and the ranking of C 34.06, a transaction with legs in two
'   asset classes, the independent portfolio of #903, the detailed OFC
'   sector of C 34.06 by the investment-firm flag (#873), its CCP type
'   by a QCCP flag written as TRUE or 0 (#933), and the EBA 4.2 rules of
'   C 34.03 on a hedging set shared by a single-category and a
'   multi-category trade (#922). After a run of
'   the demonstration portfolio, every cell the run fills holds the value
'   computed from the sheets, at the cell its row and column codes name;
'   C 34.02.a and C 34.03 agree with the netting sets of Results; every
'   active EBA rule of C 34.03 holds on the sheet (#922); C 34.06
'   is ranked by exposure value and covers every linked netting set; the
'   cells waiting for #850 and #851 keep their text; and the completeness
'   indicator counts the CRR netting sets read and withheld. Clear outputs
'   empties every filled cell, and a run that fails leaves none.
'
' PUBLIC SURFACE
'   RunCorepTests is the entry point. Option Private Module keeps it out
'   of the external workbook automation API.
'
' DEPENDENCIES
'   TEST_CaseRunner, which writes the inputs, records the checks and
'   restores the workbook; M_Main for the run, Clear outputs and the test
'   fault; CORE_Engine for the COREP facade; CORE_Util and CORE_Config for
'   the sheets, columns and constants. The cells are located here from
'   the codes on the sheets, apart from M_Main; the identities are
'   computed here from Results, NettingSets and Counterparties.
'
' WORKSHEET SAFETY
'   As TEST_CaseRunner: inputs and outputs are rewritten during the run and
'   restored at the end. Counterparties is read, never written. Use a
'   development workbook.
'
' USAGE
'   Run TEST_Corep.RunCorepTests from the Immediate window.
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
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' MODULE CONSTANTS
'------------------------------------------------------------------------------
        Private Const VALUATION     As String = "2026-09-30"                        'Valuation date of the built cases
        Private Const CASES         As Long = 10                                    'Cases in a complete run
        Private Const CHECKS        As Long = 30                                    'Checks in a complete run
        Private Const REL_TOL       As Double = 0.000000001                         'Relative tolerance of a figure
        Private Const CLASS_TAG     As String = "illustrative"                      'Reference class of every check
    'The sheets and the layout of their codes (docs/corep/C34.md).
        Private Const SHEET_ALL     As String = "C_34.02.a(0001)"                   'C 34.02.a, all CCR exposures
        Private Const SHEET_NO_CCP  As String = "C_34.02.a(0002)"                   'C 34.02.a, without exposures to CCPs
        Private Const SHEET_RISK    As String = "C_34.03(0001)"                     'C 34.03, SA-CCR by risk category
        Private Const SHEET_TOP     As String = "C_34.06"                           'C 34.06, top twenty counterparties
        Private Const CODE_ROW      As Long = 10                                    'Row of the column codes
        Private Const CODE_COLUMN   As Long = 3                                     'Column of the row codes
        Private Const FIRST_ROW     As Long = 11                                    'First row of values
        Private Const LAST_ROW      As Long = 60                                    'Last row searched for a row code
        Private Const LAST_COLUMN   As Long = 40                                    'Last column searched for a column code
        Private Const STATUS_CELL   As String = "C8"                                'Completeness indicator
        Private Const RESULTS_CELL  As String = "C5"                                'Status formula
        Private Const NOT_YET       As String = "Not yet"                           'Start of the text of a waiting cell
    'Columns of TradeCalc and HedgingSets that CORE_Config does not name.
        Private Const HS_COL_NS     As Long = 1                                     'HedgingSets: NettingSetID
        Private Const HS_COL_AC     As Long = 2                                     'HedgingSets: asset class
        Private Const HS_COL_KEY    As Long = 3                                     'HedgingSets: hedging-set key
        Private Const HS_COL_ADDON  As Long = 11                                    'HedgingSets: add-on of the EAD
        Private Const AC_ORDER      As String = "IR|FX|CR|EQ|CO|OT"                 'The add-on columns of Results
    'The active EBA 4.2 rules of C 34.03 (docs/corep/C34.md, #922), as in
    'tools/corep.py (C3403_RULES): rule|total row|operator|rows|columns.
        Private Const C3403_RULES   As String = "v09821_m|0190|=|0210,0220|0030,0040,0050,0060;" & _
            "v09823_m|0230|>=|0250,0260|0030,0040,0050;" & _
            "v09825_m|0270|=|0290,0300,0310,0320,0330|0030,0040,0050,0060,0070;" & _
            "v09817_m|0050|>=|0070,0080,0090,0100,0110|0030,0040,0050,0070;" & _
            "v09819_m|0120|>=|0140,0150,0160,0170,0180|0030,0040,0070;" & _
            "v09815_m|0010|>=|0020,0030,0040|0030,0040,0050;" & _
            "v09816_m|0050|>=|0060|0030,0040,0050;v09818_m|0120|>=|0130|0030,0040,0050;" & _
            "v09820_m|0190|>=|0200|0030,0040,0050;v09822_m|0230|>=|0240|0030,0040,0050;" & _
            "v09824_m|0270|>=|0280|0030,0040,0050"                                  'Rule definitions
        Private Const NOT_NEGATIVE  As String = "|0030|0040|0050|0070|"             'v90215_s, v90216_s: rows 0020-0340

'------------------------------------------------------------------------------
' THE ROWS OF A REFERENCE PORTFOLIO AND ITS FIGURES
'------------------------------------------------------------------------------
        Private mResults     As Collection    'Results rows, each a 1-based array
        Private mLegs        As Collection    'TradeCalc rows
        Private mHedging     As Collection    'HedgingSets rows
        Private mInputs      As Collection    'NettingSets rows
        Private mTrades      As Collection    'Trades rows
        Private mCpty        As Collection    'Counterparties rows
        Private mValues      As Variant       'Sheet, row code, column code, value
        Private mIndex       As Collection    'Position of each value by sheet|row|column
        Private mDifference  As String        'The first difference of a group of figures
        Private mNotYet      As Long          'Waiting cells on the sheets before any run


Public Sub RunCorepTests()
'
'==============================================================================
'                                RunCorepTests
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case and report through TEST_CaseRunner.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Result        As String    'Result line of a run
    Dim ErrorNumber   As Long      'Error the failed run raised

        If Not TEST_CaseRunner.BeginSuite("TEST_Corep", CASES, CHECKS) Then Exit Sub
        On Error GoTo Failed
        mNotYet = NotYetCount()

    'The portfolio of tools/test_corep.py: CRR N1 (bank, margined, V 500),
    'N2 (corporate, V -200) and N3 (a QCCP); the BCBS set N4 and the
    'invalid N5 are left out.
        TEST_CaseRunner.BeginCase "corep-reference", "CRR", VALUATION, "EUR"
        BuildReference False
        ComputeReference
        CheckReference

    'The same portfolio with T2 (IR) in the economic trade X1 (FX).
        TEST_CaseRunner.BeginCase "corep-multi-class", "CRR", VALUATION, "EUR"
        BuildReference True
        ComputeReference
        Want SHEET_RISK, "0020", "0030", 1&
        Want SHEET_RISK, "0020", "0040", 3000#
        Want SHEET_RISK, "0030", "0030", 0&
        Want SHEET_RISK, "0040", "0030", 0&
        Want SHEET_RISK, "0050", "0030", 2&
        Want SHEET_RISK, "0060", "0030", 1&
        Want SHEET_RISK, "0120", "0030", 1&
        Want SHEET_RISK, "0130", "0030", 0&
        Want SHEET_RISK, "0010", "0030", 6&
        Verdict "c3"

    'The same with T2 in EUR (#922, decision 19): T1 (+700, one category)
    'and T2 (-300, two) share the IR EUR hedging set and net apart.
        TEST_CaseRunner.BeginCase "corep-922", "CRR", VALUATION, "EUR"
        BuildReference True, "EUR"
        ComputeReference
        Want SHEET_RISK, "0050", "0050", 700#
        Want SHEET_RISK, "0050", "0060", -300#
        Want SHEET_RISK, "0060", "0050", 700#
        Want SHEET_RISK, "0060", "0060", 0#
        Want SHEET_RISK, "0020", "0050", 100#
        Want SHEET_RISK, "0020", "0060", -300#
        Want SHEET_RISK, "0010", "0050", 950#
        Verdict "c3"
        TEST_CaseRunner.ExpectTrue "rules", Len(RuleFindings(False)) = 0, RuleFindings(False), CLASS_TAG

    'The independent portfolio of #903.
        TEST_CaseRunner.BeginCase "corep-903", "CRR", VALUATION, "EUR"
        Build903
        ComputeReference
        Check903
        TEST_CaseRunner.ExpectTrue "rules", Len(RuleFindings(False)) = 0, RuleFindings(False), CLASS_TAG

    'The portfolio of #912: the CMV of credit and equity netted per
    'single-name or multi-name sub-set of each hedging set.
        TEST_CaseRunner.BeginCase "corep-912", "CRR", VALUATION, "EUR"
        Build912
        ComputeReference
        Check912

    'The detailed OFC sector of CP-C by its investment-firm flag (#873):
    'N in the reference, Y here, and blank, which leaves the sector empty.
        TEST_CaseRunner.BeginCase "corep-investment-firm", "CRR", VALUATION, "EUR"
        BuildReference False
        SetInvestmentFirm "Y"
        ComputeReference
        Want SHEET_TOP, "3", "0040", "eba_qTE:qx2024"
        Want SHEET_TOP, "1", "0040", "eba_qSR:qx2023"
        Verdict "flag-y"
        SetInvestmentFirm vbNullString
        ComputeReference
        Want SHEET_TOP, "3", "0040", Empty
        Want SHEET_TOP, "3", "0050", "eba_qTE:qx2057"
        Verdict "flag-blank"

    'The CCP type of CP-C by the QCCP flag of N3, read as the run reads it
    '(#933): the logical TRUE is a QCCP and the text 0 is not, as Y and N.
        TEST_CaseRunner.BeginCase "corep-qccp-flag", "CRR", VALUATION, "EUR"
        BuildReference False
        SetQccp True
        ComputeReference
        Want SHEET_TOP, "3", "0050", "eba_qTE:qx2057"
        Verdict "flag-true"
        SetQccp "0"
        ComputeReference
        Want SHEET_TOP, "3", "0050", "eba_qTE:qx2058"
        Verdict "flag-zero"

    'The demonstration portfolio, run as the Ribbon does.
        TEST_CaseRunner.BeginCase "corep-demo", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        Result = M_Main.RunSACCR_Silent()
        TEST_CaseRunner.ExpectTrue "run", Left$(Result, 9) = "RESULT=OK", Result, CLASS_TAG
        CheckDemo

    'Clear outputs empties every filled cell and the indicator.
        TEST_CaseRunner.BeginCase "corep-clear", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        Result = M_Main.RunSACCR_Silent()
        M_Main.ClearOutputs
        TEST_CaseRunner.ExpectTrue "empty", FirstFilled() = vbNullString, FirstFilled(), CLASS_TAG
        TEST_CaseRunner.ExpectTrue "not-yet", NotYetCount() = mNotYet, _
            NotYetCount() & " waiting cells, " & mNotYet & " before", CLASS_TAG

    'A run that fails after the cells were withdrawn leaves them empty. The
    'silent entry point raises the failure to its caller.
        TEST_CaseRunner.BeginCase "corep-failed-run", "CRR", VALUATION, "EUR"
        TEST_CaseRunner.LoadSavedInputs
        Result = M_Main.RunSACCR_Silent()
        M_Main.gTestFault = "operation"
        On Error Resume Next
        Result = M_Main.RunSACCR_Silent()
        ErrorNumber = Err.Number
        On Error GoTo Failed
        M_Main.gTestFault = ""
        TEST_CaseRunner.ExpectTrue "failed", ErrorNumber = ERR_INJECTED_FAULT, _
            "expected the injected error, got " & ErrorNumber, CLASS_TAG
        TEST_CaseRunner.ExpectTrue "empty", FirstFilled() = vbNullString, FirstFilled(), CLASS_TAG

        M_Main.gTestFault = ""
        TEST_CaseRunner.EndSuite ""
        Exit Sub

Failed:
        M_Main.gTestFault = ""
        TEST_CaseRunner.EndSuite "unexpected error " & Err.Number & ": " & Err.Description

End Sub


'
'------------------------------------------------------------------------------
'
'                             REFERENCE PORTFOLIOS
'
'------------------------------------------------------------------------------
'

Private Sub BuildReference( _
    ByVal JoinT2 As Boolean, _
    Optional ByVal T2Currency As String = "USD")
'
'==============================================================================
'                                BuildReference
'------------------------------------------------------------------------------
' PURPOSE
'   The rows of portfolio() of tools/test_corep.py; with JoinT2, T2 is a
'   leg of the economic trade X1, as in its multi-class test; T2Currency
'   EUR gives legs_in_one_hedging_set() of #922.
'
' UPDATED
'   2026-12-14
'==============================================================================
'
        NewPortfolio
        AddResult "N1", RG_CRR, "VALID", 500#, 300#, 700#, 1400#, 1500#, "IR=600|FX=100", _
                  200#, -50#, "N", "", "CI", "CP-A"
        AddResult "N2", RG_CRR, "VALID", -200#, 0#, 400#, 560#, 600#, "EQ=300|CO=100", _
                  -80#, 30#, "N", "", "NFC", "CP-B"
        AddResult "N3", RG_CRR, "VALID", 100#, 100#, 50#, 210#, 210#, "CR=50", _
                  0#, 0#, "CCP", "Y", "OFC", "CP-C"
        AddResult "N4", RG_BCBS, "VALID", 900#, 900#, 900#, 2520#, 0#, "IR=900", _
                  0#, 0#, "N", "", "", ""
        AddResult "N5", RG_CRR, "INVALID - clearing role MULTI", 0#, 0#, 0#, 0#, 0#, "", _
                  0#, 0#, "N", "", "", ""
        AddLeg "T1", "N1", "IR", "OK", "", "EUR", 1000#, 700#, ""
        AddLeg "T2", "N1", "IR", "OK", "", T2Currency, -3000#, -300#, IIf(JoinT2, "X1", "")
        AddLeg "T3", "N1", "FX", "OK", "", "EUR/USD", 2000#, 100#, "X1"
        AddLeg "T4", "N1", "FX", "OK", "", "EUR/USD", 2000#, 0#, "X1"
        AddLeg "T5", "N2", "EQ", "OK", "SINGLE", "", 500#, -150#, ""
        AddLeg "T6", "N2", "EQ", "OK", "INDEX", "", 700#, 50#, ""
        AddLeg "T7", "N2", "CO", "OK", "OIL_GAS", "", 300#, -100#, ""
        AddLeg "T8", "N3", "CR", "OK", "IG_INDEX", "", 800#, 100#, ""
        AddLeg "T9", "N1", "IR", "EXCLUDED", "", "GBP", 99999#, 0#, ""
        AddLeg "T10", "N4", "IR", "OK", "", "EUR", 99999#, 99999#, ""
        AddHedgingSet "N1", "IR", "EUR", 200#
        AddHedgingSet "N1", "IR", "USD", 400#
        AddHedgingSet "N1", "FX", "EUR/USD", 100#
        AddHedgingSet "N2", "CO", "ENERGY", 100#
        AddHedgingSet "N4", "IR", "EUR", 900#
        AddCounterparty "CP-A", "Bank A", "529900T8BM49AURSDO55", "", "IT"
        AddCounterparty "CP-B", "Corp B", "", "NAT-1", "DE"
        AddCounterparty "CP-C", "CCP C", "5299000J2N45DDNE4Y28", "", "FR", "N"

End Sub


Private Sub Build903()
'
'==============================================================================
'                                   Build903
'------------------------------------------------------------------------------
' PURPOSE
'   The rows of issue_903() of tools/test_corep.py. NS-A (CP1, no code):
'   the economic trade CCS1, an IR EUR leg (notional 100, MtM +30), an IR
'   USD leg (110, 0) and an FX EUR/USD leg (100, 0), and the IR EUR swap
'   S2 (200, -20); its EAD 223.90 is 1.4 x the multiplier 0.79966 x the
'   add-on 200. NS-B (CP2, national code only): the IR USD swap S3
'   (50, -90).
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        NewPortfolio
        AddResult "NS-A", RG_CRR, "VALID", 10#, 0#, 159.93, 223.9, 294#, "IR=150|FX=50", _
                  0#, 100#, "N", "", "NFC", "CP1"
        AddResult "NS-B", RG_CRR, "VALID", -90#, 0#, 5#, 7#, 7#, "IR=5", _
                  0#, 0#, "N", "", "NFC", "CP2"
        AddLeg "CCS1-EUR", "NS-A", "IR", "OK", "", "EUR", 100#, 30#, "CCS1"
        AddLeg "CCS1-USD", "NS-A", "IR", "OK", "", "USD", 110#, 0#, "CCS1"
        AddLeg "CCS1-FX", "NS-A", "FX", "OK", "", "EUR/USD", 100#, 0#, "CCS1"
        AddLeg "S2", "NS-A", "IR", "OK", "", "EUR", 200#, -20#, ""
        AddLeg "S3", "NS-B", "IR", "OK", "", "USD", 50#, -90#, ""
        AddHedgingSet "NS-A", "IR", "IR|EUR|STD", 100#
        AddHedgingSet "NS-A", "IR", "IR|USD|STD", 50#
        AddHedgingSet "NS-A", "FX", "FX|EUR/USD|STD", 50#
        AddHedgingSet "NS-B", "IR", "IR|USD|STD", 5#
        AddCounterparty "CP1", "Counterparty one", "", "", ""
        AddCounterparty "CP2", "Counterparty two", "", "IT-123", ""

End Sub


Private Sub NewPortfolio()
'
'==============================================================================
'                                 NewPortfolio
'------------------------------------------------------------------------------
' PURPOSE
'   Start the rows of a reference portfolio.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        Set mResults = New Collection
        Set mLegs = New Collection
        Set mHedging = New Collection
        Set mInputs = New Collection
        Set mTrades = New Collection
        Set mCpty = New Collection

End Sub


Private Sub AddResult( _
    ByVal NettingSetKey As String, _
    ByVal Regime As String, _
    ByVal Status As String, _
    ByVal NetValue As Double, _
    ByVal ReplacementCost As Double, _
    ByVal FutureExposure As Double, _
    ByVal Exposure As Double, _
    ByVal PreCrmExposure As Double, _
    ByVal AddOns As String, _
    ByVal VmAmount As Double, _
    ByVal NicaAmount As Double, _
    ByVal RoleCode As String, _
    ByVal QccpFlag As String, _
    ByVal SectorCode As String, _
    ByVal CounterpartyKey As String)
'
'==============================================================================
'                                  AddResult
'------------------------------------------------------------------------------
' PURPOSE
'   A netting set of a reference portfolio: its Results row and its
'   NettingSets row. AddOns lists the add-on of each asset class, such as
'   "IR=600|FX=100".
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim ResultRow   As Variant    'The Results row
    Dim InputRow    As Variant    'The NettingSets row
    Dim Pairs       As Variant    'class=add-on
    Dim Index       As Long       'Pair
    Dim Classes     As Variant    'The asset classes in column order
    Dim ClassIndex  As Long       'Asset class
        ReDim ResultRow(1 To RS_NCOLS)
        ReDim InputRow(1 To NS_NCOLS)
        ResultRow(RS_ID) = NettingSetKey
        ResultRow(RS_REGIME) = Regime
        ResultRow(RS_V) = NetValue
        ResultRow(RS_RC) = ReplacementCost
        ResultRow(RS_PFE) = FutureExposure
        ResultRow(RS_EAD) = Exposure
        ResultRow(RS_EAD_PRE_CRM) = PreCrmExposure
        ResultRow(RS_STATUS_COL) = Status
        Classes = Split(AC_ORDER, "|")
        If Len(AddOns) > 0 Then
            Pairs = Split(AddOns, "|")
            For Index = 0 To UBound(Pairs)
                For ClassIndex = 0 To UBound(Classes)
                    If Classes(ClassIndex) = Split(Pairs(Index), "=")(0) Then
                        ResultRow(RS_ADDON_IR + ClassIndex) = CDbl(Split(Pairs(Index), "=")(1))
                    End If
                Next ClassIndex
            Next Index
        End If
        mResults.Add ResultRow
        InputRow(NS_ID) = NettingSetKey
        InputRow(NS_CLEARED) = RoleCode
        InputRow(NS_VM) = VmAmount
        InputRow(NS_NICA) = NicaAmount
        InputRow(NS_QCCP) = QccpFlag
        InputRow(NS_SECTOR) = SectorCode
        InputRow(NS_REGIME) = Regime
        InputRow(NS_CPTY_ID) = CounterpartyKey
        mInputs.Add InputRow

End Sub


Private Sub AddLeg( _
    ByVal TradeId As String, _
    ByVal NettingSetKey As String, _
    ByVal AssetClassCode As String, _
    ByVal Status As String, _
    ByVal SubClass As String, _
    ByVal RiskFactor As String, _
    ByVal NotionalAmount As Double, _
    ByVal MarketValue As Double, _
    ByVal EconomicTrade As String)
'
'==============================================================================
'                                    AddLeg
'------------------------------------------------------------------------------
' PURPOSE
'   A leg of a reference portfolio: its TradeCalc row, without a hedging
'   set key, and its Trades row.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim LegRow     As Variant    'The TradeCalc row
    Dim TradeRow   As Variant    'The Trades row
        ReDim LegRow(1 To TC_NCOLS)
        ReDim TradeRow(1 To TR_NCOLS)
        LegRow(TC_ID) = TradeId
        LegRow(TC_NS) = NettingSetKey
        LegRow(TC_AC) = AssetClassCode
        LegRow(TC_STATUS) = Status
        LegRow(TC_NOTIONAL) = NotionalAmount
        LegRow(TC_MTM) = MarketValue
        mLegs.Add LegRow
        TradeRow(TR_ID) = TradeId
        TradeRow(TR_NS) = NettingSetKey
        TradeRow(TR_AC) = AssetClassCode
        TradeRow(TR_SUB) = SubClass
        TradeRow(TR_RF) = RiskFactor
        TradeRow(TR_ECON) = EconomicTrade
        mTrades.Add TradeRow

End Sub


Private Sub AddHedgingSet( _
    ByVal NettingSetKey As String, _
    ByVal AssetClassCode As String, _
    ByVal HedgingSetKey As String, _
    ByVal AddOn As Double)
'
'==============================================================================
'                                AddHedgingSet
'------------------------------------------------------------------------------
' PURPOSE
'   A HedgingSets row of a reference portfolio.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim HedgingRow   As Variant    'The row
        ReDim HedgingRow(1 To HS_NCOLS)
        HedgingRow(HS_COL_NS) = NettingSetKey
        HedgingRow(HS_COL_AC) = AssetClassCode
        HedgingRow(HS_COL_KEY) = HedgingSetKey
        HedgingRow(HS_COL_ADDON) = AddOn
        mHedging.Add HedgingRow

End Sub


Private Sub AddCounterparty( _
    ByVal CounterpartyKey As String, _
    ByVal CounterpartyName As String, _
    ByVal LeiCode As String, _
    ByVal NationalCode As String, _
    ByVal CountryCode As String, _
    Optional ByVal InvestmentFirm As String = vbNullString)
'
'==============================================================================
'                               AddCounterparty
'------------------------------------------------------------------------------
' PURPOSE
'   A Counterparties row of a reference portfolio, with its investment-firm
'   flag (#873).
'
' UPDATED
'   2026-12-05
'==============================================================================
'
    Dim CounterpartyRow   As Variant    'The row
        ReDim CounterpartyRow(1 To CP_NCOLS)
        CounterpartyRow(CP_ID) = CounterpartyKey
        CounterpartyRow(CP_NAME) = CounterpartyName
        CounterpartyRow(CP_INV_FIRM) = InvestmentFirm
        CounterpartyRow(CP_LEI) = LeiCode
        CounterpartyRow(CP_NATIONAL) = NationalCode
        CounterpartyRow(CP_COUNTRY) = CountryCode
        mCpty.Add CounterpartyRow

End Sub


Private Sub SetInvestmentFirm( _
    ByVal InvestmentFirm As String)
'
'==============================================================================
'                              SetInvestmentFirm
'------------------------------------------------------------------------------
' PURPOSE
'   Gives CP-C, the last counterparty of the reference portfolio, another
'   investment-firm flag (#873).
'
' UPDATED
'   2026-12-05
'==============================================================================
'
        mCpty.Remove mCpty.Count
        AddCounterparty "CP-C", "CCP C", "5299000J2N45DDNE4Y28", "", "FR", InvestmentFirm

End Sub


Private Sub SetQccp( _
    ByVal QccpFlag As Variant)
'
'==============================================================================
'                                   SetQccp
'------------------------------------------------------------------------------
' PURPOSE
'   Gives N3, the CCP netting set of the reference portfolio, another QCCP
'   flag (#933).
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Rebuilt    As Collection    'The NettingSets rows with the new flag
    Dim InputRow   As Variant       'A NettingSets row
        Set Rebuilt = New Collection
        For Each InputRow In mInputs
            If InputRow(NS_ID) = "N3" Then InputRow(NS_QCCP) = QccpFlag
            Rebuilt.Add InputRow
        Next InputRow
        Set mInputs = Rebuilt

End Sub


Private Function Block( _
    ByVal RowList As Collection, _
    ByVal ColumnCount As Long) _
    As Variant
'
'==============================================================================
'                                    Block
'------------------------------------------------------------------------------
' PURPOSE
'   The rows of a reference table as M_Main passes a sheet's rows: a
'   1-based two-dimensional array, Empty when there is none.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Values      As Variant    'The result
    Dim RowIndex    As Long       'Row
    Dim Column      As Long       'Column
        Block = Empty
        If RowList.Count = 0 Then Exit Function
        ReDim Values(1 To RowList.Count, 1 To ColumnCount)
        For RowIndex = 1 To RowList.Count
            For Column = 1 To ColumnCount
                Values(RowIndex, Column) = RowList(RowIndex)(Column)
            Next Column
        Next RowIndex
        Block = Values

End Function


Private Sub ComputeReference()
'
'==============================================================================
'                               ComputeReference
'------------------------------------------------------------------------------
' PURPOSE
'   The COREP figures of the reference portfolio, through CORE_Engine, as
'   M_Main computes those of a run.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        SetValues CORE_Engine.CorepValues(Block(mResults, RS_NCOLS), Block(mLegs, TC_NCOLS), _
                                          Block(mHedging, HS_NCOLS), Block(mInputs, NS_NCOLS), _
                                          Block(mTrades, TR_NCOLS), Block(mCpty, CP_NCOLS))

End Sub


Private Sub SetValues( _
    ByVal Values As Variant)
'
'==============================================================================
'                                  SetValues
'------------------------------------------------------------------------------
' PURPOSE
'   Keep computed figures and index them by sheet, row code and column
'   code, for Want.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Index   As Long    'Figure
        mValues = Values
        Set mIndex = New Collection
        mDifference = vbNullString
        For Index = 1 To UBound(Values, 1)
            mIndex.Add Index, Values(Index, 1) & "|" & Values(Index, 2) & "|" & Values(Index, 3)
        Next Index

End Sub


'
'------------------------------------------------------------------------------
'
'                                    CHECKS
'
'------------------------------------------------------------------------------
'

Private Sub CheckReference()
'
'==============================================================================
'                                CheckReference
'------------------------------------------------------------------------------
' PURPOSE
'   The figures that tools/test_corep.py expects of portfolio(), and the
'   targets and completeness indicator of the same portfolio.
'
' UPDATED
'   2026-12-05
'==============================================================================
'
    Dim Targets   As Variant    'CORE_Engine.CorepTargets
    Dim Index     As Long       'Target
    Dim Column    As Long       'Field
    Dim Detail    As String     'The first difference
    Dim Status    As String     'The completeness indicator

    'C 34.02.a, row 0030: X1 is one transaction of its largest leg, 2000;
    'CMV +500 +100 and -200; VM received 200 and posted 80; NICA received
    '30 and posted 50; RC, PFE and the exposure values of N1 to N3.
        Want SHEET_ALL, "0030", "0020", 7&
        Want SHEET_ALL, "0030", "0030", 8300#
        Want SHEET_ALL, "0030", "0040", 600#
        Want SHEET_ALL, "0030", "0050", 200#
        Want SHEET_ALL, "0030", "0060", 200#
        Want SHEET_ALL, "0030", "0070", 80#
        Want SHEET_ALL, "0030", "0080", 30#
        Want SHEET_ALL, "0030", "0090", 50#
        Want SHEET_ALL, "0030", "0100", 400#
        Want SHEET_ALL, "0030", "0110", 1150#
        Want SHEET_ALL, "0030", "0150", 2310#
        Want SHEET_ALL, "0030", "0160", 2170#
        Want SHEET_ALL, "0030", "0170", 2170#
        Verdict "a1"
    'The z-axis without exposures to CCPs leaves N3 out.
        Want SHEET_NO_CCP, "0030", "0170", 1960#
        Want SHEET_NO_CCP, "0030", "0040", 500#
        Want SHEET_NO_CCP, "0030", "0150", 2100#
        Verdict "a2"
    'C 34.03: totals, single-class trades, the ranked currencies and pairs,
    'the CMV of the IR hedging sets, single and multi-name, commodities.
        Want SHEET_RISK, "0010", "0070", 1150#
        Want SHEET_RISK, "0020", "0030", 0&
        Want SHEET_RISK, "0060", "0030", 2&
        Want SHEET_RISK, "0130", "0030", 1&
        Want SHEET_RISK, "0070", "0010", "EUR"
        Want SHEET_RISK, "0070", "0070", 200#
        Want SHEET_RISK, "0080", "0010", "USD"
        Want SHEET_RISK, "0080", "0070", 400#
        Want SHEET_RISK, "0090", "0010", Empty
        Want SHEET_RISK, "0140", "0010", "EUR"
        Want SHEET_RISK, "0140", "0020", "USD"
        Want SHEET_RISK, "0140", "0030", 1&
        Want SHEET_RISK, "0050", "0050", 700#
        Want SHEET_RISK, "0050", "0060", -300#
        Want SHEET_RISK, "0250", "0030", 1&
        Want SHEET_RISK, "0260", "0030", 1&
        Want SHEET_RISK, "0220", "0040", 800#
        Want SHEET_RISK, "0210", "0040", 0#
        Want SHEET_RISK, "0290", "0040", 300#
        Want SHEET_RISK, "0290", "0070", 100#
        Verdict "c3"
    'C 34.06: CP-A, CP-B and CP-C by exposure value, the fourth rank empty.
        Want SHEET_TOP, "1", "0010", "Bank A"
        Want SHEET_TOP, "1", "0020", "529900T8BM49AURSDO55"
        Want SHEET_TOP, "1", "0030", "eba_qCO:qx2000"
        Want SHEET_TOP, "1", "0040", "eba_qSR:qx2023"
        Want SHEET_TOP, "1", "0060", "eba_GA:IT"
        Want SHEET_TOP, "1", "0080", 6000#
        Want SHEET_TOP, "1", "0110", 1400#
        Want SHEET_TOP, "1", "0120", 1400#
        Want SHEET_TOP, "2", "0020", "NAT-1"
        Want SHEET_TOP, "2", "0030", "eba_qCO:qx2001"
        Want SHEET_TOP, "2", "0035", Empty
        Want SHEET_TOP, "2", "0040", "eba_qSR:qx2040"
        Want SHEET_TOP, "2", "0080", 1500#
        Want SHEET_TOP, "2", "0100", 200#
        Want SHEET_TOP, "3", "0040", "eba_qES:qx2009"
        Want SHEET_TOP, "3", "0050", "eba_qTE:qx2057"
        Want SHEET_TOP, "3", "0060", "eba_GA:FR"
        Want SHEET_TOP, "4", "0010", Empty
        Want SHEET_TOP, "4", "0110", Empty
        Verdict "top"
    'The targets are the cells of the figures, in the same order.
        Targets = CORE_Engine.CorepTargets()
        If UBound(Targets, 1) <> UBound(mValues, 1) Then
            Detail = UBound(Targets, 1) & " targets, " & UBound(mValues, 1) & " figures"
        Else
            For Index = 1 To UBound(Targets, 1)
                For Column = 1 To 3
                    If Len(Detail) = 0 And CStr(Targets(Index, Column)) <> CStr(mValues(Index, Column)) Then
                        Detail = "target " & Index & ": " & Targets(Index, 1) & "|" & Targets(Index, 2) & "|" & _
                                 Targets(Index, 3)
                    End If
                Next Column
                If Len(Detail) = 0 And Not IsEmpty(Targets(Index, 4)) Then Detail = "target " & Index & " has a value"
            Next Index
        End If
        TEST_CaseRunner.ExpectTrue "targets", Len(Detail) = 0, Detail, CLASS_TAG
    'N1 to N3 are read; N5 is withheld; N4 is BCBS.
        Status = CORE_Engine.CorepCompleteness(Block(mResults, RS_NCOLS))
        TEST_CaseRunner.ExpectTrue "completeness", _
            Status = "3 CRR netting set(s) read; 1 withheld (INCOMPLETE or INVALID), in no template.", _
            Status, CLASS_TAG

End Sub


Private Sub Build912()
'
'==============================================================================
'                                   Build912
'------------------------------------------------------------------------------
' PURPOSE
'   The rows of issue_912() of tools/test_corep.py. NS-C (CP1): one credit
'   hedging set with a single-name leg C1 (notional 100, MtM +10) and an
'   index leg C2 (800, -5). NS-E (CP2): one equity hedging set with a
'   single-name leg E1 (500, -150) and an index leg E2 (700, +50).
'
' UPDATED
'   2026-12-05
'==============================================================================
'
        NewPortfolio
        AddResult "NS-C", RG_CRR, "VALID", 5#, 5#, 40#, 63#, 63#, "CR=40", _
                  0#, 0#, "N", "", "NFC", "CP1"
        AddResult "NS-E", RG_CRR, "VALID", -100#, 0#, 200#, 280#, 280#, "EQ=250", _
                  0#, 0#, "N", "", "NFC", "CP2"
        AddLeg "C1", "NS-C", "CR", "OK", "SINGLE", "", 100#, 10#, ""
        AddLeg "C2", "NS-C", "CR", "OK", "IG_INDEX", "", 800#, -5#, ""
        AddLeg "E1", "NS-E", "EQ", "OK", "SINGLE", "", 500#, -150#, ""
        AddLeg "E2", "NS-E", "EQ", "OK", "INDEX", "", 700#, 50#, ""
        AddCounterparty "CP1", "Counterparty one", "", "", ""
        AddCounterparty "CP2", "Counterparty two", "", "IT-123", ""

End Sub


Private Sub Check912()
'
'==============================================================================
'                                   Check912
'------------------------------------------------------------------------------
' PURPOSE
'   The figures that tools/test_corep.py expects of issue_912(): rows 0210
'   and 0220 (0250 and 0260) net only their own legs, and rows 0190 and
'   0230 are their sums (#912, decision 18; EBA rule v09821_m).
'
' UPDATED
'   2026-12-05
'==============================================================================
'
        Want SHEET_RISK, "0190", "0050", 10#
        Want SHEET_RISK, "0190", "0060", -5#
        Want SHEET_RISK, "0210", "0050", 10#
        Want SHEET_RISK, "0210", "0060", 0#
        Want SHEET_RISK, "0220", "0050", 0#
        Want SHEET_RISK, "0220", "0060", -5#
        Want SHEET_RISK, "0230", "0050", 50#
        Want SHEET_RISK, "0230", "0060", -150#
        Want SHEET_RISK, "0250", "0050", 0#
        Want SHEET_RISK, "0250", "0060", -150#
        Want SHEET_RISK, "0260", "0050", 50#
        Want SHEET_RISK, "0260", "0060", 0#
        Verdict "cmv-sub-sets"

End Sub


Private Sub Check903()
'
'==============================================================================
'                                   Check903
'------------------------------------------------------------------------------
' PURPOSE
'   The figures that tools/test_corep.py expects of issue_903().
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    'Each trade once, at its largest leg: CCS1 110, S2 200, S3 50. The
    'pre-CRM exposure value disregards collateral: 1.4 x (10 + 200) + 7.
    'The CMV is netted in each hedging set and category sub-set (#922):
    'EUR +30 (CCS1, two categories) and -20 (S2, one), USD -90. USD ranks
    'first by the absolute CMV of its legs; CCS1 counts in USD, the row of
    'its larger IR leg (110), only.
        Want SHEET_ALL, "0030", "0020", 3&
        Want SHEET_ALL, "0030", "0030", 360#
        Want SHEET_ALL, "0030", "0150", 301#
        Want SHEET_ALL, "0030", "0170", 230.9
        Want SHEET_RISK, "0050", "0050", 30#
        Want SHEET_RISK, "0050", "0060", -110#
        Want SHEET_RISK, "0010", "0050", 30#
        Want SHEET_RISK, "0010", "0060", -110#
        Want SHEET_RISK, "0070", "0010", "USD"
        Want SHEET_RISK, "0080", "0010", "EUR"
        Want SHEET_RISK, "0070", "0030", 2&
        Want SHEET_RISK, "0070", "0040", 160#
        Want SHEET_RISK, "0080", "0030", 1&
        Want SHEET_RISK, "0080", "0040", 200#
        Verdict "figures"
    'C 34.06: CP1 has no code; CP2 its national code, without 0035.
        Want SHEET_TOP, "1", "0010", "Counterparty one"
        Want SHEET_TOP, "1", "0020", Empty
        Want SHEET_TOP, "2", "0020", "IT-123"
        Want SHEET_TOP, "2", "0030", "eba_qCO:qx2001"
        Want SHEET_TOP, "2", "0035", Empty
        Verdict "top"

End Sub


Private Sub CheckDemo()
'
'==============================================================================
'                                  CheckDemo
'------------------------------------------------------------------------------
' PURPOSE
'   After a run of the demonstration portfolio: every filled cell against
'   the figure computed from the sheets; C 34.02.a and C 34.03 against the
'   CRR netting sets of Results; the active EBA rules of C 34.03 (#922);
'   the ranking of C 34.06; the waiting cells; the completeness indicator
'   and the status formula.
'
' UPDATED
'   2026-12-14
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Results      As Variant    'Results rows
    Dim SheetPairs   As Variant    'COREP sheet, workbook name
    Dim Detail       As String     'The first difference
    Dim Index        As Long       'Figure, row or sheet
    Dim Classes      As Variant    'The asset classes in column order
    Dim ClassRows    As Variant    'Their rows of C 34.03
    Dim Total        As Double     'A sum over the netting sets
    Dim Previous     As Double     'Exposure value of the rank above
    Dim Filled       As Long       'Ranks filled
    Dim Cell         As Range      'A COREP cell
    Dim Expected     As String     'The completeness indicator expected

'------------------------------------------------------------------------------
' EVERY FILLED CELL
'------------------------------------------------------------------------------
        Results = TableRows(SH_RESULTS, RS_NCOLS)
        SetValues CORE_Engine.CorepValues(Results, TableRows(SH_TRADECALC, TC_NCOLS), _
                                          TableRows(SH_HEDGING, HS_NCOLS), TableRows(SH_NS, NS_NCOLS), _
                                          TableRows(SH_TRADES, TR_NCOLS), TableRows(SH_CPTY, CP_NCOLS))
        For Index = 1 To UBound(mValues, 1)
            If Len(Detail) = 0 Then
                Set Cell = CorepCell(CStr(mValues(Index, 1)), CStr(mValues(Index, 2)), CStr(mValues(Index, 3)))
                If Cell Is Nothing Then
                    Detail = FigureName(Index) & " not found on the sheet"
                ElseIf Not SameValue(Cell.Value2, mValues(Index, 4)) Then
                    Detail = FigureName(Index) & ": the sheet shows " & Shown(Cell.Value2) & ", computed " & _
                             Shown(mValues(Index, 4))
                End If
            End If
        Next Index
        TEST_CaseRunner.ExpectTrue "cells", Len(Detail) = 0, Detail, CLASS_TAG

'------------------------------------------------------------------------------
' C 34.02.A AND C 34.03 AGAINST RESULTS
'------------------------------------------------------------------------------
        Detail = vbNullString
        CompareSum Detail, SHEET_ALL, "0100", Results, RS_RC
        CompareSum Detail, SHEET_ALL, "0110", Results, RS_PFE
        CompareSum Detail, SHEET_ALL, "0150", Results, RS_EAD_PRE_CRM
        CompareSum Detail, SHEET_ALL, "0170", Results, RS_EAD
        TEST_CaseRunner.ExpectTrue "a1-results", Len(Detail) = 0, Detail, CLASS_TAG
        Classes = Split(AC_ORDER, "|")
        ClassRows = Split("0050|0120|0190|0230|0270|0340", "|")
        For Index = 0 To UBound(Classes)
            CompareSum Detail, SHEET_RISK, "0070", Results, RS_ADDON_IR + Index, CStr(ClassRows(Index))
            Total = Total + ValidSum(Results, RS_ADDON_IR + Index)
        Next Index
        If Len(Detail) = 0 And Not Near(SheetNumber(SHEET_RISK, "0010", "0070"), Total) Then
            Detail = "C 34.03 row 0010 add-on " & SheetNumber(SHEET_RISK, "0010", "0070") & ", Results " & Total
        End If
        TEST_CaseRunner.ExpectTrue "c3-add-ons", Len(Detail) = 0, Detail, CLASS_TAG

'------------------------------------------------------------------------------
' THE EBA RULES OF C 34.03
'------------------------------------------------------------------------------
    'Every active rule of module COREP_OF_4.2 on C 34.03, read on the sheet
    '(#922): the additive rules of credit and commodity, the totals against
    'their subsets and the largest currencies and pairs, and the signs.
        Detail = RuleFindings(True)
        TEST_CaseRunner.ExpectTrue "c3-rules", Len(Detail) = 0, Detail, CLASS_TAG

'------------------------------------------------------------------------------
' THE RANKING OF C 34.06
'------------------------------------------------------------------------------
        Detail = vbNullString
        Total = 0#
        For Index = 1 To C34_TOP_COUNTERPARTIES
            Set Cell = CorepCell(SHEET_TOP, CStr(Index), "0110")
            If Cell Is Nothing Then
                If Len(Detail) = 0 Then Detail = "rank " & Index & " not found on the sheet"
            ElseIf Not IsEmpty(Cell.Value2) Then
                If Filled < Index - 1 And Len(Detail) = 0 Then Detail = "rank " & Index & " follows an empty rank"
                If Filled > 0 And Cell.Value2 > Previous And Len(Detail) = 0 Then
                    Detail = "rank " & Index & " exceeds the rank above"
                End If
                Filled = Filled + 1
                Previous = Cell.Value2
                Total = Total + Cell.Value2
            End If
        Next Index
        If Len(Detail) = 0 And Filled = 0 Then Detail = "no counterparty ranked"
        If Len(Detail) = 0 And Not Near(Total, LinkedExposure(Results)) Then
            Detail = "ranked exposure " & Total & ", linked netting sets " & LinkedExposure(Results)
        End If
        TEST_CaseRunner.ExpectTrue "top-order", Len(Detail) = 0, Detail, CLASS_TAG

'------------------------------------------------------------------------------
' WAITING CELLS, INDICATOR AND STATUS
'------------------------------------------------------------------------------
        TEST_CaseRunner.ExpectTrue "not-yet", NotYetCount() = mNotYet, _
            NotYetCount() & " waiting cells, " & mNotYet & " before", CLASS_TAG
        Expected = ExpectedCompleteness(Results)
        Detail = vbNullString
        SheetPairs = CORE_Engine.CorepSheetNames()
        For Index = 1 To UBound(SheetPairs, 1)
            If Len(Detail) = 0 And SafeStr(GetSheet(CStr(SheetPairs(Index, 1))).Range(STATUS_CELL).Value) <> Expected Then
                Detail = SheetPairs(Index, 1) & " " & STATUS_CELL & ": " & _
                         SafeStr(GetSheet(CStr(SheetPairs(Index, 1))).Range(STATUS_CELL).Value)
            End If
        Next Index
        TEST_CaseRunner.ExpectTrue "completeness", Len(Detail) = 0, IIf(Len(Detail) = 0, Expected, Detail), CLASS_TAG
        Detail = vbNullString
        For Index = 1 To UBound(SheetPairs, 1)
            If Len(Detail) = 0 And _
               Left$(SafeStr(GetSheet(CStr(SheetPairs(Index, 1))).Range(RESULTS_CELL).Value), 16) <> "Inputs unchanged" Then
                Detail = SheetPairs(Index, 1) & " " & RESULTS_CELL & ": " & _
                         SafeStr(GetSheet(CStr(SheetPairs(Index, 1))).Range(RESULTS_CELL).Value)
            End If
        Next Index
        TEST_CaseRunner.ExpectTrue "status", Len(Detail) = 0, Detail, CLASS_TAG

End Sub


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub Want( _
    ByVal SheetName As String, _
    ByVal RowCode As String, _
    ByVal ColumnCode As String, _
    ByVal Expected As Variant)
'
'==============================================================================
'                                     Want
'------------------------------------------------------------------------------
' PURPOSE
'   Compare one computed figure with its expected value, keeping the first
'   difference of the group for Verdict.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Position   As Long      'The figure; 0 when not computed
    Dim Key        As String    'sheet|row|column
        If Len(mDifference) > 0 Then Exit Sub
        Key = SheetName & "|" & RowCode & "|" & ColumnCode
        On Error Resume Next
        Position = mIndex(Key)
        On Error GoTo 0
        If Position = 0 Then
            mDifference = Key & " not computed"
        ElseIf Not SameValue(mValues(Position, 4), Expected) Then
            mDifference = Key & ": computed " & Shown(mValues(Position, 4)) & ", expected " & Shown(Expected)
        End If

End Sub


Private Sub Verdict( _
    ByVal CheckId As String)
'
'==============================================================================
'                                   Verdict
'------------------------------------------------------------------------------
' PURPOSE
'   One check for the group of figures compared since the last verdict.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        TEST_CaseRunner.ExpectTrue CheckId, Len(mDifference) = 0, _
            IIf(Len(mDifference) = 0, "as expected", mDifference), CLASS_TAG
        mDifference = vbNullString

End Sub


Private Function SameValue( _
    ByVal Got As Variant, _
    ByVal Expected As Variant) _
    As Boolean
'
'==============================================================================
'                                  SameValue
'------------------------------------------------------------------------------
' PURPOSE
'   True when a figure or a cell equals the expected value: both empty, the
'   same text, or numbers within the relative tolerance.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        If IsEmpty(Expected) Then
            SameValue = IsEmpty(Got)
        ElseIf VarType(Expected) = vbString Then
            If VarType(Got) = vbString Then SameValue = (Got = Expected)
        ElseIf IsEmpty(Got) Or VarType(Got) = vbString Or IsError(Got) Then
            SameValue = False
        Else
            SameValue = Near(CDbl(Got), CDbl(Expected))
        End If

End Function


Private Function Near( _
    ByVal Actual As Double, _
    ByVal Expected As Double) _
    As Boolean
'
'==============================================================================
'                                     Near
'------------------------------------------------------------------------------
' PURPOSE
'   Two figures equal within the relative tolerance REL_TOL.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        Near = (Abs(Actual - Expected) <= REL_TOL * IIf(Abs(Expected) > 1#, Abs(Expected), 1#))

End Function


Private Function Shown( _
    ByVal Figure As Variant) _
    As String
'
'==============================================================================
'                                    Shown
'------------------------------------------------------------------------------
' PURPOSE
'   A value as a check's detail shows it.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        If IsEmpty(Figure) Then
            Shown = "(empty)"
        ElseIf IsError(Figure) Then
            Shown = "(error)"
        ElseIf VarType(Figure) = vbString Then
            Shown = """" & Figure & """"
        Else
            Shown = CStr(Figure)
        End If

End Function


Private Function FigureName( _
    ByVal Index As Long) _
    As String
'
'==============================================================================
'                                  FigureName
'------------------------------------------------------------------------------
' PURPOSE
'   The sheet, row code and column code of a computed figure.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        FigureName = mValues(Index, 1) & " row " & mValues(Index, 2) & ", column " & mValues(Index, 3)

End Function


Private Function CorepCell( _
    ByVal SheetName As String, _
    ByVal RowCode As String, _
    ByVal ColumnCode As String) _
    As Range
'
'==============================================================================
'                                  CorepCell
'------------------------------------------------------------------------------
' PURPOSE
'   The cell of a COREP sheet where a row code in column C and a column
'   code in row 10 meet, found apart from M_Main; Nothing when either code
'   is not on the sheet.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Sheet      As Worksheet    'The COREP sheet
    Dim RowAt      As Long         'Row of the row code
    Dim ColumnAt   As Long         'Column of the column code
    Dim Index      As Long         'Row or column searched
        Set Sheet = GetSheet(SheetName)
        For Index = FIRST_ROW To LAST_ROW
            If RowAt = 0 And Trim$(SafeStr(Sheet.Cells(Index, CODE_COLUMN).Value)) = RowCode Then RowAt = Index
        Next Index
        For Index = CODE_COLUMN + 1 To LAST_COLUMN
            If ColumnAt = 0 And Trim$(SafeStr(Sheet.Cells(CODE_ROW, Index).Value)) = ColumnCode Then ColumnAt = Index
        Next Index
        If RowAt > 0 And ColumnAt > 0 Then Set CorepCell = Sheet.Cells(RowAt, ColumnAt)

End Function


Private Function SheetNumber( _
    ByVal SheetName As String, _
    ByVal RowCode As String, _
    ByVal ColumnCode As String) _
    As Double
'
'==============================================================================
'                                 SheetNumber
'------------------------------------------------------------------------------
' PURPOSE
'   The number a COREP cell shows; 0 when it is empty or not found.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Cell   As Range    'The cell
        Set Cell = CorepCell(SheetName, RowCode, ColumnCode)
        If Not Cell Is Nothing Then SheetNumber = ToDbl(Cell.Value2, 0#)

End Function


Private Sub CompareSum( _
    ByRef Detail As String, _
    ByVal SheetName As String, _
    ByVal ColumnCode As String, _
    ByVal Results As Variant, _
    ByVal ResultsColumn As Long, _
    Optional ByVal RowCode As String = "0030")
'
'==============================================================================
'                                  CompareSum
'------------------------------------------------------------------------------
' PURPOSE
'   Record, as the first difference, a COREP cell that differs from the
'   sum of a Results column over the CRR netting sets read.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Expected   As Double    'The sum over Results
        If Len(Detail) > 0 Then Exit Sub
        Expected = ValidSum(Results, ResultsColumn)
        If Not Near(SheetNumber(SheetName, RowCode, ColumnCode), Expected) Then
            Detail = SheetName & " row " & RowCode & ", column " & ColumnCode & ": " & _
                     SheetNumber(SheetName, RowCode, ColumnCode) & ", Results " & Expected
        End If

End Sub


Private Function RuleFindings( _
    ByVal FromSheet As Boolean) _
    As String
'
'==============================================================================
'                                 RuleFindings
'------------------------------------------------------------------------------
' PURPOSE
'   The first active EBA rule of C 34.03 that the figures break (#922):
'   the rules of C3403_RULES, then no negative figure in columns 0030 to
'   0050 (v90215_s) and 0070 (v90216_s) of rows 0020 to 0340. FromSheet
'   reads the cells on the sheet, else the computed figures; an empty
'   cell counts as zero, as in tools/corep.py (c3403_rule_findings).
'
' RETURNS
'   vbNullString when every rule holds, else the rule and its figures.
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Rules       As Variant    'The rules
    Dim Fields      As Variant    'One rule's fields
    Dim Parts       As Variant    'The rows summed
    Dim Columns     As Variant    'Its columns
    Dim RuleIndex   As Long       'Rule
    Dim ColIndex    As Long       'Column
    Dim PartIndex   As Long       'Row summed
    Dim Total       As Double     'The total row
    Dim PartsSum    As Double     'The sum of the rows
    Dim Broken      As Boolean    'The rule fails in the column
    Dim Index       As Long       'Computed figure
    Dim Figure      As Double     'A figure
        Rules = Split(C3403_RULES, ";")
        For RuleIndex = 0 To UBound(Rules)
            Fields = Split(CStr(Rules(RuleIndex)), "|")
            Parts = Split(CStr(Fields(3)), ",")
            Columns = Split(CStr(Fields(4)), ",")
            For ColIndex = 0 To UBound(Columns)
                Total = RiskFigure(FromSheet, CStr(Fields(1)), CStr(Columns(ColIndex)))
                PartsSum = 0#
                For PartIndex = 0 To UBound(Parts)
                    PartsSum = PartsSum + RiskFigure(FromSheet, CStr(Parts(PartIndex)), CStr(Columns(ColIndex)))
                Next PartIndex
                If CStr(Fields(2)) = "=" Then
                    Broken = Not Near(Total, PartsSum)
                Else
                    Broken = (Total < PartsSum And Not Near(Total, PartsSum))
                End If
                If Broken Then
                    RuleFindings = Fields(0) & " c" & Columns(ColIndex) & ": r" & Fields(1) & " = " & Total & _
                                   ", not " & Fields(2) & " " & PartsSum & " (r" & Join(Parts, "+r") & ")"
                    Exit Function
                End If
            Next ColIndex
        Next RuleIndex
        For Index = 1 To UBound(mValues, 1)
            If CStr(mValues(Index, 1)) = SHEET_RISK And CStr(mValues(Index, 2)) >= "0020" And _
               CStr(mValues(Index, 2)) <= "0340" And _
               InStr(1, NOT_NEGATIVE, "|" & CStr(mValues(Index, 3)) & "|", vbBinaryCompare) > 0 Then
                Figure = RiskFigure(FromSheet, CStr(mValues(Index, 2)), CStr(mValues(Index, 3)))
                If Figure < 0# And Not Near(Figure, 0#) Then
                    RuleFindings = IIf(mValues(Index, 3) = "0070", "v90216_s", "v90215_s") & " r" & _
                                   mValues(Index, 2) & " c" & mValues(Index, 3) & ": " & Figure & " is negative"
                    Exit Function
                End If
            End If
        Next Index

End Function


Private Function RiskFigure( _
    ByVal FromSheet As Boolean, _
    ByVal RowCode As String, _
    ByVal ColumnCode As String) _
    As Double
'
'==============================================================================
'                                  RiskFigure
'------------------------------------------------------------------------------
' PURPOSE
'   A number of C 34.03(0001): the cell on the sheet with FromSheet, else
'   the computed figure; 0 when empty, not a number or not computed.
'
' UPDATED
'   2026-12-14
'==============================================================================
'
    Dim Position   As Long    'The computed figure; 0 when not computed
        If FromSheet Then
            RiskFigure = SheetNumber(SHEET_RISK, RowCode, ColumnCode)
            Exit Function
        End If
        On Error Resume Next
        Position = mIndex(SHEET_RISK & "|" & RowCode & "|" & ColumnCode)
        On Error GoTo 0
        If Position > 0 Then RiskFigure = ToDbl(mValues(Position, 4), 0#)

End Function


Private Function IsRead( _
    ByVal Results As Variant, _
    ByVal RowIndex As Long) _
    As Boolean
'
'==============================================================================
'                                    IsRead
'------------------------------------------------------------------------------
' PURPOSE
'   True for a Results row of a CRR netting set whose Status is VALID: one
'   that the COREP sheets read.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim RowId   As String    'Its NettingSetID, upper case
        RowId = UTxt(Results(RowIndex, RS_ID))
        If Len(RowId) = 0 Or Left$(RowId, 5) = "TOTAL" Then Exit Function
        IsRead = (UTxt(Results(RowIndex, RS_REGIME)) = RG_CRR And UTxt(Results(RowIndex, RS_STATUS_COL)) = "VALID")

End Function


Private Function ValidSum( _
    ByVal Results As Variant, _
    ByVal ResultsColumn As Long) _
    As Double
'
'==============================================================================
'                                   ValidSum
'------------------------------------------------------------------------------
' PURPOSE
'   The sum of a Results column over the CRR netting sets read.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim RowIndex   As Long    'Results row
        If Not IsArray(Results) Then Exit Function
        For RowIndex = 1 To UBound(Results, 1)
            If IsRead(Results, RowIndex) Then ValidSum = ValidSum + ToDbl(Results(RowIndex, ResultsColumn), 0#)
        Next RowIndex

End Function


Private Function LinkedExposure( _
    ByVal Results As Variant) _
    As Double
'
'==============================================================================
'                                LinkedExposure
'------------------------------------------------------------------------------
' PURPOSE
'   The exposure value of the CRR netting sets read whose Counterparty ID
'   is on the Counterparties sheet: what C 34.06 ranks, when there are at
'   most twenty such counterparties.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Inputs     As Variant      'NettingSets rows
    Dim Parties    As Variant      'Counterparties rows
    Dim Known      As Collection   'Counterparty IDs
    Dim Linked     As Collection   'Netting sets linked to a known counterparty
    Dim RowIndex   As Long         'Row
    Dim Key        As String       'An ID
        Set Known = New Collection
        Set Linked = New Collection
        Parties = TableRows(SH_CPTY, CP_NCOLS)
        If IsArray(Parties) Then
            For RowIndex = 1 To UBound(Parties, 1)
                Key = Trim$(SafeStr(Parties(RowIndex, CP_ID)))
                If Len(Key) > 0 Then
                    On Error Resume Next
                    Known.Add Key, Key
                    On Error GoTo 0
                End If
            Next RowIndex
        End If
        Inputs = TableRows(SH_NS, NS_NCOLS)
        If IsArray(Inputs) Then
            For RowIndex = 1 To UBound(Inputs, 1)
                Key = Trim$(SafeStr(Inputs(RowIndex, NS_CPTY_ID)))
                If Len(Key) > 0 And Contains(Known, Key) Then
                    On Error Resume Next
                    Linked.Add Key, Trim$(SafeStr(Inputs(RowIndex, NS_ID)))
                    On Error GoTo 0
                End If
            Next RowIndex
        End If
        For RowIndex = 1 To UBound(Results, 1)
            If IsRead(Results, RowIndex) Then
                If Contains(Linked, Trim$(SafeStr(Results(RowIndex, RS_ID)))) Then
                    LinkedExposure = LinkedExposure + ToDbl(Results(RowIndex, RS_EAD), 0#)
                End If
            End If
        Next RowIndex

End Function


Private Function Contains( _
    ByVal Items As Collection, _
    ByVal Key As String) _
    As Boolean
'
'==============================================================================
'                                   Contains
'------------------------------------------------------------------------------
' PURPOSE
'   True when the Collection holds an item under the key.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Item   As Variant    'The item
        On Error Resume Next
        Item = Items(Key)
        Contains = (Err.Number = 0)
        On Error GoTo 0

End Function


Private Function ExpectedCompleteness( _
    ByVal Results As Variant) _
    As String
'
'==============================================================================
'                             ExpectedCompleteness
'------------------------------------------------------------------------------
' PURPOSE
'   The completeness indicator, counted here from Results: the CRR netting
'   sets VALID and those INCOMPLETE or INVALID.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim RowIndex   As Long      'Results row
    Dim RowId      As String    'Its NettingSetID, upper case
    Dim Status     As String    'Its Status, upper case
    Dim Valid      As Long      'Read
    Dim Withheld   As Long      'Withheld
        For RowIndex = 1 To UBound(Results, 1)
            RowId = UTxt(Results(RowIndex, RS_ID))
            If Len(RowId) > 0 And Left$(RowId, 5) <> "TOTAL" And UTxt(Results(RowIndex, RS_REGIME)) = RG_CRR Then
                Status = UTxt(Results(RowIndex, RS_STATUS_COL))
                If Status = "VALID" Then
                    Valid = Valid + 1
                ElseIf Left$(Status, 10) = "INCOMPLETE" Or Left$(Status, 7) = "INVALID" Then
                    Withheld = Withheld + 1
                End If
            End If
        Next RowIndex
        ExpectedCompleteness = Valid & " CRR netting set(s) read; " & Withheld & _
                               " withheld (INCOMPLETE or INVALID), in no template."

End Function


Private Function FirstFilled() As String
'
'==============================================================================
'                                 FirstFilled
'------------------------------------------------------------------------------
' PURPOSE
'   The first COREP cell a run fills that is not empty, or the first sheet
'   whose completeness indicator is not empty; "" when every one is.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim Targets      As Variant    'The cells a run fills
    Dim SheetPairs   As Variant    'COREP sheet, workbook name
    Dim Index        As Long       'Target or sheet
    Dim Cell         As Range      'Its cell
        Targets = CORE_Engine.CorepTargets()
        For Index = 1 To UBound(Targets, 1)
            Set Cell = CorepCell(CStr(Targets(Index, 1)), CStr(Targets(Index, 2)), CStr(Targets(Index, 3)))
            If Cell Is Nothing Then
                FirstFilled = Targets(Index, 1) & " row " & Targets(Index, 2) & ", column " & Targets(Index, 3) & _
                              " not found on the sheet"
                Exit Function
            End If
            If Not IsEmpty(Cell.Value2) Then
                FirstFilled = Targets(Index, 1) & " row " & Targets(Index, 2) & ", column " & Targets(Index, 3) & _
                              " shows " & Shown(Cell.Value2)
                Exit Function
            End If
        Next Index
        SheetPairs = CORE_Engine.CorepSheetNames()
        For Index = 1 To UBound(SheetPairs, 1)
            If Not IsEmpty(GetSheet(CStr(SheetPairs(Index, 1))).Range(STATUS_CELL).Value2) Then
                FirstFilled = SheetPairs(Index, 1) & " " & STATUS_CELL & " is not empty"
                Exit Function
            End If
        Next Index

End Function


Private Function NotYetCount() As Long
'
'==============================================================================
'                                 NotYetCount
'------------------------------------------------------------------------------
' PURPOSE
'   The cells of the COREP sheets that wait for another issue: their text
'   starts with "Not yet".
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim SheetPairs   As Variant    'COREP sheet, workbook name
    Dim Values       As Variant    'The values of its used range
    Dim Index        As Long       'Sheet
    Dim RowIndex     As Long       'Row
    Dim Column       As Long       'Column
        SheetPairs = CORE_Engine.CorepSheetNames()
        For Index = 1 To UBound(SheetPairs, 1)
            Values = GetSheet(CStr(SheetPairs(Index, 1))).UsedRange.Value2
            If IsArray(Values) Then
                For RowIndex = 1 To UBound(Values, 1)
                    For Column = 1 To UBound(Values, 2)
                        If VarType(Values(RowIndex, Column)) = vbString Then
                            If Left$(Values(RowIndex, Column), Len(NOT_YET)) = NOT_YET Then
                                NotYetCount = NotYetCount + 1
                            End If
                        End If
                    Next Column
                Next RowIndex
            End If
        Next Index

End Function


Private Function TableRows( _
    ByVal SheetName As String, _
    ByVal ColumnCount As Long) _
    As Variant
'
'==============================================================================
'                                  TableRows
'------------------------------------------------------------------------------
' PURPOSE
'   The rows of a table, from its first row down to the last with a value
'   in its first column, as a 1-based two-dimensional array; Empty when
'   there is none.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
    Dim FirstRow   As Long       'First data row
    Dim LastRow    As Long       'Last data row
    Dim Values     As Variant    'The cells
    Dim OneCell(1 To 1, 1 To 1) As Variant    'A one-cell table as an array
        TableRows = Empty
        FirstRow = OutputFirstRow(SheetName)
        LastRow = LastDataRow(GetSheet(SheetName), FirstRow, 1)
        If LastRow < FirstRow Then Exit Function
        Values = TableRange(GetSheet(SheetName), FirstRow, 1, LastRow, ColumnCount).Value2
        If Not IsArray(Values) Then
            OneCell(1, 1) = Values
            Values = OneCell
        End If
        TableRows = Values

End Function
