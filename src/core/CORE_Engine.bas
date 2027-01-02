Attribute VB_Name = "CORE_Engine"
'==============================================================================
' MODULE: CORE_Engine
'------------------------------------------------------------------------------
' PURPOSE
'   Calculate SA-CCR exposure at default (EAD) for every netting set on the
'   input sheets, and write the intermediate and final figures to the output
'   sheets.
'
'     EAD = alpha * (RC + PFE)                                    [CRE52.1]
'     PFE = multiplier * aggregate add-on                         [CRE52.20]
'     aggregate add-on = sum of the asset-class add-ons           [CRE52.25]
'     trade effective notional = delta * d * MF
'
'   The EAD of a margined netting set is capped at the EAD of the same
'   netting set calculated as if it were unmargined.             [CRE52.2]
'
' REGIME LAYER
'   The regime is set on Params (CRR by default) and can be overridden per
'   netting set.
'   Both: the cap uses C = NICA only, the collateral of the same netting
'         set without a margin agreement.  [CRE52.2, CRE52.10; Art. 274(3),
'         275(1); EBA-QA-2023_6962]
'   BCBS: VM posted under a one-way agreement is part of C of an unmargined
'         netting set.                       [CRE52.10 footnote 2]
'   CRR:  such a netting set is margined and is rejected as unmargined.
'                                            [Art. 272(7a)]
'   CRR:  the other-risks class OT, supervisory factor 8%.       [Art. 280f]
'   CRR:  lambda for interest-rate and commodity options per Delegated
'         Regulation (EU) 2021/931 Art. 5.
'   CRR:  interest rate only with the bucket formula [Art. 280a(3)]; the
'         sum of absolute bucket values is a Basel alternative.
'   A row of the supervisory-factor table can be limited to one regime in
'   its Regimes column.
'
' FLOW
'   Calculate runs, in order:
'     ClearOutputSheets, ValidateSchema: clear old results, check the layout;
'     LoadParams, LoadSFTable, LoadFXTable, LoadNettingSets: read the inputs;
'     ClassifyRun: regulatory or what-if run;
'     ProcessTrades: one row per trade, collected into buckets;
'     ComputeHedgingSets: buckets into hedging-set and asset-class add-ons;
'     ComputeNettingSets: RC, multiplier, PFE and EAD per netting set;
'     WriteBuckets, WriteHedgingSets, WriteChecks: outputs;
'     InputFingerprint, RememberRunInputs: remember the inputs of a
'     completed run; WriteRunInfo (RunInfoText): the run summary.
'   Each netting set, factor row, FX rate, bucket and hedging set is stored
'   once in an array, with a Collection (see CORE_Util.KeyIndex) mapping its
'   key to its array position; each trade is processed in one tTrade record
'   and not kept.
'
' PUBLIC SURFACE
'   None outside this VBA project. Calculate, the run counters (with the
'   per-regime totals TotalEAD, RegimeSetCount, RegimeValidCount,
'   RegimeWithheldCount, TotalStatusText and WithheldByRegimeText), the
'   run-fingerprint procedures (InputFingerprint, LastRunInputs,
'   ForgetRunInputs, and BlockText, which M_Main also uses for the
'   reconciliation fingerprint), ParameterCodes, which M_Main uses for
'   the evidence report, the regulatory parameter set that Restore
'   parameters writes back (RegulatoryFactorRows, RegulatoryParameterCodes
'   and RegulatoryParameterValue) and DiagnosticCodes, the codes of a run
'   for its result line (#81), are Public for M_Main and the tests; so are
'   LoadRunContext, the RunContext it fills, NormalizePair and the rules
'   shared with the staging validation (FactorKey and the *Text
'   functions, #209), which M_Main and CORE_CsvReader use, and the facades
'   to CORE_Dashboard (DashboardBlocks, DashboardBlockNames), to
'   CORE_Reports (ReportOverview, #834; ResultsHistoryCheck and
'   ResultsHistoryKey, #1011; ReportCounterpartyType and
'   ReportCounterpartyTypeChange, #835; ReportTop10 and
'   ReportTop10Change, #836) and to
'   CORE_Corep (CorepValues, CorepTargets, CorepCompleteness,
'   CorepSheetNames, #666), which M_Main uses. The test seam
'   gEngineFault is Public for the tests. Option Private Module keeps them
'   off the supported external surface.
'
' DEPENDENCIES
'   CORE_Config for the layout, CORE_Util for conversions and sheet access,
'   SACCR_Formulas for the trade-level formulas, the IR bucket aggregation,
'   the replacement cost and the multiplier (the other aggregation steps,
'   PFE, EAD and the cap are computed here), and CORE_Export.NumberText
'   for the run time in the run summary, with a decimal point in every
'   locale (#45).
'
' STATE OWNERSHIP
'   Owns the module state below. ResetState clears it at the start of each
'   run; the run counters stay readable until the next run. Reads the input
'   sheets and Params; writes the TradeCalc, Buckets, HedgingSets, Results
'   and Checks sheets, and the input fingerprint of a completed run in the
'   hidden workbook name SACCR_RunInputs. Changes no Excel application
'   setting.
'
' ERROR POLICY
'   Invalid inputs are not VBA errors. They are logged as ERROR, WARNING or
'   INFO lines for the Checks sheet: an invalid trade is excluded and its
'   netting set is INCOMPLETE; an invalid netting set is INVALID, with its
'   EAD withheld; an invalid layout, parameter or Params table, or no
'   usable netting set, stops the run.
'   LoadParams, WriteChecks and WriteRunInfo contain their own errors. A
'   Checks sheet that cannot be written withdraws the results and raises
'   ERR_CHECKS_WRITE (#36). Any other unexpected error during a run also
'   withdraws the results, is logged on Checks and in the run summary, and
'   is raised to M_Main with its original number, source and description,
'   with any output-cleanup or Checks-write diagnostics appended (#36).
'
' KNOWN DEVIATION
'   This module lives in src/core but reads and writes worksheets, which the
'   repository structure reserves for src/workbook. See the known deviations
'   in docs/REPOSITORY_STRUCTURE.md.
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
    'Require explicit declarations; keep the engine inside this project.
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' DATA STRUCTURES
'------------------------------------------------------------------------------
    'What a run reads from Params before the input sheets, as LoadRunContext
    'returns it for the staging validation (#209): the reporting date, the
    'reporting currency and regime, the currencies of the FX table with a
    'usable rate, the reporting currency among them, and the keys of the
    'supervisory-factor table with their regimes. Arrays run from 1 to
    'their count.
    Public Type RunContext
        AsOf             As Double     'Reporting date, serial
        ReportingCcy     As String     'Reporting currency, upper case
        Regime           As String     'Params regime: CRR or BCBS
        CurrencyCount    As Long       'Currencies with a rate
        Currencies()     As String     'Their codes, upper case
        FactorCount      As Long       'Rows of the factor table
        FactorKeys()     As String     'Their keys, such as IR or CR_AAA
        FactorRegimes()  As String     'Their regimes: blank for both, BCBS or CRR
    End Type

    'One netting set, as read from the NettingSets sheet. Amounts are in the
    'reporting currency.
    Private Type tNettingSet
        ID                As String     'Netting-set ID, upper case
        SheetRow          As Long       'Row of the netting set on its sheet, for its Checks lines (#864)
        Counterparty      As String     'Counterparty name
        Margined          As Boolean    'Subject to a margin agreement
        ClearingRole      As String     'Client-clearing role: N, CM, CLIENT, CCP or MULTI
        RemarginBD        As Double     'Remargining frequency, business days, at least 1
        LargeOrIlliquid   As Boolean    'Over 5,000 trades or illiquid collateral
        Disputes          As Boolean    'Margin disputes; doubles the MPOR
        MPOR              As Double     'Effective MPOR, business days
        MFMargined        As Double     'Margined maturity factor for the MPOR
        VM                As Double     'Net variation margin held (+) or posted (-)
        NICA              As Double     'Net independent collateral amount
        TH                As Double     'Threshold
        MTA               As Double     'Minimum transfer amount
        Alpha             As Double     'Alpha multiplier
        Regime            As String     'BCBS or CRR
        IsCRR             As Boolean    'Regime = CRR
        V                 As Double     'Sum of trade MtM
        Trades            As Long       'Number of valid trade legs
        Rejected          As Long       'Number of trade legs rejected by validation
        EconTrades        As Long       'Number of economic trades, each counted once (#38)
        InputErrors       As Long       'Input errors that make the set INVALID; EAD withheld when > 0
        MarginedSTM       As Boolean    'Margined, with a settled-to-market trade: INVALID (#360)
        QCCP              As Boolean    'Role CCP: the CCP is qualifying (#112)
        RetainedVM        As Boolean    'Role CCP: the CCP retains VM, collateral not protected
        Sector            As String     'Counterparty sector: blank, CB, GG, CI, OFC, NFC or HH (#674)
        CptyKey           As String     'Counterparty ID, upper case; blank = not linked, # = an error value (#903)
        EadValid          As Boolean    'VALID: the EAD was calculated (#903)
        EadValue          As Double     'EAD reported when VALID (#903)
    End Type

    'One row of the supervisory-factor table on Params.
    Private Type tSupervisory
        Key          As String    'Lookup key: IR, FX, OT, or class_subclass such as CR_AAA
        AssetClass   As String    'Asset-class code
        Category     As String    'Sub-class
        SF           As Double    'Supervisory factor
        Corr         As Double    'Correlation (credit, equity, commodity)
        Vol          As Double    'Supervisory option volatility
        Group        As String    'Commodity hedging set: ENERGY, METALS, ...
        Regimes      As String    'Blank (both regimes), BCBS or CRR
    End Type

    'One trade while ProcessTrades works through it (#60): its inputs as
    'read, its validation state and its trade-level SA-CCR quantities. It is
    'reset for every trade. Amounts are in the reporting currency unless
    'stated; dates are serials, -1 when missing.
    Private Type tTrade
        ok            As Boolean    'False once any error is found
        msg           As String     'Error reasons, separated by "; "
        warn          As String     'Warnings, separated by "; "
        tid           As String     'Trade ID
        nsId          As String     'Netting-set ID, upper case
        acTxt         As String     'Asset-class code, upper case
        subCls        As String     'Sub-class, upper case
        rf            As String     'Risk factor or reference, upper case; FX: the pair in alphabetical order
        instType      As String     'LINEAR, OPTION or CDO
        isLong        As Boolean    'Long (bought) position
        optTxt        As String     'CALL or PUT
        nature        As String     'STANDARD, BASIS or VOLATILITY
        lbl           As String     'Basis or volatility hedging-set label
        nsIdx         As Long       'Netting set, position in mNS; 0 when unknown
        ac            As Long       'Asset class, an AC_ constant; 0 when unknown
        sfKey         As String     'Key into the supervisory-factor table
        sfIdx         As Long       'Position in mSF; 0 when not found
        natFactor     As Double     'Factor multiplier: 1, basis or volatility
        natTag        As String     'Hedging-set suffix: STD, BASIS:label or VOL:label
        notional      As Double     'Notional, in its currency
        nccy          As String     'Notional currency
        fxN           As Double     'Rate of the notional currency
        notionalRep   As Double     'Notional in the reporting currency
        mtm           As Double     'MtM, in its currency
        mccy          As String     'MtM currency
        fxM           As Double     'Rate of the MtM currency
        mtmRep        As Double     'MtM in the reporting currency
        dStart        As Double     'Start date
        dEnd          As Double     'End date
        dMat          As Double     'Maturity date
        dExp          As Double     'Option expiry date
        stm           As Boolean    'Settled-to-market: settlement type STM (#360)
        dReset        As Double     'Next reset date; -1 when blank
        S             As Double     'Start S, years, at least 0
        E             As Double     'End E, years
        M             As Double     'Maturity M, years; for STM the time to the next reset date
        T             As Double     'Option expiry T, years
        sd            As Double     'Supervisory duration (IR and credit)
        adjN          As Double     'Adjusted notional d
        delta         As Double     'Supervisory delta
        mfU           As Double     'Maturity factor, unmargined
        mfM           As Double     'Maturity factor, margined
        enU           As Double     'Effective notional delta * d * MF, unmargined
        enM           As Double     'Effective notional delta * d * MF, margined
        hsKey         As String     'Hedging-set key
        subKey        As String     'Bucket key within the hedging set
        bucketNo      As Long       'IR maturity bucket 1, 2 or 3
        sfEff         As Double     'Supervisory factor times natFactor
        corrEff       As Double     'Correlation
        pairSign      As Double     'FX: +1 pair kept, -1 inverted, 0 invalid; 1 otherwise
        lam           As Double     'Lambda shift applied
        lamOut        As Variant    'Lambda reported; Empty for non-options
    End Type

    'One bucket: an IR maturity bucket, an FX currency pair, a credit or
    'equity entity, or a commodity type. Effective notionals are kept on
    'both bases: unmargined (U) and margined (M) maturity factor.
    Private Type tBucket
        NSIdx    As Long      'Netting set, position in mNS
        AC       As Long      'Asset class, an AC_ constant
        HSKey    As String    'Hedging-set key
        SubKey   As String    'Bucket key within the hedging set
        SF       As Double    'Supervisory factor after the basis or volatility multiplier
        Corr     As Double    'Correlation
        ENU      As Double    'Sum of delta * d * MF, unmargined MF
        ENM      As Double    'Sum of delta * d * MF, margined MF
        Trades   As Long      'Number of trades
        HSIdx    As Long      'Hedging set, position in mHS
    End Type

    'One hedging set, on both bases. IR uses the bucket totals D1 to D3;
    'FX and OT use EN; credit, equity and commodity use the systematic and
    'idiosyncratic sums of the single-factor model.
    Private Type tHedgingSet
        NSIdx    As Long      'Netting set, position in mNS
        AC       As Long      'Asset class
        Key      As String    'Hedging-set key
        D1U      As Double    'IR bucket 1: under 1 year (CRR: up to 1 year), unmargined
        D2U      As Double    'IR bucket 1 to 5 years, unmargined
        D3U      As Double    'IR bucket over 5 years, unmargined
        D1M      As Double    'IR bucket 1: under 1 year (CRR: up to 1 year), margined
        D2M      As Double    'IR bucket 1 to 5 years, margined
        D3M      As Double    'IR bucket over 5 years, margined
        SysU     As Double    'Sum of rho * add-on, unmargined
        IdioU    As Double    'Sum of (1 - rho^2) * add-on^2, unmargined
        SysM     As Double    'Sum of rho * add-on, margined
        IdioM    As Double    'Sum of (1 - rho^2) * add-on^2, margined
        ENU      As Double    'Effective notional, unmargined
        ENM      As Double    'Effective notional, margined
        AddOnU   As Double    'Hedging-set add-on, unmargined
        AddOnM   As Double    'Hedging-set add-on, margined
        Trades   As Long      'Number of trades
    End Type

'------------------------------------------------------------------------------
' MODULE CONSTANTS
'------------------------------------------------------------------------------
    'Opens the text of every input fingerprint; changed whenever what the
    'fingerprint covers changes, so an older stored one never matches.
        Private Const FP_FORMAT   As String = "FP3"    'Typed cells, headers, date system (#197), download record (#745)
    'Opens the text of the fingerprint of the FX table that Download prices
    'stores (#745); changed whenever what it covers changes.
        Private Const FX_FP_FORMAT As String = "FX1"    'The FX table from its header row
    'The window of the business-day list (#771): from the first day of the
    'TARGET calendar to the end of 2100. A date outside it is counted by
    'SACCR_BusinessDays, as before the list.
        Private Const BD_WINDOW_FIRST        As Long = 36161    '1 January 1999
        Private Const BD_WINDOW_LAST         As Long = 73415    '31 December 2100
    'The TARGET rule, as SACCR_BusinessDays applies it (#721): from 1999 New
    'Year's Day and Christmas; from 2000 also Good Friday, Easter Monday,
    '1 May and 26 December; 31 December in 1999 and 2001 only.
        Private Const BD_TARGET_FIRST_YEAR   As Long = 1999     'First year of TARGET
        Private Const BD_TARGET_FULL_YEAR    As Long = 2000     'First year of the six closing days

'------------------------------------------------------------------------------
' MODULE STATE
'------------------------------------------------------------------------------
    'The progress object of the run in progress (#807), late bound so that
    'the engine depends on no other layer; Nothing outside Calculate.
        Private mProgress     As Object          'Told how far the run is; Nothing for none
        Private Const PROGRESS_EVERY As Long = 250  'Trades between two reports

    'Each list is an array with a count of used elements and a Collection
    'mapping keys to positions. Arrays grow by doubling.
        Private mNS()         As tNettingSet     'Netting sets
        Private mNSCount      As Long            'Netting sets used
        Private mNSIndex      As Collection      'Netting-set ID to position

        Private mSF()         As tSupervisory    'Supervisory-factor table
        Private mSFCount      As Long            'Rows used
        Private mSFIndex      As Collection      'Key to position

        Private mFXRate()     As Double          'Units of the currency per 1 unit of the reporting currency, as quoted (#725)
        Private mFXCode()     As String          'Currency of each rate, for LoadRunContext
        Private mFXCount      As Long            'Rates used
        Private mFXIndex      As Collection      'Currency code to position

        Private mBk()         As tBucket         'Buckets
        Private mBkCount      As Long            'Buckets used
        Private mBkIndex      As Collection      'Netting set # hedging set # bucket to position

        Private mHS()         As tHedgingSet     'Hedging sets
        Private mHSCount      As Long            'Hedging sets used
        Private mHSIndex      As Collection      'Netting set # hedging set to position

    'Sub-class of each credit or equity entity and commodity per netting set,
    'so that one reference cannot get two factors depending on row order.
        Private mRefClass()   As String          'Factor-table key of the reference, e.g. CR_AA
        Private mRefConflict() As Boolean        'A conflict was already reported
        Private mRefCount     As Long            'References used
        Private mRefIndex     As Collection      'Netting set | asset class | reference to position

        Private mAddOnU()     As Double          'Asset-class add-ons (netting set, asset class), unmargined
        Private mAddOnM()     As Double          'Asset-class add-ons (netting set, asset class), margined

    'Messages for the Checks sheet, one column per message, and the counts
    'reported to the user.
        Private mLog()        As Variant         '(field 1 to CK_NCOLS, message)
        Private mLogCount     As Long            'Messages logged
        Private mErrCount     As Long            'ERROR messages
        Private mWarnCount    As Long            'WARNING messages

        Private mTradesRead   As Long            'Trade rows read: with an ID, or with data but no ID
        Private mTradesUsed   As Long            'Trades included in the calculation
        Private mRegEAD(1 To 2)       As Double  'Sum of VALID EADs per regime: 1 CRR, 2 BCBS (#198)
        Private mRegSets(1 To 2)      As Long    'Netting sets per regime
        Private mRegValid(1 To 2)     As Long    'VALID netting sets per regime
        Private mRegWithheld(1 To 2)  As Long    'INVALID or INCOMPLETE netting sets per regime
        Private mIncomplete   As Long            'Netting sets whose EAD was withheld
        Private mParamError   As Boolean         'A parameter was present but not usable
        Private mRunInputs    As String          'Input fingerprint of this run; "" unless it completed
    'The input fingerprint held while an operation tidies up (#1054): the
    'status cells all ask for it, and the inputs cannot change in between
        Private mHoldFingerprint As Boolean      'True between HoldInputFingerprint and ReleaseInputFingerprint
        Private mHeldFingerprint As String       'The fingerprint computed while held; "" until asked for
        Private mRunClass     As String          'RUN_REGULATORY or RUN_WHATIF; "" until classified
        Private mEconRead     As Long            'Economic trades read: groups of legs (#38)
        Private mEconUsed     As Long            'Economic trades whose legs were all used
        Private mRowGroup()   As Long            'Economic trade of each Trades row; 0 for a row without ID
        Private mDiagnosticTradeID As String    'Current trade diagnostic context
        Private mDiagnosticTradeRow As Long     'Current source row
        Private mGrpFindings() As Collection     'Structured economic-trade violations
        Private mGrpError()   As String          'Why each economic trade is rejected; "" when it is not
        Private mGrpRejected() As Long           'Rejected legs of each economic trade
        Private mDeviations   As Long            'Parameters that differ from the regulatory set
        Private mCpIndex      As Collection      'Position of each accepted counterparty ID, upper case (#903)
        Private mCpKeys()     As String          'Accepted counterparty IDs, upper case
        Private mCpCodes()    As Boolean         'The counterparty has an LEI or a national code
        Private mCpFirm()     As String          'Investment firm: "Y", "N", or "" when blank or not a flag (#873)
        Private mCpRows()     As Long            'Row of each accepted counterparty on its sheet (#864)
        Private mCpId()       As String          'Counterparty ID as entered, trimmed (#837)
        Private mCpName()     As String          'Counterparty name as entered (#837)
        Private mCpCat()      As String          'Report category, upper case; "" when blank or not a code
        Private mCpIntra()    As String          'Intragroup: "Y", "N", or "" when blank or not a flag
        Private mCpLimit()    As Double          'Internal EAD limit, when mCpLimitKind is LIMIT_VALID
        Private mCpLimitKind() As Long           'LIMIT_NONE blank, LIMIT_VALID a number from 0, LIMIT_BAD not usable
        Private mCpCount      As Long            'Accepted counterparties
        Private mLimRows      As Variant         'Rows of Limits of the last run, LM_NCOLS wide (#837); Empty for none
        Private mLimRowCount  As Long            'Rows of mLimRows
        Private mLimCounts()  As Long            'Counterparties, then netting sets, per summary item of Limits
        Private mLimAmounts() As Double          'Their EAD
        Private mLimRegime    As String          'Regime whose netting sets Limits shows; "" before a run

'------------------------------------------------------------------------------
' TEST SEAM
'------------------------------------------------------------------------------
    'Set only by TEST_MainState: "outputs" raises ERR_INJECTED_FAULT after
    'the first output sheets are written, to prove that a failed run
    'withdraws them (#36). "outputs+cleanup" also fails the TradeCalc and
    'Results clears with a different error. "runinfo" fails the composing
    'of the run summary, which must not fail the run (#60). Empty in normal
    'use.
        Public gEngineFault   As String

'------------------------------------------------------------------------------
' RUN PARAMETERS
'------------------------------------------------------------------------------
    'Read from Params by LoadParams; see CORE_Config for each code.
        Private pAsOf         As Double     'Reporting date, serial
        Private pRepCcy       As String     'Reporting currency
        Private pAlpha        As Double     'Default alpha
        Private pFloor        As Double     'Multiplier floor
        Private pBDYear       As Double     'Business days per year
        Private pYearBasis    As Double     'Days of the conventional year, the denominator of S, E, M and T (#721)
        Private pYearActual   As Boolean    'YearConvention ACTUAL: each calendar year by its own counted days (#885)
        Private mYearDays     As Collection 'Days counted in a whole calendar year, by year, for ACTUAL (#885)
        Private pCalendar     As String     'NONE, TABLE, TARGET, TARGET+TABLE, WEEKENDS or WEEKENDS+TABLE
        Private pWeekdays     As Boolean    'The calendar closes on weekends: its business days are counted (#884)
        Private pUseTarget    As Boolean    'The calendar holds the TARGET rule
        Private pWeekendMask  As Long       'Days of the weekend, Monday 1 to Sunday 64; 96 by default (#892)
        Private mClosingMask  As Long       'The weekend mask mClosingDays was built with (#892)
        Private pHolidays     As Variant    'Closing days of the table, sorted, each once, as serial numbers; Empty for none
        Private mYearEnds     As Collection 'Business days from the reporting date to 31 December of a year, by year
        Private mClosingDays  As Variant    'Closing weekdays of the window, sorted, each once: TARGET and the table (#771)
        Private mClosingCount As Long       'Closing weekdays in mClosingDays
        Private mClosingKey   As String     'The table of closing days mClosingDays was built with (HolidayKey)
        Private mClosingBuilt As Boolean    'mClosingDays has been built at least once
        Private mClosingRun   As Collection 'mYearEnds of the run that last loaded mClosingDays
        Private pMinMatBD     As Double     'Floor on M, business days
        Private pSDFloorBD    As Double     'Floor on supervisory duration, business days
        Private pMPORBil      As Double     'MPOR floor, bilateral
        Private pMPORClr      As Double     'MPOR floor, cleared
        Private pMPORLarge    As Double     'MPOR floor, large or illiquid
        Private pBasisF       As Double     'Factor multiplier, basis transactions
        Private pVolF         As Double     'Factor multiplier, volatility transactions
        Private pRho12        As Double     'IR correlation, buckets 1 and 2
        Private pRho23        As Double     'IR correlation, buckets 2 and 3
        Private pRho13        As Double     'IR correlation, buckets 1 and 3
        Private pIRFull       As Boolean    'True: IR bucket formula; False: sum of absolutes
        Private pRegime       As String     'Default regime
        Private pLamThrIR     As Double     'CRR lambda threshold, IR options
        Private pLamThrCO     As Double     'CRR lambda threshold, commodity options
        Private pLimEarly     As Double     'Limit utilisation from which a counterparty is EARLY WARNING (#837)
        Private pLimBreach    As Double     'Limit utilisation above which a counterparty is in BREACH (#837)
        Private pLimEscal     As Double     'Limit utilisation above which a counterparty is in ESCALATION (#837)
        Private pLimitsOk     As Boolean    'The three limit levels are numbers above zero and increase (#837)


'
'------------------------------------------------------------------------------
'
'                         ENTRY POINT AND RUN COUNTERS
'
'------------------------------------------------------------------------------
'

Public Function Calculate( _
    ByVal WriteOutputs As Boolean, _
    Optional ByVal Progress As Object = Nothing) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          RUN THE ENGINE ONCE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the engine once: loads the inputs, calculates every trade,
'   hedging set and netting set, and writes the outputs
'
' WHY THIS EXISTS
'   One entry point for Run SA-CCR and Validate inputs, so that a failed
'   or validation-only run can never leave earlier results looking current
'   (#36)
'
' INPUTS
'   WriteOutputs
'     True writes every output sheet; False validates only: it clears the
'     output tables and writes the Checks sheet and the run summary
'   Progress
'     An object told how far the run is (#807): its method
'     ReportProgress(Fraction As Double, Detail As String) is called at
'     each phase and every PROGRESS_EVERY trades; Nothing for none
'
' RETURNS
'   True when the run completed. Individual trades may still have been
'   excluded; the Checks sheet lists them. False when the sheet layout is
'   not as expected, or a parameter, the factor or FX table, or the
'   netting sets could not be loaded
'
' BEHAVIOR
'   - Clears the output sheets, then loads the schema, Params, the
'     supervisory-factor and FX tables and the netting sets; a loader
'     that fails has logged why, and the run goes to the Checks output
'   - Calculates the trades, the hedging sets and the netting sets, and
'     writes Buckets and HedgingSets when WriteOutputs is True
'   - Writes Checks and the run summary; remembers the inputs of a
'     completed run that wrote its outputs, so that later edits show the
'     results as out of date
'
' ERROR POLICY
'   Raises ERR_CHECKS_WRITE when the Checks sheet cannot be written, after
'   clearing the other output sheets: results whose errors and warnings
'   cannot be shown must not look valid, and the Checks sheet would still
'   hold the previous run's messages (#36). Any other error during the run
'   clears the output sheets too, so that a run stopped halfway cannot
'   leave tables from two runs, is logged on Checks and in the run
'   summary, and is raised with its original number, source and
'   description, with any output-cleanup or Checks-write diagnostics
'   appended
'
' DEPENDENCIES
'   ResetState, ClearOutputSheets, ValidateSchema, LoadParams,
'   LoadSFTable, LoadFXTable, LoadNettingSets, ClassifyRun,
'   ProcessTrades, ComputeHedgingSets, ComputeNettingSets,
'   CheckCounterparties, CheckCorepInputs, SummarizeReferences,
'   WriteBuckets, WriteHedgingSets, WriteChecks, WithdrawOutputs, InputFingerprint,
'   RememberRunInputs, ForgetRunInputs, WriteRunInfo, LogMsg,
'   ReportProgress
'
' NOTES
'   Progress is late bound, so that the engine depends on no other layer:
'   M_Main passes ThisWorkbook, whose ReportProgress writes the status bar
'
' STATE OWNERSHIP
'   Resets all module state, then fills it for this run; holds Progress in
'   mProgress for the run only
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Engine.Calculate"

    Dim StartTime           As Double    'Timer value at the start, for the run duration
    Dim ChecksFailure       As String    'Why the Checks sheet could not be written; "" if written
    Dim ErrNumber           As Long      'Unexpected error: number
    Dim ErrSource           As String    'Unexpected error: source
    Dim WithdrawalDetails   As String    'Failures by sheet, distinct from the primary error
    Dim WithdrawalStatus    As String    'Whether every output could be withdrawn
    Dim ErrDescription      As String    'Unexpected error: description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'A fresh state, and the caller's progress for this run only
        StartTime = Timer
        ResetState
        Set mProgress = Progress
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' LOAD INPUTS
'------------------------------------------------------------------------------
    'Old outputs are cleared first, for validation too, so that a failed or
    'validation-only run can never leave earlier results looking current
    '(#36)
        ReportProgress 0#, "loading the inputs"
        ClearOutputSheets
    'Any loader that fails has logged why; skip to the Checks output
        If Not ValidateSchema() Then GoTo Finish
        If Not LoadParams() Then GoTo Finish
        If Not LoadSFTable() Then GoTo Finish
        If Not LoadFXTable() Then GoTo Finish
        If Not LoadNettingSets() Then GoTo Finish
        CheckCounterparties
        ClassifyRun

'------------------------------------------------------------------------------
' CALCULATE
'------------------------------------------------------------------------------
    'Every trade, then the hedging sets and the netting sets
        ProcessTrades WriteOutputs
        ReportProgress 0.7, "aggregating the hedging sets"
        ComputeHedgingSets
        ReportProgress 0.75, "calculating the netting sets"
        ComputeNettingSets WriteOutputs
        CheckCorepInputs
        SummarizeReferences
        CheckLimits
    'The bucket and hedging-set tables
        If WriteOutputs Then
            ReportProgress 0.85, "writing Buckets and HedgingSets"
            WriteBuckets
            If gEngineFault = "outputs" Or gEngineFault = "outputs+cleanup" Then
                Err.Raise ERR_INJECTED_FAULT, PROC_NAME, "Injected output failure."
            End If
            WriteHedgingSets
        End If
        Calculate = True

'------------------------------------------------------------------------------
' WRITE CHECKS AND RUN SUMMARY
'------------------------------------------------------------------------------
    'Reached on success and after a failed load. If the Checks sheet cannot
    'be written, the results are withdrawn and the failure raised
Finish:
        ReportProgress 0.95, "writing Checks"
        If Not WriteChecks(ChecksFailure) Then
            Calculate = False
            WithdrawalStatus = "results withdrawn"
            If Not WithdrawOutputs(WithdrawalDetails) Then
                WithdrawalStatus = "output cleanup incomplete; old results may remain - unprotect or repair outputs and rerun. " & _
                                   WithdrawalDetails
            End If
            ForgetRunInputs
            WriteRunInfo Timer - StartTime, False, WriteOutputs, "the Checks sheet could not be written (" & _
                         ChecksFailure & "); " & WithdrawalStatus & ", and Checks may show an earlier run"
            Set mProgress = Nothing
            On Error GoTo 0
            Err.Raise ERR_CHECKS_WRITE, PROC_NAME, "The Checks sheet could not be written (" & _
                      ChecksFailure & "); " & WithdrawalStatus & ". Unprotect or repair the Checks " & _
                      "sheet and run again."
        End If
    'Only a completed run that wrote its outputs leaves results; remember
    'its inputs so that later edits show the results as out of date
        If Calculate And WriteOutputs Then
            mRunInputs = InputFingerprint()
            RememberRunInputs mRunInputs
        Else
            ForgetRunInputs
        End If
        WriteRunInfo Timer - StartTime, Calculate, WriteOutputs, ""

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'The progress belongs to this run only
        Set mProgress = Nothing
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
        Calculate = False
        mRunInputs = ""
        Set mProgress = Nothing
    'With the fingerprint forgotten the results read NONE (no valid run),
    'although protected output cells may still hold old values
        ForgetRunInputs
    'Attempt withdrawal of everything written so far, and log the original
    'error on Checks and in the run summary, both best effort
        WithdrawalStatus = "results withdrawn"
        If Not WithdrawOutputs(WithdrawalDetails) Then
            WithdrawalStatus = "output cleanup incomplete; old results may remain - unprotect or repair outputs and rerun. " & _
                               WithdrawalDetails
        End If
        LogMsg DIAG_RUN_ERROR, "", SEV_ERROR, "", "", "Run stopped by error " & ErrNumber & ": " & ErrDescription & _
               " - " & WithdrawalStatus & "."
        If Not WriteChecks(ChecksFailure) Then
            WithdrawalStatus = WithdrawalStatus & "; Checks could not be updated (" & ChecksFailure & _
                               "); Checks may show an earlier run."
        End If
        WriteRunInfo Timer - StartTime, False, WriteOutputs, "error " & ErrNumber & ": " & ErrDescription & _
                     "; " & WithdrawalStatus
    'Preserve the number, source and text, and append any secondary failure
    'for M_Main to report
        If Len(WithdrawalDetails) > 0 Or Len(ChecksFailure) > 0 Then
            ErrDescription = ErrDescription & " " & WithdrawalStatus & "."
        End If
        Err.Raise ErrNumber, ErrSource, ErrDescription

End Function


Private Sub ReportProgress( _
    ByVal Fraction As Double, _
    ByVal Detail As String)
'
'------------------------------------------------------------------------------
'                          SAY HOW FAR THE RUN IS
'------------------------------------------------------------------------------
' PURPOSE
'   Tells the progress object of the run, when there is one, the fraction
'   of the run done and what is being done (#807)
'
' WHY THIS EXISTS
'   The engine shows nothing itself: the caller decides what to do with
'   the progress (Calculate)
'
' INPUTS
'   Fraction
'     The fraction done, from 0 to 1
'   Detail
'     What is being done
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing when the run has no progress object (mProgress)
'
' ERROR POLICY
'   An error of the progress object propagates
'
' DEPENDENCIES
'   mProgress.ReportProgress, late bound
'
' NOTES
'   None
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Only to a caller that asked
        If mProgress Is Nothing Then Exit Sub
        mProgress.ReportProgress Fraction, Detail

End Sub


Public Property Get ErrorCount() As Long
'
'==============================================================================
'                                  ErrorCount
'------------------------------------------------------------------------------
' PURPOSE
'   Number of ERROR messages logged by the last run.
'
' UPDATED
'   2026-10-06
'==============================================================================
'
        ErrorCount = mErrCount

End Property


Public Property Get WarningCount() As Long
'
'==============================================================================
'                                 WarningCount
'------------------------------------------------------------------------------
' PURPOSE
'   Number of WARNING messages logged by the last run.
'
' UPDATED
'   2026-10-06
'==============================================================================
'
        WarningCount = mWarnCount

End Property


Public Property Get TotalEAD( _
    ByVal RegimeCode As String) _
    As Double
'
'==============================================================================
'                                   TotalEAD
'------------------------------------------------------------------------------
' PURPOSE
'   Sum of the EADs of the VALID netting sets of one regime in the last
'   run, in the reporting currency. EADs of different regimes are never
'   added together (#198).
'
' INPUTS
'   RegimeCode: RG_CRR or RG_BCBS.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TotalEAD = mRegEAD(RegimeIndex(RegimeCode))

End Property


Public Property Get RegimeSetCount( _
    ByVal RegimeCode As String) _
    As Long
'
'==============================================================================
'                                RegimeSetCount
'------------------------------------------------------------------------------
' PURPOSE
'   Netting sets of one regime in the last run, whatever their status.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        RegimeSetCount = mRegSets(RegimeIndex(RegimeCode))

End Property


Public Property Get RegimeValidCount( _
    ByVal RegimeCode As String) _
    As Long
'
'==============================================================================
'                               RegimeValidCount
'------------------------------------------------------------------------------
' PURPOSE
'   VALID netting sets of one regime in the last run: those whose EAD is
'   in TotalEAD.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        RegimeValidCount = mRegValid(RegimeIndex(RegimeCode))

End Property


Public Property Get RegimeWithheldCount( _
    ByVal RegimeCode As String) _
    As Long
'
'==============================================================================
'                             RegimeWithheldCount
'------------------------------------------------------------------------------
' PURPOSE
'   Netting sets of one regime in the last run whose EAD was withheld
'   (INVALID or INCOMPLETE).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        RegimeWithheldCount = mRegWithheld(RegimeIndex(RegimeCode))

End Property


Public Function TotalStatusText( _
    ByVal RegimeCode As String) _
    As String
'
'==============================================================================
'                               TotalStatusText
'------------------------------------------------------------------------------
' PURPOSE
'   Describe what a regime's total covers, as written in the status column
'   of its TOTAL row: for example "3 of 4 netting set(s) VALID; 1 withheld".
'   A NO TRADES netting set is counted but neither VALID nor withheld.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TotalStatusText = RegimeValidCount(RegimeCode) & " of " & RegimeSetCount(RegimeCode) & _
                          " netting set(s) VALID; " & RegimeWithheldCount(RegimeCode) & " withheld"

End Function


Public Function WithheldByRegimeText() As String
'
'==============================================================================
'                             WithheldByRegimeText
'------------------------------------------------------------------------------
' PURPOSE
'   Split the netting sets whose EAD is withheld by regime, for the run
'   summary and the end-of-run message: for example "BCBS 2" or "BCBS 1,
'   CRR 1". A regime without a withheld netting set is left out; the text
'   is empty when none is withheld (#275).
'
' UPDATED
'   2026-10-16
'==============================================================================
'
        If RegimeWithheldCount(RG_BCBS) > 0 Then
            WithheldByRegimeText = RG_BCBS & " " & RegimeWithheldCount(RG_BCBS)
        End If
        If RegimeWithheldCount(RG_CRR) > 0 Then
            If Len(WithheldByRegimeText) > 0 Then
                WithheldByRegimeText = WithheldByRegimeText & ", "
            End If
            WithheldByRegimeText = WithheldByRegimeText & RG_CRR & " " & RegimeWithheldCount(RG_CRR)
        End If

End Function


Private Function RegimeIndex( _
    ByVal RegimeCode As String) _
    As Long
'
'==============================================================================
'                                 RegimeIndex
'------------------------------------------------------------------------------
' PURPOSE
'   Position of a regime in the per-regime totals: 1 CRR, 2 BCBS.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        If RegimeCode = RG_BCBS Then
            RegimeIndex = 2
        Else
            RegimeIndex = 1
        End If

End Function


Public Property Get TradesUsed() As Long
'
'==============================================================================
'                                  TradesUsed
'------------------------------------------------------------------------------
' PURPOSE
'   Number of trades included in the last run's calculation.
'
' UPDATED
'   2026-10-06
'==============================================================================
'
        TradesUsed = mTradesUsed

End Property


Public Property Get IncompleteCount() As Long
'
'==============================================================================
'                               IncompleteCount
'------------------------------------------------------------------------------
' PURPOSE
'   Number of netting sets in the last run whose EAD was withheld because
'   a trade was rejected or the netting set is INVALID.
'
' UPDATED
'   2026-10-21
'==============================================================================
'
        IncompleteCount = mIncomplete

End Property


Public Property Get EconomicTradesRead() As Long
'
'==============================================================================
'                              EconomicTradesRead
'------------------------------------------------------------------------------
' PURPOSE
'   Number of economic trades read by the last run: legs sharing an
'   Economic trade ID count once, a row without one counts as a trade of
'   its own (#38). TradesRead counts the legs.
'
' UPDATED
'   2026-10-12
'==============================================================================
'
        EconomicTradesRead = mEconRead

End Property


Public Property Get EconomicTradesUsed() As Long
'
'==============================================================================
'                              EconomicTradesUsed
'------------------------------------------------------------------------------
' PURPOSE
'   Number of economic trades of the last run whose legs were all used
'   (#38). TradesUsed counts the legs.
'
' UPDATED
'   2026-10-12
'==============================================================================
'
        EconomicTradesUsed = mEconUsed

End Property


Public Property Get TradesRead() As Long
'
'==============================================================================
'                                  TradesRead
'------------------------------------------------------------------------------
' PURPOSE
'   Number of trade rows (legs) read by the last run: every row with an
'   ID, and every row with data but no ID, which is rejected.
'
' UPDATED
'   2026-10-21
'==============================================================================
'
        TradesRead = mTradesRead

End Property


Public Property Get RunClass() As String
'
'==============================================================================
'                                   RunClass
'------------------------------------------------------------------------------
' PURPOSE
'   Class of the last run (#41): RUN_REGULATORY when every regulatory
'   parameter equals the set REF_SET_ID, RUN_WHATIF otherwise; "" when the
'   run stopped before its inputs were read.
'
' UPDATED
'   2026-10-11
'==============================================================================
'
        RunClass = mRunClass

End Property


Public Property Get ParameterDeviations() As Long
'
'==============================================================================
'                             ParameterDeviations
'------------------------------------------------------------------------------
' PURPOSE
'   Number of parameters of the last run that differ from the regulatory
'   set, each listed on Checks as a "What-if:" warning (#41).
'
' UPDATED
'   2026-10-11
'==============================================================================
'
        ParameterDeviations = mDeviations

End Property


Public Property Get RunInputs() As String
'
'==============================================================================
'                                  RunInputs
'------------------------------------------------------------------------------
' PURPOSE
'   Input fingerprint of the last run, "" unless it completed and wrote its
'   outputs. Identifies the inputs behind a result line (#36).
'
' UPDATED
'   2026-10-07
'==============================================================================
'
        RunInputs = mRunInputs

End Property


'
'------------------------------------------------------------------------------
'
'                           INITIALISATION AND LOG
'
'------------------------------------------------------------------------------
'

Private Sub ResetState()
'
'==============================================================================
'                                  ResetState
'------------------------------------------------------------------------------
' PURPOSE
'   Clear every list, counter and index before a run, and allocate the
'   arrays at a starting size.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' RESET COUNTERS
'------------------------------------------------------------------------------
        mNSCount = 0
        mSFCount = 0
        mFXCount = 0
        mBkCount = 0
        mHSCount = 0
        mRefCount = 0
        mLogCount = 0
        mErrCount = 0
        mWarnCount = 0
        mTradesRead = 0
        mTradesUsed = 0
        Erase mRegEAD, mRegSets, mRegValid, mRegWithheld
        mIncomplete = 0
        mParamError = False
        mRunInputs = ""
        mRunClass = ""
        mDeviations = 0
        mEconRead = 0
        mEconUsed = 0
        mCpCount = 0
        pLimitsOk = False
        mLimRows = Empty
        mLimRowCount = 0
        mLimRegime = vbNullString
        Erase mLimCounts, mLimAmounts

'------------------------------------------------------------------------------
' RESET INDEXES AND ARRAYS
'------------------------------------------------------------------------------
    'The starting sizes are a guess; each array doubles when it fills up.
        Set mNSIndex = New Collection
        Set mSFIndex = New Collection
        Set mFXIndex = New Collection
        Set mBkIndex = New Collection
        Set mHSIndex = New Collection
        Set mRefIndex = New Collection
        Set mCpIndex = New Collection
        ReDim mCpKeys(1 To 16)
        ReDim mCpCodes(1 To 16)
        ReDim mCpFirm(1 To 16)
        ReDim mCpRows(1 To 16)
        ReDim mCpId(1 To 16)
        ReDim mCpName(1 To 16)
        ReDim mCpCat(1 To 16)
        ReDim mCpIntra(1 To 16)
        ReDim mCpLimit(1 To 16)
        ReDim mCpLimitKind(1 To 16)
        ReDim mNS(1 To 16)
        ReDim mSF(1 To 32)
        ReDim mFXRate(1 To 32)
        ReDim mFXCode(1 To 32)
        ReDim mBk(1 To 64)
        ReDim mHS(1 To 32)
        ReDim mRefClass(1 To 32)
        ReDim mRefConflict(1 To 32)
        ReDim mLog(1 To CK_NCOLS, 1 To 64)

End Sub


Private Sub LogMsg( _
    ByVal DiagnosticCode As String, _
    ByVal FieldName As String, _
    ByVal Severity As String, _
    ByVal SheetName As String, _
    ByVal Reference As String, _
    ByVal Message As String, _
    Optional ByVal RowNumber As Long = 0)
'
'==============================================================================
'                                    LogMsg
'------------------------------------------------------------------------------
' PURPOSE
'   Add one message for the Checks sheet and count errors and warnings.
'   Its Origin is ORIGIN_RUN, which tells it from the lines of a staging
'   validation (#209).
'
' INPUTS
'   DiagnosticCode: declared stable rule identifier from CORE_Config.
'   FieldName: field concerned, or empty for a rule spanning fields.
'   Severity: SEV_ERROR, SEV_WARN or SEV_INFO.
'   SheetName: sheet the message refers to.
'   Reference: the ID or parameter code concerned; may be empty.
'   Message: the message text.
'   RowNumber: sheet row concerned; 0 leaves the Row column blank.
'
' UPDATED
'   2026-10-28
'==============================================================================
'

'------------------------------------------------------------------------------
' STORE MESSAGE
'------------------------------------------------------------------------------
    'mLog is (field, message) so that ReDim Preserve can grow its last
    'dimension.
        mLogCount = mLogCount + 1
        If mLogCount > UBound(mLog, 2) Then
            ReDim Preserve mLog(1 To CK_NCOLS, 1 To mLogCount * 2)
        End If
        mLog(1, mLogCount) = Severity
        mLog(2, mLogCount) = SheetName
        If RowNumber > 0 Then
            mLog(3, mLogCount) = RowNumber
        Else
            mLog(3, mLogCount) = Empty
        End If
        mLog(4, mLogCount) = Reference
        mLog(5, mLogCount) = Message
        mLog(CK_ORIGIN_COL, mLogCount) = ORIGIN_RUN
        mLog(CK_CODE_COL, mLogCount) = DiagnosticCode
        mLog(CK_FIELD_COL, mLogCount) = FieldName

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
        If Severity = SEV_ERROR Then
            mErrCount = mErrCount + 1
        End If
        If Severity = SEV_WARN Then
            mWarnCount = mWarnCount + 1
        End If

End Sub


'
'------------------------------------------------------------------------------
'
'                                SCHEMA CHECK
'
'------------------------------------------------------------------------------
'

Private Function ValidateSchema() As Boolean
'
'==============================================================================
'                                ValidateSchema
'------------------------------------------------------------------------------
' PURPOSE
'   Check the workbook layout before any input is read (#35). The engine
'   reads every input by column number, so a column inserted, deleted or
'   moved would silently shift values into the wrong fields.
'
' WHY THIS EXISTS
'   A run on a shifted layout would read wrong values without an error;
'   the Counterparties sheet is an input sheet too (#831): its rows are
'   checked on every run, so its layout is checked as the others.
'
' INPUTS
'   None
'
' RETURNS
'   True when the input sheets exist, every column the engine reads has its
'   expected header, no parameter is listed twice with different values and
'   no parameter name is broken. False otherwise, with an error logged for
'   each problem found.
'
' BEHAVIOR
'   - Checks that Params, NettingSets, Trades and Counterparties exist
'   - Checks the input headers where their workbook names point
'   - Checks the Params layout, then every parameter name and repeat
'
' ERROR POLICY
'   Logs each problem; raises nothing of its own
'
' DEPENDENCIES
'   SheetPresent, InputHeadersMatch, ParamsLayoutValid, ParameterCodes,
'   SameValue, LogMsg; GetSheet, NamedCell, TableRange, UsedLastRow,
'   ParamsCodeCol, ParamsValueCol (CORE_Util)
'
' NOTES
'   A missing output sheet is reported elsewhere (ClearOutputSheets,
'   WriteChecks)
'
' UPDATED
'   2026-11-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParamsSheet   As Worksheet    'Params sheet
    Dim AllValid      As Boolean      'No problem found so far
    Dim LayoutValid   As Boolean      'Params names and headers are valid
    Dim CodeColumn    As Long         'Table column of the parameter codes
    Dim ValueColumn   As Long         'Table column of the parameter values
    Dim LastRow       As Long         'Last used row of Params
    Dim CodeCells     As Variant      'Parameter codes, rows 1 to LastRow
    Dim ValueCells    As Variant      'Parameter values, rows 1 to LastRow
    Dim Codes         As Variant      'Every parameter code
    Dim i             As Long         'Index into Codes
    Dim r             As Long         'Params row being compared
    Dim FirstRow      As Long         'First Params row holding the code; 0 if none

'------------------------------------------------------------------------------
' INPUT SHEETS
'------------------------------------------------------------------------------
    'A missing TradeCalc, Buckets, HedgingSets or Results sheet has already
    'raised in ClearOutputSheets; a missing Checks sheet fails WriteChecks.
        AllValid = SheetPresent(SH_PARAMS)
        AllValid = SheetPresent(SH_NS) And AllValid
        AllValid = SheetPresent(SH_TRADES) And AllValid
        AllValid = SheetPresent(SH_CPTY) And AllValid
        If Not AllValid Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' COLUMN HEADERS
'------------------------------------------------------------------------------
    'The input sheets are located through workbook names: a missing or
    'broken name stops the run, and the headers are checked where the names
    'point.
        Set ParamsSheet = GetSheet(SH_PARAMS)
        AllValid = InputHeadersMatch(SH_NS, NM_NS_HEADER, NS_HEADERS) And AllValid
        AllValid = InputHeadersMatch(SH_TRADES, NM_TR_HEADER, TR_HEADERS) And AllValid
        AllValid = InputHeadersMatch(SH_CPTY, NM_CP_HEADER, CP_HEADERS) And AllValid
        LayoutValid = ParamsLayoutValid(ParamsSheet)
        AllValid = LayoutValid And AllValid
        If Not LayoutValid Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' PARAMETERS
'------------------------------------------------------------------------------
    'Every parameter is read through the workbook name equal to its code
    '(CORE_Util.GetParam), so a missing or broken name stops the run. A
    'code listed twice on Params with the same value is harmless and warned
    'about; with different values it is ambiguous.
        Codes = ParameterCodes()
        CodeColumn = ParamsCodeCol()
        ValueColumn = ParamsValueCol()
        LastRow = UsedLastRow(ParamsSheet)
        If LastRow >= 1 Then
            CodeCells = TableRange(ParamsSheet, 1, CodeColumn, LastRow, CodeColumn).Value2
            ValueCells = TableRange(ParamsSheet, 1, ValueColumn, LastRow, ValueColumn).Value2
        End If
        For i = LBound(Codes) To UBound(Codes)
            If NamedCell(CStr(Codes(i))) Is Nothing Then
                AllValid = False
                LogMsg DIAG_PRM_NAME, Codes(i), SEV_ERROR, SH_PARAMS, Codes(i), "Workbook name '" & Codes(i) & _
                       "' is missing or no longer refers to a cell (#REF!); every parameter is read " & _
                       "through its name."
            End If
            FirstRow = 0
            For r = 1 To LastRow
                If StrComp(SafeStr(CodeCells(r, 1)), Codes(i), vbTextCompare) = 0 Then
                    If FirstRow = 0 Then
                        FirstRow = r
                    ElseIf SameValue(ValueCells(FirstRow, 1), ValueCells(r, 1)) Then
                        LogMsg DIAG_PRM_DUP_SAME, Codes(i), SEV_WARN, SH_PARAMS, Codes(i), "Parameter listed twice with the same value (rows " & _
                               FirstRow & " and " & r & ").", r
                    Else
                        AllValid = False
                        LogMsg DIAG_PRM_DUP, Codes(i), SEV_ERROR, SH_PARAMS, Codes(i), "Parameter listed twice with different values (rows " & _
                               FirstRow & " and " & r & ").", r
                    End If
                End If
            Next r
        Next i
        ValidateSchema = AllValid

End Function


Public Function ParameterCodes() As Variant
'
'==============================================================================
' PURPOSE
'   The parameter vocabulary shared by the schema check (ValidateSchema),
'   the table loaders (IsParameterCode), the input fingerprint
'   (ParamsText) and the evidence report of M_Main (#45). WeekendMask is
'   one of them (#892, Codex on #894): a broken name stops the run with
'   PRM-NAME instead of being read as the default 96, and a changed mask
'   changes the input fingerprint. The three limit levels (#837) are
'   parameter codes too, so that a changed level changes the fingerprint,
'   but they are not regulatory parameters: RegulatoryParameterCodes does
'   not list them and Restore regulatory parameters leaves them as typed.
' RETURNS
'   An array of the supported parameter codes.
' UPDATED
'   2026-12-17
'==============================================================================
        ParameterCodes = Array(PRM_ASOF, PRM_REPCCY, PRM_ALPHA, PRM_FLOOR, PRM_DAYNUM, PRM_BDYEAR, _
                      PRM_MINMAT, PRM_SDFLOOR, PRM_MPOR_BIL, PRM_MPOR_CLR, PRM_MPOR_LARGE, _
                      PRM_BASIS, PRM_VOLF, PRM_RHO12, PRM_RHO23, PRM_RHO13, PRM_IRFULL, _
                      PRM_REGIME, PRM_LAMIR, PRM_LAMCO, PRM_DAYCOUNT, PRM_CALENDAR, PRM_WEEKEND, _
                      PRM_LIM_EARLY, PRM_LIM_BREACH, PRM_LIM_ESCAL)
End Function


Private Function IsParameterCode(ByVal Candidate As String) As Boolean
'
'==============================================================================
' PURPOSE
'   Tell whether Candidate is a supported parameter code, ignoring case, so
'   that ValuesAfterEnd can tell a parameter row below a table from a
'   table row that would not be read.
' UPDATED
'   2026-10-17
'==============================================================================
    Dim Code As Variant    'A supported parameter code
        For Each Code In ParameterCodes()
            If StrComp(Candidate, CStr(Code), vbTextCompare) = 0 Then
                IsParameterCode = True
                Exit Function
            End If
        Next Code
End Function


Private Function SheetPresent( _
    ByVal SheetName As String) _
    As Boolean
'
'==============================================================================
'                                 SheetPresent
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether this workbook has a worksheet with the given tab name, and
'   log an error when it has not.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CandidateSheet   As Worksheet    'Worksheet being compared

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
        For Each CandidateSheet In ThisWorkbook.Worksheets
            If StrComp(CandidateSheet.Name, SheetName, vbTextCompare) = 0 Then
                SheetPresent = True
                Exit Function
            End If
        Next CandidateSheet
        LogMsg DIAG_LAYOUT_SHEET, "", SEV_ERROR, SheetName, "", "Sheet '" & SheetName & "' not found."

End Function


Private Function ParamsLayoutValid( _
    ByVal ParamsSheet As Worksheet) _
    As Boolean
'
'==============================================================================
'                              ParamsLayoutValid
'------------------------------------------------------------------------------
' PURPOSE
'   Check the workbook names that locate the Params layout: each must exist
'   and point to Params, the "Code" and "Value" headers must be on one row,
'   and the headers found there and at the factor and FX tables must be the
'   expected ones. An error is logged for each problem.
'
' RETURNS
'   True when Params can be read through its names.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LayoutNames   As Variant    'The layout names
    Dim i             As Long       'Index into LayoutNames
    Dim NameCell      As Range      'Top-left cell of a name
    Dim AllValid      As Boolean    'No problem found so far

'------------------------------------------------------------------------------
' NAMES
'------------------------------------------------------------------------------
        AllValid = True
        LayoutNames = Array(NM_PRM_CODE, NM_PRM_VALUE, NM_SF_TABLE, NM_FX_TABLE, NM_HOLIDAY_TABLE)
        For i = LBound(LayoutNames) To UBound(LayoutNames)
            Set NameCell = NamedCell(CStr(LayoutNames(i)))
            If NameCell Is Nothing Then
                AllValid = False
                LogMsg DIAG_LAYOUT_PARAM_NAME, CStr(LayoutNames(i)), SEV_ERROR, SH_PARAMS, CStr(LayoutNames(i)), "Workbook name '" & LayoutNames(i) & _
                       "' is missing or no longer refers to a cell - rebuild the workbook from the template."
            ElseIf NameCell.Worksheet.Name <> ParamsSheet.Name Then
                AllValid = False
                LogMsg DIAG_LAYOUT_PARAM_POSITION, CStr(LayoutNames(i)), SEV_ERROR, SH_PARAMS, CStr(LayoutNames(i)), "Workbook name '" & LayoutNames(i) & _
                       "' must refer to a cell on " & SH_PARAMS & "."
            End If
        Next i
        If Not AllValid Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' HEADERS
'------------------------------------------------------------------------------
        If NamedRow(NM_PRM_CODE) <> NamedRow(NM_PRM_VALUE) Then
            AllValid = False
            LogMsg DIAG_LAYOUT_PARAM_ROW, "", SEV_ERROR, SH_PARAMS, NM_PRM_VALUE, "Workbook names '" & NM_PRM_CODE & "' and '" & _
                   NM_PRM_VALUE & "' must be on the same row."
        End If
        AllValid = HeadersMatch(ParamsSheet, NamedRow(NM_PRM_CODE), PRM_CODE_HEADER, ParamsCodeCol()) And AllValid
        AllValid = HeadersMatch(ParamsSheet, NamedRow(NM_PRM_VALUE), PRM_VALUE_HEADER, ParamsValueCol()) And AllValid
        AllValid = HeadersMatch(ParamsSheet, NamedRow(NM_SF_TABLE), SF_HEADERS, NamedTableCol(NM_SF_TABLE)) And AllValid
        AllValid = HeadersMatch(ParamsSheet, NamedRow(NM_FX_TABLE), FX_HEADERS, NamedTableCol(NM_FX_TABLE)) And AllValid
        AllValid = HeadersMatch(ParamsSheet, NamedRow(NM_HOLIDAY_TABLE), HOLIDAY_HEADERS, NamedTableCol(NM_HOLIDAY_TABLE)) And AllValid
        ParamsLayoutValid = AllValid

End Function


Private Function InputHeadersMatch( _
    ByVal SheetName As String, _
    ByVal HeaderName As String, _
    ByVal ExpectedHeaders As String) _
    As Boolean
'
'==============================================================================
'                              InputHeadersMatch
'------------------------------------------------------------------------------
' PURPOSE
'   Locate an input sheet's header row through the workbook name of its
'   first header cell and compare the headers there (HeadersMatch).
'
' INPUTS
'   SheetName: SH_NS or SH_TRADES.
'   HeaderName: NM_NS_HEADER or NM_TR_HEADER.
'   ExpectedHeaders: NS_HEADERS or TR_HEADERS.
'
' RETURNS
'   True when the name locates the header row and every header matches;
'   False, with an error logged, otherwise.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim HeaderRow   As Long    'Header row; 0 when the name cannot locate it

'------------------------------------------------------------------------------
' LOCATE AND COMPARE
'------------------------------------------------------------------------------
        HeaderRow = TableHeaderRow(SheetName)
        If HeaderRow = 0 Then
            LogMsg DIAG_LAYOUT_HEADER_NAME, HeaderName, SEV_ERROR, SheetName, HeaderName, "Workbook name '" & HeaderName & _
                   "' is missing or no longer refers to the first header cell, in column C, of " & _
                   SheetName & " - rebuild the workbook from the template."
            Exit Function
        End If
        InputHeadersMatch = HeadersMatch(GetSheet(SheetName), HeaderRow, ExpectedHeaders)

End Function


Private Function HeadersMatch( _
    ByVal HeaderSheet As Worksheet, _
    ByVal HeaderRow As Long, _
    ByVal ExpectedHeaders As String, _
    Optional ByVal FirstColumn As Long = 1) _
    As Boolean
'
'==============================================================================
'                                 HeadersMatch
'------------------------------------------------------------------------------
' PURPOSE
'   Compare a header row with the expected headers, ignoring case, spaces
'   and line breaks, so that a header reworded only in its spacing or
'   wrapped onto two lines still matches, and log an error for each header
'   that differs.
'
' INPUTS
'   HeaderSheet, HeaderRow: the sheet and its header row.
'   ExpectedHeaders: one of the _HEADERS constants in CORE_Config; an empty
'   entry is not checked.
'   FirstColumn: the table column of the first header, 1 by default.
'
' RETURNS
'   True when every checked header matches.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Headers       As Variant    'Expected headers, from index 0 for table column 1
    Dim c             As Long       'Index into Headers
    Dim FoundHeader   As Variant    'Header cell value

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        HeadersMatch = True
        Headers = Split(ExpectedHeaders, "|")
        For c = 0 To UBound(Headers)
            If Len(Headers(c)) > 0 Then
                FoundHeader = TableCell(HeaderSheet, HeaderRow, FirstColumn + c).Value
                If StrComp(HeaderKey(SafeStr(FoundHeader)), HeaderKey(CStr(Headers(c))), vbTextCompare) <> 0 Then
                    HeadersMatch = False
                    LogMsg DIAG_LAYOUT_HEADER, CStr(Headers(c)), SEV_ERROR, HeaderSheet.Name, TableCell(HeaderSheet, HeaderRow, FirstColumn + c).Address(False, False), _
                           "Header must be '" & Headers(c) & "' (found " & DescribeValue(FoundHeader) & _
                           ") - a column was inserted, deleted or moved, or the header renamed." & _
                           IIf(StrComp(HeaderKey(SafeStr(FoundHeader)), HeaderKey(FX_HEADER_BEFORE_725), vbTextCompare) = 0, _
                               " FX rates are now units of the currency per 1 unit of the reporting currency (#725): " & _
                               "invert every rate and rename the header; the rates are not converted for you.", ""), HeaderRow
                End If
            End If
        Next c

End Function


Private Function HeaderKey( _
    ByVal RawHeader As String) _
    As String
'
'==============================================================================
'                                  HeaderKey
'------------------------------------------------------------------------------
' PURPOSE
'   Strip spaces, non-breaking spaces, tabs and line breaks from a header,
'   for HeadersMatch.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        RawHeader = Replace(RawHeader, " ", "")
        RawHeader = Replace(RawHeader, Chr$(160), "")
        RawHeader = Replace(RawHeader, vbTab, "")
        RawHeader = Replace(RawHeader, vbCr, "")
        HeaderKey = Replace(RawHeader, vbLf, "")

End Function


Private Function SameValue( _
    ByVal FirstValue As Variant, _
    ByVal SecondValue As Variant) _
    As Boolean
'
'==============================================================================
'                                  SameValue
'------------------------------------------------------------------------------
' PURPOSE
'   Compare two cell values: numbers exactly, text ignoring case and
'   surrounding spaces. An error value is never the same as anything.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        If IsError(FirstValue) Or IsError(SecondValue) Then
            SameValue = False
        ElseIf IsNum(FirstValue) And IsNum(SecondValue) Then
            SameValue = (CDbl(FirstValue) = CDbl(SecondValue))
        Else
            SameValue = (StrComp(SafeStr(FirstValue), SafeStr(SecondValue), vbTextCompare) = 0)
        End If

End Function


'
'------------------------------------------------------------------------------
'
'                                INPUT LOADING
'
'------------------------------------------------------------------------------
'

Private Sub ParamInRange( _
    ByVal Code As String, _
    ByVal Amount As Double, _
    ByVal Lowest As Double, _
    ByVal Highest As Double, _
    ByVal HighestAllowed As Boolean, _
    ByVal WholeOnly As Boolean)
'
'==============================================================================
'                                ParamInRange
'------------------------------------------------------------------------------
' PURPOSE
'   Check a numeric parameter against its range: at least Lowest, and at
'   most Highest (HighestAllowed) or below it; a whole number when
'   WholeOnly. The ranges are those of the data validation on Params.
'
' STATE OWNERSHIP
'   Sets mParamError and logs an error naming the parameter when the value
'   is outside the range, so that LoadParams stops the run (#147).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim InRange     As Boolean    'The value satisfies the range
    Dim RangeText   As String     'The range, in words

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        If HighestAllowed Then
            InRange = (Amount >= Lowest And Amount <= Highest)
            RangeText = "from " & CStr(Lowest) & " to " & CStr(Highest)
        Else
            InRange = (Amount >= Lowest And Amount < Highest)
            RangeText = "at least " & CStr(Lowest) & " and below " & CStr(Highest)
        End If
        If WholeOnly Then
            InRange = InRange And (Amount = Int(Amount))
            RangeText = "a whole number " & RangeText
        End If
        If Not InRange Then
            mParamError = True
            LogMsg DIAG_PRM_RANGE, Code, SEV_ERROR, SH_PARAMS, Code, Code & " must be " & RangeText & " (found " & CStr(Amount) & ")."
        End If

End Sub


Private Sub LoadLimitLevels()
'
'------------------------------------------------------------------------------
'                          READ THE THREE LIMIT LEVELS
'------------------------------------------------------------------------------
' PURPOSE
'   Reads LimitEarlyWarning, LimitBreach and LimitEscalation from Params
'   into pLimEarly, pLimBreach and pLimEscal, and sets pLimitsOk when the
'   three are numbers above zero that increase (#837)
'
' WHY THIS EXISTS
'   The levels are an internal policy applied to the counterparty limits,
'   not a parameter of SA-CCR: a wrong level must not stop a run or change
'   an EAD, so it is an ERROR line on Checks that withholds the limit
'   statuses (CheckLimits) and never sets mParamError
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - A blank level takes its default (80%, 100%, 120%) with a PRM-DEFAULT
'     warning, as a blank numeric parameter does
'   - A level that is not a number, not above zero, or an error value, and
'     levels that do not increase strictly (early warning below breach
'     below escalation), give one PRM-LIMITS ERROR line each and leave
'     pLimitsOk False
'
' ERROR POLICY
'   None of its own: it logs and returns
'
' DEPENDENCIES
'   GetParam, IsNum, IsBlankCell, DescribeValue, LogMsg
'
' NOTES
'   The three levels are part of the input fingerprint through
'   ParameterCodes, so that a changed level shows the results as out of
'   date
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME       As String = "CORE_Engine.LoadLimitLevels"

    Dim Codes(0 To 2)     As String    'The three codes, in increasing order of level
    Dim Defaults(0 To 2)  As Double    'Their defaults
    Dim Levels(0 To 2)    As Double    'The levels read
    Dim RawValue          As Variant   'A level as typed
    Dim LevelIndex        As Long      'Level, 0 to 2
    Dim Usable            As Boolean   'Every level is a number above zero

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Each level in turn: a number above zero, or its default when blank
        Codes(0) = PRM_LIM_EARLY
        Codes(1) = PRM_LIM_BREACH
        Codes(2) = PRM_LIM_ESCAL
        Defaults(0) = 0.8
        Defaults(1) = 1#
        Defaults(2) = 1.2
        Usable = True
        For LevelIndex = 0 To 2
            RawValue = GetParam(Codes(LevelIndex))
            Levels(LevelIndex) = Defaults(LevelIndex)
            If IsNum(RawValue) Then
                If CDbl(RawValue) > 0# Then
                    Levels(LevelIndex) = CDbl(RawValue)
                Else
                    Usable = False
                    LogMsg DIAG_PRM_LIMITS, Codes(LevelIndex), SEV_ERROR, SH_PARAMS, Codes(LevelIndex), _
                           Codes(LevelIndex) & " must be a number above zero (found " & DescribeValue(RawValue) & _
                           ") - the limit statuses are not written."
                End If
            ElseIf IsBlankCell(RawValue) And Not IsError(RawValue) Then
                LogMsg DIAG_PRM_DEFAULT, Codes(LevelIndex), SEV_WARN, SH_PARAMS, Codes(LevelIndex), _
                       "Parameter missing - default " & CStr(Defaults(LevelIndex)) & " used."
            Else
                Usable = False
                LogMsg DIAG_PRM_LIMITS, Codes(LevelIndex), SEV_ERROR, SH_PARAMS, Codes(LevelIndex), _
                       Codes(LevelIndex) & " must be a number above zero (found " & DescribeValue(RawValue) & _
                       ") - the limit statuses are not written."
            End If
        Next LevelIndex

'------------------------------------------------------------------------------
' CHECK THE ORDER
'------------------------------------------------------------------------------
    'The levels must increase strictly, or no status can be told apart
        pLimEarly = Levels(0)
        pLimBreach = Levels(1)
        pLimEscal = Levels(2)
        If Usable And (pLimEarly >= pLimBreach Or pLimBreach >= pLimEscal) Then
            Usable = False
            LogMsg DIAG_PRM_LIMITS, PRM_LIM_EARLY, SEV_ERROR, SH_PARAMS, PRM_LIM_EARLY, _
                   "The limit levels must increase: LimitEarlyWarning " & CStr(pLimEarly) & ", LimitBreach " & _
                   CStr(pLimBreach) & ", LimitEscalation " & CStr(pLimEscal) & " - the limit statuses are not written."
        End If
        pLimitsOk = Usable

End Sub


Private Function NumParam( _
    ByVal Code As String, _
    ByVal DefaultValue As Double) _
    As Double
'
'==============================================================================
'                                   NumParam
'------------------------------------------------------------------------------
' PURPOSE
'   Read a numeric parameter, falling back to its regulatory default.
'
' INPUTS
'   Code: a PRM_ code from CORE_Config.
'   DefaultValue: value used, with a warning, when the parameter is blank.
'
' RETURNS
'   The parameter value, or DefaultValue.
'
' ERROR POLICY
'   A value that is present but not a number is an error and sets
'   mParamError, so that LoadParams stops the run (#35).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RawValue   As Variant    'Raw parameter value

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        RawValue = GetParam(Code)
        If IsNum(RawValue) Then
            NumParam = CDbl(RawValue)
        ElseIf IsBlankCell(RawValue) And Not IsError(RawValue) Then
            NumParam = DefaultValue
            LogMsg DIAG_PRM_DEFAULT, Code, SEV_WARN, SH_PARAMS, Code, "Parameter missing - default " & CStr(DefaultValue) & " used."
        Else
            NumParam = DefaultValue
            mParamError = True
            LogMsg DIAG_PRM_NUMBER, Code, SEV_ERROR, SH_PARAMS, Code, "Parameter must be a number (found " & DescribeValue(RawValue) & ")."
        End If

End Function


Private Function LoadParams() As Boolean
'
'==============================================================================
'                                  LoadParams
'------------------------------------------------------------------------------
' PURPOSE
'   Read every run parameter from Params into the p* variables. Numeric
'   parameters that are missing take their regulatory default with a
'   warning.
'
' RETURNS
'   True when the parameters are usable. False, with an error logged, when
'   the workbook uses the 1904 date system, the reporting date or currency
'   is missing or the currency is not three letters, alpha is not above
'   zero, a numeric parameter is not a number (NumParam) or is outside the
'   range of its data validation (ParamInRange), IRBucketOffset is not
'   TRUE or FALSE, the regime is not BCBS or CRR, or the IR bucket
'   correlations do not form a valid correlation matrix (#147).
'
' ERROR POLICY
'   An unexpected error while reading is logged as an error and returns
'   False.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' REPORTING DATE AND CURRENCY
'------------------------------------------------------------------------------
    'Both are required: there is no sensible default. The currency is three
    'letters A to Z; case and surrounding spaces are ignored. Only the format
    'is checked, not membership of ISO 4217 (#147). Dates are read in the
    '1900 date system: in a workbook set to the 1904 system, a date typed as
    'a plain number would be read 1,462 days early, so the run stops (#40).
        On Error GoTo Fail
        If ThisWorkbook.Date1904 Then
            LogMsg DIAG_LAYOUT_DATE_SYSTEM, "", SEV_ERROR, SH_PARAMS, "", "The workbook uses the 1904 date system, which is not supported. " & _
                   "Clear 'Use 1904 date system' in File > Options > Advanced and check the dates."
            Exit Function
        End If
        pAsOf = ToSerial(GetParam(PRM_ASOF))
        If pAsOf <= 0# Then
            LogMsg DIAG_PRM_ASOF, PRM_ASOF, SEV_ERROR, SH_PARAMS, PRM_ASOF, "Reporting date missing or not a date (enter a date, " & _
                   "or text in the form yyyy-mm-dd; found " & DescribeValue(GetParam(PRM_ASOF)) & ")."
            Exit Function
        End If
        pRepCcy = UTxt(GetParam(PRM_REPCCY))
        If Len(pRepCcy) = 0 Then
            LogMsg DIAG_PRM_CURRENCY_MISSING, PRM_REPCCY, SEV_ERROR, SH_PARAMS, PRM_REPCCY, "Reporting currency missing."
            Exit Function
        End If
        If Not pRepCcy Like "[A-Z][A-Z][A-Z]" Then
            LogMsg DIAG_PRM_CURRENCY, PRM_REPCCY, SEV_ERROR, SH_PARAMS, PRM_REPCCY, "Reporting currency must be three letters A to Z, " & _
                   "e.g. EUR (found " & DescribeValue(GetParam(PRM_REPCCY)) & ")."
            Exit Function
        End If

'------------------------------------------------------------------------------
' NUMERIC PARAMETERS
'------------------------------------------------------------------------------
    'Defaults are the regulatory values: CRE52 and CRR Art. 274 to 280f.
        pAlpha = NumParam(PRM_ALPHA, 1.4)
        If pAlpha <= 0# Then
            LogMsg DIAG_PRM_ALPHA, PRM_ALPHA, SEV_ERROR, SH_PARAMS, PRM_ALPHA, "Alpha must be greater than zero."
            Exit Function
        End If
        pFloor = NumParam(PRM_FLOOR, 0.05)
        pBDYear = NumParam(PRM_BDYEAR, 250#)
        pMinMatBD = NumParam(PRM_MINMAT, 10#)
        pSDFloorBD = NumParam(PRM_SDFLOOR, 10#)
        pMPORBil = NumParam(PRM_MPOR_BIL, 10#)
        pMPORClr = NumParam(PRM_MPOR_CLR, 5#)
        pMPORLarge = NumParam(PRM_MPOR_LARGE, 20#)
        pBasisF = NumParam(PRM_BASIS, 0.5)
        pVolF = NumParam(PRM_VOLF, 5#)
        pRho12 = NumParam(PRM_RHO12, 0.7)
        pRho23 = NumParam(PRM_RHO23, 0.7)
        pRho13 = NumParam(PRM_RHO13, 0.3)
        If Not TryBool(GetParam(PRM_IRFULL), True, pIRFull) Then
            LogMsg DIAG_PRM_BOOLEAN, PRM_IRFULL, SEV_ERROR, SH_PARAMS, PRM_IRFULL, "Parameter must be TRUE or FALSE (found " & _
                   DescribeValue(GetParam(PRM_IRFULL)) & ")."
            Exit Function
        End If

'------------------------------------------------------------------------------
' REGIME
'------------------------------------------------------------------------------
    'A blank regime means CRR; anything other than BCBS or CRR stops the run,
    'including an Excel error value, which is not read as blank (#194).
        pRegime = UTxt(GetParam(PRM_REGIME))
        If IsError(GetParam(PRM_REGIME)) Then
            LogMsg DIAG_PRM_REGIME, PRM_REGIME, SEV_ERROR, SH_PARAMS, PRM_REGIME, "Regime must be BCBS or CRR (found an error value)."
            Exit Function
        ElseIf Len(pRegime) = 0 Then
            pRegime = RG_CRR
            LogMsg DIAG_PRM_REGIME_DEFAULT, PRM_REGIME, SEV_WARN, SH_PARAMS, PRM_REGIME, "Regime missing - CRR assumed."
        ElseIf pRegime <> RG_BCBS And pRegime <> RG_CRR Then
            LogMsg DIAG_PRM_REGIME, PRM_REGIME, SEV_ERROR, SH_PARAMS, PRM_REGIME, "Regime must be BCBS or CRR."
            Exit Function
        End If
        pLamThrIR = NumParam(PRM_LAMIR, 0.001)
        pLamThrCO = NumParam(PRM_LAMCO, 0.1)
        ReadConvention

'------------------------------------------------------------------------------
' RANGES
'------------------------------------------------------------------------------
    'The ranges of the data validation on Params, checked again here because
    'validation does not stop pasted or VBA-written values (#147). A floor
    'of 1 would divide by zero in the multiplier; correlations that do not
    'form a correlation matrix would make the IR effective notional the
    'square root of a negative number.
        ParamInRange PRM_FLOOR, pFloor, 0#, 1#, False, False
        ParamInRange PRM_BDYEAR, pBDYear, 200#, 366#, True, True
        ParamInRange PRM_MINMAT, pMinMatBD, 0#, 250#, True, True
        ParamInRange PRM_SDFLOOR, pSDFloorBD, 0#, 250#, True, True
        ParamInRange PRM_MPOR_BIL, pMPORBil, 1#, 250#, True, True
        ParamInRange PRM_MPOR_CLR, pMPORClr, 1#, 250#, True, True
        ParamInRange PRM_MPOR_LARGE, pMPORLarge, 1#, 250#, True, True
        ParamInRange PRM_BASIS, pBasisF, 0#, 1#, True, False
        ParamInRange PRM_VOLF, pVolF, 0#, 10#, True, False
        ParamInRange PRM_RHO12, pRho12, 0#, 1#, True, False
        ParamInRange PRM_RHO23, pRho23, 0#, 1#, True, False
        ParamInRange PRM_RHO13, pRho13, 0#, 1#, True, False
        ParamInRange PRM_LAMIR, pLamThrIR, 0#, 0.1, True, False
        ParamInRange PRM_LAMCO, pLamThrCO, 0#, 1#, True, False
        If Not mParamError Then
            If 1# - pRho12 * pRho12 - pRho23 * pRho23 - pRho13 * pRho13 _
               + 2# * pRho12 * pRho23 * pRho13 < -0.000000000001 Then
                mParamError = True
                LogMsg DIAG_PRM_IR_CORRELATION, "", SEV_ERROR, SH_PARAMS, PRM_RHO12, "The IR bucket correlations " & PRM_RHO12 & ", " & _
                       PRM_RHO23 & " and " & PRM_RHO13 & " do not form a valid correlation matrix: " & _
                       "the IR effective notional would be undefined (CRE52.57)."
            End If
        End If
        If mParamError Then
            Exit Function
        End If
        LoadParams = True
        Exit Function

'------------------------------------------------------------------------------
' HANDLE ERROR
'------------------------------------------------------------------------------
Fail:
        LogMsg DIAG_PRM_READ, "", SEV_ERROR, SH_PARAMS, "", "Cannot read parameters: " & Err.Description

End Function


Private Sub ReadConvention()
'
'==============================================================================
'                               ReadConvention
'------------------------------------------------------------------------------
' PURPOSE
'   Read the day count of Params (#721): the numerator (ACTUAL, the only one
'   for the moment), the days of the conventional year that divide it and the
'   calendar that decides which days are counted, with its table of closing
'   days when the calendar uses one. NONE counts every calendar day and
'   ignores the table; WEEKENDS closes on Saturday and Sunday only, and
'   WEEKENDS+TABLE on the table's days too (#884). The defaults, a year of 365 days and the
'   calendar TABLE with an empty table, read every date as calendar days over
'   365, so a workbook that does not choose otherwise is read exactly as
'   before. A blank cell means the default.
'
' ERROR POLICY
'   A value that is not allowed, a TARGET calendar with a reporting date
'   before its first day (1 January 1999) and an entry of the table that is
'   not a date are logged as errors and set mParamError.
'
' STATE OWNERSHIP
'   Sets pYearBasis, pYearActual, mYearDays, pCalendar, pWeekdays,
'   pUseTarget, pWeekendMask (#892), pHolidays and mYearEnds.
'
' UPDATED
'   2026-12-08
'==============================================================================
'

    Dim RawValue   As Variant    'Raw parameter value
    Dim Candidate  As Double     'The year of the cell
    Dim Resolved   As Variant    'SACCR_WeekendMask of WeekendMask (#892)

        pYearBasis = DAYCOUNT_DEFAULT
        pYearActual = False
        Set mYearDays = New Collection
        pCalendar = CALENDAR_DEFAULT
        pWeekdays = False
        pUseTarget = False
        pWeekendMask = WEEKEND_DEFAULT
        pHolidays = Empty
        Set mYearEnds = New Collection

        RawValue = GetParam(PRM_DAYNUM)
        If IsError(RawValue) Then
            mParamError = True
            LogMsg DIAG_PRM_DAYCOUNT, PRM_DAYNUM, SEV_ERROR, SH_PARAMS, PRM_DAYNUM, "Day-count numerator must be " & _
                   DAYNUM_ACTUAL & " (found an error value)."
        ElseIf Len(Trim$(SafeStr(RawValue))) > 0 Then
            If StrComp(Trim$(SafeStr(RawValue)), DAYNUM_ACTUAL, vbTextCompare) <> 0 Then
                mParamError = True
                LogMsg DIAG_PRM_DAYCOUNT, PRM_DAYNUM, SEV_ERROR, SH_PARAMS, PRM_DAYNUM, "Day-count numerator must be " & _
                       DAYNUM_ACTUAL & " (found " & DescribeValue(RawValue) & ")."
            End If
        End If

        RawValue = GetParam(PRM_DAYCOUNT)
        If IsError(RawValue) Then
            mParamError = True
            LogMsg DIAG_PRM_DAYCOUNT, PRM_DAYCOUNT, SEV_ERROR, SH_PARAMS, PRM_DAYCOUNT, "Day-count convention must be " & _
                   DAYCOUNT_LIST & " (found an error value)."
        ElseIf StrComp(Trim$(SafeStr(RawValue)), DAYCOUNT_ACTUAL, vbTextCompare) = 0 Then
            pYearActual = True
        ElseIf Len(Trim$(SafeStr(RawValue))) > 0 Then
            If VarType(RawValue) <> vbBoolean And IsNum(RawValue) Then
                Candidate = CDbl(RawValue)
            End If
            If IsYearBasis(Candidate) Then
                pYearBasis = Candidate
            Else
                mParamError = True
                LogMsg DIAG_PRM_DAYCOUNT, PRM_DAYCOUNT, SEV_ERROR, SH_PARAMS, PRM_DAYCOUNT, "Day-count convention must be " & _
                       DAYCOUNT_LIST & " (found " & DescribeValue(RawValue) & ")."
            End If
        End If

        RawValue = GetParam(PRM_CALENDAR)
        If IsError(RawValue) Then
            mParamError = True
            LogMsg DIAG_PRM_CALENDAR, PRM_CALENDAR, SEV_ERROR, SH_PARAMS, PRM_CALENDAR, "Calendar must be " & _
                   CALENDAR_LIST & " (found an error value)."
        ElseIf Len(Trim$(SafeStr(RawValue))) > 0 Then
            pCalendar = UCase$(Trim$(SafeStr(RawValue)))
            If Not IsCalendar(pCalendar) Then
                mParamError = True
                LogMsg DIAG_PRM_CALENDAR, PRM_CALENDAR, SEV_ERROR, SH_PARAMS, PRM_CALENDAR, "Calendar must be " & _
                       CALENDAR_LIST & " (found " & DescribeValue(RawValue) & ")."
            End If
        End If

        RawValue = GetParam(PRM_WEEKEND)
        Resolved = SACCR_WeekendMask(RawValue)
        If IsError(RawValue) Or IsError(Resolved) Then
            mParamError = True
            LogMsg DIAG_PRM_WEEKEND, PRM_WEEKEND, SEV_ERROR, SH_PARAMS, PRM_WEEKEND, "Weekend mask must be a whole number " & _
                   "from 1 to 126 (Monday 1, Tuesday 2, Wednesday 4, Thursday 8, Friday 16, Saturday 32, Sunday 64; " & _
                   "96 = Saturday and Sunday) or day names such as SAT,SUN; a blank cell or 0 counts as 96 (found " & _
                   DescribeValue(RawValue) & ")."
        Else
            pWeekendMask = CLng(Resolved)
        End If

        LoadLimitLevels

        If mParamError Then
            Exit Sub
        End If
        pUseTarget = (pCalendar = CALENDAR_TARGET Or pCalendar = CALENDAR_BOTH)
        pWeekdays = pUseTarget Or pCalendar = CALENDAR_WEEKENDS Or pCalendar = CALENDAR_WEEKENDS_TABLE
        If pUseTarget And pAsOf < CDbl(DateSerial(1999, 1, 1)) Then
            mParamError = True
            LogMsg DIAG_PRM_CALENDAR, PRM_CALENDAR, SEV_ERROR, SH_PARAMS, PRM_CALENDAR, "The TARGET calendar starts on 1 January 1999 " & _
                   "and the reporting date is earlier: use the calendar " & CALENDAR_TABLE & ", " & CALENDAR_WEEKENDS & _
                   " or " & CALENDAR_NONE & "."
            Exit Sub
        End If
        If CalendarUsesTable(pCalendar) Then
            LoadHolidays
        End If

End Sub


Private Function IsCalendar( _
    ByVal Code As String) _
    As Boolean
'
'==============================================================================
'                                 IsCalendar
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a code in upper case is one of the calendars that Calendar
'   allows (#721, #884): NONE, TABLE, TARGET, TARGET+TABLE, WEEKENDS,
'   WEEKENDS+TABLE.
'
' UPDATED
'   2026-12-01
'==============================================================================
'
        Select Case Code
            Case CALENDAR_NONE, CALENDAR_TABLE, CALENDAR_TARGET, CALENDAR_BOTH, CALENDAR_WEEKENDS, _
                 CALENDAR_WEEKENDS_TABLE
                IsCalendar = True
            Case Else
                IsCalendar = False
        End Select

End Function

Public Function CalendarUsesTable( _
    ByVal Code As String) _
    As Boolean
'
'==============================================================================
'                              CalendarUsesTable
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a calendar, as a code in upper case, reads the table of
'   closing days on Params (#884).
'
' WHY THIS EXISTS
'   ReadConvention loads the table and HolidayTableText describes it for
'   the evidence only when the calendar reads it: one rule for both.
'
' INPUTS
'   Code
'     The calendar, as CalendarText gives it
'
' RETURNS
'   True for TABLE, TARGET+TABLE and WEEKENDS+TABLE; False for NONE, TARGET,
'   WEEKENDS and any other code.
'
' BEHAVIOR
'   Compares the code with the three calendars that read the table.
'
' ERROR POLICY
'   None: an unknown code reads no table.
'
' DEPENDENCIES
'   The CALENDAR_ constants of CORE_Config.
'
' NOTES
'   NONE, TARGET and WEEKENDS ignore the table whatever it holds.
'
' UPDATED
'   2026-12-01
'==============================================================================
'
        Select Case Code
            Case CALENDAR_TABLE, CALENDAR_BOTH, CALENDAR_WEEKENDS_TABLE
                CalendarUsesTable = True
            Case Else
                CalendarUsesTable = False
        End Select

End Function


Private Function IsYearBasis( _
    ByVal Candidate As Double) _
    As Boolean
'
'==============================================================================
'                                IsYearBasis
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a number is one of the days of the conventional year that
'   YearConvention allows (#721): 366, 365, 364, 360, 252, 250.
'
' UPDATED
'   2026-11-21
'==============================================================================
'
        Select Case Candidate
            Case 366#, 365#, 364#, 360#, 252#, 250#
                IsYearBasis = True
        End Select

End Function


Private Sub LoadHolidays()
'
'==============================================================================
'                                LoadHolidays
'------------------------------------------------------------------------------
' PURPOSE
'   Read the closing days of the table on Params (#721): the cells below its
'   header, HOLIDAY_ROWS of them, in its first column. A blank cell is
'   skipped; a date (a number, a date or text in the form yyyy-mm-dd) from 1
'   March 1900 is kept; anything else is an error. Only the days that were
'   found are kept, in pHolidays.
'
' ERROR POLICY
'   An entry that is not a date is logged with its row and sets mParamError.
'
' UPDATED
'   2026-11-20
'==============================================================================
'

    Dim ParamsSheet   As Worksheet    'Params
    Dim HeaderRow     As Long         'Header row of the table
    Dim Column        As Long         'Its first column
    Dim Entries       As Variant      'The cells below the header
    Dim Found()       As Double       'The closing days found
    Dim FoundCount    As Long         'How many
    Dim Serial        As Double       'One entry as a serial number
    Dim r             As Long         'Entry

        Set ParamsSheet = GetSheet(SH_PARAMS)
        HeaderRow = NamedRow(NM_HOLIDAY_TABLE)
        Column = NamedTableCol(NM_HOLIDAY_TABLE)
        Entries = TableRange(ParamsSheet, HeaderRow + 1, Column, HeaderRow + HOLIDAY_ROWS, Column).Value2
        ReDim Found(1 To HOLIDAY_ROWS)
        For r = 1 To HOLIDAY_ROWS
            If IsError(Entries(r, 1)) Then
                mParamError = True
                LogMsg DIAG_PRM_HOLIDAY, NM_HOLIDAY_TABLE, SEV_ERROR, SH_PARAMS, NM_HOLIDAY_TABLE, "Closing day on row " & _
                       (HeaderRow + r) & " is an error value.", HeaderRow + r
            ElseIf Not IsBlankCell(Entries(r, 1)) Then
                Serial = ToSerial(Entries(r, 1))
                If Serial < 61# Then
                    mParamError = True
                    LogMsg DIAG_PRM_HOLIDAY, NM_HOLIDAY_TABLE, SEV_ERROR, SH_PARAMS, NM_HOLIDAY_TABLE, "Closing day on row " & _
                           (HeaderRow + r) & " is not a date from 1 March 1900 (found " & DescribeValue(Entries(r, 1)) & ").", HeaderRow + r
                Else
                    FoundCount = FoundCount + 1
                    Found(FoundCount) = Int(Serial)
                End If
            End If
        Next r
        If FoundCount > 0 And Not mParamError Then
            SortDistinct Found, FoundCount
            ReDim Preserve Found(1 To FoundCount)
            pHolidays = Found
        End If

End Sub


Private Sub SortDistinct( _
    ByRef Days() As Double, _
    ByRef Count As Long)
'
'==============================================================================
'                                SortDistinct
'------------------------------------------------------------------------------
' PURPOSE
'   Put the first Count closing days in ascending order and keep each one
'   once; Count becomes the number kept (#721).
'
' UPDATED
'   2026-11-21
'==============================================================================
'

    Dim i       As Long      'Day being placed
    Dim j       As Long      'Position it moves to
    Dim Held    As Double    'The day being placed
    Dim Kept    As Long      'Days kept

        For i = 2 To Count
            Held = Days(i)
            j = i - 1
            Do While j >= 1
                If Days(j) <= Held Then Exit Do
                Days(j + 1) = Days(j)
                j = j - 1
            Loop
            Days(j + 1) = Held
        Next i
        Kept = 0
        For i = 1 To Count
            If Kept = 0 Then
                Kept = 1
                Days(1) = Days(i)
            ElseIf Days(i) <> Days(Kept) Then
                Kept = Kept + 1
                Days(Kept) = Days(i)
            End If
        Next i
        Count = Kept

End Sub


Private Function YearsTo( _
    ByVal Target As Double) _
    As Double
'
'==============================================================================
'                                  YearsTo
'------------------------------------------------------------------------------
' PURPOSE
'   Years from the reporting date to a date (#721): the ACTUAL days after the
'   reporting date, up to and including the date, over the days of the
'   conventional year. The calendar decides which days are counted: with
'   TARGET, TARGET+TABLE, WEEKENDS or WEEKENDS+TABLE the business days
'   (SACCR_BusinessDays); with TABLE every day except those of the table, so
'   calendar days while the table is empty; with NONE every day (#884). A date that is not after the reporting date takes the calendar-day
'   measure whatever the calendar: it is zero or negative, and only the checks
'   for a matured or expired trade and the floor of S read it. With
'   YearConvention ACTUAL each calendar year is divided by its own days
'   (ActualYearsTo, #885).
'
' UPDATED
'   2026-12-01
'==============================================================================
'

    Dim Days   As Double    'Days counted

        If pYearActual Then
            YearsTo = ActualYearsTo(Target)
            Exit Function
        End If
        If Target <= pAsOf Then
            Days = Target - pAsOf
        Else
            Days = CountedTo(Target)
        End If
        YearsTo = Days / pYearBasis

End Function


Private Function CountedTo( _
    ByVal Target As Double) _
    As Double
'
'==============================================================================
'                                 CountedTo
'------------------------------------------------------------------------------
' PURPOSE
'   The days the calendar counts in (reporting date, Target] (#721, #884):
'   business days on a calendar that closes on weekends, otherwise every day
'   less those of the table; 0 for a date that is not after the reporting
'   date.
'
' UPDATED
'   2026-12-01
'==============================================================================
'
        If Target <= pAsOf Then
            CountedTo = 0#
        ElseIf pWeekdays Then
            CountedTo = BusinessDaysTo(Target)
        Else
            CountedTo = (Target - pAsOf) - ClosedDaysTo(Target)
        End If

End Function


Private Function ActualYearsTo( _
    ByVal Target As Double) _
    As Double
'
'==============================================================================
'                               ActualYearsTo
'------------------------------------------------------------------------------
' PURPOSE
'   Years from the reporting date to a date with YearConvention ACTUAL, the
'   ACT/ACT ISDA convention (#885): the days counted in each calendar year,
'   over the days counted in that whole year, summed. Both are counted on the
'   calendar, so NONE or an empty TABLE give 365 or 366 days a year and
'   exactly ISDA, and a business-day calendar its business days of the year.
'   The years are split on 1 January, as ISDA does: it counts the first day
'   and not the last, the engine the last and not the first, so the days of
'   (Date, 1 January] are those of [Date, 1 January) one day later. A year
'   wholly inside the period is 1. A date that is not after the reporting
'   date takes calendar days over 365 or 366, as YearsTo does on the other
'   conventions.
'
' UPDATED
'   2026-12-01
'==============================================================================
'

    Dim FirstYear   As Long      'Year of the reporting date
    Dim LastYear    As Long      'Year of the date
    Dim YearStart   As Double    '1 January of the year of the date

        If Target <= pAsOf Then
            ActualYearsTo = -CalendarYears(Target, pAsOf)
            Exit Function
        End If
        FirstYear = Year(pAsOf)
        LastYear = Year(Target)
        If LastYear = FirstYear Then
            ActualYearsTo = CountedTo(Target) / YearDays(FirstYear)
        Else
            YearStart = CDbl(DateSerial(LastYear, 1, 1))
            ActualYearsTo = CountedTo(CDbl(DateSerial(FirstYear + 1, 1, 1))) / YearDays(FirstYear) + _
                            (LastYear - FirstYear - 1) + _
                            (CountedTo(Target) - CountedTo(YearStart)) / YearDays(LastYear)
        End If

End Function


Private Function CalendarYears( _
    ByVal FromDate As Double, _
    ByVal ToDate As Double) _
    As Double
'
'==============================================================================
'                               CalendarYears
'------------------------------------------------------------------------------
' PURPOSE
'   The calendar days from FromDate to ToDate, FromDate not after ToDate,
'   each over the days of its calendar year, 365 or 366, the years split on
'   1 January: ACT/ACT ISDA on calendar days (#885).
'
' UPDATED
'   2026-12-01
'==============================================================================
'

    Dim FirstYear   As Long    'Year of FromDate
    Dim LastYear    As Long    'Year of ToDate

        FirstYear = Year(FromDate)
        LastYear = Year(ToDate)
        If LastYear = FirstYear Then
            CalendarYears = (ToDate - FromDate) / YearLength(FirstYear)
        Else
            CalendarYears = (CDbl(DateSerial(FirstYear + 1, 1, 1)) - FromDate) / YearLength(FirstYear) + _
                            (LastYear - FirstYear - 1) + _
                            (ToDate - CDbl(DateSerial(LastYear, 1, 1))) / YearLength(LastYear)
        End If

End Function


Private Function YearLength( _
    ByVal Yr As Long) _
    As Double
'
'==============================================================================
'                                 YearLength
'------------------------------------------------------------------------------
' PURPOSE
'   The days of a calendar year: 366 in a leap year, else 365 (#885).
'
' UPDATED
'   2026-12-01
'==============================================================================
'
        YearLength = CDbl(DateSerial(Yr + 1, 1, 1)) - CDbl(DateSerial(Yr, 1, 1))

End Function


Private Function YearDays( _
    ByVal Yr As Long) _
    As Double
'
'==============================================================================
'                                  YearDays
'------------------------------------------------------------------------------
' PURPOSE
'   The days the calendar counts in the whole calendar year Yr, the
'   denominator of YearConvention ACTUAL (#885), kept by year for the run:
'   the days of (1 January, 1 January of the next year], split as
'   ActualYearsTo splits the period. Business days on a calendar that closes
'   on weekends, otherwise 365 or 366 less the table's days in it.
'
' ERROR POLICY
'   A year with no counted day raises, as it would divide by zero; an error
'   value of SACCR_BusinessDays raises through FormulaNumber.
'
' UPDATED
'   2026-12-01
'==============================================================================
'

    Const PROC_NAME   As String = "CORE_Engine.YearDays"

    Dim Cached   As Variant    'The kept count; Empty when there is none
    Dim Count    As Double     'Days counted in the year
    Dim i        As Long       'Closing day of the table

        On Error Resume Next
        Cached = mYearDays(CStr(Yr))
        On Error GoTo 0
        If Not IsEmpty(Cached) Then
            YearDays = CDbl(Cached)
            Exit Function
        End If
        If pWeekdays Then
            Count = FormulaNumber(SACCR_BusinessDays(CDbl(DateSerial(Yr, 1, 1)), CDbl(DateSerial(Yr + 1, 1, 1)), _
                                  pHolidays, pUseTarget, pWeekendMask), "SACCR_BusinessDays")
        Else
            Count = YearLength(Yr)
            If Not IsEmpty(pHolidays) Then
                For i = LBound(pHolidays) To UBound(pHolidays)
                    If pHolidays(i) > CDbl(DateSerial(Yr, 1, 1)) And pHolidays(i) <= CDbl(DateSerial(Yr + 1, 1, 1)) Then
                        Count = Count - 1#
                    End If
                Next i
            End If
        End If
        If Count <= 0# Then
            Err.Raise vbObjectError + 885, PROC_NAME, "The calendar counts no day in " & Yr & ": ACTUAL cannot divide by it."
        End If
        mYearDays.Add Count, CStr(Yr)
        YearDays = Count

End Function


Private Function ClosedDaysTo( _
    ByVal Target As Double) _
    As Double
'
'==============================================================================
'                                ClosedDaysTo
'------------------------------------------------------------------------------
' PURPOSE
'   The days of the table of closing days in (reporting date, Target]: the
'   calendar TABLE does not count them (#721). pHolidays is sorted and holds
'   each day once.
'
' UPDATED
'   2026-11-21
'==============================================================================
'

    Dim i   As Long    'Closing day

        If IsEmpty(pHolidays) Then
            Exit Function
        End If
        For i = LBound(pHolidays) To UBound(pHolidays)
            If pHolidays(i) > Target Then Exit For
            If pHolidays(i) > pAsOf Then ClosedDaysTo = ClosedDaysTo + 1#
        Next i

End Function

Private Function BusinessDaysTo( _
    ByVal Target As Double) _
    As Double
'
'------------------------------------------------------------------------------
'                        COUNT BUSINESS DAYS TO A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the business days in (reporting date, Target] on the run's
'   calendar, as SACCR_BusinessDays counts them
'
' WHY THIS EXISTS
'   YearsTo reads up to four dates per trade on a business-day convention
'   (#721). Counting each date from the calendar's rules redid a year of
'   closing days and read the whole table on every call; the list of closing
'   days, built once, answers in two searches (#771)
'
' INPUTS
'   Target
'     The date, after the reporting date, as a serial number
'
' RETURNS
'   The business days, a whole number
'
' BEHAVIOR
'   - Both dates in the window, 1 January 1999 to 31 December 2100: the
'     weekdays between them less the closing weekdays between them, on the
'     list LoadClosingDays loads once per run
'   - Otherwise: the whole years before the year of Target from the run's
'     cache of year ends, and the rest of that year by one call of
'     SACCR_BusinessDays
'
' ERROR POLICY
'   An error value of SACCR_BusinessDays raises through FormulaNumber
'
' DEPENDENCIES
'   LoadClosingDays, ListBusinessDays, YearEndCount, SACCR_BusinessDays,
'   FormulaNumber
'
' NOTES
'   ReadConvention starts every run with a new mYearEnds: a run has loaded
'   the list once mClosingRun is its mYearEnds. The caller uses this count
'   only on a calendar that closes on weekends (pWeekdays); without the
'   TARGET rule (WEEKENDS, WEEKENDS+TABLE, #884) the count is one call of
'   SACCR_BusinessDays, which then reads only the table
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME   As String = "CORE_Engine.BusinessDaysTo"

    Dim TargetYear   As Long    'Year of the date

'------------------------------------------------------------------------------
' COUNT WITHOUT THE TARGET RULE
'------------------------------------------------------------------------------
    'WEEKENDS and WEEKENDS+TABLE: the weekdays less the table's, in one call
    'that reads only the table (#884)
        If Not pUseTarget Then
            BusinessDaysTo = FormulaNumber(SACCR_BusinessDays(pAsOf, Target, pHolidays, False, pWeekendMask), _
                "SACCR_BusinessDays")
            Exit Function
        End If

'------------------------------------------------------------------------------
' COUNT INSIDE THE WINDOW
'------------------------------------------------------------------------------
    'Count on the list of closing days, loaded once per run
        If pAsOf >= BD_WINDOW_FIRST And Target < BD_WINDOW_LAST + 1 Then
            If Not mClosingRun Is mYearEnds Then
                LoadClosingDays pHolidays, pWeekendMask
                Set mClosingRun = mYearEnds
            End If
            BusinessDaysTo = ListBusinessDays(CLng(Int(pAsOf)), CLng(Int(Target)))
            Exit Function
        End If

'------------------------------------------------------------------------------
' COUNT OUTSIDE THE WINDOW
'------------------------------------------------------------------------------
    'The whole years from the cache of year ends, the rest by one call
        TargetYear = Year(Target)
        If TargetYear = Year(pAsOf) Then
            BusinessDaysTo = FormulaNumber(SACCR_BusinessDays(pAsOf, Target, pHolidays, pUseTarget, pWeekendMask), _
                "SACCR_BusinessDays")
        Else
            BusinessDaysTo = YearEndCount(TargetYear - 1) + _
                FormulaNumber(SACCR_BusinessDays(CDbl(DateSerial(TargetYear - 1, 12, 31)), Target, _
                pHolidays, pUseTarget, pWeekendMask), "SACCR_BusinessDays")
        End If

End Function

Public Function WindowBusinessDays( _
    ByVal StartDate As Double, _
    ByVal EndDate As Double, _
    ByVal Holidays As Variant, _
    Optional ByVal WeekendMask As Long = WEEKEND_DEFAULT) _
    As Variant
'
'------------------------------------------------------------------------------
'                   COUNT BUSINESS DAYS ON THE CLOSING LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the business days in (StartDate, EndDate] on the TARGET calendar
'   and a table of closing days, counted on the list the engine builds
'
' WHY THIS EXISTS
'   The engine counts business days on its own list of closing days (#771),
'   which must agree with SACCR_BusinessDays on every day; TEST_Formulas
'   compares the two through this function
'
' INPUTS
'   StartDate
'     The day before the first day counted, as a serial number
'
'   EndDate
'     The last day counted, not before StartDate
'
'   Holidays
'     The table of closing days: a one-dimensional array of serial numbers,
'     as pHolidays, or Empty
'
' RETURNS
'   The business days as a Double; Empty when either date is outside the
'   window, 1 January 1999 to 31 December 2100, or EndDate is before
'   StartDate
'
' BEHAVIOR
'   Loads the list for Holidays (LoadClosingDays) and counts on it
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LoadClosingDays, ListBusinessDays
'
' NOTES
'   Loading for another table replaces the run's list; the next run loads
'   its own again, as every run does
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave a date outside the window, or a reversed interval, uncounted
        If StartDate < BD_WINDOW_FIRST Or EndDate >= BD_WINDOW_LAST + 1 Or EndDate < StartDate Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count on the list of the table
        LoadClosingDays Holidays, WeekendMask
        Set mClosingRun = Nothing
        WindowBusinessDays = CDbl(ListBusinessDays(CLng(Int(StartDate)), CLng(Int(EndDate))))

End Function

Private Function ListBusinessDays( _
    ByVal FirstDay As Long, _
    ByVal LastDay As Long) _
    As Long
'
'------------------------------------------------------------------------------
'                       COUNT BUSINESS DAYS ON THE LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the business days in (FirstDay, LastDay]: the weekdays less the
'   closing weekdays of the list loaded last
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Weekdays less closing weekdays, both counted up to each end
        ListBusinessDays = (WeekdaysThrough(LastDay, mClosingMask) - WeekdaysThrough(FirstDay, mClosingMask)) - _
            (ClosingThrough(LastDay) - ClosingThrough(FirstDay))

End Function

Private Function WeekdaysThrough( _
    ByVal Serial As Long, _
    ByVal Mask As Long) _
    As Long
'
'------------------------------------------------------------------------------
'                          COUNT WEEKDAYS UP TO A DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Mondays to Fridays from a fixed Monday up to and including
'   Serial, the count SACCR_BusinessDays starts from
'
' NOTES
'   Serial 2 is a Monday in the 1900 date system; dates of the window are
'   far after it, so Mod and \ see only positive numbers
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Offset   As Long    'Days from the Monday that day 0 stands for
    Dim OpenDays As Long    'Open days of a whole week
    Dim Part     As Long    'Open days of the week begun, up to the date
    Dim DayIndex As Long    'Day of the week, 0 for Monday

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The open days of each whole week, and those of the week begun (#892)
        Offset = Serial - 2
        For DayIndex = 0 To 6
            If (Mask And (2 ^ DayIndex)) = 0 Then
                OpenDays = OpenDays + 1
                If DayIndex <= Offset Mod 7 Then Part = Part + 1
            End If
        Next DayIndex
        WeekdaysThrough = OpenDays * (Offset \ 7) + Part

End Function

Private Function ClosingThrough( _
    ByVal Serial As Long) _
    As Long
'
'------------------------------------------------------------------------------
'                        COUNT CLOSING DAYS UP TO A DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the closing weekdays of the list loaded last that are not after
'   Serial, by binary search
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Low    As Long    'Entries known not after Serial
    Dim High   As Long    'Entries that may be not after Serial
    Dim Probe  As Long    'Entry tried

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Keep Low entries not after Serial and the entries after High after it
        Low = 0
        High = mClosingCount
        Do While Low < High
            Probe = (Low + High + 1) \ 2
            If mClosingDays(Probe) <= Serial Then
                Low = Probe
            Else
                High = Probe - 1
            End If
        Loop
        ClosingThrough = Low

End Function

Private Sub LoadClosingDays( _
    ByVal Holidays As Variant, _
    ByVal Mask As Long)
'
'------------------------------------------------------------------------------
'                        LOAD THE LIST OF CLOSING DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the sorted list of the closing weekdays of the window for a table
'   of closing days, unless the list was last built for the same table
'
' WHY THIS EXISTS
'   The business days between two dates are their weekdays less the closing
'   weekdays between them; with the closing weekdays sorted, each count is
'   two binary searches (#771)
'
' INPUTS
'   Holidays
'     The table of closing days: a one-dimensional array of serial numbers,
'     in any order, or Empty
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - The TARGET closing days of 1999 to 2100, in date order
'   - The days of the table inside the window, whole, sorted
'   - Both merged, weekends and repeats left out: a day is closed once,
'     as SACCR_BusinessDays takes it off once
'
' ERROR POLICY
'   None: an entry of the table that is not a number is left out, as
'   SACCR_BusinessDays leaves out an empty one; the engine reads only
'   numbers into pHolidays
'
' DEPENDENCIES
'   HolidayKey, TargetEaster
'
' NOTES
'   About 600 TARGET days; the build takes well under a second and runs
'   again only when the table changes
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME   As String = "CORE_Engine.LoadClosingDays"

    Dim Key          As String    'HolidayKey of the table
    Dim TargetDays() As Long      'TARGET closing days, in date order
    Dim TargetCount  As Long      'Entries of Target
    Dim TableDays()  As Long      'Days of the table inside the window, sorted
    Dim TableCount   As Long      'Entries of Table
    Dim Merged()     As Long      'Closing weekdays, sorted, each once
    Dim MergedCount  As Long      'Entries of Merged
    Dim Easter       As Long      'Easter Sunday of the year
    Dim Yr           As Long      'Year
    Dim Item         As Variant   'Entry of the table
    Dim Closing      As Long      'Day being placed or merged
    Dim TargetIndex  As Long      'Next entry of Target to merge
    Dim TableIndex   As Long      'Next entry of Table to merge
    Dim Position     As Long      'Place of the day in TableDays

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Keep a list already built for the same table
        Key = HolidayKey(Holidays) & "|" & Mask
        If mClosingBuilt And Key = mClosingKey Then Exit Sub

'------------------------------------------------------------------------------
' COLLECT THE TARGET DAYS
'------------------------------------------------------------------------------
    'Each year's closing days, in date order: Easter falls from 22 March to
    '25 April, so Good Friday and Easter Monday come between 1 January and
    '1 May
        ReDim TargetDays(1 To 7 * (2100 - BD_TARGET_FIRST_YEAR + 1))
        For Yr = BD_TARGET_FIRST_YEAR To 2100
            TargetCount = TargetCount + 1
            TargetDays(TargetCount) = CLng(DateSerial(Yr, 1, 1))
            If Yr >= BD_TARGET_FULL_YEAR Then
                Easter = TargetEaster(Yr)
                TargetDays(TargetCount + 1) = Easter - 2
                TargetDays(TargetCount + 2) = Easter + 1
                TargetDays(TargetCount + 3) = CLng(DateSerial(Yr, 5, 1))
                TargetCount = TargetCount + 3
            End If
            TargetCount = TargetCount + 1
            TargetDays(TargetCount) = CLng(DateSerial(Yr, 12, 25))
            If Yr >= BD_TARGET_FULL_YEAR Then
                TargetCount = TargetCount + 1
                TargetDays(TargetCount) = CLng(DateSerial(Yr, 12, 26))
            End If
            If Yr = 1999 Or Yr = 2001 Then
                TargetCount = TargetCount + 1
                TargetDays(TargetCount) = CLng(DateSerial(Yr, 12, 31))
            End If
        Next Yr

'------------------------------------------------------------------------------
' COLLECT THE TABLE DAYS
'------------------------------------------------------------------------------
    'The whole days of the window, placed in order as they come
        If HolidayKey(Holidays) <> "-" Then
            ReDim TableDays(1 To UBound(Holidays) - LBound(Holidays) + 1)
            For Each Item In Holidays
                If IsNum(Item) Then
                    If Item >= BD_WINDOW_FIRST And Item < BD_WINDOW_LAST + 1 Then
                        Closing = CLng(Int(Item))
                        Position = TableCount
                        Do While Position > 0
                            If TableDays(Position) <= Closing Then Exit Do
                            TableDays(Position + 1) = TableDays(Position)
                            Position = Position - 1
                        Loop
                        TableDays(Position + 1) = Closing
                        TableCount = TableCount + 1
                    End If
                End If
            Next Item
        End If

'------------------------------------------------------------------------------
' MERGE
'------------------------------------------------------------------------------
    'Take the earlier day of the two lists; keep a weekday not kept yet
        ReDim Merged(1 To TargetCount + TableCount + 1)
        TargetIndex = 1
        TableIndex = 1
        Do While TargetIndex <= TargetCount Or TableIndex <= TableCount
            If TableIndex > TableCount Then
                Closing = TargetDays(TargetIndex)
                TargetIndex = TargetIndex + 1
            ElseIf TargetIndex > TargetCount Then
                Closing = TableDays(TableIndex)
                TableIndex = TableIndex + 1
            ElseIf TargetDays(TargetIndex) <= TableDays(TableIndex) Then
                Closing = TargetDays(TargetIndex)
                TargetIndex = TargetIndex + 1
            Else
                Closing = TableDays(TableIndex)
                TableIndex = TableIndex + 1
            End If
            If (Mask And (2 ^ ((Closing - 2) Mod 7))) = 0 Then
                If MergedCount = 0 Then
                    MergedCount = 1
                    Merged(MergedCount) = Closing
                ElseIf Merged(MergedCount) <> Closing Then
                    MergedCount = MergedCount + 1
                    Merged(MergedCount) = Closing
                End If
            End If
        Loop

'------------------------------------------------------------------------------
' STORE THE LIST
'------------------------------------------------------------------------------
    'Keep the list and the table it was built for
        mClosingDays = Merged
        mClosingCount = MergedCount
        mClosingKey = Key
        mClosingMask = Mask
        mClosingBuilt = True

End Sub

Private Function HolidayKey( _
    ByVal Holidays As Variant) _
    As String
'
'------------------------------------------------------------------------------
'                       DESCRIBE A TABLE OF CLOSING DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a text that names a table of closing days, its numbers in order,
'   so that LoadClosingDays can tell the same table from another
'
' WHY THIS EXISTS
'   The list of closing days is kept while the table stays the same; the
'   table is an array, compared through this text
'
' INPUTS
'   Holidays
'     The table of closing days: a one-dimensional array, or Empty
'
' RETURNS
'   The entries joined by commas, an entry that is not a number by its
'   type; "-" for Empty or an empty array
'
' BEHAVIOR
'   Writes each entry in the order of the array
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsNum
'
' NOTES
'   The engine's table is sorted and holds each day once, so the same table
'   gives the same text
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME   As String = "CORE_Engine.HolidayKey"

    Dim Parts()   As String     'Text of each entry
    Dim Count     As Long       'Entries written
    Dim Item      As Variant    'Entry of the table

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'No table
        HolidayKey = "-"
        If Not IsArray(Holidays) Then Exit Function
        If UBound(Holidays) < LBound(Holidays) Then Exit Function
    'Every entry, numbers as numbers and the rest by type
        ReDim Parts(1 To UBound(Holidays) - LBound(Holidays) + 1)
        For Each Item In Holidays
            Count = Count + 1
            If IsNum(Item) Then
                Parts(Count) = CStr(CDbl(Item))
            Else
                Parts(Count) = "?" & TypeName(Item)
            End If
        Next Item
        HolidayKey = Join(Parts, ",")

End Function

Private Function TargetEaster( _
    ByVal Yr As Long) _
    As Long
'
'------------------------------------------------------------------------------
'                              FIND EASTER SUNDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Easter Sunday of a year of the Gregorian calendar as a serial
'   number, by the anonymous Gregorian algorithm SACCR_BusinessDays uses
'
' WHY THIS EXISTS
'   Good Friday and Easter Monday are TARGET closing days from 2000; the
'   list of closing days needs them for every year of its window
'
' INPUTS
'   Yr
'     The year, 1999 to 2100 in the window
'
' RETURNS
'   Easter Sunday as a serial number
'
' BEHAVIOR
'   The steps of the algorithm, each named; the same arithmetic as
'   BDEasterSunday of SACCR_Formulas
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   TEST_Formulas compares the engine's business days with
'   SACCR_BusinessDays on every day of the window, Easter included
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME   As String = "CORE_Engine.TargetEaster"

    Dim Golden       As Long    'Year in the 19-year cycle
    Dim Century      As Long    'Century
    Dim YearInCent   As Long    'Year in the century
    Dim LeapSkip     As Long    'Century leap years left out
    Dim CentMod      As Long    'Century modulo 4
    Dim MoonFix      As Long    'Correction of the moon's orbit
    Dim MoonShift    As Long    'Century correction of the full moon
    Dim Epact        As Long    'Days from 21 March to the full moon
    Dim YearLeap     As Long    'Leap years of the century so far
    Dim YearMod      As Long    'Year in the century modulo 4
    Dim ToSunday     As Long    'Days from the full moon to Sunday
    Dim Correction   As Long    'Correction for late full moons
    Dim MonthDay     As Long    'Month and day in one number

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The steps of the algorithm, named
        Golden = Yr Mod 19
        Century = Yr \ 100
        YearInCent = Yr Mod 100
        LeapSkip = Century \ 4
        CentMod = Century Mod 4
        MoonFix = (Century + 8) \ 25
        MoonShift = (Century - MoonFix + 1) \ 3
        Epact = (19 * Golden + Century - LeapSkip - MoonShift + 15) Mod 30
        YearLeap = YearInCent \ 4
        YearMod = YearInCent Mod 4
        ToSunday = (32 + 2 * CentMod + 2 * YearLeap - Epact - YearMod) Mod 7
        Correction = (Golden + 11 * Epact + 22 * ToSunday) \ 451
        MonthDay = Epact + ToSunday - 7 * Correction + 114
        TargetEaster = CLng(DateSerial(Yr, MonthDay \ 31, (MonthDay Mod 31) + 1))

End Function


Private Function YearEndCount( _
    ByVal LastYear As Long) _
    As Double
'
'==============================================================================
'                              YearEndCount
'------------------------------------------------------------------------------
' PURPOSE
'   The business days in (reporting date, 31 December of LastYear], built
'   from the years after the year of the reporting date and kept by year.
'   LastYear is not before the year of the reporting date.
'
' UPDATED
'   2026-11-20
'==============================================================================
'

    Dim Cached      As Variant    'The kept count; Empty when there is none
    Dim Count       As Double     'Business days up to the end of the year
    Dim FirstYear   As Long       'Year of the reporting date
    Dim y           As Long       'Year

        On Error Resume Next
        Cached = mYearEnds(CStr(LastYear))
        On Error GoTo 0
        If Not IsEmpty(Cached) Then
            YearEndCount = CDbl(Cached)
            Exit Function
        End If
        FirstYear = Year(pAsOf)
        Count = FormulaNumber(SACCR_BusinessDays(pAsOf, CDbl(DateSerial(FirstYear, 12, 31)), pHolidays, pUseTarget, _
                              pWeekendMask), "SACCR_BusinessDays")
        KeepYearEnd FirstYear, Count
        For y = FirstYear + 1 To LastYear
            Count = Count + FormulaNumber(SACCR_BusinessDays(CDbl(DateSerial(y - 1, 12, 31)), CDbl(DateSerial(y, 12, 31)), _
                                                            pHolidays, pUseTarget, pWeekendMask), "SACCR_BusinessDays")
            KeepYearEnd y, Count
        Next y
        YearEndCount = Count

End Function


Private Sub KeepYearEnd( _
    ByVal Yr As Long, _
    ByVal Count As Double)
'
'==============================================================================
'                                KeepYearEnd
'------------------------------------------------------------------------------
' PURPOSE
'   Keep the business days up to the end of a year, once.
'
' ERROR POLICY
'   Contains the expected error of adding a key the Collection already has.
'
' UPDATED
'   2026-11-20
'==============================================================================
'
        On Error Resume Next
        mYearEnds.Add Count, CStr(Yr)
        Err.Clear

End Sub


Private Function LoadSFTable() As Boolean
'
'==============================================================================
'                                 LoadSFTable
'------------------------------------------------------------------------------
' PURPOSE
'   Read the supervisory-factor table on Params: the rows below the SF_Key
'   header, down to the first blank key.
'
' RETURNS
'   True when at least one row was read. False, with an error logged, when
'   the header is missing, the table is empty, a value is not a number, a
'   factor or correlation is outside 0 to 1 or a volatility outside 0 to 5
'   (#147), a key is listed twice with different values, or a row with a
'   factor lies below the first blank key and would not be read (#35).
'
' STATE OWNERSHIP
'   Fills mSF, mSFCount and mSFIndex. A key listed twice with the same
'   values is warned about and the first row kept. "BOTH" in the Regimes
'   column is stored as blank.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParamsSheet       As Worksheet       'Params sheet
    Dim r                 As Long            'Row being read
    Dim HeaderRow         As Long            'Header row of the table
    Dim KeyColumn         As Long            'Table column of the keys
    Dim RowKey            As String          'Key of the row, upper case
    Dim TableInvalid      As Boolean         'Some row is unusable or conflicts
    Dim RowInvalid        As Boolean         'This row has a value that is not a number
    Dim FactorRow         As tSupervisory    'This row
    Dim EarlierPosition   As Long            'Position of an earlier row with the key; 0 if none
    Dim LastRow           As Long            'Last row searched for rows after the end
    Dim FXHeaderRow       As Long            'Header row of the FX table; 0 if absent

'------------------------------------------------------------------------------
' FIND THE TABLE
'------------------------------------------------------------------------------
        Set ParamsSheet = GetSheet(SH_PARAMS)
        HeaderRow = NamedRow(NM_SF_TABLE)
        KeyColumn = NamedTableCol(NM_SF_TABLE)
        If HeaderRow = 0 Then
            LogMsg DIAG_SF_TABLE, "", SEV_ERROR, SH_PARAMS, HDR_SF, "Supervisory factor table not found (workbook name '" & _
                   NM_SF_TABLE & "')."
            Exit Function
        End If

'------------------------------------------------------------------------------
' READ ROWS
'------------------------------------------------------------------------------
    'Columns: 1 key, 2 asset class, 3 category, 4 factor, 5 correlation,
    '6 option volatility, 7 commodity hedging set, 8 regimes.
        r = HeaderRow + 1
        Do While Not IsBlankCell(TableCell(ParamsSheet, r, KeyColumn).Value)
            RowKey = UTxt(TableCell(ParamsSheet, r, KeyColumn).Value)
            FactorRow.Key = RowKey
            FactorRow.AssetClass = UTxt(TableCell(ParamsSheet, r, KeyColumn + 1).Value2)
            FactorRow.Category = UTxt(TableCell(ParamsSheet, r, KeyColumn + 2).Value2)
            RowInvalid = Not TryDbl(TableCell(ParamsSheet, r, KeyColumn + 3).Value2, 0#, FactorRow.SF)
            RowInvalid = Not TryDbl(TableCell(ParamsSheet, r, KeyColumn + 4).Value2, 0#, FactorRow.Corr) Or RowInvalid
            RowInvalid = Not TryDbl(TableCell(ParamsSheet, r, KeyColumn + 5).Value2, 0#, FactorRow.Vol) Or RowInvalid
            FactorRow.Group = UTxt(TableCell(ParamsSheet, r, KeyColumn + 6).Value2)
            FactorRow.Regimes = UTxt(TableCell(ParamsSheet, r, KeyColumn + 7).Value2)
            If FactorRow.Regimes = "BOTH" Then
                FactorRow.Regimes = ""
            End If
            If RowInvalid Then
                TableInvalid = True
                LogMsg DIAG_SF_NUMBER, "", SEV_ERROR, SH_PARAMS, RowKey, "Supervisory factor, correlation and volatility must be numbers.", r
            ElseIf FactorRow.SF < 0# Or FactorRow.SF > 1# Or FactorRow.Corr < 0# Or FactorRow.Corr > 1# _
                   Or FactorRow.Vol < 0# Or FactorRow.Vol > 5# Then
                RowInvalid = True
                TableInvalid = True
                LogMsg DIAG_SF_RANGE, "", SEV_ERROR, SH_PARAMS, RowKey, "Supervisory factor and correlation must be from 0 to 1 and " & _
                       "the option volatility from 0 to 5 (found " & CStr(FactorRow.SF) & ", " & CStr(FactorRow.Corr) & _
                       ", " & CStr(FactorRow.Vol) & ").", r
            End If

    'A key seen before: the same values are harmless, different values are
    'ambiguous and stop the run. A row with a value that is not a number has
    'already been reported.
            EarlierPosition = KeyIndex(mSFIndex, RowKey)
            If EarlierPosition = 0 Then
                mSFCount = mSFCount + 1
                If mSFCount > UBound(mSF) Then
                    ReDim Preserve mSF(1 To mSFCount * 2)
                End If
                mSF(mSFCount) = FactorRow
                KeyAdd mSFIndex, RowKey, mSFCount
            ElseIf Not RowInvalid Then
                If SameFactorRow(mSF(EarlierPosition), FactorRow) Then
                    LogMsg DIAG_SF_DUP_SAME, "", SEV_WARN, SH_PARAMS, RowKey, "Supervisory factor key listed twice with the same values - " & _
                           "first occurrence used.", r
                Else
                    TableInvalid = True
                    LogMsg DIAG_SF_DUP, "", SEV_ERROR, SH_PARAMS, RowKey, "Supervisory factor key listed twice with different values.", r
                End If
            End If
            r = r + 1
        Loop

'------------------------------------------------------------------------------
' ROWS AFTER THE END
'------------------------------------------------------------------------------
    'The table ends at the first blank key. A row further down with a
    'factor would be dropped silently, so it is an error. The search stops
    'at the FX table when that follows.
        LastRow = UsedLastRow(ParamsSheet)
        FXHeaderRow = NamedRow(NM_FX_TABLE)
        If FXHeaderRow > r Then
            LastRow = FXHeaderRow - 1
        End If
        If ValuesAfterEnd(ParamsSheet, r, LastRow, KeyColumn, KeyColumn + 3, "Supervisory factor") Then
            TableInvalid = True
        End If

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        If mSFCount = 0 Then
            LogMsg DIAG_SF_EMPTY, "", SEV_ERROR, SH_PARAMS, HDR_SF, "Supervisory factor table is empty."
            Exit Function
        End If
        If TableInvalid Then
            Exit Function
        End If
        LoadSFTable = True

End Function


Private Function SameFactorRow( _
    ByRef FirstEntry As tSupervisory, _
    ByRef OtherEntry As tSupervisory) _
    As Boolean
'
'==============================================================================
'                                SameFactorRow
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether two rows of the supervisory-factor table hold the same
'   values in every column the engine reads.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        SameFactorRow = (FirstEntry.AssetClass = OtherEntry.AssetClass) And (FirstEntry.Category = OtherEntry.Category) And _
                        (FirstEntry.SF = OtherEntry.SF) And (FirstEntry.Corr = OtherEntry.Corr) And (FirstEntry.Vol = OtherEntry.Vol) And _
                        (FirstEntry.Group = OtherEntry.Group) And (FirstEntry.Regimes = OtherEntry.Regimes)

End Function


Private Function LoadFXTable() As Boolean
'
'==============================================================================
'                                 LoadFXTable
'------------------------------------------------------------------------------
' PURPOSE
'   Read the FX table on Params: the rows below the Currency Code header, down to
'   the first blank currency. The third column of the table holds the
'   units of the currency per one unit of the reporting currency (#725).
'
' RETURNS
'   True when the table was read. False, with an error logged, when the
'   header is missing, a currency is listed twice with different rates, a
'   row with a rate lies below the first blank currency and would not be
'   read (#35), or the reporting currency's rate is not 1 (#41).
'
' STATE OWNERSHIP
'   Fills mFXRate, mFXCode, mFXCount and mFXIndex. A rate that is missing or not
'   positive is warned about and the currency left out; a currency listed
'   twice with the same rate is warned about and the first row kept. The
'   reporting currency is added at rate 1 if absent; a rate other than 1
'   is an error (#41).
'
' UPDATED
'   2026-11-04
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParamsSheet       As Worksheet    'Params sheet
    Dim r                 As Long         'Row being read
    Dim HeaderRow         As Long         'Header row of the table
    Dim CurrencyColumn    As Long         'Table column of the currencies
    Dim CurrencyCode      As String       'Currency code, upper case
    Dim RowRate           As Double       'Rate of the row; -1 when missing
    Dim EarlierPosition   As Long         'Position of an earlier row with the currency; 0 if none
    Dim TableInvalid      As Boolean      'A currency conflicts or a rate would not be read
    Dim LastRow           As Long         'Last row searched for rows after the end
    Dim SFHeaderRow       As Long         'Header row of the factor table; 0 if absent

'------------------------------------------------------------------------------
' FIND THE TABLE
'------------------------------------------------------------------------------
        Set ParamsSheet = GetSheet(SH_PARAMS)
        HeaderRow = NamedRow(NM_FX_TABLE)
        CurrencyColumn = NamedTableCol(NM_FX_TABLE)
        If HeaderRow = 0 Then
            LogMsg DIAG_FX_TABLE, "", SEV_ERROR, SH_PARAMS, HDR_FX, "FX table not found (workbook name '" & NM_FX_TABLE & "')."
            Exit Function
        End If

'------------------------------------------------------------------------------
' READ ROWS
'------------------------------------------------------------------------------
    'A currency seen before: the same rate is harmless, a different rate is
    'ambiguous and stops the run.
        r = HeaderRow + 1
        Do While Not IsBlankCell(TableCell(ParamsSheet, r, CurrencyColumn).Value)
            CurrencyCode = UTxt(TableCell(ParamsSheet, r, CurrencyColumn).Value)
            RowRate = ToDbl(TableCell(ParamsSheet, r, CurrencyColumn + 2).Value2, -1#)
            EarlierPosition = KeyIndex(mFXIndex, CurrencyCode)
            If RowRate <= 0# Then
                LogMsg DIAG_FX_RATE, "Rate", SEV_WARN, SH_PARAMS, CurrencyCode, "FX rate missing or not positive - currency ignored.", r
            ElseIf EarlierPosition = 0 Then
                mFXCount = mFXCount + 1
                If mFXCount > UBound(mFXRate) Then
                    ReDim Preserve mFXRate(1 To mFXCount * 2)
                    ReDim Preserve mFXCode(1 To mFXCount * 2)
                End If
                mFXRate(mFXCount) = RowRate
                mFXCode(mFXCount) = CurrencyCode
                KeyAdd mFXIndex, CurrencyCode, mFXCount
            ElseIf mFXRate(EarlierPosition) = RowRate Then
                LogMsg DIAG_FX_DUP_SAME, "Currency", SEV_WARN, SH_PARAMS, CurrencyCode, "Currency listed twice with the same rate - first row used.", r
            Else
                TableInvalid = True
                LogMsg DIAG_FX_DUP, "Currency", SEV_ERROR, SH_PARAMS, CurrencyCode, "Currency listed twice with different rates.", r
            End If
            r = r + 1
        Loop

'------------------------------------------------------------------------------
' ROWS AFTER THE END
'------------------------------------------------------------------------------
    'As for the factor table: a rate below the first blank currency would be
    'dropped silently. The search stops at the factor table when that
    'follows.
        LastRow = UsedLastRow(ParamsSheet)
        SFHeaderRow = NamedRow(NM_SF_TABLE)
        If SFHeaderRow > r Then
            LastRow = SFHeaderRow - 1
        End If
        If ValuesAfterEnd(ParamsSheet, r, LastRow, CurrencyColumn, CurrencyColumn + 2, "FX") Then
            TableInvalid = True
        End If
        If TableInvalid Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' ENSURE THE REPORTING CURRENCY
'------------------------------------------------------------------------------
        If KeyIndex(mFXIndex, pRepCcy) = 0 Then
            mFXCount = mFXCount + 1
            If mFXCount > UBound(mFXRate) Then
                ReDim Preserve mFXRate(1 To mFXCount * 2)
                ReDim Preserve mFXCode(1 To mFXCount * 2)
            End If
            mFXRate(mFXCount) = 1#
            mFXCode(mFXCount) = pRepCcy
            KeyAdd mFXIndex, pRepCcy, mFXCount
        ElseIf Abs(mFXRate(KeyIndex(mFXIndex, pRepCcy)) - 1#) > 0.0000001 Then
            LogMsg DIAG_FX_REPORTING_RATE, "Rate", SEV_ERROR, SH_PARAMS, pRepCcy, "Rate of the reporting currency must be 1 (found " & _
                   CStr(mFXRate(KeyIndex(mFXIndex, pRepCcy))) & "): rates are units of the currency " & _
                   "per 1 unit of the reporting currency, so that of the reporting currency is 1. After a change " & _
                   "of the reporting currency, accept the rebase of the FX table the workbook offers, press " & _
                   "Download prices, or divide every rate by that of the reporting currency."
            Exit Function
        End If
        LoadFXTable = True

End Function


Private Function FormulaNumber( _
    ByVal Result As Variant, _
    ByVal FunctionName As String) _
    As Double
'
'==============================================================================
'                                FormulaNumber
'------------------------------------------------------------------------------
' PURPOSE
'   Return the result of a SACCR_Formulas function as a number. The engine
'   checks its inputs before it calls these functions, so an error value
'   means the two disagree on a domain (#42): the run stops with an error
'   that names the function, not with a type mismatch.
'
' ERROR POLICY
'   Raises ERR_FORMULA_DOMAIN when Result is an error value; Calculate
'   withdraws the results and reports it.
'
' UPDATED
'   2026-11-04
'==============================================================================
'
        If IsError(Result) Then
            Err.Raise ERR_FORMULA_DOMAIN, "CORE_Engine." & FunctionName, FunctionName & " returned " & _
                      CStr(Result) & " for inputs the engine had accepted."
        End If
        FormulaNumber = CDbl(Result)

End Function


Private Function ValuesAfterEnd( _
    ByVal ParamsSheet As Worksheet, _
    ByVal EndRow As Long, _
    ByVal LastRow As Long, _
    ByVal KeyColumn As Long, _
    ByVal ValueColumn As Long, _
    ByVal TableName As String) _
    As Boolean
'
'==============================================================================
'                                ValuesAfterEnd
'------------------------------------------------------------------------------
' PURPOSE
'   Find rows of a Params table that its loader will not read: from the
'   blank key that ends the table down to LastRow, any row with a number
'   in the table's value column. Each is logged as an error (#35). A row
'   whose Params code cell holds a parameter code is a parameter row, not
'   a table row, and is skipped.
'
' INPUTS
'   ParamsSheet: Params sheet.
'   EndRow: the row with the blank key that ended the table.
'   LastRow: last row to search.
'   KeyColumn: the table column of the table's keys.
'   ValueColumn: the table column that always holds a number in a table
'   row: the factor or the rate.
'   TableName: for the messages.
'
' RETURNS
'   True when such a row was found.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim r            As Long      'Row being checked
    Dim RowKey       As String    'Key in the key column, upper case
    Dim CodeColumn   As Long      'Table column of the parameter codes

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
        CodeColumn = ParamsCodeCol()
        For r = EndRow To LastRow
            RowKey = UTxt(TableCell(ParamsSheet, r, KeyColumn).Value)
            If IsNum(TableCell(ParamsSheet, r, ValueColumn).Value) And Not IsParameterCode(UTxt(TableCell(ParamsSheet, r, CodeColumn).Value)) Then
                ValuesAfterEnd = True
                If Len(RowKey) = 0 Then
                    LogMsg DIAG_TABLE_KEY, "Key", SEV_ERROR, SH_PARAMS, "", TableName & " row has a value but no key - not read.", r
                Else
                    LogMsg DIAG_TABLE_GAP, "", SEV_ERROR, SH_PARAMS, RowKey, TableName & " row below a blank row - not read; " & _
                           "remove the blank row.", r
                End If
            End If
        Next r

End Function


Private Function FXRate( _
    ByVal CurrencyCode As String) _
    As Double
'
'==============================================================================
'                                    FXRate
'------------------------------------------------------------------------------
' PURPOSE
'   Look up the conversion rate of a currency.
'
' INPUTS
'   CurrencyCode: currency code, upper case; blank means the reporting
'   currency.
'
' RETURNS
'   Units of the currency per one unit of the reporting currency; -1 when
'   unknown.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position   As Long    'Position of the currency in mFXRate; 0 when unknown

'------------------------------------------------------------------------------
' LOOK UP
'------------------------------------------------------------------------------
        If Len(CurrencyCode) = 0 Then
            CurrencyCode = pRepCcy
        End If
        Position = KeyIndex(mFXIndex, CurrencyCode)
        If Position = 0 Then
            FXRate = -1#
        Else
            FXRate = mFXRate(Position)
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                       RUN CONTEXT AND SHARED INPUT RULES
'
'------------------------------------------------------------------------------
'

Public Function LoadRunContext( _
    ByRef Context As RunContext, _
    ByRef ProblemSheet As String, _
    ByRef ProblemReference As String, _
    ByRef ProblemRow As Long, _
    ByRef ProblemMessage As String) _
    As Boolean
'
'==============================================================================
'                                LoadRunContext
'------------------------------------------------------------------------------
' PURPOSE
'   Read what a run reads before the input sheets, with the procedures a
'   run uses: the layout (ValidateSchema), the parameters (LoadParams),
'   the supervisory-factor table (LoadSFTable) and the FX table
'   (LoadFXTable), for the staging validation (#209). Nothing is written
'   to a sheet.
'
' RETURNS
'   True, with Context filled, when a run would get past them. False when
'   a run would stop there, with the first ERROR it would log: its sheet,
'   its reference (a parameter code, a table key or an ID; may be blank),
'   its row (0 for none) and its message.
'
' STATE OWNERSHIP
'   Keeps what the last run leaves readable: its messages, its counters and
'   its fingerprint. The log and its counts are saved first and restored
'   on every path. The parameters and the two tables are read into the
'   state a run fills before it uses them, which nothing reads between
'   runs.
'
' ERROR POLICY
'   An unexpected error is raised, unchanged, after the log is restored.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SavedLog            As Variant    'mLog of the last run
    Dim LogAllocated        As Boolean    'mLog had been allocated by a run
    Dim SavedLogCount       As Long       'Its message count
    Dim SavedErrors         As Long       'Its ERROR count
    Dim SavedWarnings       As Long       'Its WARNING count
    Dim SavedParamError     As Boolean    'Its mParamError
    Dim Loaded              As Boolean    'Every loader got through
    Dim ErrorNumber         As Long       'Unexpected error: number; 0 for none
    Dim ErrorSource         As String     'Unexpected error: source
    Dim ErrorDescription    As String     'Unexpected error: description
    Dim i                   As Long       'Message, currency or factor counter

'------------------------------------------------------------------------------
' SAVE THE LAST RUN'S LOG
'------------------------------------------------------------------------------
        On Error Resume Next
        LogAllocated = (UBound(mLog, 2) >= 1)
        On Error GoTo 0
        If LogAllocated Then
            SavedLog = mLog
        End If
        SavedLogCount = mLogCount
        SavedErrors = mErrCount
        SavedWarnings = mWarnCount
        SavedParamError = mParamError
        ProblemSheet = vbNullString
        ProblemReference = vbNullString
        ProblemRow = 0
        ProblemMessage = vbNullString
        On Error GoTo Failed
        ReDim mLog(1 To CK_NCOLS, 1 To 16)
        mLogCount = 0
        mErrCount = 0
        mWarnCount = 0
        mParamError = False

'------------------------------------------------------------------------------
' LOAD
'------------------------------------------------------------------------------
    'The tables are emptied first, as ResetState empties them for a run.
        mSFCount = 0
        Set mSFIndex = New Collection
        ReDim mSF(1 To 32)
        mFXCount = 0
        Set mFXIndex = New Collection
        ReDim mFXRate(1 To 32)
        ReDim mFXCode(1 To 32)
        Loaded = ValidateSchema()
        If Loaded Then Loaded = LoadParams()
        If Loaded Then Loaded = LoadSFTable()
        If Loaded Then Loaded = LoadFXTable()

'------------------------------------------------------------------------------
' RETURN THE CONTEXT OR THE PROBLEM
'------------------------------------------------------------------------------
        If Loaded Then
            Context.AsOf = pAsOf
            Context.ReportingCcy = pRepCcy
            Context.Regime = pRegime
            Context.CurrencyCount = mFXCount
            ReDim Context.Currencies(1 To mFXCount)
            For i = 1 To mFXCount
                Context.Currencies(i) = mFXCode(i)
            Next i
            Context.FactorCount = mSFCount
            ReDim Context.FactorKeys(1 To mSFCount)
            ReDim Context.FactorRegimes(1 To mSFCount)
            For i = 1 To mSFCount
                Context.FactorKeys(i) = mSF(i).Key
                Context.FactorRegimes(i) = mSF(i).Regimes
            Next i
        Else
            ProblemMessage = "the inputs a run reads first cannot be read"
            For i = 1 To mLogCount
                If mLog(1, i) = SEV_ERROR Then
                    ProblemSheet = CStr(mLog(2, i))
                    If Not IsEmpty(mLog(3, i)) Then
                        ProblemRow = CLng(mLog(3, i))
                    End If
                    ProblemReference = CStr(mLog(4, i))
                    ProblemMessage = CStr(mLog(5, i))
                    Exit For
                End If
            Next i
        End If
        LoadRunContext = Loaded

'------------------------------------------------------------------------------
' RESTORE THE LAST RUN'S LOG
'------------------------------------------------------------------------------
CleanUp:
        On Error GoTo 0
        If LogAllocated Then
            mLog = SavedLog
        Else
            Erase mLog
        End If
        mLogCount = SavedLogCount
        mErrCount = SavedErrors
        mWarnCount = SavedWarnings
        mParamError = SavedParamError
        If ErrorNumber <> 0 Then
            Err.Raise ErrorNumber, ErrorSource, ErrorDescription
        End If
        Exit Function

Failed:
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        LoadRunContext = False
        Resume CleanUp

End Function


Public Function FactorKey( _
    ByVal AssetClass As String, _
    ByVal SubClass As String) _
    As String
'
'==============================================================================
'                                  FactorKey
'------------------------------------------------------------------------------
' PURPOSE
'   The supervisory-factor key of a trade (#209): IR, FX and OT have one
'   factor each; the other classes are looked up by class and sub-class,
'   for example CR_AAA. Both inputs are upper case, as UTxt reads them.
'
' UPDATED
'   2026-10-31
'==============================================================================
'
        Select Case AssetClass
            Case "IR", "FX", "OT"
                FactorKey = AssetClass
            Case Else
                FactorKey = AssetClass & "_" & SubClass
        End Select

End Function


Public Function MissingFactorText( _
    ByVal Key As String) _
    As String
'
'==============================================================================
' PURPOSE
'   Why a trade whose key has no row in the factor table is rejected.
'==============================================================================
'
        MissingFactorText = "no supervisory factor for '" & Key & "' (check sub-class)"

End Function


Public Function OtherRisksRegimeText( _
    ByVal SetRegime As String) _
    As String
'
'==============================================================================
'                             OtherRisksRegimeText
'------------------------------------------------------------------------------
' PURPOSE
'   Why an OT trade is rejected in a netting set of SetRegime; "" under
'   CRR, where the class exists.
'
' UPDATED
'   2026-10-31
'==============================================================================
'
        If SetRegime <> RG_CRR Then
            OtherRisksRegimeText = "asset class OT (other risks) exists only under CRR (Art. 277(1)(f), 280f); " & _
                                   "under BCBS map the trade to the class of its primary risk driver (CRE52)"
        End If

End Function


Public Function FactorRegimeText( _
    ByVal Key As String, _
    ByVal FactorRegimes As String, _
    ByVal SetRegime As String) _
    As String
'
'==============================================================================
'                               FactorRegimeText
'------------------------------------------------------------------------------
' PURPOSE
'   Why a trade is rejected whose factor row is limited to another regime
'   than its netting set's; "" when the row has no limit or the same.
'
' UPDATED
'   2026-10-31
'==============================================================================
'
        If Len(FactorRegimes) > 0 And FactorRegimes <> SetRegime Then
            FactorRegimeText = "'" & Key & "' is defined only for regime " & FactorRegimes & _
                               " (netting set uses " & SetRegime & ")"
        End If

End Function


Private Function RegimesShown( _
    ByVal Regimes As String) _
    As String
'
'==============================================================================
'                                 RegimesShown
'------------------------------------------------------------------------------
' PURPOSE
'   The regimes of a factor row as Params shows them: BOTH when blank.
'
' UPDATED
'   2026-11-10
'==============================================================================
'
        RegimesShown = IIf(Len(Regimes) = 0, "BOTH", Regimes)

End Function


Public Function MaturedText( _
    ByVal Maturity As Double, _
    ByVal AsOf As Double) _
    As String
'
'==============================================================================
'                                 MaturedText
'------------------------------------------------------------------------------
' PURPOSE
'   Why a trade whose maturity (or the end date or expiry that fills it) is
'   not after the reporting date is rejected; "" otherwise. Both are
'   serials.
'
' UPDATED
'   2026-10-31
'==============================================================================
'
        If Maturity <= AsOf Then
            MaturedText = "trade has matured (maturity <= reporting date)"
        End If

End Function


Public Function ExpiredText( _
    ByVal Expiry As Double, _
    ByVal AsOf As Double) _
    As String
'
'==============================================================================
' PURPOSE
'   Why an option whose expiry is not after the reporting date is
'   rejected; "" otherwise. Both are serials.
'==============================================================================
'
        If Expiry <= AsOf Then
            ExpiredText = "option has expired"
        End If

End Function


Public Function ResetText( _
    ByVal NextReset As Double, _
    ByVal AsOf As Double) _
    As String
'
'==============================================================================
'                                  ResetText
'------------------------------------------------------------------------------
' PURPOSE
'   Why an STM trade whose next reset is not after the reporting date is
'   rejected; "" otherwise. Both are serials. The MtM is the value after
'   any settlement due on the reporting date, so the next reset is the
'   first one after it.
'
' UPDATED
'   2026-10-31
'==============================================================================
'
        If NextReset <= AsOf Then
            ResetText = "next reset date must be after the reporting date (the MtM is the value after that " & _
                        "day's settlement)"
        End If

End Function


Public Function NoRateText( _
    ByVal Role As String, _
    ByVal CurrencyCode As String) _
    As String
'
'==============================================================================
' PURPOSE
'   Why a trade is rejected whose notional or MtM currency has no rate:
'   Role is "notional" or "MtM".
'==============================================================================
'
        NoRateText = "no FX rate for " & Role & " currency '" & CurrencyCode & "'"

End Function


Public Function NoPairRateText( _
    ByVal CurrencyCode As String, _
    ByVal Pair As String) _
    As String
'
'==============================================================================
' PURPOSE
'   Why an FX trade is rejected when a currency of its pair has no rate.
'==============================================================================
'
        NoPairRateText = "no FX rate for currency '" & CurrencyCode & "' of the pair " & Pair

End Function


Public Function FxNotionalText( _
    ByVal CurrencyCode As String, _
    ByVal Pair As String) _
    As String
'
'==============================================================================
' PURPOSE
'   Why an FX trade is rejected when its notional currency is not a
'   currency of its pair (#678).
'==============================================================================
'
        FxNotionalText = "notional currency '" & CurrencyCode & "' is not a currency of the pair " & Pair

End Function


Public Function RegulatoryFactorRows() As Variant
'
'==============================================================================
'                             RegulatoryFactorRows
'------------------------------------------------------------------------------
' PURPOSE
'   The supervisory-factor table of the regulatory set REF_SET_ID (#41),
'   in the template's order: the rows ClassifyRun compares the table with,
'   and the rows M_Main.RestoreRegulatoryParameters writes back (#357).
'
' RETURNS
'   A zero-based array of texts, one per row: key|asset class|category|
'   factor|correlation|volatility|commodity hedging set|regimes, as the
'   engine stores a row. A blank correlation is no correlation; blank
'   regimes are both regimes, BOTH on Params. Each regime has its own
'   credit scale (#659): the ratings AAA to CCC apply under BCBS only,
'   the credit quality steps CQS1 to CQS6 under CRR only.
'
' REFERENCE
'   CRE52.72; CRR Art. 280a to 280f; CRR-RTS Art. 5.
'
' UPDATED
'   2026-11-10
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FirstRows     As Variant    'Rows, first half: one Array call holds 24 continuations
    Dim SecondRows    As Variant    'Rows, second half
    Dim AllRows()     As String     'Every row
    Dim k             As Long       'Row

'------------------------------------------------------------------------------
' ROWS
'------------------------------------------------------------------------------
        FirstRows = Array( _
            "IR|IR||0.005||0.5||", _
            "FX|FX||0.04||0.15||", _
            "CR_AAA|CR|AAA|0.0038|0.5|1||BCBS", _
            "CR_AA|CR|AA|0.0038|0.5|1||BCBS", _
            "CR_A|CR|A|0.0042|0.5|1||BCBS", _
            "CR_BBB|CR|BBB|0.0054|0.5|1||BCBS", _
            "CR_BB|CR|BB|0.0106|0.5|1||BCBS", _
            "CR_B|CR|B|0.016|0.5|1||BCBS", _
            "CR_CCC|CR|CCC|0.06|0.5|1||BCBS", _
            "CR_CQS1|CR|CQS1|0.0038|0.5|1||CRR", _
            "CR_CQS2|CR|CQS2|0.0042|0.5|1||CRR", _
            "CR_CQS3|CR|CQS3|0.0054|0.5|1||CRR", _
            "CR_CQS4|CR|CQS4|0.0106|0.5|1||CRR")
        SecondRows = Array( _
            "CR_CQS5|CR|CQS5|0.016|0.5|1||CRR", _
            "CR_CQS6|CR|CQS6|0.06|0.5|1||CRR", _
            "CR_IG_INDEX|CR|IG_INDEX|0.0038|0.8|0.8||", _
            "CR_SG_INDEX|CR|SG_INDEX|0.0106|0.8|0.8||", _
            "EQ_SINGLE|EQ|SINGLE|0.32|0.5|1.2||", _
            "EQ_INDEX|EQ|INDEX|0.2|0.8|0.75||", _
            "CO_ELECTRICITY|CO|ELECTRICITY|0.4|0.4|1.5|ENERGY|", _
            "CO_OIL_GAS|CO|OIL_GAS|0.18|0.4|0.7|ENERGY|", _
            "CO_METALS|CO|METALS|0.18|0.4|0.7|METALS|", _
            "CO_AGRICULTURAL|CO|AGRICULTURAL|0.18|0.4|0.7|AGRICULTURAL|", _
            "CO_OTHER|CO|OTHER|0.18|0.4|0.7|OTHER|", _
            "CO_CLIMATIC|CO|CLIMATIC|0.18|0.4|0.7|CLIMATIC|CRR", _
            "OT|OT||0.08||1.5||CRR")
        ReDim AllRows(0 To UBound(FirstRows) + UBound(SecondRows) + 1)
        For k = 0 To UBound(FirstRows)
            AllRows(k) = FirstRows(k)
        Next k
        For k = 0 To UBound(SecondRows)
            AllRows(UBound(FirstRows) + 1 + k) = SecondRows(k)
        Next k
        RegulatoryFactorRows = AllRows

End Function


Public Function RegulatoryParameterCodes() As Variant
'
'==============================================================================
'                           RegulatoryParameterCodes
'------------------------------------------------------------------------------
' PURPOSE
'   The Params codes that M_Main.RestoreRegulatoryParameters writes back
'   (#357): the reference parameters ClassifyRun compares, then the
'   conventions DaycountConvention and IRBucketOffset. AsOfDate, ReportingCcy, Regime,
'   YearConvention and Calendar are run settings and are not listed.
'
' UPDATED
'   2026-11-06
'==============================================================================
'
        RegulatoryParameterCodes = Array(PRM_ALPHA, PRM_FLOOR, PRM_DAYNUM, PRM_BDYEAR, PRM_MINMAT, PRM_SDFLOOR, _
                                   PRM_MPOR_BIL, PRM_MPOR_CLR, PRM_MPOR_LARGE, PRM_BASIS, PRM_VOLF, PRM_RHO12, _
                                   PRM_RHO23, PRM_RHO13, PRM_IRFULL, PRM_LAMIR, PRM_LAMCO)

End Function


Public Function RegulatoryParameterValue( _
    ByVal Code As String) _
    As Variant
'
'==============================================================================
'                           RegulatoryParameterValue
'------------------------------------------------------------------------------
' PURPOSE
'   The value of a code of RegulatoryParameterCodes in the regulatory set
'   REF_SET_ID, or of a convention, as Params holds it: a number, or
'   TRUE for IRBucketOffset.
'
' RETURNS
'   Empty for a code that is not listed.
'
' UPDATED
'   2026-11-06
'==============================================================================
'
        Select Case Code
            Case PRM_ALPHA
                RegulatoryParameterValue = REF_ALPHA
            Case PRM_FLOOR
                RegulatoryParameterValue = REF_FLOOR
            Case PRM_DAYNUM
                RegulatoryParameterValue = DAYNUM_ACTUAL
            Case PRM_BDYEAR
                RegulatoryParameterValue = REF_BDYEAR
            Case PRM_MINMAT
                RegulatoryParameterValue = REF_MINMAT
            Case PRM_SDFLOOR
                RegulatoryParameterValue = REF_SDFLOOR
            Case PRM_MPOR_BIL
                RegulatoryParameterValue = REF_MPOR_BIL
            Case PRM_MPOR_CLR
                RegulatoryParameterValue = REF_MPOR_CLR
            Case PRM_MPOR_LARGE
                RegulatoryParameterValue = REF_MPOR_LARGE
            Case PRM_BASIS
                RegulatoryParameterValue = REF_BASIS
            Case PRM_VOLF
                RegulatoryParameterValue = REF_VOLF
            Case PRM_RHO12
                RegulatoryParameterValue = REF_RHO12
            Case PRM_RHO23
                RegulatoryParameterValue = REF_RHO23
            Case PRM_RHO13
                RegulatoryParameterValue = REF_RHO13
            Case PRM_IRFULL
                RegulatoryParameterValue = REF_IRFULL
            Case PRM_LAMIR
                RegulatoryParameterValue = REF_LAMIR
            Case PRM_LAMCO
                RegulatoryParameterValue = REF_LAMCO
        End Select

End Function


Private Sub ClassifyRun()
'
'==============================================================================
'                                 ClassifyRun
'------------------------------------------------------------------------------
' PURPOSE
'   Compare the run's regulatory parameters with the regulatory set
'   REF_SET_ID (#41): the numeric parameters on Params, every row of the
'   supervisory-factor table, and the alpha override of each netting set.
'   Each difference is logged as a "What-if:" warning; the run is
'   RUN_REGULATORY when there is none, RUN_WHATIF otherwise. DaycountConvention,
'   IRBucketOffset, YearConvention and Calendar are conventions and are not compared.
'
' STATE OWNERSHIP
'   Sets mRunClass and mDeviations.
'
' REFERENCE
'   CRE52.72; CRR Art. 274(2), 278(3), 279b, 279c, 280 to 280f, 285;
'   CRR-RTS Art. 5. Values listed in docs/methodology/README.md.
'
' UPDATED
'   2026-11-10
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RegulatoryRows    As Collection    'Every regulatory factor row, by key
    Dim RegulatoryRow     As Variant       'One row: key|class|category|SF|corr|vol|group|regimes
    Dim Fields            As Variant       'Fields of the row
    Dim Position          As Long          'Position of the key in mSF; 0 if absent
    Dim k                 As Long          'Netting set or factor row

'------------------------------------------------------------------------------
' PARAMETERS
'------------------------------------------------------------------------------
        mDeviations = 0
        CompareParam PRM_ALPHA, pAlpha, REF_ALPHA
        CompareParam PRM_FLOOR, pFloor, REF_FLOOR
        CompareParam PRM_BDYEAR, pBDYear, REF_BDYEAR
        CompareParam PRM_MINMAT, pMinMatBD, REF_MINMAT
        CompareParam PRM_SDFLOOR, pSDFloorBD, REF_SDFLOOR
        CompareParam PRM_MPOR_BIL, pMPORBil, REF_MPOR_BIL
        CompareParam PRM_MPOR_CLR, pMPORClr, REF_MPOR_CLR
        CompareParam PRM_MPOR_LARGE, pMPORLarge, REF_MPOR_LARGE
        CompareParam PRM_BASIS, pBasisF, REF_BASIS
        CompareParam PRM_VOLF, pVolF, REF_VOLF
        CompareParam PRM_RHO12, pRho12, REF_RHO12
        CompareParam PRM_RHO23, pRho23, REF_RHO23
        CompareParam PRM_RHO13, pRho13, REF_RHO13
        CompareParam PRM_LAMIR, pLamThrIR, REF_LAMIR
        CompareParam PRM_LAMCO, pLamThrCO, REF_LAMCO

'------------------------------------------------------------------------------
' SUPERVISORY-FACTOR TABLE
'------------------------------------------------------------------------------
    'RegulatoryFactorRows gives the fields of each row. A row missing,
    'different or added makes the run what-if.
        Set RegulatoryRows = New Collection
        For Each RegulatoryRow In RegulatoryFactorRows()
            RegulatoryRows.Add RegulatoryRow, Split(RegulatoryRow, "|")(0)
        Next RegulatoryRow
        For Each RegulatoryRow In RegulatoryRows
            Fields = Split(RegulatoryRow, "|")
            Position = KeyIndex(mSFIndex, CStr(Fields(0)))
            If Position = 0 Then
                Deviation SH_PARAMS, CStr(Fields(0)), "factor row " & Fields(0) & " is missing from the factor table."
            ElseIf mSF(Position).AssetClass <> Fields(1) Or mSF(Position).Category <> Fields(2) Or mSF(Position).Group <> Fields(6) _
                   Or mSF(Position).Regimes <> Fields(7) Or Not SameAmount(mSF(Position).SF, Val(Fields(3))) _
                   Or Not SameAmount(mSF(Position).Corr, Val(Fields(4))) Or Not SameAmount(mSF(Position).Vol, Val(Fields(5))) Then
                Deviation SH_PARAMS, CStr(Fields(0)), "factor row " & Fields(0) & " differs from the regulatory set " & _
                          "(factor " & CStr(mSF(Position).SF) & ", correlation " & CStr(mSF(Position).Corr) & _
                          ", volatility " & CStr(mSF(Position).Vol) & ", regimes " & RegimesShown(mSF(Position).Regimes) & _
                          "; regulatory " & Fields(3) & ", " & IIf(Len(Fields(4)) = 0, "-", Fields(4)) & ", " & _
                          Fields(5) & ", " & RegimesShown(CStr(Fields(7))) & ")."
            End If
        Next RegulatoryRow
        For k = 1 To mSFCount
            If Not InCollection(RegulatoryRows, mSF(k).Key) Then
                Deviation SH_PARAMS, mSF(k).Key, "factor row " & mSF(k).Key & " is not in the regulatory set."
            End If
        Next k

'------------------------------------------------------------------------------
' ALPHA OVERRIDES
'------------------------------------------------------------------------------
    'A set without an override takes the Params alpha, already compared.
        For k = 1 To mNSCount
            If Not SameAmount(mNS(k).Alpha, pAlpha) And Not SameAmount(mNS(k).Alpha, REF_ALPHA) Then
                Deviation SH_NS, mNS(k).ID, "alpha override " & CStr(mNS(k).Alpha) & " (regulatory " & _
                          CStr(REF_ALPHA) & ")."
            End If
        Next k
        mRunClass = IIf(mDeviations = 0, RUN_REGULATORY, RUN_WHATIF)

End Sub


Private Sub CompareParam( _
    ByVal Code As String, _
    ByVal Amount As Double, _
    ByVal RegulatoryAmount As Double)
'
'==============================================================================
'                                CompareParam
'------------------------------------------------------------------------------
' PURPOSE
'   Log a "What-if:" deviation when a parameter differs from its value in
'   the regulatory set.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        If Not SameAmount(Amount, RegulatoryAmount) Then
            Deviation SH_PARAMS, Code, Code & " is " & CStr(Amount) & " (regulatory " & CStr(RegulatoryAmount) & ")."
        End If

End Sub


Private Sub Deviation( _
    ByVal SheetName As String, _
    ByVal Reference As String, _
    ByVal Detail As String)
'
'==============================================================================
'                                  Deviation
'------------------------------------------------------------------------------
' PURPOSE
'   Count one difference from the regulatory set and list it on Checks as
'   a warning starting "What-if:".
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        mDeviations = mDeviations + 1
        LogMsg DIAG_RUN_WHATIF, Reference, SEV_WARN, SheetName, Reference, "What-if: " & Detail

End Sub


Private Function SameAmount( _
    ByVal Amount As Double, _
    ByVal RegulatoryAmount As Double) _
    As Boolean
'
'==============================================================================
'                                  SameAmount
'------------------------------------------------------------------------------
' PURPOSE
'   Compare a parameter with its regulatory value, allowing for the binary
'   representation of decimals entered on the sheet.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        SameAmount = Abs(Amount - RegulatoryAmount) <= 0.000000001 * Max2(1#, Abs(RegulatoryAmount))

End Function


Private Function InCollection( _
    ByVal Items As Collection, _
    ByVal ItemKey As String) _
    As Boolean
'
'==============================================================================
'                                 InCollection
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether a collection holds an item under a key.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Probe   As Variant    'The item, when present

'------------------------------------------------------------------------------
' LOOK UP
'------------------------------------------------------------------------------
    'Item(ItemKey) raises when the key is absent.
        On Error Resume Next
        Probe = Items.Item(ItemKey)
        InCollection = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0

End Function


Private Function LoadNettingSets() As Boolean
'
'==============================================================================
'                               LoadNettingSets
'------------------------------------------------------------------------------
' PURPOSE
'   Read every netting set from the NettingSets sheet, apply the defaults,
'   and work out the effective MPOR and margined maturity factor of each
'   margined netting set.
'
' RETURNS
'   True when at least one netting set with a usable ID was read, even if
'   its fields make it INVALID. False, with an error logged, when there is
'   none.
'
' STATE OWNERSHIP
'   Fills mNS, mNSCount and mNSIndex, and sizes the asset-class add-on
'   arrays. A duplicate ID is an error and the later row is ignored, and so
'   is a row whose ID is reserved for a TOTAL row on Results (#198).
'
' REFERENCE
'   MPOR floors CRE52.50 to CRE52.52 and CRR Art. 285(2) to (5); the
'   client-clearing floor CRE54.12 and CRR Art. 279c(1), configurable on
'   Params. VM on an unmargined set CRE52.2, CRE52.10 and CRR Art. 272(7),
'   (7a). Margin-agreement structures CRE52.74, CRE52.75 and CRR Art.
'   274(4), 275(3). A clearing member's trade exposure to a CCP: MPOR
'   floor CRE54.8(2) and CRR Art. 304(3)(b), risk weight CRE54.7, CRE54.41
'   and CRR Art. 306(1) (stated, not applied), retained VM CRE54.8(3) and
'   CRR Art. 304(3)(d) (#112). A multi-level client structure is
'   rejected, CRE54.14(3) and CRR Art. 305(4) (#359).
'
' UPDATED
'   2026-10-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim NettingSetsSheet   As Worksheet    'NettingSets sheet
    Dim LastRow            As Long         'Last row with a netting-set ID
    Dim TopRow             As Long         'First data row, below the headers
    Dim DataRowCount       As Long         'Number of rows to read
    Dim i                  As Long         'Row within InputBlock
    Dim RowNumber          As Long         'Sheet row of InputBlock row i
    Dim InputBlock         As Variant      'Input block, (row, column)
    Dim NettingSetRef      As String       'Netting-set ID, upper case
    Dim FloorBD            As Double       'MPOR floor before remargining, business days
    Dim EffectiveMPOR      As Double       'Effective MPOR, business days
    Dim MPOROverride       As Double       'MPOR override entered; 0 when none
    Dim RoleText           As String       'Clearing role named on Checks; empty for role N
    Dim RoleRule           As String       'Rule of that role's MPOR floor
    Dim InfoText           As String       'INFO line naming the role, floor and rule
    Dim NettingSetRegime   As String       'Regime of the netting set
    Dim FieldErrors        As Long         'Invalid fields found on the row
    Dim ErrorsBefore       As Long         'FieldErrors before the QCCP field was read
    Dim QccpKnown          As Boolean      'Role CCP: the QCCP field is a valid Y or N

'------------------------------------------------------------------------------
' READ THE INPUT BLOCK
'------------------------------------------------------------------------------
        Set NettingSetsSheet = GetSheet(SH_NS)
        TopRow = TableFirstRow(SH_NS)
        LastRow = LastDataRowAny(NettingSetsSheet, TopRow, NS_NCOLS, 0)
        If LastRow < TopRow Then
            LogMsg DIAG_NS_EMPTY, "", SEV_ERROR, SH_NS, "", "No netting sets defined."
            Exit Function
        End If
        DataRowCount = LastRow - TopRow + 1
        InputBlock = TableRange(NettingSetsSheet, TopRow, 1, LastRow, NS_NCOLS).Value2

'------------------------------------------------------------------------------
' READ EACH NETTING SET
'------------------------------------------------------------------------------
    'An empty row is skipped; a row with data but no ID is an error, so a
    'netting set cannot silently drop out (#35). A repeated ID is ignored and
    'makes the first set with that ID INVALID: which row's terms apply to
    'its trades is ambiguous, so its EAD is withheld. TOTAL, TOTAL CRR and
    'TOTAL BCBS label the TOTAL rows on Results (#198), so a netting set
    'with one of them would be mistaken for a total; its row is ignored.
        For i = 1 To DataRowCount
            RowNumber = TopRow + i - 1
            NettingSetRef = UTxt(InputBlock(i, NS_ID))
            If Len(NettingSetRef) = 0 Then
                If RowHasData(InputBlock, i, NS_NCOLS, 0) Then
                    LogMsg DIAG_NS_ID_MISSING, "Netting set ID", SEV_ERROR, SH_NS, "", "Row has netting-set data but no ID - row ignored.", RowNumber
                End If
                GoTo NextRow
            End If
            If NettingSetRef = "TOTAL" Or NettingSetRef = "TOTAL " & RG_CRR Or NettingSetRef = "TOTAL " & RG_BCBS Then
                LogMsg DIAG_NS_ID_RESERVED, "Netting set ID", SEV_ERROR, SH_NS, NettingSetRef, "Netting set ID " & NettingSetRef & " is reserved for a TOTAL row on Results - row ignored.", RowNumber
                GoTo NextRow
            End If
            If KeyIndex(mNSIndex, NettingSetRef) > 0 Then
                With mNS(KeyIndex(mNSIndex, NettingSetRef))
                    .InputErrors = .InputErrors + 1
                End With
                LogMsg DIAG_NS_DUP_ID, "Netting set ID", SEV_ERROR, SH_NS, NettingSetRef, "Netting set ID listed twice - row ignored and EAD withheld.", RowNumber
                GoTo NextRow
            End If
            mNSCount = mNSCount + 1
            If mNSCount > UBound(mNS) Then
                ReDim Preserve mNS(1 To mNSCount * 2)
            End If
            With mNS(mNSCount)

    'Plain fields. A blank field takes its default; a value that cannot be
    'read is an error that makes the netting set INVALID (#35), and so is a
    'negative threshold or MTA, a remargining frequency that is not a whole
    'number of business days from 0 to 10000, an alpha override at or below
    'zero, or an MPOR override that is not a whole number above zero
    '(#147). A remargining frequency of 0 is raised to 1 with a warning.
                FieldErrors = 0
                .ID = NettingSetRef
                .SheetRow = RowNumber
                .Counterparty = SafeStr(InputBlock(i, NS_CPTY))
                .Margined = NsFlag(InputBlock(i, NS_MARGINED), False, "Margined", NettingSetRef, RowNumber, FieldErrors)
                .ClearingRole = NsCode(InputBlock(i, NS_CLEARED), CL_NONE, _
                                       CL_NONE & "|" & CL_CM & "|" & CL_CLIENT & "|" & CL_CCP & "|" & CL_MULTI, _
                                       "Client clearing role", NettingSetRef, RowNumber, FieldErrors)
                .RemarginBD = NsNumber(InputBlock(i, NS_FREQ), 1#, "Remargin frequency", NettingSetRef, RowNumber, FieldErrors)
                If .RemarginBD < 0# Or .RemarginBD > 10000# Or .RemarginBD <> Int(.RemarginBD) Then
                    FieldErrors = FieldErrors + 1
                    LogMsg DIAG_NS_REMARGIN, "Remargin frequency", SEV_ERROR, SH_NS, NettingSetRef, "Remargin frequency must be a whole number of business days " & _
                           "from 0 to 10000 (found " & CStr(.RemarginBD) & ").", RowNumber
                    .RemarginBD = 1#
                ElseIf .RemarginBD < 1# Then
                    LogMsg DIAG_NS_REMARGIN_FLOOR, "Remargin frequency", SEV_WARN, SH_NS, NettingSetRef, "Remargin frequency " & CStr(.RemarginBD) & _
                           " BD is below 1 - daily remargining (1 BD) used.", RowNumber
                    .RemarginBD = 1#
                End If
                .LargeOrIlliquid = NsFlag(InputBlock(i, NS_LARGE), False, "Large or illiquid", NettingSetRef, RowNumber, FieldErrors)
                .Disputes = NsFlag(InputBlock(i, NS_DISPUTE), False, "Margin disputes", NettingSetRef, RowNumber, FieldErrors)
                .VM = NsNumber(InputBlock(i, NS_VM), 0#, "Net VM", NettingSetRef, RowNumber, FieldErrors)
                .NICA = NsNumber(InputBlock(i, NS_NICA), 0#, "NICA", NettingSetRef, RowNumber, FieldErrors)
                .TH = NsNumber(InputBlock(i, NS_TH), 0#, "Threshold", NettingSetRef, RowNumber, FieldErrors)
                .MTA = NsNumber(InputBlock(i, NS_MTA), 0#, "MTA", NettingSetRef, RowNumber, FieldErrors)
                If .TH < 0# Then
                    FieldErrors = FieldErrors + 1
                    LogMsg DIAG_NS_TH, "TH", SEV_ERROR, SH_NS, NettingSetRef, "Threshold TH must not be negative (found " & CStr(.TH) & ").", RowNumber
                End If
                If .MTA < 0# Then
                    FieldErrors = FieldErrors + 1
                    LogMsg DIAG_NS_MTA, "MTA", SEV_ERROR, SH_NS, NettingSetRef, "MTA must not be negative (found " & CStr(.MTA) & ").", RowNumber
                End If
                .Alpha = NsNumber(InputBlock(i, NS_ALPHA), pAlpha, "Alpha override", NettingSetRef, RowNumber, FieldErrors)
                If .Alpha <= 0# Then
                    FieldErrors = FieldErrors + 1
                    LogMsg DIAG_NS_ALPHA, "Alpha override", SEV_ERROR, SH_NS, NettingSetRef, "Alpha override must be greater than zero (found " & _
                           CStr(.Alpha) & ") - leave it blank to use the Params alpha.", RowNumber
                    .Alpha = pAlpha
                End If

    'Regime: blank takes the Params default; any other value than BCBS or
    'CRR, or an Excel error value, is an input error (#194).
                NettingSetRegime = UTxt(InputBlock(i, NS_REGIME))
                If Len(NettingSetRegime) = 0 And Not IsError(InputBlock(i, NS_REGIME)) Then
                    NettingSetRegime = pRegime
                ElseIf NettingSetRegime <> RG_BCBS And NettingSetRegime <> RG_CRR Then
                    FieldErrors = FieldErrors + 1
                    LogMsg DIAG_NS_REGIME, "Regime override", SEV_ERROR, SH_NS, NettingSetRef, "Regime override must be BCBS or CRR (found " & _
                           DescribeValue(InputBlock(i, NS_REGIME)) & ").", RowNumber
                    NettingSetRegime = pRegime
                End If
                .Regime = NettingSetRegime
                .IsCRR = (NettingSetRegime = RG_CRR)

    'VM on an unmargined netting set. VM received means the counterparty
    'posts VM, so the set is margined [CRE52.2; CRR Art. 272(7)]. VM
    'posted is the one-way agreement in favour of the counterparty: under
    'BCBS the set is unmargined and C includes that VM with a negative sign
    '[CRE52.2, CRE52.10 footnote 2]; under CRR a one-way agreement is a
    'margin agreement [Art. 272(7a), 275(2)], so the set must be margined.
                If Not .Margined And .VM > 0# Then
                    FieldErrors = FieldErrors + 1
                    LogMsg DIAG_NS_VM_RECEIVED, "VM received", SEV_ERROR, SH_NS, NettingSetRef, "VM received on an unmargined netting set: a counterparty " & _
                           "that posts VM makes the netting set margined - set Margined = Y.", RowNumber
                ElseIf Not .Margined And .VM < 0# Then
                    If .IsCRR Then
                        FieldErrors = FieldErrors + 1
                        LogMsg DIAG_NS_VM_POSTED, "VM posted", SEV_ERROR, SH_NS, NettingSetRef, "VM posted on an unmargined CRR netting set: under CRR " & _
                               "a one-way margin agreement is a margin agreement (Art. 272(7a)) - set Margined = Y.", RowNumber
                    Else
                        LogMsg DIAG_NS_ONEWAY, "", SEV_INFO, SH_NS, NettingSetRef, "VM posted under a one-way margin agreement: unmargined " & _
                               "netting set, posted VM included in C with a negative sign (CRE52.10).", RowNumber
                    End If
                End If

    'A multi-level client structure is declared so that it is rejected
    'rather than calculated as an ordinary client-clearing set: the engine
    'does not model the conditions at each level (#359).
                If .ClearingRole = CL_MULTI Then
                    FieldErrors = FieldErrors + 1
                    LogMsg DIAG_NS_MULTILEVEL, "Client clearing role", SEV_ERROR, SH_NS, NettingSetRef, "A multi-level client structure is not supported " & _
                           "(CRE54.14(3); CRR Art. 305(4)).", RowNumber
                End If

    'A clearing member's trade exposure to a CCP (role CCP, #112) needs its
    'QCCP status and whether the CCP retains VM without protecting the
    'bank's collateral; both are blank for every other role, so that a
    'value meant for a CCP cannot sit unnoticed on another netting set.
    'Retained VM is variation margin, so it needs a margined netting set.
                .QCCP = False
                .RetainedVM = False
                QccpKnown = False
                If .ClearingRole = CL_CCP Then
                    ErrorsBefore = FieldErrors
                    .QCCP = NsRequiredFlag(InputBlock(i, NS_QCCP), "QCCP", NettingSetRef, RowNumber, FieldErrors)
                    QccpKnown = (FieldErrors = ErrorsBefore)
                    .RetainedVM = NsRequiredFlag(InputBlock(i, NS_RETAINVM), "CCP retains VM", NettingSetRef, RowNumber, _
                                                 FieldErrors)
                    If .RetainedVM And Not .Margined Then
                        FieldErrors = FieldErrors + 1
                        LogMsg DIAG_NS_RETAINS_UNMARGINED, "CCP retains VM", SEV_ERROR, SH_NS, NettingSetRef, "CCP retains VM is Y on an unmargined netting set: " & _
                               "variation margin needs Margined = Y.", RowNumber
                    End If
                Else
                    If Not IsBlankCell(InputBlock(i, NS_QCCP)) Or IsError(InputBlock(i, NS_QCCP)) Then
                        FieldErrors = FieldErrors + 1
                        LogMsg DIAG_NS_QCCP_ROLE, "QCCP", SEV_ERROR, SH_NS, NettingSetRef, "QCCP applies only to Client clearing role CCP - " & _
                               "leave it blank (found " & DescribeValue(InputBlock(i, NS_QCCP)) & ").", RowNumber
                    End If
                    If Not IsBlankCell(InputBlock(i, NS_RETAINVM)) Or IsError(InputBlock(i, NS_RETAINVM)) Then
                        FieldErrors = FieldErrors + 1
                        LogMsg DIAG_NS_RETAINS_ROLE, "CCP retains VM", SEV_ERROR, SH_NS, NettingSetRef, "CCP retains VM applies only to Client clearing role " & _
                               "CCP - leave it blank (found " & DescribeValue(InputBlock(i, NS_RETAINVM)) & ").", RowNumber
                    End If
                End If

    'Margin-agreement structures the engine does not model are declared, so
    'that the netting set is rejected rather than calculated as one with a
    'single agreement of its own.
                Select Case NsCode(InputBlock(i, NS_STRUCT), "", MS_MIXED & "|" & MS_SHARED, _
                                   "Margin agreements", NettingSetRef, RowNumber, FieldErrors)
                    Case MS_MIXED
                        FieldErrors = FieldErrors + 1
                        LogMsg DIAG_NS_MARGIN_MULTIPLE, "Margin agreement ID", SEV_ERROR, SH_NS, NettingSetRef, "Several margin agreements, or margined and unmargined " & _
                               "trades, in one netting set are not supported (CRE52.74; CRR Art. 274(4)).", RowNumber
                    Case MS_SHARED
                        FieldErrors = FieldErrors + 1
                        LogMsg DIAG_NS_MARGIN_SHARED, "Margin agreement ID", SEV_ERROR, SH_NS, NettingSetRef, "One margin agreement over several netting sets is not " & _
                               "supported (CRE52.75; CRR Art. 275(3), 278(2)).", RowNumber
                End Select

    'Counterparty sector (#674): input only, read by no SA-CCR rule. A code
    'outside the list makes the netting set INVALID, as any other code.
                .Sector = NsCode(InputBlock(i, NS_SECTOR), "", SECTOR_CODES, "Counterparty sector", _
                                 NettingSetRef, RowNumber, FieldErrors)

    'Counterparty ID (#831), for the COREP checks after the calculation
    '(#903): # marks an error value, which no counterparty ID can match.
                If IsError(InputBlock(i, NS_CPTY_ID)) Then
                    .CptyKey = "#"
                Else
                    .CptyKey = UTxt(InputBlock(i, NS_CPTY_ID))
                End If
                .V = 0#
                .Trades = 0
                .Rejected = 0
                .EconTrades = 0
                MPOROverride = NsNumber(InputBlock(i, NS_MPOR), 0#, "MPOR override", NettingSetRef, RowNumber, FieldErrors)
                If IsNum(InputBlock(i, NS_MPOR)) And (MPOROverride <= 0# Or MPOROverride <> Int(MPOROverride)) Then
                    FieldErrors = FieldErrors + 1
                    LogMsg DIAG_NS_MPOR, "MPOR override", SEV_ERROR, SH_NS, NettingSetRef, "MPOR override must be a whole number of business days " & _
                           "greater than zero (found " & CStr(MPOROverride) & ") - leave it blank for none.", RowNumber
                End If
                .InputErrors = FieldErrors
                .MPOR = 0#
                .MFMargined = 0#

    'Effective MPOR of a margined netting set: the floor (client clearing
    'or bilateral, raised for large or illiquid sets) plus the remargining
    'period minus one day, doubled for disputes. The override, read and
    'validated above for every set, is accepted only if it is not below
    'that. The client-clearing floor applies to the clearing member facing
    'its client [CRE54.12; CRR Art. 279c(1)], and under CRR also to the
    'client facing its clearing member; under BCBS the client keeps the
    'bilateral floor, a conservative interpretation [CRE54.8, CRE54.14]. A
    'clearing member's trade exposure to a CCP has a floor of 10 business
    'days [CRE54.8(2); CRR Art. 304(3)(b)]; the large or illiquid flag stays
    'one input and still sets 20 days, a conservative limitation (#112).
    'Every CM, CLIENT and CCP netting set gets an INFO line naming its role,
    'the floor and the rule applied, and for CCP the retained-VM horizon and
    'the risk weight, so that the evidence shows them (#359, #112); it is
    'written after the large-or-illiquid adjustment, so that it names the
    'floor actually applied.
                If .Margined Then
                    RoleText = ""
                    RoleRule = ""
                    Select Case .ClearingRole
                        Case CL_CM
                            FloorBD = pMPORClr
                            RoleText = "Clearing member facing its client"
                            RoleRule = "CRE54.12; CRR Art. 279c(1)"
                        Case CL_CLIENT
                            If .IsCRR Then
                                FloorBD = pMPORClr
                                RoleText = "Client facing its clearing member under CRR"
                                RoleRule = "CRR Art. 279c(1)"
                            Else
                                FloorBD = pMPORBil
                                RoleText = "Client facing its clearing member under BCBS"
                                RoleRule = "a conservative interpretation: CRE54.8(2), CRE54.14-.17; the client-clearing " & _
                                           "floor of CRE54.12 is for the clearing member"
                            End If
                        Case CL_CCP
                            FloorBD = MPOR_CCP_BD
                            RoleText = CcpRoleText(.QCCP, QccpKnown)
                            RoleRule = "CRE54.8(2); CRR Art. 304(3)(b)"
                        Case Else
                            FloorBD = pMPORBil
                    End Select
                    If Len(RoleText) > 0 Then
                        If .LargeOrIlliquid And pMPORLarge > FloorBD Then
                            InfoText = RoleText & ": MPOR floor " & CStr(FloorBD) & " BD (" & RoleRule & "), raised to " & _
                                       CStr(pMPORLarge) & " BD by the large or illiquid flag (CRE52.51; CRR Art. 285(3))"
                        Else
                            InfoText = RoleText & ": MPOR floor " & CStr(FloorBD) & " BD (" & RoleRule & ")"
                        End If
                        If .ClearingRole = CL_CCP Then
                            If .RetainedVM Then
                                InfoText = InfoText & "; the CCP retains VM and the collateral is not protected, so " & _
                                           "each trade's horizon is the lower of one year and its remaining maturity, at " & _
                                           "least " & CStr(pMinMatBD) & " BD, where it exceeds the MPOR (CRE54.8(3); " & _
                                           "CRR Art. 304(3)(d))"
                            End If
                            InfoText = InfoText & "; " & CcpRiskWeightText(.QCCP, QccpKnown)
                        End If
                        LogMsg DIAG_NS_MPOR_INFO, "", SEV_INFO, SH_NS, NettingSetRef, InfoText & ".", RowNumber
                    End If
                    If .LargeOrIlliquid Then
                        FloorBD = Max2(FloorBD, pMPORLarge)
                    End If
                    EffectiveMPOR = FloorBD + .RemarginBD - 1#
                    If .Disputes Then
                        EffectiveMPOR = 2# * EffectiveMPOR
                    End If
                    If MPOROverride > 0# Then
                        If MPOROverride < EffectiveMPOR Then
                            LogMsg DIAG_NS_MPOR_FLOOR, "MPOR override", SEV_WARN, SH_NS, NettingSetRef, "MPOR override " & CStr(MPOROverride) & _
                                   " BD is below the regulatory floor - " & CStr(EffectiveMPOR) & " BD applied.", RowNumber
                        Else
                            EffectiveMPOR = MPOROverride
                        End If
                    End If
                    .MPOR = EffectiveMPOR
                    .MFMargined = FormulaNumber(SACCR_MaturityFactor(0#, True, .MPOR, pMinMatBD, pBDYear), "SACCR_MaturityFactor")
                ElseIf .ClearingRole = CL_CM Or .ClearingRole = CL_CLIENT Then
                    LogMsg DIAG_NS_CLEARING_UNMARGINED, "Client clearing role", SEV_INFO, SH_NS, NettingSetRef, "Client clearing role " & .ClearingRole & " on an unmargined " & _
                           "netting set: no MPOR floor applies; each trade's maturity factor uses its remaining " & _
                           "maturity (CRE52.48; CRR Art. 279c(1)(a)).", RowNumber
                ElseIf .ClearingRole = CL_CCP Then
                    LogMsg DIAG_NS_CCP_UNMARGINED, "", SEV_INFO, SH_NS, NettingSetRef, CcpRoleText(.QCCP, QccpKnown) & " on an unmargined netting set: no MPOR " & _
                           "floor applies; each trade's maturity factor uses its remaining maturity (CRE52.48; CRR " & _
                           "Art. 279c(1)(a)); " & CcpRiskWeightText(.QCCP, QccpKnown) & ".", RowNumber
                End If
            End With
            KeyAdd mNSIndex, NettingSetRef, mNSCount
NextRow:
        Next i

'------------------------------------------------------------------------------
' CHECK AND SIZE THE ADD-ON ARRAYS
'------------------------------------------------------------------------------
        If mNSCount = 0 Then
            LogMsg DIAG_NS_NONE_VALID, "", SEV_ERROR, SH_NS, "", "No valid netting sets."
            Exit Function
        End If
        ReDim mAddOnU(1 To mNSCount, 1 To AC_COUNT)
        ReDim mAddOnM(1 To mNSCount, 1 To AC_COUNT)
        LoadNettingSets = True

End Function


'
'------------------------------------------------------------------------------
'
'                           TRADE-LEVEL CALCULATION
'
'------------------------------------------------------------------------------
'

Private Sub CheckCounterparties()
'
'------------------------------------------------------------------------------
'                     CHECK THE COUNTERPARTY INPUT
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the rows of the Counterparties sheet and the Counterparty ID of
'   every netting set (#831), and writes each finding to Checks
'
' WHY THIS EXISTS
'   The counterparty input feeds the COREP sheets and the report views,
'   not SA-CCR: a row typed by hand, or loaded, must be checked as the CSV
'   contract checks a file, without the findings ever touching an EAD
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - An empty sheet is valid and gives no line: the input is optional
'   - Each row with data outside the comment column is checked with the
'     rules of the CSV contract: an ID (required, at most 64 characters,
'     no | or #, unique compared case-insensitively), a name (required),
'     the report category, the intragroup and investment-firm flags
'     (#873), the internal EAD limit (a number, not negative), the LEI (form and ISO 7064 MOD 97-10 check
'     digits) and the country (an assigned ISO code); an Excel error value
'     in any of them is invalid, never blank; every finding is an ERROR
'     line
'   - A row with a comment only is not a counterparty: it is skipped, as
'     the input fingerprint, which leaves the comment out, skips it
'   - A netting set whose Counterparty ID is not on the sheet, or is an
'     error value, is a WARNING line; a blank Counterparty ID is not
'     linked and gives none
'   - An accepted counterparty that no row of NettingSets names is an
'     INFO line CP-NO-NETTING-SET with its row (#864)
'   - A counterparty of report category BANK without an LEI is a WARNING
'     line, since COREP C 34.06 reports an institution by its LEI (#903)
'   - Each accepted counterparty, whether it has an LEI or a national
'     code, and its investment-firm flag ("Y", "N", or "" when blank or
'     not a flag) are kept in mCpIndex, mCpKeys, mCpCodes and mCpFirm
'     for CheckCorepInputs, and its row in mCpRows
'
' ERROR POLICY
'   None of its own: a sheet or name that cannot be located has stopped
'   the run in ValidateSchema
'
' DEPENDENCIES
'   GetSheet, TableFirstRow, LastDataRowAny, TableRange, RowHasData, UTxt,
'   SafeStr, IsBlankCell, IsNum, TryBool, KeyAdd, KeyIndex (CORE_Util); IsValidLei,
'   IsValidCountry (CORE_CsvReader); LogMsg, DescribeValue, InCollection
'
' NOTES
'   No finding changes a netting set's status or EAD, and the run class
'   is unchanged: SA-CCR does not read the counterparty input. IsBlankCell
'   reads an error value as blank, so each field is tested with IsError
'   first (Codex on #855). The two references are those the CSV contract
'   declares (#864); SummarizeReferences counts their lines
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CptySheet       As Worksheet     'Counterparties sheet
    Dim NsSheet         As Worksheet     'NettingSets sheet
    Dim Known           As Collection    'Counterparty IDs, upper case, as keys
    Dim Block           As Variant       'A sheet's table, (row, column)
    Dim TopRow          As Long          'First data row of a table
    Dim LastRow         As Long          'Last row with data of a table
    Dim RowNumber       As Long          'Sheet row of Block row i
    Dim i               As Long          'Row within Block
    Dim CptyId          As String        'Counterparty ID as entered
    Dim CptyKey         As String        'The same, upper case
    Dim NettingSetRef   As String        'Netting-set ID, upper case
    Dim FlagValue       As Boolean       'Intragroup or investment firm as read
    Dim CodeText        As String        'A coded or checked field as text
    Dim CategoryInvalid As Boolean       'The report category is not a code or blank
    Dim Position        As Long          'Accepted counterparty, position in mCpKeys; 0 for none
    Dim Referenced()    As Boolean       'Whether a netting set names each accepted counterparty

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'The IDs found, for the netting sets' references
        Set Known = New Collection
        Set CptySheet = GetSheet(SH_CPTY)

'------------------------------------------------------------------------------
' CHECK THE COUNTERPARTIES
'------------------------------------------------------------------------------
    'A row with data in the comment column only is not a counterparty
        TopRow = TableFirstRow(SH_CPTY)
        LastRow = LastDataRowAny(CptySheet, TopRow, CP_NCOLS, 0)
        If LastRow >= TopRow Then
            Block = TableRange(CptySheet, TopRow, 1, LastRow, CP_NCOLS).Value2
            For i = 1 To LastRow - TopRow + 1
                RowNumber = TopRow + i - 1
                If Not RowHasData(Block, i, CP_COMMENT - 1, 0) Then GoTo NextCounterparty

    'The ID: present, well formed and not seen before; a row without a
    'usable ID takes no further check, as a repeated one
                CptyId = Trim$(SafeStr(Block(i, CP_ID)))
                CptyKey = UTxt(Block(i, CP_ID))
                If Len(CptyId) = 0 Then
                    LogMsg DIAG_CP_ID, "Counterparty ID", SEV_ERROR, SH_CPTY, "", _
                           "Row has counterparty data but no ID - row not used.", RowNumber
                    GoTo NextCounterparty
                End If
                If Len(CptyId) > 64 Or InStr(1, CptyId, "|", vbBinaryCompare) > 0 Or _
                   InStr(1, CptyId, "#", vbBinaryCompare) > 0 Then
                    LogMsg DIAG_CP_ID, "Counterparty ID", SEV_ERROR, SH_CPTY, CptyKey, _
                           "Counterparty ID must have at most 64 characters and no | or # - row not used.", RowNumber
                    GoTo NextCounterparty
                End If
                If InCollection(Known, CptyKey) Then
                    LogMsg DIAG_CP_DUP_ID, "Counterparty ID", SEV_ERROR, SH_CPTY, CptyKey, _
                           "Counterparty ID listed twice - row not used.", RowNumber
                    GoTo NextCounterparty
                End If
                Known.Add CptyKey, CptyKey

    'The counterparty and whether it has a code, for the COREP checks
    'after the calculation (#903)
                mCpCount = mCpCount + 1
                If mCpCount > UBound(mCpKeys) Then
                    ReDim Preserve mCpKeys(1 To 2 * UBound(mCpKeys))
                    ReDim Preserve mCpCodes(1 To 2 * UBound(mCpCodes))
                    ReDim Preserve mCpFirm(1 To 2 * UBound(mCpFirm))
                    ReDim Preserve mCpRows(1 To 2 * UBound(mCpRows))
                    ReDim Preserve mCpId(1 To 2 * UBound(mCpId))
                    ReDim Preserve mCpName(1 To 2 * UBound(mCpName))
                    ReDim Preserve mCpCat(1 To 2 * UBound(mCpCat))
                    ReDim Preserve mCpIntra(1 To 2 * UBound(mCpIntra))
                    ReDim Preserve mCpLimit(1 To 2 * UBound(mCpLimit))
                    ReDim Preserve mCpLimitKind(1 To 2 * UBound(mCpLimitKind))
                End If
                mCpKeys(mCpCount) = CptyKey
                mCpRows(mCpCount) = RowNumber
                mCpId(mCpCount) = CptyId
                mCpName(mCpCount) = vbNullString
                mCpCat(mCpCount) = vbNullString
                mCpIntra(mCpCount) = vbNullString
                mCpLimit(mCpCount) = 0#
                mCpLimitKind(mCpCount) = LIMIT_NONE
                If Not IsError(Block(i, CP_NAME)) Then mCpName(mCpCount) = Trim$(SafeStr(Block(i, CP_NAME)))
                mCpCodes(mCpCount) = Len(Trim$(SafeStr(Block(i, CP_LEI)))) > 0 Or _
                                     Len(Trim$(SafeStr(Block(i, CP_NATIONAL)))) > 0
                KeyAdd mCpIndex, CptyKey, mCpCount

    'The name is required, and an error value is not a name
                If IsError(Block(i, CP_NAME)) Then
                    LogMsg DIAG_CP_NAME, "Counterparty name", SEV_ERROR, SH_CPTY, CptyKey, _
                           "Counterparty name is an error value - enter the name.", RowNumber
                ElseIf Len(Trim$(SafeStr(Block(i, CP_NAME)))) = 0 Then
                    LogMsg DIAG_CP_NAME, "Counterparty name", SEV_ERROR, SH_CPTY, CptyKey, _
                           "Counterparty name is required.", RowNumber
                End If

    'The report category, blank for not classified
                If IsError(Block(i, CP_CATEGORY)) Then
                    CategoryInvalid = True
                ElseIf IsBlankCell(Block(i, CP_CATEGORY)) Then
                    CategoryInvalid = False
                Else
                    CodeText = UTxt(Block(i, CP_CATEGORY))
                    CategoryInvalid = (InStr(1, "|" & CP_CATEGORY_CODES & "|", "|" & CodeText & "|", _
                                             vbBinaryCompare) = 0)
                End If
                If Not CategoryInvalid And Not IsError(Block(i, CP_CATEGORY)) Then
                    mCpCat(mCpCount) = UTxt(Block(i, CP_CATEGORY))
                End If
                If CategoryInvalid Then
                    LogMsg DIAG_CP_CATEGORY, "Report category", SEV_ERROR, SH_CPTY, CptyKey, _
                           "Report category must be one of " & Replace(CP_CATEGORY_CODES, "|", ", ") & _
                           ", or blank (found " & DescribeValue(Block(i, CP_CATEGORY)) & ").", RowNumber
                ElseIf UTxt(Block(i, CP_CATEGORY)) = CP_CATEGORY_BANK And Not IsError(Block(i, CP_LEI)) Then
    'A bank is reported in COREP C 34.06 by its LEI (#903)
                    If IsBlankCell(Block(i, CP_LEI)) Then
                        LogMsg DIAG_CP_LEI_REQUIRED, "LEI", SEV_WARN, SH_CPTY, CptyKey, _
                               "Report category BANK without an LEI: COREP C 34.06 reports an institution by " & _
                               "its LEI. The EAD is unaffected.", RowNumber
                    End If
                End If

    'The intragroup flag, blank for not provided
                If Not TryBool(Block(i, CP_INTRAGROUP), False, FlagValue) Then
                    LogMsg DIAG_CP_INTRAGROUP, "Intragroup", SEV_ERROR, SH_CPTY, CptyKey, _
                           "Intragroup must be Y or N, or blank (found " & _
                           DescribeValue(Block(i, CP_INTRAGROUP)) & ").", RowNumber
                ElseIf Not IsBlankCell(Block(i, CP_INTRAGROUP)) Then
                    mCpIntra(mCpCount) = IIf(FlagValue, "Y", "N")
                End If

    'The investment-firm flag, blank for not provided; kept for the
    'detailed sector of COREP C 34.06 (#873)
                mCpFirm(mCpCount) = vbNullString
                If Not TryBool(Block(i, CP_INV_FIRM), False, FlagValue) Then
                    LogMsg DIAG_CP_INV_FIRM, "Investment firm", SEV_ERROR, SH_CPTY, CptyKey, _
                           "Investment firm must be Y or N, or blank (found " & _
                           DescribeValue(Block(i, CP_INV_FIRM)) & ").", RowNumber
                ElseIf Not IsBlankCell(Block(i, CP_INV_FIRM)) Then
                    mCpFirm(mCpCount) = IIf(FlagValue, "Y", "N")
                End If

    'The internal EAD limit: blank for no limit, 0 for a limit of zero
                If IsError(Block(i, CP_LIMIT)) Or Not IsBlankCell(Block(i, CP_LIMIT)) Then
                    mCpLimitKind(mCpCount) = LIMIT_BAD
                    If IsError(Block(i, CP_LIMIT)) Or Not IsNum(Block(i, CP_LIMIT)) Then
                        LogMsg DIAG_CP_LIMIT, "Internal EAD limit", SEV_ERROR, SH_CPTY, CptyKey, _
                               "Internal EAD limit must be a number (found " & _
                               DescribeValue(Block(i, CP_LIMIT)) & ").", RowNumber
                    ElseIf CDbl(Block(i, CP_LIMIT)) < 0# Then
                        LogMsg DIAG_CP_LIMIT, "Internal EAD limit", SEV_ERROR, SH_CPTY, CptyKey, _
                               "Internal EAD limit must not be negative (found " & _
                               DescribeValue(Block(i, CP_LIMIT)) & _
                               ") - leave it blank for no limit.", RowNumber
                    Else
                        mCpLimit(mCpCount) = CDbl(Block(i, CP_LIMIT))
                        mCpLimitKind(mCpCount) = LIMIT_VALID
                    End If
                End If

    'The LEI and the country, by their form
                If IsError(Block(i, CP_LEI)) Or Not IsBlankCell(Block(i, CP_LEI)) Then
                    CodeText = SafeStr(Block(i, CP_LEI))
                    If IsError(Block(i, CP_LEI)) Or Not IsValidLei(CodeText) Then
                        LogMsg DIAG_CP_LEI, "LEI", SEV_ERROR, SH_CPTY, CptyKey, _
                               "LEI must be 18 capital letters or digits and 2 check digits that pass ISO 7064 " & _
                               "MOD 97-10 (found " & DescribeValue(Block(i, CP_LEI)) & ").", RowNumber
                    End If
                End If
                If IsError(Block(i, CP_COUNTRY)) Or Not IsBlankCell(Block(i, CP_COUNTRY)) Then
                    CodeText = SafeStr(Block(i, CP_COUNTRY))
                    If IsError(Block(i, CP_COUNTRY)) Or Not IsValidCountry(CodeText) Then
                        LogMsg DIAG_CP_COUNTRY, "Country", SEV_ERROR, SH_CPTY, CptyKey, _
                               "Country must be an assigned ISO 3166-1 alpha-2 code, as on the Lists sheet (found " & _
                               DescribeValue(Block(i, CP_COUNTRY)) & ").", RowNumber
                    End If
                End If
NextCounterparty:
            Next i
        End If

'------------------------------------------------------------------------------
' CHECK THE NETTING SETS' REFERENCES
'------------------------------------------------------------------------------
    'A Counterparty ID that is an accepted counterparty links it, whether or
    'not its row has a netting-set ID; one that is not, or an error value,
    'is a WARNING line of a netting set with an ID, a row without one being
    'reported by LoadNettingSets; a blank one is not linked (#864)
        ReDim Referenced(0 To mCpCount)
        Set NsSheet = GetSheet(SH_NS)
        TopRow = TableFirstRow(SH_NS)
        LastRow = LastDataRowAny(NsSheet, TopRow, NS_NCOLS, 0)
        If LastRow >= TopRow Then
            Block = TableRange(NsSheet, TopRow, 1, LastRow, NS_NCOLS).Value2
            For i = 1 To LastRow - TopRow + 1
                NettingSetRef = UTxt(Block(i, NS_ID))
                If IsError(Block(i, NS_CPTY_ID)) Then
                    Position = 0
                ElseIf IsBlankCell(Block(i, NS_CPTY_ID)) Then
                    GoTo NextNettingSet
                Else
                    Position = KeyIndex(mCpIndex, UTxt(Block(i, NS_CPTY_ID)))
                End If
                If Position > 0 Then
                    Referenced(Position) = True
                ElseIf Len(NettingSetRef) > 0 Then
                    LogMsg DIAG_NS_CPTY_UNKNOWN, "Counterparty ID", SEV_WARN, SH_NS, _
                        NettingSetRef, _
                        "Counterparty ID " & DescribeValue(Block(i, NS_CPTY_ID)) & " is not on " & SH_CPTY & _
                        " - the netting set is not linked to a counterparty; its EAD is unaffected.", _
                        TopRow + i - 1
                End If
NextNettingSet:
            Next i
        End If

'------------------------------------------------------------------------------
' REPORT THE COUNTERPARTIES NO NETTING SET NAMES
'------------------------------------------------------------------------------
    'An INFO line for each, with its row: the reverse of the reference of
    'the netting sets to their counterparties (#864)
        For Position = 1 To mCpCount
            If Not Referenced(Position) Then
                LogMsg DIAG_CP_NO_NS, "Counterparty ID", SEV_INFO, SH_CPTY, mCpKeys(Position), _
                    "No netting set names this counterparty in its Counterparty ID.", mCpRows(Position)
            End If
        Next Position

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the references
        Set Known = Nothing
        Set CptySheet = Nothing
        Set NsSheet = Nothing

End Sub


Private Sub CheckCorepInputs()
'
'------------------------------------------------------------------------------
'                      CHECK THE COREP C 34 INPUTS
'------------------------------------------------------------------------------
' PURPOSE
'   Ranks the counterparties as COREP C 34.06 does and writes a WARNING
'   line for each input that template would lack (#903)
'
' WHY THIS EXISTS
'   C 34.06 reports the twenty counterparties with the largest exposure
'   value, each with a code and one sector, and ranks every netting set.
'   The inputs that miss one of these do not change an EAD, so the run
'   says so on Checks instead of leaving a cell of the template empty
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the VALID CRR netting sets: their EAD, Counterparty ID and
'     sector, as ComputeNettingSets and LoadNettingSets kept them
'   - A netting set whose Counterparty ID is blank, an error value or not
'     an accepted counterparty cannot be ranked; when at least one VALID
'     CRR netting set is linked, so that the counterparty input is in use,
'     one WARNING line gives their number and EAD (C34-UNRANKED)
'   - The counterparties are ranked by the sum of the EAD of their
'     netting sets, largest first, ties by ID; of the first twenty, one
'     without an LEI or a national code is a WARNING line
'     (C34-CODE-MISSING), one whose netting sets have no sector or
'     disagree on it is a WARNING line (C34-SECTOR), and one whose sector
'     is OFC without an investment-firm flag of Y or N is a WARNING line
'     (C34-INVESTMENT-FIRM, #873), since the detailed sector of column
'     0040 cannot be chosen
'
' ERROR POLICY
'   None of its own: it reads the engine's state only
'
' DEPENDENCIES
'   mNS and mNSCount (LoadNettingSets, ComputeNettingSets); mCpIndex,
'   mCpKeys, mCpCodes, mCpFirm and mCpCount (CheckCounterparties); KeyIndex
'   (CORE_Util); LogMsg
'
' NOTES
'   tools/corep.py (counterparty_rows, run_findings) is the reference of
'   the ranking and of the four findings; docs/corep/C34.md describes
'   them. The twenty largest are chosen by a selection over the
'   counterparties, twenty passes at most, so no sort is needed
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Exposure()     As Double     'EAD of each counterparty's VALID CRR netting sets
    Dim Linked()       As Boolean    'The counterparty has a VALID CRR netting set
    Dim SectorOf()     As String     'Sector of its first such netting set
    Dim SectorMixed()  As Boolean    'Its netting sets disagree on the sector
    Dim Chosen()       As Boolean    'The counterparty is already ranked
    Dim k              As Long       'Netting set, position in mNS
    Dim Position       As Long       'Counterparty, position in mCpKeys
    Dim RankIndex      As Long       'Rank, 1 to C34_TOP_COUNTERPARTIES
    Dim Best           As Long       'Largest counterparty not yet ranked; 0 when none
    Dim UnrankedSets   As Long       'VALID CRR netting sets that cannot be ranked
    Dim UnrankedEAD    As Double     'Their EAD
    Dim LinkedSets     As Long       'VALID CRR netting sets linked to an accepted counterparty

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'One slot per accepted counterparty
        If mCpCount > 0 Then
            ReDim Exposure(1 To mCpCount)
            ReDim Linked(1 To mCpCount)
            ReDim SectorOf(1 To mCpCount)
            ReDim SectorMixed(1 To mCpCount)
            ReDim Chosen(1 To mCpCount)
        End If

'------------------------------------------------------------------------------
' GROUP THE NETTING SETS BY COUNTERPARTY
'------------------------------------------------------------------------------
    'A VALID CRR netting set adds its EAD to its counterparty, or to the
    'exposure that cannot be ranked
        For k = 1 To mNSCount
            With mNS(k)
                If .IsCRR And .EadValid Then
                    Position = 0
                    If Len(.CptyKey) > 0 Then Position = KeyIndex(mCpIndex, .CptyKey)
                    If Position = 0 Then
                        UnrankedSets = UnrankedSets + 1
                        UnrankedEAD = UnrankedEAD + .EadValue
                    Else
                        LinkedSets = LinkedSets + 1
                        Exposure(Position) = Exposure(Position) + .EadValue
                        If Not Linked(Position) Then
                            Linked(Position) = True
                            SectorOf(Position) = .Sector
                        ElseIf StrComp(SectorOf(Position), .Sector, vbBinaryCompare) <> 0 Then
                            SectorMixed(Position) = True
                        End If
                    End If
                End If
            End With
        Next k

'------------------------------------------------------------------------------
' CHECK THE TOP TWENTY
'------------------------------------------------------------------------------
    'Each pass takes the largest counterparty not yet ranked, ties by ID
        For RankIndex = 1 To C34_TOP_COUNTERPARTIES
            Best = 0
            For Position = 1 To mCpCount
                If Linked(Position) And Not Chosen(Position) Then
                    If Best = 0 Then
                        Best = Position
                    ElseIf Exposure(Position) > Exposure(Best) Then
                        Best = Position
                    ElseIf Exposure(Position) = Exposure(Best) And _
                           StrComp(mCpKeys(Position), mCpKeys(Best), vbBinaryCompare) < 0 Then
                        Best = Position
                    End If
                End If
            Next Position
            If Best = 0 Then Exit For
            Chosen(Best) = True
    'C 34.06 column 0020 must always have a value
            If Not mCpCodes(Best) Then
                LogMsg DIAG_C34_CODE_MISSING, "LEI", SEV_WARN, SH_CPTY, mCpKeys(Best), _
                       "Counterparty ranked " & RankIndex & " in COREP C 34.06 has neither an LEI nor a " & _
                       "national code. The EAD is unaffected."
            End If
    'C 34.06 column 0040 needs one sector for the counterparty
            If SectorMixed(Best) Or Len(SectorOf(Best)) = 0 Then
                LogMsg DIAG_C34_SECTOR, "Counterparty sector", SEV_WARN, SH_NS, mCpKeys(Best), _
                       "Counterparty ranked " & RankIndex & " in COREP C 34.06 has no single sector on its " & _
                       "netting sets. The EAD is unaffected."
    'An OFC counterparty is reported as an investment firm or as another
    'financial corporation, which needs its flag (#873)
            ElseIf SectorOf(Best) = "OFC" And Len(mCpFirm(Best)) = 0 Then
                LogMsg DIAG_C34_INV_FIRM, "Investment firm", SEV_WARN, SH_CPTY, mCpKeys(Best), _
                       "Counterparty ranked " & RankIndex & " in COREP C 34.06 has the sector OFC but " & _
                       "Investment firm is not Y or N, so its detailed sector is left empty. The EAD is unaffected."
            End If
        Next RankIndex

'------------------------------------------------------------------------------
' CHECK THE EXPOSURE NOT RANKED
'------------------------------------------------------------------------------
    'Netting sets without an accepted counterparty are outside the ranking;
    'a run that links none does not use the counterparty input
        If UnrankedSets > 0 And LinkedSets > 0 Then
            LogMsg DIAG_C34_UNRANKED, "Counterparty ID", SEV_WARN, SH_RESULTS, "TOTAL " & RG_CRR, _
                   UnrankedSets & " VALID CRR netting set(s) without a counterparty on " & SH_CPTY & _
                   ", EAD " & Format$(UnrankedEAD, "#,##0") & ", are not ranked in COREP C 34.06. " & _
                   "The EAD is unaffected."
        End If

End Sub


Private Sub CheckLimits()
'
'------------------------------------------------------------------------------
'                     COMPARE THE EAD WITH THE LIMITS
'------------------------------------------------------------------------------
' PURPOSE
'   Compares the EAD of each counterparty with its internal limit and the
'   three levels of Params, keeps the rows of the Limits sheet for M_Main
'   and writes a line on Checks for each counterparty that is not OK (#837)
'
' WHY THIS EXISTS
'   The limits are an input of the run: the user reads the result on
'   Limits and on Reports, and Checks keeps the same findings with the
'   run, as every other rule of the engine does
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Uses the netting sets of the default regime, or of the other one
'     when the default has none (the regime Limits shows is kept)
'   - Hands the counterparties and netting sets to CORE_Reports.
'     LimitsFigures and keeps its rows and summary (LimitRows,
'     LimitSummary)
'   - One WARNING line for each ESCALATION and each BREACH (LIMIT-
'     ESCALATION, LIMIT-BREACH), one INFO line for each EARLY WARNING
'     (LIMIT-EARLY-WARNING) and one for a limit of zero with an EAD above
'     zero (LIMIT-ZERO), on the counterparty's row of Counterparties
'   - Levels that are not valid give no status and no line: PRM-LIMITS
'     already said so
'
' ERROR POLICY
'   None of its own: it reads the engine's state only
'
' DEPENDENCIES
'   CORE_Reports.LimitsFigures; mCp* (CheckCounterparties) and mNS
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------
'
    Dim RegimePosition As Long           'Regime shown: 1 CRR, 2 BCBS
    Dim RegimeCode     As String         'Its code
    Dim SetKeys()      As String         'Counterparty key of each netting set of the regime
    Dim SetValid()     As Boolean        'Its EAD was calculated
    Dim SetEad()       As Double         'That EAD
    Dim SetCount       As Long           'Netting sets of the regime
    Dim Figures        As Variant        'CORE_Reports.LimitsFigures
    Dim Table          As Variant        'Its rows
    Dim RowIndex       As Long           'Row of Table
    Dim Position       As Long           'Counterparty, position in mCpKeys
    Dim StatusText     As String         'Status of a row
    Dim UtilisationText As String        'Its utilisation, as a percentage
    Dim k              As Long           'Netting set

'------------------------------------------------------------------------------
' CHOOSE THE REGIME AND GATHER THE NETTING SETS
'------------------------------------------------------------------------------
    'The default regime, or the other one when the default has no netting set
        RegimePosition = RegimeIndex(pRegime)
        If mRegSets(RegimePosition) = 0 And mRegSets(3 - RegimePosition) > 0 Then
            RegimePosition = 3 - RegimePosition
        End If
        RegimeCode = Choose(RegimePosition, RG_CRR, RG_BCBS)
        mLimRegime = RegimeCode
    'The netting sets of that regime, with their counterparty and EAD
        ReDim SetKeys(1 To mNSCount + 1)
        ReDim SetValid(1 To mNSCount + 1)
        ReDim SetEad(1 To mNSCount + 1)
        For k = 1 To mNSCount
            If mNS(k).Regime = RegimeCode Then
                SetCount = SetCount + 1
                SetKeys(SetCount) = mNS(k).CptyKey
                SetValid(SetCount) = mNS(k).EadValid
                SetEad(SetCount) = mNS(k).EadValue
            End If
        Next k

'------------------------------------------------------------------------------
' COMPUTE THE FIGURES
'------------------------------------------------------------------------------
    'The rows and the summary
        Figures = CORE_Reports.LimitsFigures(pLimitsOk, pLimEarly, pLimBreach, pLimEscal, mCpCount, _
                                             mCpId, mCpName, mCpCat, mCpIntra, mCpLimit, mCpLimitKind, _
                                             SetCount, SetKeys, SetValid, SetEad)
        mLimRowCount = Figures(LM_FIG_ROWCOUNT)
        mLimCounts = Figures(LM_FIG_COUNTS)
        mLimAmounts = Figures(LM_FIG_AMOUNTS)
        If mLimRowCount > 0 Then mLimRows = Figures(LM_FIG_ROWS)

'------------------------------------------------------------------------------
' WRITE THE LINES OF CHECKS
'------------------------------------------------------------------------------
    'One line for each counterparty that is not OK, most critical first
        If mLimRowCount > 0 And pLimitsOk Then
            Table = mLimRows
            For RowIndex = 1 To mLimRowCount
                StatusText = SafeStr(Table(RowIndex, LM_STATUS))
                If StatusText <> LS_ESCALATION And StatusText <> LS_BREACH And StatusText <> LS_EARLY Then
                    GoTo NextRow
                End If
                Position = KeyIndex(mCpIndex, UTxt(Table(RowIndex, LM_ID)))
                UtilisationText = vbNullString
                If Not IsEmpty(Table(RowIndex, LM_UTILISATION)) Then
                    UtilisationText = Format$(100# * CDbl(Table(RowIndex, LM_UTILISATION)), "0.0") & "% of the limit"
                End If
                Select Case StatusText
                    Case LS_ESCALATION
                        LogMsg DIAG_LIMIT_ESCALATION, "Internal EAD limit", SEV_WARN, SH_CPTY, mCpKeys(Position), _
                               "ESCALATION: EAD " & Format$(CDbl(Table(RowIndex, LM_EAD)), "#,##0") & " is " & _
                               UtilisationText & " (" & RegimeCode & ").", mCpRows(Position)
                    Case LS_BREACH
                        LogMsg DIAG_LIMIT_BREACH, "Internal EAD limit", SEV_WARN, SH_CPTY, mCpKeys(Position), _
                               "BREACH: EAD " & Format$(CDbl(Table(RowIndex, LM_EAD)), "#,##0") & " is " & _
                               UtilisationText & " (" & RegimeCode & ").", mCpRows(Position)
                    Case Else
                        If Len(UtilisationText) > 0 Then
                            LogMsg DIAG_LIMIT_EARLY, "Internal EAD limit", SEV_INFO, SH_CPTY, mCpKeys(Position), _
                                   "EARLY WARNING: EAD " & Format$(CDbl(Table(RowIndex, LM_EAD)), "#,##0") & _
                                   " is " & UtilisationText & " (" & RegimeCode & ").", mCpRows(Position)
                        Else
                            LogMsg DIAG_LIMIT_ZERO, "Internal EAD limit", SEV_INFO, SH_CPTY, mCpKeys(Position), _
                                   "The limit is zero and the EAD is " & _
                                   Format$(CDbl(Table(RowIndex, LM_EAD)), "#,##0") & " (" & RegimeCode & ").", _
                                   mCpRows(Position)
                        End If
                End Select
NextRow:
            Next RowIndex
        End If

End Sub


Private Sub SummarizeReferences()
'
'------------------------------------------------------------------------------
'                   SUMMARIZE THE REFERENCES BETWEEN SHEETS
'------------------------------------------------------------------------------
' PURPOSE
'   Writes one INFO line REF-SUMMARY for each reference between the input
'   sheets that the CSV contract declares (#864) and that has an orphan or
'   a row that no row refers to, with the number of each
'
' WHY THIS EXISTS
'   The rules between the sheets each report their own lines under their
'   own codes; the user also needs one view of what does not hold
'   together. The references, their codes and their sheets come from the
'   contract (CsvReferenceOf, generated into CORE_CsvSchema), so that the
'   workbook, the Python reference and the documentation read one
'   declaration
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - For each reference, counts the lines already logged under its
'     orphan code and under its unreferenced code: TR-NETTING-SET and
'     NS-NO-TRADES for the legs and their netting sets, NS-COUNTERPARTY-
'     UNKNOWN and CP-NO-NETTING-SET for the netting sets and their
'     counterparties
'   - Writes one INFO line on the referring sheet, its reference the
'     reference's identifier, when either count is above zero: a
'     reference that holds together gives no line, so that a clean run
'     still reads "No issues found." (RUN-CLEAN)
'
' ERROR POLICY
'   None of its own: a reference the generated module does not fill is
'   skipped, which the CSV contract gate prevents
'
' DEPENDENCIES
'   CsvReferenceOf, CsvSpecOf, CSV_REFERENCE_COUNT (CORE_CsvSchema); mLog,
'   mLogCount; LogMsg
'
' NOTES
'   Called after ComputeNettingSets, which writes the NS-NO-TRADES lines,
'   so that every line it counts has been logged; it changes no EAD and
'   no run class
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Engine.SummarizeReferences"

    Dim Reference       As CsvReference    'One reference of the contract
    Dim Spec            As CsvSpec         'The referring file, for its sheet
    Dim Columns()       As CsvColumn       'Its columns, unused
    Dim Rules()         As CsvRule         'Its rules, unused
    Dim Target          As CsvSpec         'The file referred to, for its sheet
    Dim Index           As Long            'Reference, 1 To CSV_REFERENCE_COUNT
    Dim LogIndex        As Long            'Line of the log
    Dim Orphans         As Long            'Lines under the orphan code
    Dim Unreferenced    As Long            'Lines under the unreferenced code

'------------------------------------------------------------------------------
' COUNT AND WRITE
'------------------------------------------------------------------------------
    'One line per reference that does not hold together, with the counts
    'of the lines logged so far
        For Index = 1 To CSV_REFERENCE_COUNT
            If CsvReferenceOf(Index, Reference) Then
                If CsvSpecOf(Reference.Kind, Spec, Columns, Rules) And _
                    CsvSpecOf(Reference.References, Target, Columns, Rules) Then
                    Orphans = 0
                    Unreferenced = 0
                    For LogIndex = 1 To mLogCount
                        Select Case CStr(mLog(CK_CODE_COL, LogIndex))
                            Case Reference.OrphanCode
                                Orphans = Orphans + 1
                            Case Reference.UnreferencedCode
                                Unreferenced = Unreferenced + 1
                            Case Else
                        End Select
                    Next LogIndex
                    If Orphans + Unreferenced > 0 Then
                        LogMsg DIAG_REF_SUMMARY, "", SEV_INFO, Spec.Sheet, Reference.Id, _
                            Spec.Sheet & " " & Reference.ColumnName & " refers to " & Target.Sheet & ": " & _
                            Orphans & " orphan(s) (" & Reference.OrphanSeverity & " " & Reference.OrphanCode & _
                            "), " & Unreferenced & " row(s) of " & Target.Sheet & " that no row names (" & _
                            Reference.UnreferencedSeverity & " " & Reference.UnreferencedCode & ")."
                    End If
                End If
            End If
        Next Index

End Sub


Private Function NsFlag( _
    ByVal RawValue As Variant, _
    ByVal DefaultValue As Boolean, _
    ByVal FieldName As String, _
    ByVal NettingSetRef As String, _
    ByVal RowNumber As Long, _
    ByRef FieldErrors As Long) _
    As Boolean
'
'==============================================================================
'                                    NsFlag
'------------------------------------------------------------------------------
' PURPOSE
'   Read a Y/N field of a netting set strictly: blank takes the default; an
'   unrecognised value is logged and counted as an input error (#35).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result   As Boolean    'Value read

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        If Not TryBool(RawValue, DefaultValue, Result) Then
            FieldErrors = FieldErrors + 1
            LogMsg DIAG_NS_FLAG, FieldName, SEV_ERROR, SH_NS, NettingSetRef, FieldName & " must be Y or N (found " & DescribeValue(RawValue) & ").", RowNumber
        End If
        NsFlag = Result

End Function


Private Function NsRequiredFlag( _
    ByVal RawValue As Variant, _
    ByVal FieldName As String, _
    ByVal NettingSetRef As String, _
    ByVal RowNumber As Long, _
    ByRef FieldErrors As Long) _
    As Boolean
'
'==============================================================================
'                                NsRequiredFlag
'------------------------------------------------------------------------------
' PURPOSE
'   Read a Y/N field of a netting set that has no default: blank is an
'   input error, like an unrecognised value (#112).
'
' UPDATED
'   2026-10-22
'==============================================================================
'
        If IsBlankCell(RawValue) And Not IsError(RawValue) Then
            FieldErrors = FieldErrors + 1
            LogMsg DIAG_NS_CCP_FLAG_REQUIRED, FieldName, SEV_ERROR, SH_NS, NettingSetRef, FieldName & " (Y/N) is required for Client clearing role CCP.", _
                   RowNumber
        Else
            NsRequiredFlag = NsFlag(RawValue, False, FieldName, NettingSetRef, RowNumber, FieldErrors)
        End If

End Function


Private Function CcpRoleText( _
    ByVal Qualifying As Boolean, _
    ByVal Known As Boolean) _
    As String
'
'==============================================================================
'                                 CcpRoleText
'------------------------------------------------------------------------------
' PURPOSE
'   Name a CCP netting set's role on Checks: a clearing member's trade
'   exposure to a qualifying or a non-qualifying CCP (#112). When the QCCP
'   field is blank or invalid (Known is False) the status is unknown, and
'   the line says so rather than naming one.
'
' UPDATED
'   2026-10-22
'==============================================================================
'
        If Not Known Then
            CcpRoleText = "Trade exposure to a CCP of unknown QCCP status"
        ElseIf Qualifying Then
            CcpRoleText = "Trade exposure to a QCCP"
        Else
            CcpRoleText = "Trade exposure to a non-qualifying CCP"
        End If

End Function


Private Function CcpRiskWeightText( _
    ByVal Qualifying As Boolean, _
    ByVal Known As Boolean) _
    As String
'
'==============================================================================
'                              CcpRiskWeightText
'------------------------------------------------------------------------------
' PURPOSE
'   State the risk weight that applies to a CCP trade exposure. K-SACCR
'   calculates exposure values only, so the weight is stated, not applied;
'   for a non-qualifying CCP it depends on the CCP's counterparty category
'   and credit quality, which the workbook does not take (#112). With the
'   QCCP status unknown, no rule is named.
'
' UPDATED
'   2026-10-22
'==============================================================================
'
        If Not Known Then
            CcpRiskWeightText = "risk weight not stated: the QCCP status is not a valid Y or N"
        ElseIf Qualifying Then
            CcpRiskWeightText = "risk weight 2% (CRE54.7; CRR Art. 306(1)(a)), not applied"
        Else
            CcpRiskWeightText = "standardised risk weight of the CCP (CRE54.41; CRR Art. 306(1)(b)), to be " & _
                                "determined outside K-SACCR"
        End If

End Function


Private Function NsCode( _
    ByVal RawValue As Variant, _
    ByVal DefaultValue As String, _
    ByVal AllowedCodes As String, _
    ByVal FieldName As String, _
    ByVal NettingSetRef As String, _
    ByVal RowNumber As Long, _
    ByRef FieldErrors As Long) _
    As String
'
'==============================================================================
'                                    NsCode
'------------------------------------------------------------------------------
' PURPOSE
'   Read a coded field of a netting set strictly: blank takes the default;
'   a value that is not one of the allowed codes, or an Excel error value,
'   is logged and counted as an input error (#35).
'
' INPUTS
'   AllowedCodes: the accepted codes, upper case, separated by "|".
'
' RETURNS
'   The code in upper case, or the default.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Code   As String    'Value read, upper case

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        Code = UTxt(RawValue)
        If IsError(RawValue) Or (Len(Code) > 0 And InStr(1, "|" & AllowedCodes & "|", "|" & Code & "|") = 0) Then
            FieldErrors = FieldErrors + 1
            LogMsg DIAG_NS_CODE, FieldName, SEV_ERROR, SH_NS, NettingSetRef, FieldName & " must be " & Replace(AllowedCodes, "|", ", ") & _
                   " or blank (found " & DescribeValue(RawValue) & ").", RowNumber
            NsCode = DefaultValue
        ElseIf Len(Code) = 0 Then
            NsCode = DefaultValue
        Else
            NsCode = Code
        End If

End Function


Private Function NsNumber( _
    ByVal RawValue As Variant, _
    ByVal DefaultValue As Double, _
    ByVal FieldName As String, _
    ByVal NettingSetRef As String, _
    ByVal RowNumber As Long, _
    ByRef FieldErrors As Long) _
    As Double
'
'==============================================================================
'                                   NsNumber
'------------------------------------------------------------------------------
' PURPOSE
'   Read a numeric field of a netting set strictly: blank takes the
'   default; a value that is not a number, text or an Excel error value,
'   is logged and counted as an input error (#35).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result   As Double    'Value read

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        If Not TryDbl(RawValue, DefaultValue, Result) Then
            FieldErrors = FieldErrors + 1
            LogMsg DIAG_NS_NUMBER, FieldName, SEV_ERROR, SH_NS, NettingSetRef, FieldName & " must be a number (found " & DescribeValue(RawValue) & ").", RowNumber
        End If
        NsNumber = Result

End Function


Private Function TradeDate( _
    ByVal RawValue As Variant, _
    ByVal FieldName As String, _
    ByRef IsValid As Boolean, _
    ByRef Reasons As String) _
    As Double
'
'==============================================================================
'                                  TradeDate
'------------------------------------------------------------------------------
' PURPOSE
'   Read a trade date: blank is "not given" (-1); a value that is not a
'   date makes the trade invalid instead of being treated as blank (#35).
'
' RETURNS
'   The date serial, or -1 when blank or unreadable.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        TradeDate = ToSerial(RawValue)
        If TradeDate < 0# Then
            If IsError(RawValue) Or Not IsBlankCell(RawValue) Then
                AddErr DIAG_TR_DATE, FieldName, IsValid, Reasons, FieldName & " is not a date (found " & DescribeValue(RawValue) & ")"
            End If
            TradeDate = -1#
        End If

End Function


Private Function TradeText( _
    ByVal RawValue As Variant, _
    ByVal FieldName As String, _
    ByRef IsValid As Boolean, _
    ByRef Reasons As String) _
    As String
'
'==============================================================================
'                                  TradeText
'------------------------------------------------------------------------------
' PURPOSE
'   Read an optional text field of a trade, upper case. A blank field is ""
'   and takes the caller's default; an Excel error value, such as #N/A from
'   a broken lookup, makes the trade invalid instead of being read as blank
'   and taking that default (#194).
'
' RETURNS
'   The trimmed upper-case text; "" when blank or an error value.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        If IsError(RawValue) Then
            AddErr DIAG_TR_TEXT, FieldName, IsValid, Reasons, FieldName & " must be text or blank (found an error value)"
        End If
        TradeText = UTxt(RawValue)

End Function


Private Function DescribeValue( _
    ByVal Content As Variant) _
    As String
'
'==============================================================================
'                                DescribeValue
'------------------------------------------------------------------------------
' PURPOSE
'   Describe a cell value for a message: its text in quotes, or "an error
'   value" for #N/A and the like.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        If IsError(Content) Then
            DescribeValue = "an error value"
        Else
            DescribeValue = "'" & SafeStr(Content) & "'"
        End If

End Function


Private Sub AddErr( _
    ByVal DiagnosticCode As String, _
    ByVal FieldName As String, _
    ByRef IsValid As Boolean, _
    ByRef Reasons As String, _
    ByVal Reason As String)
'
'==============================================================================
'                                    AddErr
'------------------------------------------------------------------------------
' PURPOSE
'   Mark the current trade as invalid and append the reason.
'
' INPUTS
'   IsValid: set to False.
'   Reasons: the trade's reasons so far; Reason is appended after "; ".
'   Reason: the reason.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' APPEND
'------------------------------------------------------------------------------
        LogMsg DiagnosticCode, FieldName, SEV_ERROR, SH_TRADES, mDiagnosticTradeID, Reason, mDiagnosticTradeRow
        IsValid = False
        If Len(Reasons) > 0 Then
            Reasons = Reasons & "; "
        End If
        Reasons = Reasons & Reason

End Sub


Private Sub AddWarn( _
    ByVal DiagnosticCode As String, _
    ByVal FieldName As String, _
    ByRef Warnings As String, _
    ByVal Warning As String)
'
'==============================================================================
'                                   AddWarn
'------------------------------------------------------------------------------
' PURPOSE
'   Append a warning for the current trade; the trade stays valid.
'
' INPUTS
'   Warnings: the trade's warnings so far; Warning is appended after "; ".
'   Warning: the warning.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' APPEND
'------------------------------------------------------------------------------
        LogMsg DiagnosticCode, FieldName, SEV_WARN, SH_TRADES, mDiagnosticTradeID, Warning, mDiagnosticTradeRow
        If Len(Warnings) > 0 Then
            Warnings = Warnings & "; "
        End If
        Warnings = Warnings & Warning

End Sub

Private Sub CheckEconomicTrades( _
    ByRef InputBlock As Variant, _
    ByVal DataRowCount As Long, _
    ByVal TopRow As Long)
'
'------------------------------------------------------------------------------
'                     GROUP THE LEGS INTO ECONOMIC TRADES
'------------------------------------------------------------------------------
' PURPOSE
'   Groups the Trades rows into economic trades (#38) and finds the groups
'   that cannot be used
'
' WHY THIS EXISTS
'   Each row is a leg with a unique Trade ID; legs sharing an Economic
'   trade ID form one economic trade, and a row with a blank Economic trade
'   ID is a whole trade on its own. The rules below keep a decomposed trade
'   from counting its MtM twice or from being split where the regulation
'   does not allow it
'
' INPUTS
'   InputBlock
'     The Trades block read by ProcessTrades, (row, column); read only
'
'   DataRowCount
'     Rows in InputBlock
'
'   TopRow
'     Sheet row of InputBlock row 1, for the messages
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   An economic trade with legs is rejected, every leg with it, when:
'     - not exactly one leg has MtM leg = Y, or a leg that is not the MtM
'       leg has a MtM other than 0: the economic MtM must be counted once
'     - its legs are in different netting sets, and so possibly different
'       regimes
'     - two of its legs are in the same asset class and not both options:
'       only option structures may be split into options [CRE52 FAQ on
'       decomposition, CRE52.42(4), CRE52.43; CRR Art. 274(6)], while legs
'       in different asset classes map one transaction to several risk
'       categories [CRE52.28; CRR Art. 277(3)]
'     - a MtM leg flag is not Y, N or blank, or a whole trade is flagged N
'     - its legs differ in settlement type (blank read as N) or next reset
'       date (#360)
'
' ERROR POLICY
'   A rule broken is recorded with AddGroupError, not raised; an unexpected
'   error raises to ProcessTrades
'
' DEPENDENCIES
'   AddGroupError, KeyIndex, KeyAdd, SafeStr, UTxt, ToSerial, IsNum,
'   DescribeValue
'
' NOTES
'   InputBlock is passed by reference so that the block is not copied
'   (#771); nothing here writes to it
'
' STATE OWNERSHIP
'   Fills mRowGroup, mGrpError and mGrpRejected (zeroed) and sets
'   mEconRead; adds one economic trade per group to its netting set's
'   EconTrades
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME              As String = "CORE_Engine.CheckEconomicTrades"

    Dim Groups                   As Collection    'Group number by key: E|economic ID or L|trade ID
    Dim ClassEntries             As Collection    'Per group and asset class: index into ClassLegs
    Dim GroupName()              As String        'Economic trade ID, or the Trade ID of a whole trade
    Dim GroupNS()                As String        'Netting set of the first leg
    Dim GroupLegs()              As Long          'Legs of the group
    Dim GroupMtmLegs()           As Long          'Legs flagged Y
    Dim GroupHasEconomicID()     As Boolean       'The group has an Economic trade ID
    Dim GroupSettlement()        As String        'Settlement type of the first leg, blank read as N
    Dim GroupReset()             As Double        'Next reset date of the first leg; -1 when blank
    Dim ClassLegs()              As Long          'Legs in one asset class of one group
    Dim ClassLinearLegs()        As Long          'Of those, legs that are not options
    Dim ClassGroup()             As Long          'Group of each asset-class entry
    Dim ClassName()              As String        'Asset class of each entry
    Dim ClassCount               As Long          'Asset-class entries
    Dim RowIndex                 As Long          'Data row
    Dim GroupIndex               As Long          'Group number
    Dim ClassIndex               As Long          'Asset-class entry
    Dim TradeID                  As String        'Trade ID of the row
    Dim EconomicID               As String        'Economic trade ID of the row
    Dim GroupKey                 As String        'Key of the row's group
    Dim MtmLegFlag               As String        'MtM leg flag of the row
    Dim NSPosition               As Long          'Netting set of a new group; 0 if unknown
    Dim Settlement               As String        'Settlement type of the row, blank read as N

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'One slot per row for the module's arrays and the group's working arrays
        ReDim mRowGroup(0 To DataRowCount)
        ReDim mGrpError(0 To DataRowCount)
        ReDim mGrpFindings(0 To DataRowCount)
        ReDim mGrpRejected(0 To DataRowCount)
        ReDim GroupName(0 To DataRowCount)
        ReDim GroupNS(0 To DataRowCount)
        ReDim GroupLegs(0 To DataRowCount)
        ReDim GroupMtmLegs(0 To DataRowCount)
        ReDim GroupHasEconomicID(0 To DataRowCount)
        ReDim GroupSettlement(0 To DataRowCount)
        ReDim GroupReset(0 To DataRowCount)
        ReDim ClassLegs(1 To DataRowCount + 1)
        ReDim ClassLinearLegs(1 To DataRowCount + 1)
        ReDim ClassGroup(1 To DataRowCount + 1)
        ReDim ClassName(1 To DataRowCount + 1)
    'No group and no asset-class entry yet
        Set Groups = New Collection
        Set ClassEntries = New Collection
        mEconRead = 0
        ClassCount = 0

'------------------------------------------------------------------------------
' GROUP THE LEGS
'------------------------------------------------------------------------------
    'Each row with a Trade ID joins the group of its Economic trade ID, or
    'is a group of its own
        For RowIndex = 1 To DataRowCount
            TradeID = SafeStr(InputBlock(RowIndex, TR_ID))
            If Len(TradeID) > 0 Then
                EconomicID = SafeStr(InputBlock(RowIndex, TR_ECON))
                Settlement = UTxt(InputBlock(RowIndex, TR_SETTLE))
                If Len(Settlement) = 0 Then
                    Settlement = ST_NONE
                End If
                If Len(EconomicID) = 0 Then
                    GroupKey = "L|" & UCase$(TradeID)
                Else
                    GroupKey = "E|" & UCase$(EconomicID)
                End If
                GroupIndex = KeyIndex(Groups, GroupKey)
                If GroupIndex = 0 Then
                    mEconRead = mEconRead + 1
                    GroupIndex = mEconRead
                    KeyAdd Groups, GroupKey, GroupIndex
                    GroupName(GroupIndex) = IIf(Len(EconomicID) = 0, TradeID, EconomicID)
                    GroupHasEconomicID(GroupIndex) = (Len(EconomicID) > 0)
                    GroupSettlement(GroupIndex) = Settlement
                    GroupReset(GroupIndex) = ToSerial(InputBlock(RowIndex, TR_RESET))
                    GroupNS(GroupIndex) = UTxt(InputBlock(RowIndex, TR_NS))
                    NSPosition = KeyIndex(mNSIndex, GroupNS(GroupIndex))
                    If NSPosition > 0 Then
                        mNS(NSPosition).EconTrades = mNS(NSPosition).EconTrades + 1
                    End If
                ElseIf GroupHasEconomicID(GroupIndex) Then
                    If UTxt(InputBlock(RowIndex, TR_NS)) <> GroupNS(GroupIndex) Then
                        AddGroupError DIAG_ECON_NETTING_SET, "Netting set ID", GroupIndex, _
                            "its legs are in different netting sets (" & GroupNS(GroupIndex) & ", " & _
                            UTxt(InputBlock(RowIndex, TR_NS)) & ")"
                    End If
    'The legs decompose one contractual trade, so they share its settlement
    'arrangement; separately contracted trades have their own Economic
    'trade ID, or none, and may differ (#360)
                    If Settlement <> GroupSettlement(GroupIndex) Then
                        AddGroupError DIAG_ECON_SETTLEMENT, "Settlement type", GroupIndex, _
                            "its legs have different settlement types (" & GroupSettlement(GroupIndex) & _
                            ", " & Settlement & ")"
                    ElseIf ToSerial(InputBlock(RowIndex, TR_RESET)) <> GroupReset(GroupIndex) Then
                        AddGroupError DIAG_ECON_RESET, "Next reset date", GroupIndex, _
                            "its legs have different next reset dates"
                    End If
                End If
                mRowGroup(RowIndex) = GroupIndex
                GroupLegs(GroupIndex) = GroupLegs(GroupIndex) + 1
                If IsError(InputBlock(RowIndex, TR_ECON)) Then
                    AddGroupError DIAG_ECON_ID, "Economic trade ID", GroupIndex, _
                        "Economic trade ID must be text or blank (found an error value on row " & _
                        (TopRow + RowIndex - 1) & ")"
                End If
    'The MtM leg flag: Y, N or blank (N for a leg, Y for a whole trade); an
    'error value is not read as blank
                MtmLegFlag = UTxt(InputBlock(RowIndex, TR_MTMLEG))
                If IsError(InputBlock(RowIndex, TR_MTMLEG)) Then
                    AddGroupError DIAG_ECON_MTM_FLAG, "MtM leg", GroupIndex, _
                        "MtM leg must be Y or N (found an error value on row " & (TopRow + RowIndex - 1) & ")"
                ElseIf MtmLegFlag = "Y" Then
                    GroupMtmLegs(GroupIndex) = GroupMtmLegs(GroupIndex) + 1
                ElseIf MtmLegFlag = "N" Then
                    If Not GroupHasEconomicID(GroupIndex) Then
                        AddGroupError DIAG_ECON_WHOLE_MTM, "MtM leg", GroupIndex, _
                            "a trade without an Economic trade ID carries its own MtM, so " & _
                            "MtM leg must be Y or blank"
                    End If
                ElseIf Len(MtmLegFlag) > 0 Then
                    AddGroupError DIAG_ECON_MTM_FLAG, "MtM leg", GroupIndex, _
                        "MtM leg must be Y or N (found " & DescribeValue(InputBlock(RowIndex, TR_MTMLEG)) & _
                        " on row " & (TopRow + RowIndex - 1) & ")"
                End If
    'Asset classes of the group's legs, for the decomposition rule
                ClassIndex = KeyIndex(ClassEntries, GroupIndex & "|" & UTxt(InputBlock(RowIndex, TR_AC)))
                If ClassIndex = 0 Then
                    ClassCount = ClassCount + 1
                    ClassIndex = ClassCount
                    KeyAdd ClassEntries, GroupIndex & "|" & UTxt(InputBlock(RowIndex, TR_AC)), ClassIndex
                    ClassGroup(ClassIndex) = GroupIndex
                    ClassName(ClassIndex) = UTxt(InputBlock(RowIndex, TR_AC))
                End If
                ClassLegs(ClassIndex) = ClassLegs(ClassIndex) + 1
                If UTxt(InputBlock(RowIndex, TR_INSTR)) <> "OPTION" Then
                    ClassLinearLegs(ClassIndex) = ClassLinearLegs(ClassIndex) + 1
                End If
            End If
        Next RowIndex

'------------------------------------------------------------------------------
' CHECK EACH ECONOMIC TRADE
'------------------------------------------------------------------------------
    'The MtM is counted once: exactly one MtM leg
        For GroupIndex = 1 To mEconRead
            If GroupHasEconomicID(GroupIndex) And GroupMtmLegs(GroupIndex) <> 1 Then
                AddGroupError DIAG_ECON_MTM_COUNT, "MtM leg", GroupIndex, _
                    "exactly one leg must be the MtM leg (MtM leg = Y), found " & GroupMtmLegs(GroupIndex)
            End If
        Next GroupIndex
    'And 0 on every other leg
        For RowIndex = 1 To DataRowCount
            GroupIndex = mRowGroup(RowIndex)
            If GroupIndex > 0 Then
                If GroupHasEconomicID(GroupIndex) And UTxt(InputBlock(RowIndex, TR_MTMLEG)) <> "Y" And _
                    IsNum(InputBlock(RowIndex, TR_MTM)) Then
                    If CDbl(InputBlock(RowIndex, TR_MTM)) <> 0# Then
                        AddGroupError DIAG_ECON_MTM_VALUE, "MtM", GroupIndex, _
                            "leg " & SafeStr(InputBlock(RowIndex, TR_ID)) & " is not the MtM leg, so its MtM " & _
                            "must be 0 (found " & DescribeValue(InputBlock(RowIndex, TR_MTM)) & ")"
                    End If
                End If
            End If
        Next RowIndex
    'Legs in one asset class must all be options: a linear product is not
    'split into legs of the same class. A Trade ID repeated without an
    'Economic trade ID is not a group: ProcessTrades rejects the repeat
        For ClassIndex = 1 To ClassCount
            If GroupHasEconomicID(ClassGroup(ClassIndex)) And ClassLegs(ClassIndex) > 1 And _
                ClassLinearLegs(ClassIndex) > 0 Then
                AddGroupError DIAG_ECON_ASSET_CLASS, "", ClassGroup(ClassIndex), _
                    "it has " & ClassLegs(ClassIndex) & " legs in asset class " & ClassName(ClassIndex) & _
                    " that are not all options: only an option structure may be split into " & _
                    "options (CRE52.42-43; CRR Art. 274(6)), and one risk category takes " & _
                    "one leg (CRR Art. 277(3))"
            End If
        Next ClassIndex
    'Name the economic trade in front of its errors
        For GroupIndex = 1 To mEconRead
            If Len(mGrpError(GroupIndex)) > 0 Then
                mGrpError(GroupIndex) = "economic trade " & GroupName(GroupIndex) & ": " & mGrpError(GroupIndex)
            End If
        Next GroupIndex

End Sub


Private Sub AddGroupError( _
    ByVal DiagnosticCode As String, _
    ByVal FieldName As String, _
    ByVal GroupNumber As Long, _
    ByVal Reason As String)
'
'==============================================================================
'                                AddGroupError
'------------------------------------------------------------------------------
' PURPOSE
'   Add a reason why economic trade GroupNumber is rejected, once.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        If InStr(1, mGrpError(GroupNumber), Reason, vbBinaryCompare) = 0 Then
            If mGrpFindings(GroupNumber) Is Nothing Then Set mGrpFindings(GroupNumber) = New Collection
            mGrpFindings(GroupNumber).Add Array(DiagnosticCode, FieldName, Reason)
            If Len(mGrpError(GroupNumber)) > 0 Then
                mGrpError(GroupNumber) = mGrpError(GroupNumber) & "; "
            End If
            mGrpError(GroupNumber) = mGrpError(GroupNumber) & Reason
        End If

End Sub


Private Sub LogGroupFindings(ByVal GroupNumber As Long)
'
'==============================================================================
' PURPOSE
'   Emit each economic-trade violation for the current leg without parsing text.
'==============================================================================
'
    Dim Finding As Variant    'Code, field and message
        If mGrpFindings(GroupNumber) Is Nothing Then Exit Sub
        For Each Finding In mGrpFindings(GroupNumber)
            LogMsg CStr(Finding(0)), CStr(Finding(1)), SEV_ERROR, SH_TRADES, _
                   mDiagnosticTradeID, CStr(Finding(2)), mDiagnosticTradeRow
        Next Finding
End Sub

Private Sub ProcessTrades( _
    ByVal WriteOutputs As Boolean)
'
'------------------------------------------------------------------------------
'                            CALCULATE EVERY TRADE
'------------------------------------------------------------------------------
' PURPOSE
'   Validates and calculates every trade on the Trades sheet, adds each
'   valid trade to its bucket, and writes one TradeCalc row per trade,
'   valid or not
'
' WHY THIS EXISTS
'   The trade-level quantities feed the hedging sets, the add-ons and the
'   checks: one pass over the Trades block computes them all, in a fixed
'   order on one tTrade record (#60, #360)
'
' INPUTS
'   WriteOutputs
'     True writes the TradeCalc sheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the Trades block once, as Value2; with no trade, logs
'     DIAG_TR_EMPTY and clears TradeCalc
'   - Groups the legs into economic trades (CheckEconomicTrades)
'   - For each row: classification, supervisory factor, amounts in the
'     reporting currency, time to maturity, supervisory delta, adjusted
'     notional, maturity factor and effective notional, in the order
'     ReadTradeClass, ReadTradeAmounts, ReadTradeDates,
'     ReadTradeSettlement, TradeDelta, TradeHedgingSet, UseTrade and
'     TradeCalcRow
'   - Says how far it is every PROGRESS_EVERY rows (ReportProgress, #807)
'   - Counts the economic trades none of whose legs was rejected
'   - Writes TradeCalc, formats its columns, and formats the lambda of the
'     commodity rows as a number (FormatCommodityLambdas, #708)
'
' ERROR POLICY
'   An invalid trade is logged with all its reasons and left out of the
'   calculation; an unexpected error raises to the caller
'
' DEPENDENCIES
'   CheckEconomicTrades, ReadTradeClass, ReadTradeAmounts, ReadTradeDates,
'   ReadTradeSettlement, TradeDelta, TradeHedgingSet, UseTrade,
'   TradeCalcRow, WriteBlock, FormatColumns, FormatCommodityLambdas,
'   ReportProgress
'
' NOTES
'   Trade starts from FreshTrade for every row, so nothing of the previous
'   trade reaches the next output row
'
' STATE OWNERSHIP
'   Adds to mBk through AddToBucket, adds MtM and trade counts to mNS, and
'   updates mTradesRead, mTradesUsed, mGrpRejected and mEconUsed;
'   CheckEconomicTrades fills the economic-trade arrays first
'
' REFERENCE
'   CRE52.30 to CRE52.52 for the trade-level quantities; CRR Art. 277 to
'   280f for OT and the regime rules
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME        As String = "CORE_Engine.ProcessTrades"

    Dim TradesSheet        As Worksheet     'Trades sheet
    Dim TradeCalcSheet     As Worksheet     'TradeCalc sheet
    Dim OutputTop          As Long          'First TradeCalc data row
    Dim LastRow            As Long          'Last row with a trade ID
    Dim TopRow             As Long          'First data row, below the headers
    Dim DataRowCount       As Long          'Number of rows to read
    Dim RowIndex           As Long          'Row within InputBlock
    Dim RowNumber          As Long          'Sheet row of InputBlock row RowIndex
    Dim InputBlock         As Variant       'Input block, (row, column)
    Dim OutputBlock()      As Variant       'TradeCalc rows, (row, column)
    Dim OutputCount        As Long          'TradeCalc rows filled
    Dim SeenIDs            As Collection    'Trade IDs seen so far, mapped to their sheet row
    Dim NSPosition         As Long          'Netting set of a row without a trade ID
    Dim Trade              As tTrade        'The trade being processed
    Dim FreshTrade         As tTrade        'Every field at its default, to reset Trade
    Dim GroupIndex         As Long          'Economic trade

'------------------------------------------------------------------------------
' READ THE INPUT BLOCK
'------------------------------------------------------------------------------
    'With no trades there is nothing to calculate; the old TradeCalc rows
    'are cleared so they cannot be mistaken for results
        Set TradesSheet = GetSheet(SH_TRADES)
        TopRow = TableFirstRow(SH_TRADES)
        LastRow = LastDataRowAny(TradesSheet, TopRow, TR_NCOLS, TR_COMMENT)
        If LastRow < TopRow Then
            LogMsg DIAG_TR_EMPTY, "", SEV_ERROR, SH_TRADES, "", "No trades found."
            If WriteOutputs Then
                ClearOutputBlock GetSheet(SH_TRADECALC), OutputFirstRow(SH_TRADECALC), TC_NCOLS
            End If
            Exit Sub
        End If
        DataRowCount = LastRow - TopRow + 1
    'Value2 gives the stored values: a Currency or Accounting format would
    'otherwise round a price or rate to four decimals, and dates come as
    'serials, which ToSerial reads (#196)
        InputBlock = TableRange(TradesSheet, TopRow, 1, LastRow, TR_NCOLS).Value2
        ReDim OutputBlock(1 To DataRowCount, 1 To TC_NCOLS)
        OutputCount = 0

'------------------------------------------------------------------------------
' PROCESS EACH TRADE
'------------------------------------------------------------------------------
    'Group the legs into economic trades before any leg is used
        CheckEconomicTrades InputBlock, DataRowCount, TopRow
        Set SeenIDs = New Collection
    'An empty row is skipped. A row with data but no trade ID is rejected,
    'and so is a repeated trade ID; either makes its netting set INCOMPLETE
    '(#35)
        For RowIndex = 1 To DataRowCount
            If (RowIndex - 1) Mod PROGRESS_EVERY = 0 Then
                ReportProgress 0.05 + 0.65 * (RowIndex - 1) / DataRowCount, _
                               "calculating trade " & RowIndex & " of " & DataRowCount
            End If
            RowNumber = TopRow + RowIndex - 1
            Trade = FreshTrade
            Trade.tid = SafeStr(InputBlock(RowIndex, TR_ID))
            mDiagnosticTradeID = Trade.tid
            mDiagnosticTradeRow = RowNumber
            If Len(Trade.tid) = 0 Then
                If RowHasData(InputBlock, RowIndex, TR_NCOLS, TR_COMMENT) Then
                    mTradesRead = mTradesRead + 1
                    LogMsg DIAG_TR_ID_MISSING, "Trade ID", SEV_ERROR, SH_TRADES, "", _
                        "Row has trade data but no Trade ID - trade rejected.", RowNumber
                    NSPosition = KeyIndex(mNSIndex, UTxt(InputBlock(RowIndex, TR_NS)))
                    If NSPosition > 0 Then
                        mNS(NSPosition).Rejected = mNS(NSPosition).Rejected + 1
                    End If
                End If
                GoTo NextTrade
            End If
            mTradesRead = mTradesRead + 1
            Trade.ok = True
            Trade.pairSign = 1#
            ReadTradeClass Trade, InputBlock, RowIndex, RowNumber, SeenIDs
            ReadTradeAmounts Trade, InputBlock, RowIndex
            ReadTradeDates Trade, InputBlock, RowIndex
            ReadTradeSettlement Trade, InputBlock, RowIndex
            TradeDelta Trade, InputBlock, RowIndex
            TradeHedgingSet Trade
            UseTrade Trade, RowNumber
            If Not Trade.ok And Trade.nsIdx > 0 Then
                mNS(Trade.nsIdx).Rejected = mNS(Trade.nsIdx).Rejected + 1
            End If
            If Not Trade.ok Then
                mGrpRejected(mRowGroup(RowIndex)) = mGrpRejected(mRowGroup(RowIndex)) + 1
            End If
            OutputCount = OutputCount + 1
            TradeCalcRow Trade, OutputBlock, OutputCount
NextTrade:
        Next RowIndex

'------------------------------------------------------------------------------
' COUNT THE ECONOMIC TRADES USED
'------------------------------------------------------------------------------
    'An economic trade is used when none of its legs was rejected
        For GroupIndex = 1 To mEconRead
            If mGrpRejected(GroupIndex) = 0 Then
                mEconUsed = mEconUsed + 1
            End If
        Next GroupIndex

'------------------------------------------------------------------------------
' WRITE TRADECALC
'------------------------------------------------------------------------------
    'Write the rows, format the columns, and the commodity lambdas apart
        If WriteOutputs Then
            Set TradeCalcSheet = GetSheet(SH_TRADECALC)
            OutputTop = OutputFirstRow(SH_TRADECALC)
            ClearOutputBlock TradeCalcSheet, OutputTop, TC_NCOLS
            WriteBlock TradeCalcSheet, OutputTop, OutputBlock, OutputCount, TC_NCOLS
            FormatColumns TradeCalcSheet, OutputTop, OutputCount, _
                "@|@|@|@|@|@|0.00%|#,##0|#,##0|0.0000|0.0000|0.0000|0.0000|0.0000|#,##0|0.0000|0.0000|0.0000|#,##0|#,##0|0|#,##0|0.0000%|@|@"
            FormatCommodityLambdas TradeCalcSheet, OutputTop, OutputBlock, OutputCount
        End If

End Sub

Private Sub FormatCommodityLambdas( _
    ByVal TradeCalcSheet As Worksheet, _
    ByVal OutputTop As Long, _
    ByRef OutputBlock() As Variant, _
    ByVal OutputCount As Long)
'
'------------------------------------------------------------------------------
'                         FORMAT THE COMMODITY LAMBDAS
'------------------------------------------------------------------------------
' PURPOSE
'   Formats the lambda of the commodity rows of TradeCalc as a number,
'   one range per run of consecutive commodity rows
'
' WHY THIS EXISTS
'   A commodity lambda shifts a price, not a rate, so it is a number where
'   the column shows a percentage (#708); setting the format once per run
'   rather than once per row saves a call of Excel per commodity trade
'   (#771)
'
' INPUTS
'   TradeCalcSheet
'     The TradeCalc sheet
'
'   OutputTop
'     The first TradeCalc data row
'
'   OutputBlock
'     The TradeCalc rows written, (row, column)
'
'   OutputCount
'     The rows of OutputBlock written
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Walks the rows once; a run of rows whose asset class is CO gets the
'   format 0.0000 in the lambda column when it ends
'
' ERROR POLICY
'   None here: an error raises to ProcessTrades
'
' DEPENDENCIES
'   TableRange
'
' NOTES
'   The rows outside the runs keep the column's percentage format
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Engine.FormatCommodityLambdas"

    Dim OutputRow       As Long    'Row of OutputBlock
    Dim RunStart        As Long    'First row of the current commodity run; 0 outside one

'------------------------------------------------------------------------------
' FORMAT EACH RUN
'------------------------------------------------------------------------------
    'Open a run at a commodity row and format it at the first other row
        RunStart = 0
        For OutputRow = 1 To OutputCount
            If OutputBlock(OutputRow, TC_AC) = "CO" Then
                If RunStart = 0 Then RunStart = OutputRow
            ElseIf RunStart > 0 Then
                TableRange(TradeCalcSheet, OutputTop + RunStart - 1, TC_LAMBDA, _
                    OutputTop + OutputRow - 2, TC_LAMBDA).NumberFormat = "0.0000"
                RunStart = 0
            End If
        Next OutputRow
    'Format a run that reaches the last row
        If RunStart > 0 Then
            TableRange(TradeCalcSheet, OutputTop + RunStart - 1, TC_LAMBDA, _
                OutputTop + OutputCount - 1, TC_LAMBDA).NumberFormat = "0.0000"
        End If

End Sub


Private Sub ReadTradeClass( _
    ByRef Trade As tTrade, _
    ByRef InputBlock As Variant, _
    ByVal DataRow As Long, _
    ByVal RowNumber As Long, _
    ByVal SeenIDs As Collection)
'
'==============================================================================
'                                ReadTradeClass
'------------------------------------------------------------------------------
' PURPOSE
'   Read and check a trade's classification: a repeated Trade ID, netting
'   set, economic-trade errors, asset class, sub-class, risk factor,
'   instrument, direction and nature; then its supervisory-factor row and
'   the regime rules for OT and for regime-limited factor rows (#60).
'
' INPUTS
'   Trade: the trade being processed, from ProcessTrades.
'   InputBlock, DataRow: the Trades input block and the trade's row in it.
'   RowNumber: the trade's sheet row; SeenIDs: Trade IDs seen so far.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FirstRow        As Long      'Sheet row where a duplicate ID first appeared
    Dim DirectionText   As String    'Direction text, upper case
    Dim Problem         As String    'Why a shared rule rejects the trade; "" when it passes

'------------------------------------------------------------------------------
' CLASSIFICATION
'------------------------------------------------------------------------------
    'Netting set, asset class, risk factor, instrument, direction and
    'nature. Basis and volatility trades form their own hedging sets, one
    'per label, with the factor multiplied by BasisFactor or
    'VolatilityFactor [CRE52.46, CRE52.47].
        FirstRow = KeyIndex(SeenIDs, Trade.tid)
        If FirstRow > 0 Then
            AddErr DIAG_TR_DUP_ID, "Trade ID", Trade.ok, Trade.msg, "duplicate Trade ID (first used on row " & FirstRow & ")"
        Else
            KeyAdd SeenIDs, Trade.tid, RowNumber
        End If

        Trade.nsId = UTxt(InputBlock(DataRow, TR_NS))
        Trade.nsIdx = KeyIndex(mNSIndex, Trade.nsId)
        If Trade.nsIdx = 0 Then AddErr DIAG_TR_NETTING_SET, "Netting set ID", Trade.ok, Trade.msg, "unknown netting set '" & Trade.nsId & "'"
        If Len(mGrpError(mRowGroup(DataRow))) > 0 Then
            Trade.ok = False
            Trade.msg = Trade.msg & IIf(Len(Trade.msg) > 0, "; ", "") & mGrpError(mRowGroup(DataRow))
            LogGroupFindings mRowGroup(DataRow)
        End If

        Trade.acTxt = UTxt(InputBlock(DataRow, TR_AC))
        Trade.ac = ACIndex(Trade.acTxt)
        If Trade.ac = 0 Then AddErr DIAG_TR_ASSET_CLASS, "Asset class", Trade.ok, Trade.msg, "asset class must be IR, FX, CR, EQ, CO or OT"

        Trade.subCls = TradeText(InputBlock(DataRow, TR_SUB), "Sub-class", Trade.ok, Trade.msg)
        Trade.rf = UTxt(InputBlock(DataRow, TR_RF))
        If Len(Trade.rf) = 0 Then AddErr DIAG_TR_REFERENCE_MISSING, "Risk factor", Trade.ok, Trade.msg, "risk factor / reference missing"
        If InStr(Trade.rf, "|") > 0 Or InStr(Trade.rf, "#") > 0 Then
            AddErr DIAG_TR_REFERENCE_CHAR, "Risk factor", Trade.ok, Trade.msg, "risk factor / reference must not contain '|' or '#'"
        End If
        If Trade.ac = AC_IR And Len(Trade.rf) > 0 And _
           Not (Trade.rf Like "[A-Z][A-Z][A-Z]" Or Trade.rf Like "[A-Z][A-Z][A-Z]-INFL") Then
            AddErr DIAG_TR_IR_CURRENCY, "Risk factor", Trade.ok, Trade.msg, "interest-rate risk factor must be a 3-letter currency code such as EUR, " & _
                   "or EUR-INFL for inflation"
        End If

        Trade.instType = TradeText(InputBlock(DataRow, TR_INSTR), "Instrument", Trade.ok, Trade.msg)
        If Len(Trade.instType) = 0 Then Trade.instType = "LINEAR"
        If Trade.instType <> "LINEAR" And Trade.instType <> "OPTION" And Trade.instType <> "CDO" Then
            AddErr DIAG_TR_INSTRUMENT, "Instrument", Trade.ok, Trade.msg, "instrument type must be Linear, Option or CDO"
        End If
        If Trade.instType = "CDO" And Trade.ac <> AC_CR Then AddErr DIAG_TR_CDO_CLASS, "Asset class", Trade.ok, Trade.msg, "CDO tranches are credit (CR) trades"

        DirectionText = UTxt(InputBlock(DataRow, TR_DIR))
        Select Case DirectionText
            Case "LONG", "BUY", "BOUGHT", "L", "B"
                Trade.isLong = True
            Case "SHORT", "SELL", "SOLD", "S"
                Trade.isLong = False
            Case Else
                AddErr DIAG_TR_DIRECTION, "Direction", Trade.ok, Trade.msg, "direction must be Long or Short"
        End Select

        Trade.nature = TradeText(InputBlock(DataRow, TR_NATURE), "Nature", Trade.ok, Trade.msg)
        If Len(Trade.nature) = 0 Then Trade.nature = "STANDARD"
        Trade.lbl = TradeText(InputBlock(DataRow, TR_LABEL), "Hedging-set label", Trade.ok, Trade.msg)
        If InStr(Trade.lbl, "|") > 0 Or InStr(Trade.lbl, "#") > 0 Then
            AddErr DIAG_TR_LABEL_CHAR, "Hedging-set label", Trade.ok, Trade.msg, "hedging-set label must not contain '|' or '#'"
        End If
        Select Case Trade.nature
            Case "STANDARD"
                Trade.natFactor = 1#
                Trade.natTag = "STD"
            Case "BASIS"
                Trade.natFactor = pBasisF
                Trade.natTag = "BASIS:" & Trade.lbl
                If Len(Trade.lbl) = 0 Then AddErr DIAG_TR_BASIS_LABEL, "Hedging-set label", Trade.ok, Trade.msg, "basis trade needs a hedging-set label"
            Case "VOLATILITY"
                Trade.natFactor = pVolF
                Trade.natTag = "VOL:" & Trade.lbl
                If Len(Trade.lbl) = 0 Then AddErr DIAG_TR_VOL_LABEL, "Hedging-set label", Trade.ok, Trade.msg, "volatility trade needs a hedging-set label"
            Case Else
                AddErr DIAG_TR_NATURE, "Nature", Trade.ok, Trade.msg, "nature must be Standard, Basis or Volatility"
        End Select

    'IR, FX and OT have one factor each; the other classes are looked up by
    'class and sub-class, for example CR_AAA (FactorKey). The rules of this
    'paragraph and the next are shared with the staging validation (#209).
        If Trade.ac > 0 Then
            Trade.sfKey = FactorKey(Trade.acTxt, Trade.subCls)
            Trade.sfIdx = KeyIndex(mSFIndex, Trade.sfKey)
            If Trade.sfIdx = 0 Then AddErr DIAG_TR_FACTOR, "Sub-class", Trade.ok, Trade.msg, MissingFactorText(Trade.sfKey)
        End If

    'OT exists only under CRR, and a factor-table row limited to one regime
    'cannot be used by a netting set under the other.
        If Trade.nsIdx > 0 And Trade.ac = AC_OT Then
            Problem = OtherRisksRegimeText(mNS(Trade.nsIdx).Regime)
            If Len(Problem) > 0 Then AddErr DIAG_TR_OTHER_REGIME, "Asset class", Trade.ok, Trade.msg, Problem
        End If
        If Trade.nsIdx > 0 And Trade.sfIdx > 0 Then
            Problem = FactorRegimeText(Trade.sfKey, mSF(Trade.sfIdx).Regimes, mNS(Trade.nsIdx).Regime)
            If Len(Problem) > 0 Then AddErr DIAG_TR_FACTOR_REGIME, "Sub-class", Trade.ok, Trade.msg, Problem
        End If

End Sub


Private Sub ReadTradeAmounts( _
    ByRef Trade As tTrade, _
    ByRef InputBlock As Variant, _
    ByVal DataRow As Long)
'
'==============================================================================
'                               ReadTradeAmounts
'------------------------------------------------------------------------------
' PURPOSE
'   Read a trade's notional and MtM with their currencies, and convert
'   both to the reporting currency when the trade is still valid (#60).
'
' INPUTS
'   Trade: the trade being processed, from ProcessTrades.
'   InputBlock, DataRow: the Trades input block and the trade's row in it.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' AMOUNTS
'------------------------------------------------------------------------------
    'The notional is unsigned; Direction gives the sign. A missing MtM is an
    'error, not an assumed 0 (#35); a blank notional currency means the
    'reporting currency, and a blank MtM currency the notional currency.
    'Both amounts are converted to the reporting currency.
        If IsNum(InputBlock(DataRow, TR_NOTIONAL)) Then
            Trade.notional = CDbl(InputBlock(DataRow, TR_NOTIONAL))
            If Trade.notional < 0# Then AddErr DIAG_TR_NOTIONAL_NEGATIVE, "Notional", Trade.ok, Trade.msg, "notional must not be negative (use Direction for the sign)"
        ElseIf IsBlankCell(InputBlock(DataRow, TR_NOTIONAL)) And Not IsError(InputBlock(DataRow, TR_NOTIONAL)) Then
            AddErr DIAG_TR_NOTIONAL_MISSING, "Notional", Trade.ok, Trade.msg, "notional missing"
        Else
            AddErr DIAG_TR_NOTIONAL_NUMBER, "Notional", Trade.ok, Trade.msg, "notional must be a number (found " & DescribeValue(InputBlock(DataRow, TR_NOTIONAL)) & ")"
        End If
        Trade.nccy = TradeText(InputBlock(DataRow, TR_NCCY), "Notional currency", Trade.ok, Trade.msg)
        If Len(Trade.nccy) = 0 Then Trade.nccy = pRepCcy
        Trade.fxN = FXRate(Trade.nccy)
        If Trade.fxN < 0# Then AddErr DIAG_TR_NOTIONAL_CURRENCY, "Notional currency", Trade.ok, Trade.msg, NoRateText("notional", Trade.nccy)
        If IsNum(InputBlock(DataRow, TR_MTM)) Then
            Trade.mtm = CDbl(InputBlock(DataRow, TR_MTM))
        ElseIf IsBlankCell(InputBlock(DataRow, TR_MTM)) And Not IsError(InputBlock(DataRow, TR_MTM)) Then
            Trade.mtm = 0#
            AddErr DIAG_TR_MTM_MISSING, "MtM", Trade.ok, Trade.msg, "MtM missing (enter 0 if the trade has no value)"
        Else
            Trade.mtm = 0#
            AddErr DIAG_TR_MTM_NUMBER, "MtM", Trade.ok, Trade.msg, "MtM must be a number (found " & DescribeValue(InputBlock(DataRow, TR_MTM)) & ")"
        End If
        Trade.mccy = TradeText(InputBlock(DataRow, TR_MCCY), "MtM currency", Trade.ok, Trade.msg)
        If Len(Trade.mccy) = 0 Then Trade.mccy = Trade.nccy
        Trade.fxM = FXRate(Trade.mccy)
        If Trade.fxM < 0# Then AddErr DIAG_TR_MTM_CURRENCY, "MtM currency", Trade.ok, Trade.msg, NoRateText("MtM", Trade.mccy)
        If Trade.ok Then
            Trade.notionalRep = Trade.notional / Trade.fxN
            Trade.mtmRep = Trade.mtm / Trade.fxM
        End If

End Sub


Private Sub ReadTradeDates( _
    ByRef Trade As tTrade, _
    ByRef InputBlock As Variant, _
    ByVal DataRow As Long)
'
'==============================================================================
'                                ReadTradeDates
'------------------------------------------------------------------------------
' PURPOSE
'   Read a trade's start, end, maturity and expiry dates and turn them into
'   the years S, E and M from the reporting date (#60).
'
' INPUTS
'   Trade: the trade being processed, from ProcessTrades.
'   InputBlock, DataRow: the Trades input block and the trade's row in it.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' DATES
'------------------------------------------------------------------------------
    'A date that is present but cannot be read is an error (#35). Missing
    'dates are filled from each other: maturity from the end date,
    'then from the option expiry; the end date from the maturity. S, E and M
    'are years from the reporting date on the day count of Params (YearsTo:
    'ACTUAL days on the calendar over the days of the year), with S floored at 0.
        Trade.dStart = TradeDate(InputBlock(DataRow, TR_START), "start date", Trade.ok, Trade.msg)
        Trade.dEnd = TradeDate(InputBlock(DataRow, TR_END), "end date", Trade.ok, Trade.msg)
        Trade.dMat = TradeDate(InputBlock(DataRow, TR_MAT), "maturity date", Trade.ok, Trade.msg)
        Trade.dExp = TradeDate(InputBlock(DataRow, TR_EXPIRY), "option expiry", Trade.ok, Trade.msg)
        If Trade.dMat < 0# Then Trade.dMat = Trade.dEnd
        If Trade.dMat < 0# Then Trade.dMat = Trade.dExp
        If Trade.dEnd < 0# Then Trade.dEnd = Trade.dMat
        If Trade.dMat < 0# Then
            AddErr DIAG_TR_MATURITY_MISSING, "", Trade.ok, Trade.msg, "maturity / end date missing"
        Else
            Trade.M = YearsTo(Trade.dMat)
            Trade.E = YearsTo(Trade.dEnd)
            If Trade.dStart >= 0# Then
                Trade.S = Max2(0#, YearsTo(Trade.dStart))
            Else
                Trade.S = 0#
            End If
            If Len(MaturedText(Trade.dMat, pAsOf)) > 0 Then
                AddErr DIAG_TR_MATURED, "", Trade.ok, Trade.msg, MaturedText(Trade.dMat, pAsOf)
            ElseIf (Trade.ac = AC_IR Or Trade.ac = AC_CR) And Trade.dEnd <= Max2(Trade.dStart, pAsOf) Then
                'The order is that of the dates, not of the years: with a calendar
                'of business days two dates apart can be the same number of days, and the
                'floor of the supervisory duration is there for that case.
                AddErr DIAG_TR_DATE_ORDER, "", Trade.ok, Trade.msg, "end date must be after start date"
            End If
        End If

    'An interest-rate or credit option takes S from its underlying
    '[CRE52.31(2), Table 1 of CRE52.32]: for a swaption the exercise date,
    'for a Bermudan swaption the earliest allowed exercise date
    '[CRE52.42(2)], for a cap or floor the start of its first period. A
    'blank start date would read as 0, the duration of a swap starting
    'today, so it is an error (#40).
        If Trade.instType = "OPTION" And (Trade.ac = AC_IR Or Trade.ac = AC_CR) And Trade.dStart < 0# Then
            If IsBlankCell(InputBlock(DataRow, TR_START)) And Not IsError(InputBlock(DataRow, TR_START)) Then
                AddErr DIAG_TR_START_REQUIRED, "Start date", Trade.ok, Trade.msg, "an interest-rate or credit option needs the start date S of its underlying " & _
                       "(swaption: the exercise date, the earliest one if Bermudan; cap or floor: the " & _
                       "start of the first period)"
            End If
        End If

End Sub


Private Sub ReadTradeSettlement( _
    ByRef Trade As tTrade, _
    ByRef InputBlock As Variant, _
    ByVal DataRow As Long)
'
'==============================================================================
'                             ReadTradeSettlement
'------------------------------------------------------------------------------
' PURPOSE
'   Read a trade's settlement type and next reset date (#360). A
'   settled-to-market trade (STM) settles its outstanding exposure on set
'   dates and resets its value to zero, so its remaining maturity M is the
'   time to the next reset date [CRE52.37(5); CRR Art. 279c(2)]. STM is the
'   user's attestation of these contractual facts; daily variation margin
'   alone is not STM. The engine checks the declaration and the dates.
'
' INPUTS
'   Trade: the trade being processed, after ReadTradeDates.
'   InputBlock, DataRow: the Trades input block and the trade's row in it.
'
' STATE OWNERSHIP
'   Sets MarginedSTM and adds one input error to a margined netting set
'   on its first STM trade: the set becomes INVALID.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SettlementType   As String    'Settlement type as entered, upper case

'------------------------------------------------------------------------------
' SETTLEMENT TYPE
'------------------------------------------------------------------------------
    'Blank and N are the ordinary treatment.
        SettlementType = TradeText(InputBlock(DataRow, TR_SETTLE), "Settlement type", Trade.ok, Trade.msg)
        If SettlementType = ST_STM Then
            Trade.stm = True
        ElseIf Len(SettlementType) > 0 And SettlementType <> ST_NONE Then
            AddErr DIAG_TR_SETTLEMENT, "Settlement type", Trade.ok, Trade.msg, "settlement type must be N, STM or blank (found " & _
                   DescribeValue(InputBlock(DataRow, TR_SETTLE)) & ")"
        End If

'------------------------------------------------------------------------------
' NEXT RESET DATE
'------------------------------------------------------------------------------
    'The MtM is the value after any settlement due on the reporting date,
    'so the next reset is the first one after it; a reset on the reporting
    'date would give the 10-day floor to a contract reset months later. The
    'reset is compared with the maturity as entered (or the end date or
    'expiry that fills it), before it replaces M; a final reset on the
    'maturity date is allowed. The floor of 10 business days still applies
    'in the maturity factor [CRE52.48; CRR Art. 279c(1)(a)].
        Trade.dReset = TradeDate(InputBlock(DataRow, TR_RESET), "next reset date", Trade.ok, Trade.msg)
        If Not Trade.stm Then
            If Trade.dReset >= 0# Then
                AddErr DIAG_TR_RESET_NONSTM, "Next reset date", Trade.ok, Trade.msg, "a next reset date is given but the settlement type is not STM " & _
                       "(blank or N is the ordinary treatment, without a reset date)"
            End If
        ElseIf Trade.dReset < 0# Then
            If IsBlankCell(InputBlock(DataRow, TR_RESET)) And Not IsError(InputBlock(DataRow, TR_RESET)) Then
                AddErr DIAG_TR_RESET_MISSING, "Next reset date", Trade.ok, Trade.msg, "a settled-to-market trade (STM) needs its next reset date"
            End If
        ElseIf Len(ResetText(Trade.dReset, pAsOf)) > 0 Then
            AddErr DIAG_TR_RESET_PAST, "Next reset date", Trade.ok, Trade.msg, ResetText(Trade.dReset, pAsOf)
        ElseIf Trade.dMat >= 0# And Trade.dReset > Trade.dMat Then
            AddErr DIAG_TR_RESET_MATURITY, "Next reset date", Trade.ok, Trade.msg, "next reset date is after the maturity date"
        Else
            Trade.M = YearsTo(Trade.dReset)
        End If

'------------------------------------------------------------------------------
' MARGINED NETTING SET
'------------------------------------------------------------------------------
    'A settled trade is unmargined (Basel FAQ to CRE52.31-32). In a margined
    'netting set the classification is inconsistent, or the set mixes
    'margined and unmargined trades, whose treatment [CRE52.74; CRR Art.
    '274(4)] is not implemented: the netting set is INVALID. This is a
    'limitation of the engine, not a regulatory prohibition.
        If Trade.stm And Trade.nsIdx > 0 Then
            With mNS(Trade.nsIdx)
                If .Margined And Not .MarginedSTM Then
                    .MarginedSTM = True
                    .InputErrors = .InputErrors + 1
                    LogMsg DIAG_NS_STM_MARGINED, "Margined", SEV_ERROR, SH_NS, .ID, "Trade " & Trade.tid & " is settled-to-market (STM) in a " & _
                           "margined netting set: STM requires unmargined treatment; mixed margined/" & _
                           "unmargined netting sets are not supported (CRE52.74; CRR Art. 274(4)) - netting " & _
                           "set INVALID, EAD withheld."
                End If
            End With
        End If

End Sub


Private Sub TradeDelta( _
    ByRef Trade As tTrade, _
    ByRef InputBlock As Variant, _
    ByVal DataRow As Long)
'
'==============================================================================
'                                  TradeDelta
'------------------------------------------------------------------------------
' PURPOSE
'   Compute the supervisory delta of a valid trade: linear, option (with
'   its expiry T and lambda shift) or CDO tranche (#60).
'
' INPUTS
'   Trade: the trade being processed, from ProcessTrades.
'   InputBlock, DataRow: the Trades input block and the trade's row in it.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Price         As Double     'Underlying price
    Dim Strike        As Double     'Strike
    Dim Attachment    As Double     'CDO attachment point
    Dim Detachment    As Double     'CDO detachment point
    Dim LambdaInput   As Variant    'Lambda as entered
    Dim DeltaResult   As Variant    'Option delta as returned by SACCR_OptionDelta

'------------------------------------------------------------------------------
' SUPERVISORY DELTA
'------------------------------------------------------------------------------
    'Linear trades: +1 long, -1 short [CRE52.39]. Options: the option delta
    'with the lambda shift; under CRR the regulatory lambda replaces any
    'entered value for IR and commodity options [CRE52.40]. CDO tranches:
    'the tranche delta [CRE52.41].
        If Trade.ok Then
            Select Case Trade.instType
                Case "LINEAR"
                    If Trade.isLong Then
                        Trade.delta = 1#
                    Else
                        Trade.delta = -1#
                    End If
                Case "OPTION"
                    Trade.optTxt = UTxt(InputBlock(DataRow, TR_OPT))
                    If Trade.optTxt <> "CALL" And Trade.optTxt <> "PUT" Then AddErr DIAG_TR_OPTION_TYPE, "Option type", Trade.ok, Trade.msg, "option type must be Call or Put"
                    If Trade.dExp < 0# Then
                        AddErr DIAG_TR_EXPIRY_MISSING, "Option expiry", Trade.ok, Trade.msg, "option expiry missing"
                    Else
                        Trade.T = YearsTo(Trade.dExp)
                        If Len(ExpiredText(Trade.dExp, pAsOf)) > 0 Then
                            AddErr DIAG_TR_EXPIRED, "Option expiry", Trade.ok, Trade.msg, ExpiredText(Trade.dExp, pAsOf)
                        ElseIf Trade.T <= 0# Then
                            'No counted day lies between the reporting date and the
                            'expiry (every day closed on the calendar), so the option has
                            'no time left to price.
                            AddErr DIAG_TR_EXPIRED, "Option expiry", Trade.ok, Trade.msg, "option has no counted day left before its expiry"
                        ElseIf Trade.dExp > Trade.dMat Then
                            AddErr DIAG_TR_EXPIRY_MATURITY, "Option expiry", Trade.ok, Trade.msg, "option expiry is after the maturity date (M is the latest " & _
                                   "date the contract may still be active)"
                        End If
                    End If
                    If Not IsNum(InputBlock(DataRow, TR_PRICE)) Or Not IsNum(InputBlock(DataRow, TR_STRIKE)) Then
                        AddErr DIAG_TR_OPTION_INPUTS, "", Trade.ok, Trade.msg, "option needs underlying price and strike"
                    End If
                    If Trade.ok Then
                        Price = CDbl(InputBlock(DataRow, TR_PRICE))
                        Strike = CDbl(InputBlock(DataRow, TR_STRIKE))
                        LambdaInput = InputBlock(DataRow, TR_LAMBDA)
                        If Not IsNum(LambdaInput) And Not (IsBlankCell(LambdaInput) And Not IsError(LambdaInput)) Then
                            AddErr DIAG_TR_LAMBDA_NUMBER, "Lambda", Trade.ok, Trade.msg, "lambda must be a number (found " & DescribeValue(LambdaInput) & ")"
                        End If
                        If mNS(Trade.nsIdx).IsCRR And (Trade.ac = AC_IR Or Trade.ac = AC_CO) Then
                            'Delegated Regulation (EU) 2021/931 Art. 5, as amended by 2025/855.
                            If Trade.ac = AC_IR Then
                                Trade.lam = FormulaNumber(SACCR_LambdaCRR(Price, Strike, True, pLamThrIR), "SACCR_LambdaCRR")
                            Else
                                Trade.lam = FormulaNumber(SACCR_LambdaCRR(Price, Strike, False, pLamThrCO), "SACCR_LambdaCRR")
                            End If
                            If IsNum(LambdaInput) Then
                                If Abs(CDbl(LambdaInput) - Trade.lam) > 0.000000001 Then
                                    AddWarn DIAG_TR_LAMBDA_IGNORED, "Lambda", Trade.warn, "lambda input ignored under CRR - RTS lambda applied"
                                End If
                            End If
                        Else
                            Trade.lam = ToDbl(LambdaInput, 0#)
                        End If
                        Trade.lamOut = Trade.lam
                        If Price + Trade.lam <= 0# Or Strike + Trade.lam <= 0# Then
                            AddErr DIAG_TR_SHIFTED_PRICE, "", Trade.ok, Trade.msg, "price and strike must be > 0 after lambda shift (BCBS: enter lambda per CRE52.40 FAQ)"
                        ElseIf mSF(Trade.sfIdx).Vol <= 0# Then
                            AddErr DIAG_TR_VOLATILITY, "Sub-class", Trade.ok, Trade.msg, "supervisory volatility missing for '" & Trade.sfKey & "'"
                        Else
                            DeltaResult = SACCR_OptionDelta(Price, Strike, Trade.T, mSF(Trade.sfIdx).Vol, (Trade.optTxt = "CALL"), Trade.isLong, Trade.lam)
                            Trade.delta = FormulaNumber(DeltaResult, "SACCR_OptionDelta")
                        End If
                    End If
                Case "CDO"
                    If Not IsNum(InputBlock(DataRow, TR_ATTACH)) Or Not IsNum(InputBlock(DataRow, TR_DETACH)) Then
                        AddErr DIAG_TR_CDO_POINTS, "", Trade.ok, Trade.msg, "CDO tranche needs attachment and detachment points"
                    Else
                        Attachment = CDbl(InputBlock(DataRow, TR_ATTACH))
                        Detachment = CDbl(InputBlock(DataRow, TR_DETACH))
                        If Attachment < 0# Or Detachment > 1# Or Attachment >= Detachment Then
                            AddErr DIAG_TR_CDO_RANGE, "", Trade.ok, Trade.msg, "attachment/detachment must satisfy 0 <= A < D <= 1"
                        Else
                            Trade.delta = FormulaNumber(SACCR_CDODelta(Attachment, Detachment, Trade.isLong), "SACCR_CDODelta")
                        End If
                    End If
            End Select
        End If

End Sub


Private Sub TradeHedgingSet( _
    ByRef Trade As tTrade)
'
'==============================================================================
'                               TradeHedgingSet
'------------------------------------------------------------------------------
' PURPOSE
'   Give a valid trade its adjusted notional d, hedging set and bucket, with
'   the FX pair checks (#60).
'
' INPUTS
'   Trade: the trade being processed, from ProcessTrades.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' HEDGING SET, ADJUSTED NOTIONAL AND BUCKET
'------------------------------------------------------------------------------
    'IR: d = notional * SD, hedging set per currency (risk factor), bucket
    'by end date [CRE52.34, CRE52.57(2)-(3)]: under CRR up to and including
    '1 year, over 1 to 5 years, over 5 years [Art. 280a(3), Table 2]; under
    'BCBS under 1 year, 1 to 5 years, over 5 years, so an end date of
    'exactly 1 year is bucket 1 under CRR and bucket 2 under BCBS (#191). The
    'key of bucket 1 stays "<1Y" in both regimes. An inflation risk factor
    'such as EUR-INFL is its own hedging set [CRR Art. 277(4)(a), 277a(1)].
    'FX: d = notional, hedging set per currency pair written in alphabetical
    'order; an inverted pair flips the delta [CRE52.58]; both currencies of
    'the pair need an FX rate, and the notional is that of one of the pair's
    'legs (#40). An FX option must be entered in market quote order
    '(MarketPair): a call on one order and the put on the other give
    'different deltas, so the order must be one and the same for every
    'trade [CRE52.59 FAQ1] (#40). CR: d = notional * SD, one hedging set,
    'bucket per entity [CRE52.60, CRE52.64]. EQ: one hedging set, bucket
    'per entity [CRE52.66]. CO: hedging set per commodity group, bucket per
    'commodity [CRE52.70]. OT: hedging set per primary risk driver [CRR
    'Art. 277a].
        If Trade.ok Then
            Select Case Trade.ac
                Case AC_IR
                    Trade.sd = FormulaNumber(SACCR_SupervisoryDuration(Trade.S, Trade.E, pSDFloorBD / pBDYear), "SACCR_SupervisoryDuration")
                    Trade.adjN = Trade.notionalRep * Trade.sd
                    If Trade.E < 1# Or (mNS(Trade.nsIdx).IsCRR And Trade.E <= 1#) Then
                        Trade.bucketNo = 1
                        Trade.subKey = "<1Y"
                    ElseIf Trade.E <= 5# Then
                        Trade.bucketNo = 2
                        Trade.subKey = "1-5Y"
                    Else
                        Trade.bucketNo = 3
                        Trade.subKey = ">5Y"
                    End If
                    Trade.hsKey = "IR|" & Trade.rf & "|" & Trade.natTag
                Case AC_FX
                    Trade.rf = NormalizePair(Trade.rf, Trade.pairSign)
                    If Trade.pairSign = 0# Then
                        AddErr DIAG_TR_FX_PAIR, "Risk factor", Trade.ok, Trade.msg, "FX risk factor must be a currency pair such as EUR/USD"
                    ElseIf FXRate(Left$(Trade.rf, 3)) < 0# Then
                        AddErr DIAG_TR_FX_PAIR_RATE, "Risk factor", Trade.ok, Trade.msg, NoPairRateText(Left$(Trade.rf, 3), Trade.rf)
                    ElseIf FXRate(Right$(Trade.rf, 3)) < 0# Then
                        AddErr DIAG_TR_FX_PAIR_RATE, "Risk factor", Trade.ok, Trade.msg, NoPairRateText(Right$(Trade.rf, 3), Trade.rf)
                    ElseIf Trade.nccy <> Left$(Trade.rf, 3) And Trade.nccy <> Right$(Trade.rf, 3) Then
                        AddErr DIAG_TR_FX_NOTIONAL, "Notional currency", Trade.ok, Trade.msg, FxNotionalText(Trade.nccy, Trade.rf)
                    ElseIf Trade.instType = "OPTION" And Trade.pairSign * MarketSign(Trade.rf) < 0# Then
                        AddErr DIAG_TR_FX_QUOTE, "Risk factor", Trade.ok, Trade.msg, "FX option must be entered in market quote order as " & MarketPair(Trade.rf) & _
                               ", with price and strike in " & Right$(MarketPair(Trade.rf), 3) & " per " & _
                               Left$(MarketPair(Trade.rf), 3) & " (CRE52.59 FAQ1)"
                    End If
                    Trade.delta = Trade.delta * Trade.pairSign
                    Trade.adjN = Trade.notionalRep
                    Trade.hsKey = "FX|" & Trade.rf & "|" & Trade.natTag
                    Trade.subKey = Trade.rf
                Case AC_CR
                    Trade.sd = FormulaNumber(SACCR_SupervisoryDuration(Trade.S, Trade.E, pSDFloorBD / pBDYear), "SACCR_SupervisoryDuration")
                    Trade.adjN = Trade.notionalRep * Trade.sd
                    Trade.hsKey = "CR|" & Trade.natTag
                    Trade.subKey = Trade.rf
                Case AC_EQ
                    Trade.adjN = Trade.notionalRep
                    Trade.hsKey = "EQ|" & Trade.natTag
                    Trade.subKey = Trade.rf
                Case AC_CO
                    Trade.adjN = Trade.notionalRep
                    If Len(mSF(Trade.sfIdx).Group) = 0 Then
                        AddErr DIAG_TR_COMMODITY_GROUP, "Sub-class", Trade.ok, Trade.msg, "commodity hedging group missing for '" & Trade.sfKey & "'"
                    End If
                    Trade.hsKey = "CO|" & mSF(Trade.sfIdx).Group & "|" & Trade.natTag
                    Trade.subKey = Trade.rf
                Case AC_OT
                    'Art. 277a: same hedging set only for an identical primary risk driver.
                    Trade.adjN = Trade.notionalRep
                    Trade.hsKey = "OT|" & Trade.rf & "|" & Trade.natTag
                    Trade.subKey = Trade.rf
            End Select
        End If

End Sub


Private Sub UseTrade( _
    ByRef Trade As tTrade, _
    ByVal RowNumber As Long)
'
'==============================================================================
'                                   UseTrade
'------------------------------------------------------------------------------
' PURPOSE
'   Compute the maturity factors and effective notionals of a valid trade
'   and add it to its bucket, its netting set's MtM and the trade counts
'   (#60).
'
' INPUTS
'   Trade: the trade being processed, from ProcessTrades.
'   RowNumber: the trade's sheet row.
'
' STATE OWNERSHIP
'   Adds to mBk through AddToBucket, to mNS and to mTradesUsed, and to the
'   reference sub-classes through CheckReferenceClass.
'
' UPDATED
'   2026-10-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim HorizonBD   As Double    'Retained-VM horizon of the trade, business days

'------------------------------------------------------------------------------
' MATURITY FACTOR AND EFFECTIVE NOTIONAL
'------------------------------------------------------------------------------
    'The effective notional is kept on both bases: unmargined MF from the
    'trade's maturity, and margined MF from the netting set's MPOR. The
    'margined basis equals the unmargined one for an unmargined set. When a
    'CCP retains VM and the bank's collateral is not protected, each trade's
    'horizon is the lower of one year and its remaining maturity, floored at
    'MinMaturityBD [CRE54.8(3); CRR Art. 304(3)(d)]; CRE54.8(3) makes it a
    'minimum, so it applies only where it exceeds the netting set's MPOR
    '(#112).
        If Trade.ok Then
            Trade.sfEff = mSF(Trade.sfIdx).SF * Trade.natFactor
            Trade.corrEff = mSF(Trade.sfIdx).Corr
            Trade.mfU = FormulaNumber(SACCR_MaturityFactor(Trade.M, False, 0#, pMinMatBD, pBDYear), "SACCR_MaturityFactor")
            If mNS(Trade.nsIdx).Margined And mNS(Trade.nsIdx).RetainedVM Then
                HorizonBD = Max2(pMinMatBD, Min2(pBDYear, Trade.M * pBDYear))
                If HorizonBD > mNS(Trade.nsIdx).MPOR Then
                    Trade.mfM = FormulaNumber(SACCR_MaturityFactor(0#, True, HorizonBD, pMinMatBD, pBDYear), _
                                              "SACCR_MaturityFactor")
                Else
                    Trade.mfM = mNS(Trade.nsIdx).MFMargined
                End If
            ElseIf mNS(Trade.nsIdx).Margined Then
                Trade.mfM = mNS(Trade.nsIdx).MFMargined
            Else
                Trade.mfM = Trade.mfU
            End If
            Trade.enU = Trade.delta * Trade.adjN * Trade.mfU
            Trade.enM = Trade.delta * Trade.adjN * Trade.mfM
            If Trade.ac = AC_CR Or Trade.ac = AC_EQ Or Trade.ac = AC_CO Then
                CheckReferenceClass Trade.nsIdx, Trade.ac, Trade.rf, Trade.sfKey, Trade.tid, RowNumber
            End If
            AddToBucket Trade.nsIdx, Trade.ac, Trade.hsKey, Trade.subKey, Trade.sfEff, Trade.corrEff, Trade.enU, Trade.enM, Trade.tid, RowNumber
            mNS(Trade.nsIdx).V = mNS(Trade.nsIdx).V + Trade.mtmRep
            mNS(Trade.nsIdx).Trades = mNS(Trade.nsIdx).Trades + 1
            mTradesUsed = mTradesUsed + 1
        End If

End Sub


Private Sub TradeCalcRow( _
    ByRef Trade As tTrade, _
    ByRef OutputBlock() As Variant, _
    ByVal OutputRow As Long)
'
'==============================================================================
'                                 TradeCalcRow
'------------------------------------------------------------------------------
' PURPOSE
'   Fill row OutputRow of the TradeCalc block with a trade's results, or
'   with its rejection reasons (#60).
'
' INPUTS
'   Trade: the trade being processed, from ProcessTrades.
'   OutputBlock, OutputRow: the TradeCalc block and the row to fill.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' TRADECALC ROW
'------------------------------------------------------------------------------
    'Columns: 1 ID, 2 netting set, 3 asset class, 4 status, 5 hedging set,
    '6 bucket, 7 effective SF, 8 notional, 9 MtM, 10 S, 11 E, 12 M, 13 T,
    '14 SD, 15 d, 16 delta, 17 MF unmargined, 18 MF margined, 19 effective
    'notional unmargined, 20 effective notional margined, 21 IR bucket,
    '22 stand-alone add-on, 23 lambda, 24 regime, 25 messages. Columns that
    'do not apply to the trade stay blank.
        OutputBlock(OutputRow, 1) = Trade.tid
        OutputBlock(OutputRow, 2) = Trade.nsId
        OutputBlock(OutputRow, 3) = Trade.acTxt
        If Trade.ok Then
            OutputBlock(OutputRow, 4) = "OK"
            OutputBlock(OutputRow, 5) = Trade.hsKey
            OutputBlock(OutputRow, 6) = Trade.subKey
            OutputBlock(OutputRow, 7) = Trade.sfEff
            OutputBlock(OutputRow, 8) = Trade.notionalRep
            OutputBlock(OutputRow, 9) = Trade.mtmRep
            OutputBlock(OutputRow, 10) = Trade.S
            OutputBlock(OutputRow, 11) = Trade.E
            OutputBlock(OutputRow, 12) = Trade.M
            If Trade.instType = "OPTION" Then OutputBlock(OutputRow, 13) = Trade.T
            If Trade.ac = AC_IR Or Trade.ac = AC_CR Then OutputBlock(OutputRow, 14) = Trade.sd
            OutputBlock(OutputRow, 15) = Trade.adjN
            OutputBlock(OutputRow, 16) = Trade.delta
            OutputBlock(OutputRow, 17) = Trade.mfU
            If mNS(Trade.nsIdx).Margined Then OutputBlock(OutputRow, 18) = Trade.mfM
            OutputBlock(OutputRow, 19) = Trade.enU
            If mNS(Trade.nsIdx).Margined Then OutputBlock(OutputRow, 20) = Trade.enM
            If Trade.ac = AC_IR Then OutputBlock(OutputRow, 21) = Trade.bucketNo
            OutputBlock(OutputRow, 22) = Trade.sfEff * Abs(Trade.enU)
            OutputBlock(OutputRow, 23) = Trade.lamOut
            OutputBlock(OutputRow, 24) = mNS(Trade.nsIdx).Regime
            OutputBlock(OutputRow, 25) = Trade.warn
        Else
            OutputBlock(OutputRow, 4) = "EXCLUDED"
            If Trade.nsIdx > 0 Then
                OutputBlock(OutputRow, 24) = mNS(Trade.nsIdx).Regime
            End If
            OutputBlock(OutputRow, 25) = Trade.msg
        End If

End Sub


Public Function NormalizePair( _
    ByVal PairText As String, _
    ByRef OrderSign As Double) _
    As String
'
'==============================================================================
'                                NormalizePair
'------------------------------------------------------------------------------
' PURPOSE
'   Write a currency pair in one canonical form, so that EUR/USD and
'   USD/EUR fall in the same hedging set. Public for the staging
'   validation, which checks the pair's currencies against the FX table
'   as a run does (#209).
'
' INPUTS
'   PairText: the pair as entered, for example "EUR/USD", "EURUSD" or
'   "eur-usd".
'
' RETURNS
'   The pair as "AAA/BBB" with the two codes in alphabetical order;
'   PairText unchanged when it is not a valid pair.
'   OrderSign: +1 when the order was kept, -1 when it was inverted, 0 when
'   PairText is not two different three-letter codes.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Letters          As String    'Pair without separators, upper case
    Dim FirstCurrency    As String    'First currency
    Dim SecondCurrency   As String    'Second currency

'------------------------------------------------------------------------------
' NORMALIZE
'------------------------------------------------------------------------------
    'Remove the separators "/", "-", " " and "." and expect six letters.
        Letters = UCase$(Replace(Replace(Replace(Replace(PairText, "/", ""), "-", ""), " ", ""), ".", ""))
        If Len(Letters) <> 6 Then
            OrderSign = 0#
            NormalizePair = PairText
            Exit Function
        End If
        FirstCurrency = Left$(Letters, 3)
        SecondCurrency = Right$(Letters, 3)
        If FirstCurrency = SecondCurrency Then
            OrderSign = 0#
            NormalizePair = PairText
        ElseIf FirstCurrency < SecondCurrency Then
            OrderSign = 1#
            NormalizePair = FirstCurrency & "/" & SecondCurrency
        Else
            OrderSign = -1#
            NormalizePair = SecondCurrency & "/" & FirstCurrency
        End If

End Function


Private Function MarketPair( _
    ByVal Pair As String) _
    As String
'
'==============================================================================
'                                  MarketPair
'------------------------------------------------------------------------------
' PURPOSE
'   Write a currency pair "AAA/BBB" in market quote order: the currency
'   listed earlier in FX_QUOTE_ORDER first; a currency not listed after
'   every listed one; of two unlisted currencies, the alphabetical first
'   (#40).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FirstCurrency    As String    'First currency of pair
    Dim SecondCurrency   As String    'Second currency of pair
    Dim FirstRank        As Long      'Rank of FirstCurrency
    Dim SecondRank       As Long      'Rank of SecondCurrency

'------------------------------------------------------------------------------
' ORDER
'------------------------------------------------------------------------------
        FirstCurrency = Left$(Pair, 3)
        SecondCurrency = Right$(Pair, 3)
        FirstRank = QuoteRank(FirstCurrency)
        SecondRank = QuoteRank(SecondCurrency)
        If FirstRank < SecondRank Or (FirstRank = SecondRank And FirstCurrency < SecondCurrency) Then
            MarketPair = FirstCurrency & "/" & SecondCurrency
        Else
            MarketPair = SecondCurrency & "/" & FirstCurrency
        End If

End Function


Private Function MarketSign( _
    ByVal Pair As String) _
    As Double
'
'==============================================================================
'                                  MarketSign
'------------------------------------------------------------------------------
' PURPOSE
'   +1 when a pair written in alphabetical order (NormalizePair) is also
'   in market quote order, -1 when the market order is the reverse
'   (JPY/USD is quoted USD/JPY). Compared with the sign NormalizePair
'   gives, it tells whether a pair was entered in market order (#40).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        If MarketPair(Pair) = Pair Then
            MarketSign = 1#
        Else
            MarketSign = -1#
        End If

End Function


Private Function QuoteRank( _
    ByVal CurrencyCode As String) _
    As Long
'
'==============================================================================
'                                  QuoteRank
'------------------------------------------------------------------------------
' PURPOSE
'   Rank of a currency in FX_QUOTE_ORDER, lower first; a currency not
'   listed ranks after every listed one (#40).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        QuoteRank = InStr(1, " " & FX_QUOTE_ORDER & " ", " " & CurrencyCode & " ", vbBinaryCompare)
        If QuoteRank = 0 Then
            QuoteRank = Len(FX_QUOTE_ORDER) + 2
        End If

End Function


Private Sub CheckReferenceClass( _
    ByVal NSPosition As Long, _
    ByVal ClassIndex As Long, _
    ByVal Reference As String, _
    ByVal FactorKey As String, _
    ByVal TradeID As String, _
    ByVal RowNumber As Long)
'
'==============================================================================
'                             CheckReferenceClass
'------------------------------------------------------------------------------
' PURPOSE
'   Make sure a credit or equity entity, or a commodity, has one sub-class
'   in its netting set. Its bucket takes one supervisory factor and
'   correlation; with two sub-classes the result would depend on which
'   trade comes first (#37).
'
' INPUTS
'   NSPosition, ClassIndex, Reference: netting set, asset class and
'   reference of the trade.
'   FactorKey: the factor-table key the trade's sub-class gives, such as
'   CR_AA.
'   TradeID, RowNumber: trade ID and sheet row, for the message.
'
' STATE OWNERSHIP
'   Adds to mRefClass, mRefCount and mRefIndex. On the first conflict for a
'   reference, logs an error and adds an input error to the netting set,
'   which makes it INVALID with its EAD withheld whatever the row order.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ReferenceKey   As String    'Netting set | asset class | reference
    Dim Position       As Long      'Position of the reference; 0 when new

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'References contain no "|" (checked in ReadTradeClass), so the key is
    'unambiguous.
        ReferenceKey = CStr(NSPosition) & "|" & CStr(ClassIndex) & "|" & Reference
        Position = KeyIndex(mRefIndex, ReferenceKey)
        If Position = 0 Then
            mRefCount = mRefCount + 1
            If mRefCount > UBound(mRefClass) Then
                ReDim Preserve mRefClass(1 To mRefCount * 2)
                ReDim Preserve mRefConflict(1 To mRefCount * 2)
            End If
            mRefClass(mRefCount) = FactorKey
            KeyAdd mRefIndex, ReferenceKey, mRefCount
        ElseIf mRefClass(Position) <> FactorKey And Not mRefConflict(Position) Then
            mRefConflict(Position) = True
            mNS(NSPosition).InputErrors = mNS(NSPosition).InputErrors + 1
            LogMsg DIAG_TR_REFERENCE_CONFLICT, "Risk factor", SEV_ERROR, SH_TRADES, TradeID, "Reference '" & Reference & "' is " & FactorKey & " here but " & _
                   mRefClass(Position) & " on another trade of the netting set - netting set INVALID, EAD withheld.", RowNumber
        End If

End Sub


Private Sub AddToBucket( _
    ByVal NSPosition As Long, _
    ByVal ClassIndex As Long, _
    ByVal HedgingSetKey As String, _
    ByVal BucketKey As String, _
    ByVal EffectiveSF As Double, _
    ByVal Correlation As Double, _
    ByVal EffectiveNotionalU As Double, _
    ByVal EffectiveNotionalM As Double, _
    ByVal TradeID As String, _
    ByVal RowNumber As Long)
'
'==============================================================================
'                                 AddToBucket
'------------------------------------------------------------------------------
' PURPOSE
'   Add a trade's effective notionals to its bucket, creating the bucket on
'   its first trade.
'
' INPUTS
'   NSPosition, ClassIndex, HedgingSetKey, BucketKey: netting set, asset
'      class, hedging set and bucket of the trade; the netting set, hedging
'      set and bucket identify the bucket.
'   EffectiveSF, Correlation: the trade's effective supervisory factor and
'      correlation.
'   EffectiveNotionalU, EffectiveNotionalM: the trade's effective
'      notional, unmargined and margined.
'   TradeID, RowNumber: trade ID and sheet row; not used at present, as
'      nothing is logged here.
'
' STATE OWNERSHIP
'   Adds to mBk, mBkCount and mBkIndex. Every trade of a bucket has the
'   same factor and correlation: the key holds the hedging set, which
'   includes the nature, and CheckReferenceClass makes a netting set whose
'   credit, equity or commodity reference has two sub-classes INVALID
'   (#37).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FullKey    As String    'Bucket key: netting set # hedging set # bucket
    Dim Position   As Long      'Position of the bucket in mBk

'------------------------------------------------------------------------------
' FIND OR CREATE THE BUCKET
'------------------------------------------------------------------------------
        FullKey = CStr(NSPosition) & "#" & HedgingSetKey & "#" & BucketKey
        Position = KeyIndex(mBkIndex, FullKey)
        If Position = 0 Then
            mBkCount = mBkCount + 1
            If mBkCount > UBound(mBk) Then
                ReDim Preserve mBk(1 To mBkCount * 2)
            End If
            Position = mBkCount
            mBk(Position).NSIdx = NSPosition
            mBk(Position).AC = ClassIndex
            mBk(Position).HSKey = HedgingSetKey
            mBk(Position).SubKey = BucketKey
            mBk(Position).SF = EffectiveSF
            mBk(Position).Corr = Correlation
            mBk(Position).ENU = 0#
            mBk(Position).ENM = 0#
            mBk(Position).Trades = 0
            KeyAdd mBkIndex, FullKey, Position
        End If

'------------------------------------------------------------------------------
' ACCUMULATE
'------------------------------------------------------------------------------
        mBk(Position).ENU = mBk(Position).ENU + EffectiveNotionalU
        mBk(Position).ENM = mBk(Position).ENM + EffectiveNotionalM
        mBk(Position).Trades = mBk(Position).Trades + 1

End Sub


'
'------------------------------------------------------------------------------
'
'                     HEDGING-SET AND ASSET-CLASS ADD-ONS
'
'------------------------------------------------------------------------------
'

Private Sub ComputeHedgingSets()
'
'==============================================================================
'                              ComputeHedgingSets
'------------------------------------------------------------------------------
' PURPOSE
'   Collect the buckets into hedging sets, calculate each hedging-set
'   add-on on both bases, and sum them into the asset-class add-ons of each
'   netting set.
'
' STATE OWNERSHIP
'   Fills mHS, mHSCount and mHSIndex, links each bucket to its hedging set,
'   and adds to mAddOnU and mAddOnM.
'
' REFERENCE
'   IR CRE52.57; FX CRE52.59; credit CRE52.61; equity CRE52.66; commodity
'   CRE52.70; other risks CRR Art. 280f. The sum of absolute IR bucket
'   values is a Basel alternative (CRE52.57(5)); the CRR has only the
'   formula with offsets (Art. 280a(3)), so with IRBucketOffset FALSE a
'   CRR netting set with interest-rate trades is INVALID.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim b               As Long       'Bucket, position in mBk
    Dim h               As Long       'Hedging set, position in mHS
    Dim HedgingSetKey   As String     'Hedging-set key: netting set # hedging set
    Dim EntityAddOnU    As Double     'Entity or type add-on, unmargined
    Dim EntityAddOnM    As Double     'Entity or type add-on, margined
    Dim HedgingSetSF    As Double     'Supervisory factor of an IR, FX or OT hedging set
    Dim IRRefused()     As Boolean    'Per netting set: CRR set refused the IR alternative

'------------------------------------------------------------------------------
' COLLECT BUCKETS INTO HEDGING SETS
'------------------------------------------------------------------------------
    'IR buckets go into D1, D2 or D3. FX and OT add their effective
    'notionals. Credit, equity and commodity first turn each bucket into an
    'entity or type add-on (SF * EN), then add it to the systematic and
    'idiosyncratic sums of the single-factor model.
        For b = 1 To mBkCount
            HedgingSetKey = CStr(mBk(b).NSIdx) & "#" & mBk(b).HSKey
            h = KeyIndex(mHSIndex, HedgingSetKey)
            If h = 0 Then
                mHSCount = mHSCount + 1
                If mHSCount > UBound(mHS) Then
                    ReDim Preserve mHS(1 To mHSCount * 2)
                End If
                h = mHSCount
                mHS(h).NSIdx = mBk(b).NSIdx
                mHS(h).AC = mBk(b).AC
                mHS(h).Key = mBk(b).HSKey
                KeyAdd mHSIndex, HedgingSetKey, h
            End If
            mBk(b).HSIdx = h
            mHS(h).Trades = mHS(h).Trades + mBk(b).Trades
            Select Case mBk(b).AC
                Case AC_IR
                    Select Case mBk(b).SubKey
                        Case "<1Y"
                            mHS(h).D1U = mHS(h).D1U + mBk(b).ENU
                            mHS(h).D1M = mHS(h).D1M + mBk(b).ENM
                        Case "1-5Y"
                            mHS(h).D2U = mHS(h).D2U + mBk(b).ENU
                            mHS(h).D2M = mHS(h).D2M + mBk(b).ENM
                        Case Else
                            mHS(h).D3U = mHS(h).D3U + mBk(b).ENU
                            mHS(h).D3M = mHS(h).D3M + mBk(b).ENM
                    End Select
                Case AC_FX, AC_OT
                    mHS(h).ENU = mHS(h).ENU + mBk(b).ENU
                    mHS(h).ENM = mHS(h).ENM + mBk(b).ENM
                Case Else
                    EntityAddOnU = mBk(b).SF * mBk(b).ENU
                    EntityAddOnM = mBk(b).SF * mBk(b).ENM
                    mHS(h).SysU = mHS(h).SysU + mBk(b).Corr * EntityAddOnU
                    mHS(h).IdioU = mHS(h).IdioU + (1# - mBk(b).Corr ^ 2) * EntityAddOnU * EntityAddOnU
                    mHS(h).SysM = mHS(h).SysM + mBk(b).Corr * EntityAddOnM
                    mHS(h).IdioM = mHS(h).IdioM + (1# - mBk(b).Corr ^ 2) * EntityAddOnM * EntityAddOnM
            End Select
        Next b

'------------------------------------------------------------------------------
' HEDGING-SET ADD-ONS
'------------------------------------------------------------------------------
    'IR: SF * effective notional across the buckets, with the bucket
    'formula or, when IRBucketOffset is False, the sum of absolute bucket
    'values. FX and OT: SF * |effective notional|. Credit, equity and
    'commodity: sqrt(systematic^2 + idiosyncratic). Each add-on is then
    'added to its netting set's asset-class total.
        If mNSCount > 0 Then
            ReDim IRRefused(1 To mNSCount)
        End If
        For h = 1 To mHSCount
            Select Case mHS(h).AC
                Case AC_IR
                    HedgingSetSF = BucketSF(h)
                    If Not pIRFull And mNS(mHS(h).NSIdx).IsCRR Then
                        If Not IRRefused(mHS(h).NSIdx) Then
                            IRRefused(mHS(h).NSIdx) = True
                            mNS(mHS(h).NSIdx).InputErrors = mNS(mHS(h).NSIdx).InputErrors + 1
                            LogMsg DIAG_NS_IR_OFFSET, PRM_IRFULL, SEV_ERROR, SH_NS, mNS(mHS(h).NSIdx).ID, "IRBucketOffset is FALSE, but the " & _
                                   "CRR allows only the formula with offsets across maturity buckets " & _
                                   "(Art. 280a(3)) - netting set INVALID, EAD withheld."
                        End If
                    End If
                    If pIRFull Then
                        mHS(h).ENU = FormulaNumber(SACCR_IREffectiveNotional(mHS(h).D1U, mHS(h).D2U, mHS(h).D3U, _
                                     pRho12, pRho23, pRho13), "SACCR_IREffectiveNotional")
                        mHS(h).ENM = FormulaNumber(SACCR_IREffectiveNotional(mHS(h).D1M, mHS(h).D2M, mHS(h).D3M, _
                                     pRho12, pRho23, pRho13), "SACCR_IREffectiveNotional")
                    Else
                        mHS(h).ENU = Abs(mHS(h).D1U) + Abs(mHS(h).D2U) + Abs(mHS(h).D3U)
                        mHS(h).ENM = Abs(mHS(h).D1M) + Abs(mHS(h).D2M) + Abs(mHS(h).D3M)
                    End If
                    mHS(h).AddOnU = HedgingSetSF * mHS(h).ENU
                    mHS(h).AddOnM = HedgingSetSF * mHS(h).ENM
                Case AC_FX, AC_OT
                    HedgingSetSF = BucketSF(h)
                    mHS(h).AddOnU = HedgingSetSF * Abs(mHS(h).ENU)
                    mHS(h).AddOnM = HedgingSetSF * Abs(mHS(h).ENM)
                Case Else
                    mHS(h).AddOnU = Sqr(mHS(h).SysU ^ 2 + mHS(h).IdioU)
                    mHS(h).AddOnM = Sqr(mHS(h).SysM ^ 2 + mHS(h).IdioM)
            End Select
            mAddOnU(mHS(h).NSIdx, mHS(h).AC) = mAddOnU(mHS(h).NSIdx, mHS(h).AC) + mHS(h).AddOnU
            mAddOnM(mHS(h).NSIdx, mHS(h).AC) = mAddOnM(mHS(h).NSIdx, mHS(h).AC) + mHS(h).AddOnM
        Next h

End Sub


Private Function IsFactorClass( _
    ByVal ClassIndex As Long) _
    As Boolean
'
'==============================================================================
'                                IsFactorClass
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether an asset class uses entity or type add-ons with
'   single-factor aggregation: credit, equity and commodity.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
        IsFactorClass = (ClassIndex = AC_CR Or ClassIndex = AC_EQ Or ClassIndex = AC_CO)

End Function


Private Function BucketSF( _
    ByVal HedgingSetPosition As Long) _
    As Double
'
'==============================================================================
'                                   BucketSF
'------------------------------------------------------------------------------
' PURPOSE
'   Return the supervisory factor of a hedging set from its first bucket.
'   Used for IR, FX and OT, where every bucket of a hedging set has the same
'   factor.
'
' INPUTS
'   HedgingSetPosition: hedging set, position in mHS.
'
' RETURNS
'   The factor of the first bucket linked to the hedging set; 0 when there
'   is none.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim b   As Long    'Bucket, position in mBk

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
        For b = 1 To mBkCount
            If mBk(b).HSIdx = HedgingSetPosition Then
                BucketSF = mBk(b).SF
                Exit Function
            End If
        Next b

End Function


'
'------------------------------------------------------------------------------
'
'                             NETTING-SET RESULTS
'
'------------------------------------------------------------------------------
'

Private Sub ComputeNettingSets( _
    ByVal WriteOutputs As Boolean)
'
'==============================================================================
'                              ComputeNettingSets
'------------------------------------------------------------------------------
' PURPOSE
'   Calculate RC, multiplier, PFE and EAD for every netting set whose
'   trades are all valid, apply the margined-EAD cap, and write the Results
'   sheet with one row per input netting set, with its status, and a TOTAL
'   row for each regime that has netting sets.
'   A netting set with a rejected trade is INCOMPLETE: its EAD is withheld,
'   because a figure on the remaining trades would understate the exposure
'   (#36). One without trades is NO TRADES. Every netting set that no
'   trade leg names, INVALID ones included, is an INFO line NS-NO-TRADES
'   with its sheet row (#864).
'
' INPUTS
'   WriteOutputs: True writes the Results sheet.
'
' STATE OWNERSHIP
'   Adds each VALID EAD to the total of its regime (mRegEAD) and counts
'   the netting sets of each regime, VALID and withheld; counts INCOMPLETE
'   and INVALID sets in mIncomplete. Only VALID sets enter the totals, and
'   each regime has its own TOTAL row: EADs under CRR and BCBS are never
'   added together (#198).
'
' REFERENCE
'   EAD CRE52.1; cap CRE52.2 and CRR Art. 274(3); RC CRE52.10, CRE52.18 and
'   CRR Art. 275(1); multiplier CRE52.23; collateral of the cap, NICA, per
'   CRE52.10 and EBA-QA-2023_6962; trade-count warning CRE52.51(1) and
'   CRR Art. 285(3)(a). The status of a multi-level client structure names
'   the reason (#359). Trade exposures to CCPs stay in their regime's total,
'   with their share on Checks (#112). The EAD pre-CRM of COREP C 34.02
'   column 0150 recognises netting and disregards collateral and margining:
'   C = 0 and the unmargined add-on (EBA instructions, Annex II, C 34.02;
'   #903).
'
' UPDATED
'   2026-12-13
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    'Results columns (RS_NCOLS = 28): 1 ID, 2 counterparty, 3 regime,
    '4 margined, 5 trades, 6 MPOR, 7 V, 8 C, 9 RC, 10 to 15 add-ons IR, FX,
    'CR, EQ, CO, OT, 16 aggregate add-on, 17 multiplier, 18 PFE, 19 alpha,
    '20 EAD margined, 21 EAD cap, 22 EAD, 23 cap applied, 24 C (cap basis),
    '25 RC (cap basis), 26 add-on unmargined, 27 multiplier (cap basis),
    '28 EAD pre-CRM, 29 status.
    Dim ResultsSheet       As Worksheet    'Results sheet
    Dim k                  As Long         'Netting set, position in mNS
    Dim a                  As Long         'Asset class, or Results column in loops
    Dim OutputBlock()      As Variant      'Results rows, (row, column)
    Dim OutputCount        As Long         'Results rows filled
    Dim Collateral         As Double       'Collateral C = VM + NICA
    Dim CapCollateral      As Double       'Collateral used for the unmargined basis
    Dim AggregateU         As Double       'Aggregate add-on, unmargined
    Dim AggregateM         As Double       'Aggregate add-on, margined
    Dim ReplacementCostU   As Double       'RC, unmargined basis
    Dim ReplacementCostM   As Double       'RC, margined
    Dim MultiplierU        As Double       'Multiplier, unmargined basis
    Dim MultiplierM        As Double       'Multiplier, margined
    Dim PFEU               As Double       'PFE, unmargined basis
    Dim PFEM               As Double       'PFE, margined
    Dim EADU               As Double       'EAD, unmargined basis: the EAD or the cap
    Dim EADM               As Double       'EAD, margined, before the cap
    Dim ReportedEAD        As Double       'EAD reported
    Dim MultiplierPreCRM   As Double       'Multiplier at C = 0, unmargined add-on
    Dim PreCrmEAD          As Double       'EAD pre-CRM: unmargined, no collateral (#903)
    Dim RegimePosition     As Long         'Regime of the netting set: 1 CRR, 2 BCBS
    Dim FirstTotalRow      As Long         'Results row of the first TOTAL row
    Dim OutputTop          As Long         'First Results data row
    Dim StatusText         As String       'Status of an INVALID netting set
    Dim Totals(1 To 2, 1 To RS_NCOLS) As Double    'Column totals of each regime's TOTAL row
    Dim CcpSets(1 To 2)    As Long         'CCP netting sets per regime (#112)
    Dim CcpValid(1 To 2)   As Long         'Of those, VALID
    Dim CcpEAD(1 To 2)     As Double       'EAD of the VALID CCP netting sets, in the regime's total

'------------------------------------------------------------------------------
' CALCULATE EACH NETTING SET
'------------------------------------------------------------------------------
        ReDim OutputBlock(1 To mNSCount + 2, 1 To RS_NCOLS)
        OutputCount = 0
        For k = 1 To mNSCount
            RegimePosition = RegimeIndex(mNS(k).Regime)
            mRegSets(RegimePosition) = mRegSets(RegimePosition) + 1
            If mNS(k).ClearingRole = CL_CCP Then CcpSets(RegimePosition) = CcpSets(RegimePosition) + 1

    'More than 5,000 trades at any point in a quarter sets the 20-day MPOR
    'floor for the following quarter [CRE52.51(1); CRR Art. 285(3)(a)].
    'The workbook sees only today's count, so it warns when the declared
    'flag may be wrong instead of setting it.
            With mNS(k)
                If .Margined And Not .LargeOrIlliquid And .EconTrades > LARGE_NS_TRADES Then
                    LogMsg DIAG_NS_LARGE, "", SEV_WARN, SH_NS, .ID, "Netting set has " & .EconTrades & _
                           " trades, more than " & LARGE_NS_TRADES & ": if it had more than " & _
                           LARGE_NS_TRADES & " during the previous quarter, set the large or illiquid " & _
                           "flag to Y (20-day MPOR floor)."
                End If
            End With
            If mNS(k).InputErrors > 0 Then
                mIncomplete = mIncomplete + 1
                mRegWithheld(RegimePosition) = mRegWithheld(RegimePosition) + 1
                LogMsg DIAG_NS_INPUT_INCOMPLETE, "", SEV_ERROR, SH_NS, mNS(k).ID, "EAD withheld: " & mNS(k).InputErrors & _
                       " invalid netting-set field(s)."
    'An INVALID netting set that no trade leg names is reported as one
    'without trades too, so that the reference of the legs to their
    'netting sets counts every such set (#864)
                If mNS(k).Trades + mNS(k).Rejected = 0 Then
                    LogMsg DIAG_NS_NO_TRADES, "", SEV_INFO, SH_NS, mNS(k).ID, "Netting set has no trades - no EAD.", _
                        mNS(k).SheetRow
                End If
                Select Case mNS(k).ClearingRole
                    Case CL_MULTI
                        StatusText = "INVALID: multi-level client structure, not supported"
                    Case Else
                        If mNS(k).MarginedSTM Then
                            StatusText = "INVALID: STM requires unmargined treatment; mixed margined/" & _
                                         "unmargined netting sets are not supported"
                        Else
                            StatusText = ""
                        End If
                End Select
                If Len(StatusText) = 0 Then
                    StatusText = "INVALID: " & mNS(k).InputErrors & " input error(s)"
                ElseIf mNS(k).InputErrors > 1 Then
                    StatusText = StatusText & "; " & (mNS(k).InputErrors - 1) & " other input error(s)"
                End If
                OutputCount = OutputCount + 1
                WriteStatusRow OutputBlock, OutputCount, k, StatusText
                GoTo NextNS
            End If
            If mNS(k).Rejected > 0 Then
                mIncomplete = mIncomplete + 1
                mRegWithheld(RegimePosition) = mRegWithheld(RegimePosition) + 1
                LogMsg DIAG_NS_TRADE_INCOMPLETE, "", SEV_ERROR, SH_NS, mNS(k).ID, "EAD withheld: " & mNS(k).Rejected & _
                       " trade(s) rejected - see the Trades messages."
                OutputCount = OutputCount + 1
                WriteStatusRow OutputBlock, OutputCount, k, "INCOMPLETE: " & mNS(k).Rejected & " of " & _
                               (mNS(k).Trades + mNS(k).Rejected) & " trade(s) rejected"
                GoTo NextNS
            End If
            If mNS(k).Trades = 0 Then
                LogMsg DIAG_NS_NO_TRADES, "", SEV_INFO, SH_NS, mNS(k).ID, "Netting set has no trades - no EAD.", _
                    mNS(k).SheetRow
                OutputCount = OutputCount + 1
                WriteStatusRow OutputBlock, OutputCount, k, "NO TRADES"
                GoTo NextNS
            End If
            With mNS(k)

    'Collateral and aggregate add-ons on both bases.
                Collateral = .VM + .NICA
                AggregateU = 0#
                AggregateM = 0#
                For a = 1 To AC_COUNT
                    AggregateU = AggregateU + mAddOnU(k, a)
                    AggregateM = AggregateM + mAddOnM(k, a)
                Next a

    'Unmargined basis: the EAD of an unmargined netting set, or the cap of
    'a margined one. The cap of a margined set uses NICA only, the
    'collateral of the same set without a margin agreement [CRE52.2,
    'CRE52.10; CRR Art. 274(3), 275(1); EBA-QA-2023_6962]. An unmargined
    'set uses C: NICA, plus VM posted under a one-way agreement under BCBS.
                If .Margined Then
                    CapCollateral = .NICA
                Else
                    CapCollateral = Collateral
                End If
                ReplacementCostU = FormulaNumber(SACCR_ReplacementCost(.V, CapCollateral, False), "SACCR_ReplacementCost")
                MultiplierU = FormulaNumber(SACCR_Multiplier(.V - CapCollateral, AggregateU, pFloor), "SACCR_Multiplier")
                PFEU = MultiplierU * AggregateU
                EADU = .Alpha * (ReplacementCostU + PFEU)

    'Margined basis, then the cap: the EAD is the lower of the two.
                If .Margined Then
                    ReplacementCostM = FormulaNumber(SACCR_ReplacementCost(.V, Collateral, True, .TH, .MTA, .NICA), "SACCR_ReplacementCost")
                    MultiplierM = FormulaNumber(SACCR_Multiplier(.V - Collateral, AggregateM, pFloor), "SACCR_Multiplier")
                    PFEM = MultiplierM * AggregateM
                    EADM = .Alpha * (ReplacementCostM + PFEM)
                    ReportedEAD = Min2(EADM, EADU)
                Else
                    ReportedEAD = EADU
                End If

    'EAD pre-CRM (COREP C 34.02 column 0150): netting recognised, collateral
    'and margining disregarded, so C = 0 on the unmargined add-on (#903).
                MultiplierPreCRM = FormulaNumber(SACCR_Multiplier(.V, AggregateU, pFloor), "SACCR_Multiplier")
                PreCrmEAD = .Alpha * (FormulaNumber(SACCR_ReplacementCost(.V, 0#, False), "SACCR_ReplacementCost") + _
                                      MultiplierPreCRM * AggregateU)
                .EadValid = True
                .EadValue = ReportedEAD
                mRegEAD(RegimePosition) = mRegEAD(RegimePosition) + ReportedEAD
                mRegValid(RegimePosition) = mRegValid(RegimePosition) + 1
                If .ClearingRole = CL_CCP Then
                    CcpValid(RegimePosition) = CcpValid(RegimePosition) + 1
                    CcpEAD(RegimePosition) = CcpEAD(RegimePosition) + ReportedEAD
                End If

    'Results row. A margined netting set shows its margined figures in
    'columns 9 to 18 and the cap figures in 21 and 24 to 27.
                OutputCount = OutputCount + 1
                OutputBlock(OutputCount, 1) = .ID
                OutputBlock(OutputCount, 2) = .Counterparty
                OutputBlock(OutputCount, 3) = .Regime
                OutputBlock(OutputCount, 4) = IIf(.Margined, "Y", "N")
                OutputBlock(OutputCount, 5) = .Trades
                If .Margined Then
                    OutputBlock(OutputCount, 6) = .MPOR
                End If
                OutputBlock(OutputCount, 7) = .V
                OutputBlock(OutputCount, 8) = Collateral
                For a = 1 To AC_COUNT
                    If .Margined Then
                        OutputBlock(OutputCount, 9 + a) = mAddOnM(k, a)
                    Else
                        OutputBlock(OutputCount, 9 + a) = mAddOnU(k, a)
                    End If
                Next a
                If .Margined Then
                    OutputBlock(OutputCount, 9) = ReplacementCostM
                    OutputBlock(OutputCount, 16) = AggregateM
                    OutputBlock(OutputCount, 17) = MultiplierM
                    OutputBlock(OutputCount, 18) = PFEM
                    OutputBlock(OutputCount, 20) = EADM
                    OutputBlock(OutputCount, 21) = EADU
                    OutputBlock(OutputCount, 23) = IIf(EADU < EADM, "Y", "N")
                    OutputBlock(OutputCount, 24) = CapCollateral
                    OutputBlock(OutputCount, 25) = ReplacementCostU
                    OutputBlock(OutputCount, 26) = AggregateU
                    OutputBlock(OutputCount, 27) = MultiplierU
                Else
                    OutputBlock(OutputCount, 9) = ReplacementCostU
                    OutputBlock(OutputCount, 16) = AggregateU
                    OutputBlock(OutputCount, 17) = MultiplierU
                    OutputBlock(OutputCount, 18) = PFEU
                    OutputBlock(OutputCount, 23) = "n/a"
                End If
                OutputBlock(OutputCount, 19) = .Alpha
                OutputBlock(OutputCount, 22) = ReportedEAD
                OutputBlock(OutputCount, RS_EAD_PRE_CRM) = PreCrmEAD
                OutputBlock(OutputCount, RS_STATUS_COL) = "VALID"

    'Running totals of the regime for V, C, RC, the add-ons, PFE and EAD.
                Totals(RegimePosition, 7) = Totals(RegimePosition, 7) + .V
                Totals(RegimePosition, 8) = Totals(RegimePosition, 8) + Collateral
                For a = 9 To 16
                    Totals(RegimePosition, a) = Totals(RegimePosition, a) + ToDbl(OutputBlock(OutputCount, a))
                Next a
                Totals(RegimePosition, 18) = Totals(RegimePosition, 18) + ToDbl(OutputBlock(OutputCount, 18))
                Totals(RegimePosition, 22) = Totals(RegimePosition, 22) + ReportedEAD
                Totals(RegimePosition, RS_EAD_PRE_CRM) = Totals(RegimePosition, RS_EAD_PRE_CRM) + PreCrmEAD
            End With
NextNS:
        Next k

    'Trade exposures to CCPs stay in their regime's EAD total; an INFO line
    'gives their share of it, so that it is identifiable (#112).
        For RegimePosition = 1 To 2
            If CcpSets(RegimePosition) > 0 Then
                LogMsg DIAG_RUN_TOTAL, "", SEV_INFO, SH_RESULTS, "TOTAL " & Choose(RegimePosition, RG_CRR, RG_BCBS), _
                       "Trade exposures to CCPs in this total: " & CcpValid(RegimePosition) & " of " & _
                       CcpSets(RegimePosition) & " CCP netting set(s) VALID, EAD " & _
                       Format$(CcpEAD(RegimePosition), "#,##0") & "; risk weights not applied."
            End If
        Next RegimePosition

'------------------------------------------------------------------------------
' WRITE RESULTS
'------------------------------------------------------------------------------
    'One TOTAL row per regime with netting sets, CRR first: TOTAL CRR and
    'TOTAL BCBS (#198). Each sums, over the regime's VALID netting sets,
    'columns 7 to 18 except the multiplier (17), the EAD (22) and the EAD
    'pre-CRM (28); its status column says how many netting sets it covers
    'and how many were withheld. There is no total across regimes. The rows
    'are in bold.
        If WriteOutputs Then
            Set ResultsSheet = GetSheet(SH_RESULTS)
            OutputTop = OutputFirstRow(SH_RESULTS)
            ClearOutputBlock ResultsSheet, OutputTop, RS_NCOLS
            If OutputCount > 0 Then
                FirstTotalRow = OutputCount + 1
                For RegimePosition = 1 To 2
                    If mRegSets(RegimePosition) > 0 Then
                        OutputCount = OutputCount + 1
                        OutputBlock(OutputCount, 1) = "TOTAL " & Choose(RegimePosition, RG_CRR, RG_BCBS)
                        OutputBlock(OutputCount, 3) = Choose(RegimePosition, RG_CRR, RG_BCBS)
                        For a = 7 To 18
                            If a <> 17 Then
                                OutputBlock(OutputCount, a) = Totals(RegimePosition, a)
                            End If
                        Next a
                        OutputBlock(OutputCount, 22) = Totals(RegimePosition, 22)
                        OutputBlock(OutputCount, RS_EAD_PRE_CRM) = Totals(RegimePosition, RS_EAD_PRE_CRM)
                        OutputBlock(OutputCount, RS_STATUS_COL) = TotalStatusText(Choose(RegimePosition, RG_CRR, RG_BCBS))
                    End If
                Next RegimePosition
                WriteBlock ResultsSheet, OutputTop, OutputBlock, OutputCount, RS_NCOLS
                FormatColumns ResultsSheet, OutputTop, OutputCount, _
                    "@|@|@|@|0|0|#,##0|#,##0|#,##0|#,##0|#,##0|#,##0|#,##0|#,##0|#,##0|#,##0|0.0000|#,##0|0.00|#,##0|#,##0|#,##0|@|#,##0|#,##0|#,##0|0.0000|#,##0|@"
                TableRange(ResultsSheet, OutputTop + FirstTotalRow - 1, 1, OutputTop + OutputCount - 1, RS_NCOLS).Font.Bold = True
                'The counterparty column wraps; the rows take the height of their text (#708).
                TableRange(ResultsSheet, OutputTop, 1, OutputTop + OutputCount - 1, RS_NCOLS).Rows.AutoFit
            End If
        End If

End Sub


'
'------------------------------------------------------------------------------
'
'                                OUTPUT WRITERS
'
'------------------------------------------------------------------------------
'

Private Sub WriteStatusRow( _
    ByRef OutputBlock() As Variant, _
    ByVal OutputRow As Long, _
    ByVal NSPosition As Long, _
    ByVal Status As String)
'
'==============================================================================
'                                WriteStatusRow
'------------------------------------------------------------------------------
' PURPOSE
'   Fill a Results row for a netting set that has no EAD: its identity, its
'   valid-trade count and its status. The exposure columns stay blank.
'
' INPUTS
'   OutputBlock: the Results rows; OutputRow: the row to fill; NSPosition:
'   the netting set, position in mNS; Status: the text for the status
'   column.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        OutputBlock(OutputRow, 1) = mNS(NSPosition).ID
        OutputBlock(OutputRow, 2) = mNS(NSPosition).Counterparty
        OutputBlock(OutputRow, 3) = mNS(NSPosition).Regime
        OutputBlock(OutputRow, 4) = IIf(mNS(NSPosition).Margined, "Y", "N")
        OutputBlock(OutputRow, 5) = mNS(NSPosition).Trades
        OutputBlock(OutputRow, RS_STATUS_COL) = Status

End Sub


Private Sub ClearOutputSheets()
'
'==============================================================================
'                              ClearOutputSheets
'------------------------------------------------------------------------------
' PURPOSE
'   Clear the TradeCalc, Buckets, HedgingSets and Results tables before a
'   run. Checks is rewritten by every run.
'
' UPDATED
'   2026-10-06
'==============================================================================
'
        ClearOutputBlock GetSheet(SH_TRADECALC), OutputFirstRow(SH_TRADECALC), TC_NCOLS
        ClearOutputBlock GetSheet(SH_BUCKETS), OutputFirstRow(SH_BUCKETS), BK_NCOLS
        ClearOutputBlock GetSheet(SH_HEDGING), OutputFirstRow(SH_HEDGING), HS_NCOLS
        ClearOutputBlock GetSheet(SH_RESULTS), OutputFirstRow(SH_RESULTS), RS_NCOLS

End Sub


'
'------------------------------------------------------------------------------
'
'                               RUN FINGERPRINT
'
'------------------------------------------------------------------------------
'

Public Function InputFingerprint() As String
'
'==============================================================================
'                               InputFingerprint
'------------------------------------------------------------------------------
' PURPOSE
'   Fingerprint everything a run reads: the workbook's date system, the
'   NettingSets, Trades and Counterparties headers (HeaderText) and input
'   rows (BlockText, without the unread Comment column) and the Params
'   inputs, located through the workbook names wherever the layout has
'   moved them (ParamsText) (#36, #152).
'
' WHY THIS EXISTS
'   The status cells and the evidence export compare it with the
'   fingerprint stored by the last run, so that an edit shows the results
'   as out of date. The Counterparties sheet is part of it since #831:
'   its checks are part of the run's Checks.
'
' INPUTS
'   None
'
' RETURNS
'   An 8-digit hexadecimal fingerprint (CORE_Util.TextHash). Equal
'   fingerprints mean the inputs are, all but certainly, unchanged.
'
' BEHAVIOR
'   - Writes each part as text, each cell with its type (CellToken), so a
'     number and the same digits as text, or two error values, differ
'     (#197)
'   - FP_FORMAT opens the text, so a fingerprint stored before the format
'     changed reads as out of date rather than as current
'
' ERROR POLICY
'   Raises ERR_PARAMS_LAYOUT when a Params name is missing, broken or not
'   on Params: a fingerprint of fixed columns could miss an edit, so none
'   is given.
'
' DEPENDENCIES
'   HeaderText, BlockText, ParamsText; GetSheet, TableFirstRow, TextHash
'   (CORE_Util)
'
' NOTES
'   Between HoldInputFingerprint and ReleaseInputFingerprint the first
'   fingerprint is kept and given to every later caller (#1054)
'
' UPDATED
'   2026-12-24
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Parts(1 To 8)   As String    'Text of each input block

'------------------------------------------------------------------------------
' FINGERPRINT
'------------------------------------------------------------------------------
    'The run stops in a 1904 workbook (#185), and a renamed header stops
    'it too (#35), so both are part of what the results depend on.
        If mHoldFingerprint And VBA.Len(mHeldFingerprint) > 0 Then
            InputFingerprint = mHeldFingerprint
            Exit Function
        End If
        Parts(1) = FP_FORMAT & "|1904=" & IIf(ThisWorkbook.Date1904, "1", "0")
        Parts(2) = HeaderText(SH_NS, NS_NCOLS)
        Parts(3) = BlockText(GetSheet(SH_NS), TableFirstRow(SH_NS), NS_NCOLS)
        Parts(4) = HeaderText(SH_TRADES, TR_COMMENT - 1)
        Parts(5) = BlockText(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_COMMENT - 1)
        Parts(6) = ParamsText()
        Parts(7) = HeaderText(SH_CPTY, CP_COMMENT - 1)
        Parts(8) = BlockText(GetSheet(SH_CPTY), TableFirstRow(SH_CPTY), CP_COMMENT - 1)
        InputFingerprint = TextHash(Join(Parts, Chr$(29)))
    'Held, the next callers get this one
        If mHoldFingerprint Then mHeldFingerprint = InputFingerprint

End Function


Public Sub HoldInputFingerprint()
'
'------------------------------------------------------------------------------
'                   HOLD THE INPUT FINGERPRINT FOR A WHILE
'------------------------------------------------------------------------------
' PURPOSE
'   Makes InputFingerprint compute once and give the same value to every
'   later caller, until ReleaseInputFingerprint
'
' WHY THIS EXISTS
'   At the end of an operation the 18 status cells of the workbook each
'   ask for the fingerprint, twice: when they are recalculated and when
'   Excel returns to automatic calculation. On a portfolio of 100,000
'   legs each fingerprint takes about 2 s, so the end of a run took 80 s
'   (#1054). No input can change while the operation tidies up
'
' NOTES
'   Only M_Main.ExecuteOperation holds it, and releases it in the same
'   clean-up, on success and after an error
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' HOLD
'------------------------------------------------------------------------------
    'The first fingerprint asked for is computed afresh
        mHoldFingerprint = True
        mHeldFingerprint = VBA.vbNullString

End Sub


Public Sub ReleaseInputFingerprint()
'
'------------------------------------------------------------------------------
'                        RELEASE THE INPUT FINGERPRINT
'------------------------------------------------------------------------------
' PURPOSE
'   Ends HoldInputFingerprint: every later InputFingerprint is computed
'   from the inputs as they are then
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RELEASE
'------------------------------------------------------------------------------
    'Forget the held value
        mHoldFingerprint = False
        mHeldFingerprint = VBA.vbNullString

End Sub


Public Function InputFingerprintHeld() As Boolean
'
'------------------------------------------------------------------------------
'                     TELL WHETHER AN INPUT FINGERPRINT IS HELD
'------------------------------------------------------------------------------
' PURPOSE
'   True when HoldInputFingerprint is in force and InputFingerprint has
'   been asked for since, so that a value is held
'
' WHY THIS EXISTS
'   M_Main.RecheckStatusFingerprints compares the held value with the
'   inputs after the return to automatic calculation; with nothing held,
'   no status cell read a fingerprint and there is nothing to compare
'   (#1054)
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Held and computed
        InputFingerprintHeld = mHoldFingerprint And VBA.Len(mHeldFingerprint) > 0

End Function


Private Function HeaderText( _
    ByVal SheetName As String, _
    ByVal ColumnCount As Long) _
    As String
'
'==============================================================================
'                                  HeaderText
'------------------------------------------------------------------------------
' PURPOSE
'   Write the header row of an input block (NettingSets, Trades or
'   Counterparties, #831) as one text, each header as HeadersMatch
'   compares it: without spaces, tabs and line breaks (HeaderKey), in
'   upper case.
'
' WHY THIS EXISTS
'   A header changed only in those ways passes the schema check, so it
'   must not make the results out of date; any other change stops the run,
'   so it must (#197).
'
' INPUTS
'   SheetName
'     The input sheet
'
'   ColumnCount
'     The table columns to write, from the first
'
' RETURNS
'   "" when the header row cannot be located; the run then stops on the
'   same broken name.
'
' BEHAVIOR
'   - A header that is not text is written as CellToken writes it
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   HeaderKey, CellToken; TableHeaderRow, GetSheet, TableCell (CORE_Util)
'
' NOTES
'   None
'
' UPDATED
'   2026-11-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim InputSheet    As Worksheet    'Input sheet
    Dim HeaderRow     As Long         'Header row; 0 when it cannot be located
    Dim Pieces()      As String       'One text per header
    Dim c             As Long         'Table column
    Dim HeaderValue   As Variant      'Header cell value

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
        HeaderRow = TableHeaderRow(SheetName)
        If HeaderRow = 0 Then
            Exit Function
        End If
        Set InputSheet = GetSheet(SheetName)
        ReDim Pieces(1 To ColumnCount)
        For c = 1 To ColumnCount
            HeaderValue = TableCell(InputSheet, HeaderRow, c).Value2
            If VarType(HeaderValue) = vbString Then
                Pieces(c) = "T" & UCase$(HeaderKey(CStr(HeaderValue)))
            Else
                Pieces(c) = CellToken(HeaderValue)
            End If
        Next c
        HeaderText = Join(Pieces, Chr$(31))

End Function


Private Function ParamsText() As String
'
'==============================================================================
'                                  ParamsText
'------------------------------------------------------------------------------
' PURPOSE
'   Write the Params inputs of a run as one text, located through the
'   workbook names as the run locates them: the value of each parameter's
'   named cell, the "Code" and "Value" columns (ValidateSchema reads them
'   for repeated codes), and the factor and FX tables from their header
'   rows (ParamsLayoutValid checks the headers) to their last row with a
'   value, or to the row above the other table when that follows
'   (LoadSFTable, LoadFXTable). Other cells, such as descriptions and
'   references, are left out. The record of the last Download prices
'   (FxDownloadText) is part of it: rates of another source are other
'   inputs, even when they are equal (#745).
'
' ERROR POLICY
'   Raises ERR_PARAMS_LAYOUT when a name is missing or broken, or when one
'   of the four layout names is not on Params.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParamsSheet   As Worksheet    'Params sheet
    Dim NameList      As Variant      'Layout names, then parameter codes
    Dim i             As Long         'Index into NameList
    Dim TopLeftCell   As Range        'A name's top-left cell
    Dim Pieces()      As String       'Parameters, then the blocks
    Dim PieceCount    As Long         'Position in Pieces
    Dim SFHeaderRow   As Long         'Header row of the factor table
    Dim FXHeaderRow   As Long         'Header row of the FX table
    Dim SFLastRow     As Long         'Last row of the factor block; 0 = last used

'------------------------------------------------------------------------------
' CHECK THE LAYOUT NAMES
'------------------------------------------------------------------------------
        Set ParamsSheet = GetSheet(SH_PARAMS)
        NameList = Array(NM_PRM_CODE, NM_PRM_VALUE, NM_SF_TABLE, NM_FX_TABLE, NM_HOLIDAY_TABLE)
        For i = LBound(NameList) To UBound(NameList)
            Set TopLeftCell = NamedCell(CStr(NameList(i)))
            If TopLeftCell Is Nothing Then
                Err.Raise ERR_PARAMS_LAYOUT, "CORE_Engine.InputFingerprint", "Workbook name '" & _
                          NameList(i) & "' is missing or no longer refers to a cell."
            ElseIf TopLeftCell.Worksheet.Name <> ParamsSheet.Name Then
                Err.Raise ERR_PARAMS_LAYOUT, "CORE_Engine.InputFingerprint", "Workbook name '" & _
                          NameList(i) & "' must refer to a cell on " & SH_PARAMS & "."
            End If
        Next i

'------------------------------------------------------------------------------
' PARAMETERS
'------------------------------------------------------------------------------
    'Code=value of each named cell, in the order of ParameterCodes.
        NameList = ParameterCodes()
        ReDim Pieces(1 To UBound(NameList) - LBound(NameList) + 7)
        For i = LBound(NameList) To UBound(NameList)
            Set TopLeftCell = NamedCell(CStr(NameList(i)))
            If TopLeftCell Is Nothing Then
                Err.Raise ERR_PARAMS_LAYOUT, "CORE_Engine.InputFingerprint", "Workbook name '" & _
                          NameList(i) & "' is missing or no longer refers to a cell."
            End If
            PieceCount = PieceCount + 1
            Pieces(PieceCount) = NameList(i) & "=" & CellToken(TopLeftCell.Value2)
        Next i

'------------------------------------------------------------------------------
' COLUMNS AND TABLES
'------------------------------------------------------------------------------
    'A table starts at its header row, whose headers ParamsLayoutValid
    'checks, and stops above the other table when that follows it, as the
    'loaders stop; otherwise at its last row with a value (FxBlockText).
        SFHeaderRow = NamedRow(NM_SF_TABLE)
        FXHeaderRow = NamedRow(NM_FX_TABLE)
        If FXHeaderRow > SFHeaderRow Then
            SFLastRow = FXHeaderRow - 1
        End If
        Pieces(PieceCount + 1) = BlockText(ParamsSheet, 1, 1, ParamsCodeCol())
        Pieces(PieceCount + 2) = BlockText(ParamsSheet, 1, 1, ParamsValueCol())
        Pieces(PieceCount + 3) = BlockText(ParamsSheet, SFHeaderRow, UBound(Split(SF_HEADERS, "|")) + 1, _
                                  NamedTableCol(NM_SF_TABLE), SFLastRow)
        Pieces(PieceCount + 4) = FxBlockText()
        Pieces(PieceCount + 5) = HolidayBlockText()
        Pieces(PieceCount + 6) = FxDownloadText()
        ParamsText = Join(Pieces, Chr$(30))

End Function


Private Function FxBlockText() As String
'
'==============================================================================
'                                 FxBlockText
'------------------------------------------------------------------------------
' PURPOSE
'   The FX table as one text (BlockText), as InputFingerprint and the
'   fingerprint of a download read it: from its header row to its last row
'   with a value, or to the row above the factor table when that follows.
'
' ERROR POLICY
'   Raises when the name FX_Table or SF_Table does not locate a row.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FXHeaderRow   As Long    'Header row of the FX table
    Dim SFHeaderRow   As Long    'Header row of the factor table
    Dim FXLastRow     As Long    'Last row of the FX block; 0 = last used

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        FXHeaderRow = NamedRow(NM_FX_TABLE)
        SFHeaderRow = NamedRow(NM_SF_TABLE)
        If SFHeaderRow > FXHeaderRow Then
            FXLastRow = SFHeaderRow - 1
        End If
        FxBlockText = BlockText(GetSheet(SH_PARAMS), FXHeaderRow, UBound(Split(FX_HEADERS, "|")) + 1, _
                                NamedTableCol(NM_FX_TABLE), FXLastRow)

End Function


Private Function HolidayBlockText() As String
'
'==============================================================================
'                               HolidayBlockText
'------------------------------------------------------------------------------
' PURPOSE
'   The table of closing days as one text (BlockText), from its header row
'   down the HOLIDAY_ROWS rows the run reads.
'
' ERROR POLICY
'   Raises when the name Holiday_Table does not locate a row.
'
' UPDATED
'   2026-11-22
'==============================================================================
'
        HolidayBlockText = BlockText(GetSheet(SH_PARAMS), NamedRow(NM_HOLIDAY_TABLE), _
                                     UBound(Split(HOLIDAY_HEADERS, "|")) + 1, NamedTableCol(NM_HOLIDAY_TABLE), _
                                     NamedRow(NM_HOLIDAY_TABLE) + HOLIDAY_ROWS)

End Function


Private Function FxDownloadText() As String
'
'==============================================================================
'                                FxDownloadText
'------------------------------------------------------------------------------
' PURPOSE
'   The record of the last Download prices (#745) as one text: the source,
'   the date and the fingerprint of the FX table it wrote, from the hidden
'   cells FX_PriceSource, FX_PriceDate and FX_PriceFingerprint. A cell
'   whose name is missing, in a workbook older than the cell, reads "-".
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim NameList   As Variant    'The three names
    Dim Cell       As Range      'A named cell
    Dim i          As Long       'Index into NameList

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        NameList = Array(NM_FX_PRICE_SRC, NM_FX_PRICE_DATE, NM_FX_PRICE_FP)
        For i = LBound(NameList) To UBound(NameList)
            Set Cell = NamedCell(CStr(NameList(i)))
            If Cell Is Nothing Then
                FxDownloadText = FxDownloadText & "|-"
            Else
                FxDownloadText = FxDownloadText & "|" & CellToken(Cell.Value2)
            End If
        Next i

End Function


Public Function FxTableFingerprint() As String
'
'==============================================================================
'                              FxTableFingerprint
'------------------------------------------------------------------------------
' PURPOSE
'   Fingerprint the FX table as it is (#745): Download prices stores it in
'   FX_PriceFingerprint once the rates are written, and FxSourceText
'   compares it with the table at the run, so that a rate edited after the
'   download shows.
'
' RETURNS
'   An 8-digit hexadecimal fingerprint (CORE_Util.TextHash); "" when the
'   table cannot be located.
'
' ERROR POLICY
'   Never raises.
'
' UPDATED
'   2026-11-22
'==============================================================================
'
        On Error GoTo Failed
        FxTableFingerprint = TextHash(FX_FP_FORMAT & Chr$(29) & FxBlockText())
        Exit Function

Failed:
        FxTableFingerprint = vbNullString

End Function


Public Function FxSourceText() As String
'
'==============================================================================
'                                 FxSourceText
'------------------------------------------------------------------------------
' PURPOSE
'   The source of the rates of the FX table, as the run, its summary and
'   the evidence record it (#745):
'   - "ECB reference rate of 2026-09-30" or "Closing price of 2026-09-30":
'     the table is as Download prices wrote it, from that source, for that
'     date;
'   - "Manual (edited after ECB reference rate download)": a rate, a
'     currency or a row changed after the download;
'   - "Manual": no download is recorded, in a new workbook or one saved
'     before the record existed.
'   A currency the source had no rate for keeps its earlier rate and is
'   part of the table as downloaded; the message of the download names it.
'
' ERROR POLICY
'   Never raises: a record that cannot be read gives "Manual".
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Source      As String     'The source of the download
    Dim Stored      As String     'The fingerprint of the table it wrote
    Dim DateValue   As Variant    'The date of its rates
    Dim Current     As String     'The fingerprint of the table now

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        FxSourceText = FX_SOURCE_MANUAL
        On Error GoTo Failed
        If NamedCell(NM_FX_PRICE_SRC) Is Nothing Or NamedCell(NM_FX_PRICE_FP) Is Nothing Or _
           NamedCell(NM_FX_PRICE_DATE) Is Nothing Then
            Exit Function
        End If
        Source = Trim$(SafeStr(NamedCell(NM_FX_PRICE_SRC).Value2))
        Stored = Trim$(SafeStr(NamedCell(NM_FX_PRICE_FP).Value2))
        DateValue = NamedCell(NM_FX_PRICE_DATE).Value2
        If Len(Source) = 0 Or Len(Stored) = 0 Then
            Exit Function
        End If
        Current = FxTableFingerprint()
        If Len(Current) > 0 And Current = Stored And VarType(DateValue) = vbDouble Then
            FxSourceText = Source & " of " & Format$(CDate(DateValue), "yyyy-mm-dd")
        Else
            FxSourceText = FX_SOURCE_MANUAL & " (edited after " & Source & " download)"
        End If
        Exit Function

Failed:
        FxSourceText = FX_SOURCE_MANUAL

End Function


Public Function YearConventionText() As String
'
'==============================================================================
'                              YearConventionText
'------------------------------------------------------------------------------
' PURPOSE
'   The days of the conventional year (YearConvention) as the run reads
'   them (ReadConvention), for its summary and the evidence (#721): a blank
'   cell is the default, 365.
'
' ERROR POLICY
'   Never raises: a value the run would refuse is written as it is.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RawValue   As Variant    'The cell

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        On Error GoTo Failed
        RawValue = GetParam(PRM_DAYCOUNT)
        If IsError(RawValue) Then
            YearConventionText = "error"
        ElseIf Len(Trim$(SafeStr(RawValue))) = 0 Then
            YearConventionText = CORE_Export.NumberText(DAYCOUNT_DEFAULT)
        ElseIf VarType(RawValue) <> vbBoolean And IsNum(RawValue) Then
            YearConventionText = CORE_Export.NumberText(CDbl(RawValue))
        ElseIf StrComp(Trim$(SafeStr(RawValue)), DAYCOUNT_ACTUAL, vbTextCompare) = 0 Then
            YearConventionText = DAYCOUNT_ACTUAL
        Else
            YearConventionText = Trim$(SafeStr(RawValue))
        End If
        Exit Function

Failed:
        YearConventionText = "unknown"

End Function


Public Function WeekendMaskText() As String
'
'==============================================================================
'                               WeekendMaskText
'------------------------------------------------------------------------------
' PURPOSE
'   The weekend mask (WeekendMask) as the run reads it (ReadConvention), for
'   the result line and the evidence (#892): the number SACCR_WeekendMask
'   gives, 96 for a blank cell, or the cell as it is when it is refused.
'
' WHY THIS EXISTS
'   Two runs on different weekends count different business days, so the
'   evidence names the mask, as it names the calendar.
'
' INPUTS
'   None.
'
' RETURNS
'   The mask as text, "error" for an error value, "unknown" when the cell
'   cannot be read.
'
' BEHAVIOR
'   Reads Params WeekendMask and resolves it as the run does.
'
' ERROR POLICY
'   Never raises.
'
' DEPENDENCIES
'   GetParam, SACCR_WeekendMask.
'
' NOTES
'   The calendars TABLE and NONE count every weekday and ignore the mask;
'   the evidence names it all the same, as it names YearConvention.
'
' UPDATED
'   2026-12-01
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RawValue   As Variant    'The cell
    Dim Resolved   As Variant    'Its mask

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        On Error GoTo Failed
        RawValue = GetParam(PRM_WEEKEND)
        If IsError(RawValue) Then
            WeekendMaskText = "error"
            Exit Function
        End If
        Resolved = SACCR_WeekendMask(RawValue)
        If IsError(Resolved) Then
            WeekendMaskText = Trim$(SafeStr(RawValue))
        Else
            WeekendMaskText = CStr(Resolved)
        End If
        Exit Function

Failed:
        WeekendMaskText = "unknown"

End Function


Public Function CalendarText() As String
'
'==============================================================================
'                                 CalendarText
'------------------------------------------------------------------------------
' PURPOSE
'   The calendar (Calendar) as the run reads it (ReadConvention), for its
'   summary and the evidence (#721): in upper case, a blank cell being the
'   default, TABLE.
'
' ERROR POLICY
'   Never raises.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RawValue   As Variant    'The cell

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        On Error GoTo Failed
        RawValue = GetParam(PRM_CALENDAR)
        If IsError(RawValue) Then
            CalendarText = "error"
        ElseIf Len(Trim$(SafeStr(RawValue))) = 0 Then
            CalendarText = CALENDAR_DEFAULT
        Else
            CalendarText = UCase$(Trim$(SafeStr(RawValue)))
        End If
        Exit Function

Failed:
        CalendarText = "unknown"

End Function


Public Function HolidayTableText() As String
'
'==============================================================================
'                               HolidayTableText
'------------------------------------------------------------------------------
' PURPOSE
'   The table of closing days as the run uses it (#721), for its summary
'   and the evidence: "unused" when the calendar reads no table (NONE,
'   TARGET, WEEKENDS, #884), "empty" when the table has no date, otherwise
'   the number of entries and the fingerprint of the table, e.g. "3 days,
'   1A2B3C4D", so that two runs on different tables are not taken for one
'   convention.
'
' ERROR POLICY
'   Never raises.
'
' UPDATED
'   2026-12-01
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParamsSheet   As Worksheet    'Params
    Dim HeaderRow     As Long         'Header row of the table
    Dim KeyColumn     As Long         'Its date column
    Dim r             As Long         'Row
    Dim Entries       As Long         'Rows with a date

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
        On Error GoTo Failed
        If Not CalendarUsesTable(CalendarText()) Then
            HolidayTableText = "unused"
            Exit Function
        End If
        Set ParamsSheet = GetSheet(SH_PARAMS)
        HeaderRow = NamedRow(NM_HOLIDAY_TABLE)
        KeyColumn = NamedTableCol(NM_HOLIDAY_TABLE)
        For r = HeaderRow + 1 To HeaderRow + HOLIDAY_ROWS
            If Not IsBlankCell(TableCell(ParamsSheet, r, KeyColumn).Value) Then
                Entries = Entries + 1
            End If
        Next r
        If Entries = 0 Then
            HolidayTableText = "empty"
        Else
            HolidayTableText = Entries & " days, " & TextHash(HolidayBlockText())
        End If
        Exit Function

Failed:
        HolidayTableText = "unknown"

End Function


Public Function BlockText( _
    ByVal SourceSheet As Worksheet, _
    ByVal FirstRow As Long, _
    ByVal ColumnCount As Long, _
    Optional ByVal FirstColumn As Long = 1, _
    Optional ByVal LastRowLimit As Long = 0) _
    As String
'
'==============================================================================
'                                  BlockText
'------------------------------------------------------------------------------
' PURPOSE
'   Write a block of cells as one text, cell by cell (CellToken), from
'   FirstRow to the last row with a value. Blank rows below it are left
'   out, so that a used range that grew without new values does not
'   change the text. Public for M_Main, which fingerprints the bank
'   figures with it (#45).
'
' INPUTS
'   SourceSheet, FirstRow, ColumnCount: the sheet, the block's first row
'   and its width in table columns; FirstRow below 1 gives "".
'   FirstColumn: the block's first table column, as TableCell counts it.
'   LastRowLimit: the last row to read; 0 for the last used row.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LastRow          As Long       'Last row read
    Dim RawBlock         As Variant    'Cell values, Value2 (dates as serials)
    Dim Grid             As Variant    'The same as a 2-D array, also for one cell
    Dim FilledRowCount   As Long       'Rows up to the last with a value
    Dim Pieces()         As String     'One text per cell
    Dim r                As Long       'Row of Grid
    Dim c                As Long       'Column of Grid
    Dim PieceCount       As Long       'Position in Pieces

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
        If FirstRow < 1 Then
            Exit Function
        End If
        LastRow = UsedLastRow(SourceSheet)
        If LastRowLimit > 0 And LastRowLimit < LastRow Then
            LastRow = LastRowLimit
        End If
        If LastRow < FirstRow Then
            Exit Function
        End If
        RawBlock = TableRange(SourceSheet, FirstRow, FirstColumn, LastRow, FirstColumn + ColumnCount - 1).Value2
        If IsArray(RawBlock) Then
            Grid = RawBlock
        Else
            ReDim Grid(1 To 1, 1 To 1)
            Grid(1, 1) = RawBlock
        End If
        For r = UBound(Grid, 1) To 1 Step -1
            If RowHasData(Grid, r, ColumnCount, 0) Then
                FilledRowCount = r
                Exit For
            End If
        Next r
        If FilledRowCount = 0 Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' WRITE AS TEXT
'------------------------------------------------------------------------------
    'Chr$(31) separates cells; the column count fixes where rows end.
        ReDim Pieces(1 To FilledRowCount * ColumnCount)
        For r = 1 To FilledRowCount
            For c = 1 To ColumnCount
                PieceCount = PieceCount + 1
                Pieces(PieceCount) = CellToken(Grid(r, c))
            Next c
        Next r
        BlockText = Join(Pieces, Chr$(31))

End Function


Private Function CellToken( _
    ByVal Content As Variant) _
    As String
'
'==============================================================================
'                                  CellToken
'------------------------------------------------------------------------------
' PURPOSE
'   Write one cell value (Value2) for the fingerprint with a tag for its
'   type: N for a number, T for text, B for a logical value, E for an
'   error value with its code, and nothing for an empty cell. The number
'   47756 and the text '47756 are read differently since #185, so they
'   must not give the same text (#197). Formatting does not reach Value2,
'   so a formatting-only edit leaves the token unchanged.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        Select Case VarType(Content)
            Case vbEmpty
                CellToken = ""
            Case vbString
                CellToken = "T" & Content
            Case vbBoolean
                CellToken = IIf(Content, "B1", "B0")
            Case vbError
                CellToken = "E" & CStr(Content)
            Case Else
                CellToken = "N" & CStr(Content)
        End Select

End Function


Public Function LastRunInputs() As String
'
'==============================================================================
'                                LastRunInputs
'------------------------------------------------------------------------------
' PURPOSE
'   Return the input fingerprint stored by the last completed run, or ""
'   when no run's results are on the sheets (the name is empty or absent).
'
' ERROR POLICY
'   Contains the expected error of a missing name.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim StoredName   As Name    'The stored name, Nothing when absent

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'The name refers to a text constant: ="5A428560".
        On Error Resume Next
        Set StoredName = ThisWorkbook.Names(RUN_INPUTS_NAME)
        Err.Clear
        On Error GoTo 0
        If Not StoredName Is Nothing Then
            LastRunInputs = Replace(Replace(StoredName.RefersTo, "=", ""), """", "")
        End If

End Function


Private Sub RememberRunInputs( _
    ByVal Fingerprint As String)
'
'==============================================================================
'                              RememberRunInputs
'------------------------------------------------------------------------------
' PURPOSE
'   Store the input fingerprint of a completed run in a hidden workbook
'   name.
'
' ERROR POLICY
'   Best effort: a workbook whose names cannot be changed (protected
'   structure) still runs, but its fingerprint is not stored, so its
'   results are not reported as current.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        On Error GoTo Failed
        ThisWorkbook.Names.Add Name:=RUN_INPUTS_NAME, RefersTo:="=""" & Fingerprint & """", Visible:=False
        Exit Sub

Failed:
        ForgetRunInputs

End Sub


Public Sub ForgetRunInputs()
'
'==============================================================================
'                               ForgetRunInputs
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the stored fingerprint, because no run's results are on the
'   sheets: after a failed or validation-only run, and after Clear outputs.
'   The name is kept, empty, because the status formula on Results refers
'   to it.
'
' ERROR POLICY
'   Contains any error.
'
' UPDATED
'   2026-10-07
'==============================================================================
'
        On Error GoTo Failed
        ThisWorkbook.Names.Add Name:=RUN_INPUTS_NAME, RefersTo:="=""""", Visible:=False

Failed:

End Sub


Private Function WithdrawOutputs(ByRef FailureDetails As String) As Boolean
'
'==============================================================================
'                               WithdrawOutputs
'------------------------------------------------------------------------------
' PURPOSE
'   Attempt every output independently after a run fails (#36, review #85).
' RETURNS
'   True only if all four clears succeeded. FailureDetails is reset on entry
'   and contains every failed sheet, error number, source and description.
' ERROR POLICY
'   Each helper contains its own error; a failed clear never skips another.
'   The caller keeps the original run error and appends cleanup diagnostics.
' UPDATED
'   2026-10-17
'==============================================================================
'
        FailureDetails = ""
        WithdrawOutputs = True
        If Not TryClearOutput(SH_TRADECALC, TC_NCOLS, FailureDetails) Then WithdrawOutputs = False
        If Not TryClearOutput(SH_BUCKETS, BK_NCOLS, FailureDetails) Then WithdrawOutputs = False
        If Not TryClearOutput(SH_HEDGING, HS_NCOLS, FailureDetails) Then WithdrawOutputs = False
        If Not TryClearOutput(SH_RESULTS, RS_NCOLS, FailureDetails) Then WithdrawOutputs = False
End Function


Private Function TryClearOutput( _
    ByVal SheetName As String, _
    ByVal ColumnCount As Long, _
    ByRef FailureDetails As String) As Boolean
'
'==============================================================================
'                                TryClearOutput
'------------------------------------------------------------------------------
' PURPOSE
'   Clear one output and capture its failure before any other operation.
' INPUTS
'   SheetName, ColumnCount: output sheet and table width, from the first
'   table column.
' RETURNS
'   True only when this output was cleared. Appends any failure to
'   FailureDetails, preserving details from earlier sheets.
' ERROR POLICY
'   Contains this cleanup failure; the original run error remains primary.
' UPDATED
'   2026-10-17
'==============================================================================
    Dim ErrNumber        As Long      'Cleanup error, captured before formatting
    Dim ErrSource        As String    'Cleanup error source
    Dim ErrDescription   As String    'Cleanup error description
        On Error GoTo Failed
        If gEngineFault = "outputs+cleanup" Then
            If SheetName = SH_TRADECALC Or SheetName = SH_RESULTS Then
                Err.Raise ERR_CLEANUP_FAILED, "CORE_Engine.TryClearOutput", "Injected output cleanup failure."
            End If
        End If
        ClearOutputBlock GetSheet(SheetName), OutputFirstRow(SheetName), ColumnCount
        TryClearOutput = True
        Exit Function
Failed:
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
        If Len(FailureDetails) > 0 Then FailureDetails = FailureDetails & "; "
        FailureDetails = FailureDetails & SheetName & " [error " & CStr(ErrNumber) & _
                         "; source=" & ErrSource & "]: " & ErrDescription
End Function


Private Sub WriteBuckets()
'
'==============================================================================
'                                 WriteBuckets
'------------------------------------------------------------------------------
' PURPOSE
'   Write one Buckets row per bucket.
'
' STATE OWNERSHIP
'   Clears and rewrites the Buckets sheet.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BucketsSheet    As Worksheet    'Buckets sheet
    Dim TopRow          As Long         'First Buckets data row
    Dim OutputBlock()   As Variant      'Output rows, (row, column)
    Dim b               As Long         'Bucket, position in mBk

'------------------------------------------------------------------------------
' BUILD ROWS
'------------------------------------------------------------------------------
    'Columns: 1 netting set, 2 asset class, 3 hedging set, 4 bucket,
    '5 trades, 6 SF, 7 correlation, 8 and 9 effective notional unmargined
    'and margined, 10 and 11 entity or type add-on unmargined and margined.
    'Correlation and add-ons apply to credit, equity and commodity only;
    'margined figures to margined netting sets only.
        Set BucketsSheet = GetSheet(SH_BUCKETS)
        TopRow = OutputFirstRow(SH_BUCKETS)
        ClearOutputBlock BucketsSheet, TopRow, BK_NCOLS
        If mBkCount = 0 Then
            Exit Sub
        End If
        ReDim OutputBlock(1 To mBkCount, 1 To BK_NCOLS)
        For b = 1 To mBkCount
            OutputBlock(b, 1) = mNS(mBk(b).NSIdx).ID
            OutputBlock(b, 2) = ACCode(mBk(b).AC)
            OutputBlock(b, 3) = mBk(b).HSKey
            OutputBlock(b, 4) = mBk(b).SubKey
            OutputBlock(b, 5) = mBk(b).Trades
            OutputBlock(b, 6) = mBk(b).SF
            If IsFactorClass(mBk(b).AC) Then OutputBlock(b, 7) = mBk(b).Corr
            OutputBlock(b, 8) = mBk(b).ENU
            OutputBlock(b, 9) = IIf(mNS(mBk(b).NSIdx).Margined, mBk(b).ENM, Empty)
            If IsFactorClass(mBk(b).AC) Then
                OutputBlock(b, 10) = mBk(b).SF * mBk(b).ENU
                If mNS(mBk(b).NSIdx).Margined Then OutputBlock(b, 11) = mBk(b).SF * mBk(b).ENM
            End If
        Next b

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
        WriteBlock BucketsSheet, TopRow, OutputBlock, mBkCount, BK_NCOLS
        FormatColumns BucketsSheet, TopRow, mBkCount, "@|@|@|@|0|0.00%|0%|#,##0|#,##0|#,##0|#,##0"

End Sub


Private Sub WriteHedgingSets()
'
'==============================================================================
'                               WriteHedgingSets
'------------------------------------------------------------------------------
' PURPOSE
'   Write one HedgingSets row per hedging set, on the basis that applies to
'   its netting set: margined figures for a margined set, unmargined
'   otherwise.
'
' STATE OWNERSHIP
'   Clears and rewrites the HedgingSets sheet.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim HedgingSheet    As Worksheet    'HedgingSets sheet
    Dim TopRow          As Long         'First HedgingSets data row
    Dim OutputBlock()   As Variant      'Output rows, (row, column)
    Dim h               As Long         'Hedging set, position in mHS
    Dim IsMargined      As Boolean      'Netting set of h is margined

'------------------------------------------------------------------------------
' BUILD ROWS
'------------------------------------------------------------------------------
    'Columns: 1 netting set, 2 asset class, 3 hedging set, 4 trades, 5 to 7
    'IR buckets D1 to D3, 8 effective notional (IR, FX, OT), 9 systematic
    'and 10 idiosyncratic part (credit, equity, commodity), 11 hedging-set
    'add-on, 12 add-on unmargined, 13 basis, 14 SF (IR, FX, OT).
        Set HedgingSheet = GetSheet(SH_HEDGING)
        TopRow = OutputFirstRow(SH_HEDGING)
        ClearOutputBlock HedgingSheet, TopRow, HS_NCOLS
        If mHSCount = 0 Then
            Exit Sub
        End If
        ReDim OutputBlock(1 To mHSCount, 1 To HS_NCOLS)
        For h = 1 To mHSCount
            IsMargined = mNS(mHS(h).NSIdx).Margined
            OutputBlock(h, 1) = mNS(mHS(h).NSIdx).ID
            OutputBlock(h, 2) = ACCode(mHS(h).AC)
            OutputBlock(h, 3) = mHS(h).Key
            OutputBlock(h, 4) = mHS(h).Trades
            If mHS(h).AC = AC_IR Then
                If IsMargined Then
                    OutputBlock(h, 5) = mHS(h).D1M
                    OutputBlock(h, 6) = mHS(h).D2M
                    OutputBlock(h, 7) = mHS(h).D3M
                Else
                    OutputBlock(h, 5) = mHS(h).D1U
                    OutputBlock(h, 6) = mHS(h).D2U
                    OutputBlock(h, 7) = mHS(h).D3U
                End If
            End If
            If Not IsFactorClass(mHS(h).AC) Then
                If IsMargined Then
                    OutputBlock(h, 8) = mHS(h).ENM
                Else
                    OutputBlock(h, 8) = mHS(h).ENU
                End If
            Else
                If IsMargined Then
                    OutputBlock(h, 9) = mHS(h).SysM
                    OutputBlock(h, 10) = Sqr(mHS(h).IdioM)
                Else
                    OutputBlock(h, 9) = mHS(h).SysU
                    OutputBlock(h, 10) = Sqr(mHS(h).IdioU)
                End If
            End If
            If IsMargined Then
                OutputBlock(h, 11) = mHS(h).AddOnM
            Else
                OutputBlock(h, 11) = mHS(h).AddOnU
            End If
            OutputBlock(h, 12) = mHS(h).AddOnU
            OutputBlock(h, 13) = IIf(IsMargined, "Margined", "Unmargined")
            If Not IsFactorClass(mHS(h).AC) Then
                OutputBlock(h, 14) = BucketSF(h)
            End If
        Next h

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
        WriteBlock HedgingSheet, TopRow, OutputBlock, mHSCount, HS_NCOLS
        FormatColumns HedgingSheet, TopRow, mHSCount, "@|@|@|0|#,##0|#,##0|#,##0|#,##0|#,##0|#,##0|#,##0|#,##0|@|0.00%"

End Sub


Private Function WriteChecks( _
    ByRef Failure As String) _
    As Boolean
'
'==============================================================================
'                                 WriteChecks
'------------------------------------------------------------------------------
' PURPOSE
'   Write the logged messages to the Checks sheet, errors in bold, or a
'   single "No issues found." line, each with the origin RUN.
'
' RETURNS
'   True when the sheet was written. False when writing failed, with the
'   reason in Failure; Calculate then withdraws the results (#36).
'
' STATE OWNERSHIP
'   Clears and rewrites the Checks sheet, the lines and links of a staging
'   validation included (ClearChecksBlock).
'
' ERROR POLICY
'   Contains any error and reports it through the result, never silently.
'
' UPDATED
'   2026-10-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ChecksSheet     As Worksheet    'Checks sheet
    Dim TopRow          As Long         'First Checks data row
    Dim OutputBlock()   As Variant      'Output rows, (message, field)
    Dim i               As Long         'Message
    Dim j               As Long         'Field

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'mLog is stored (field, message); it is transposed into sheet rows.
        On Error GoTo Failed
        Failure = ""
        Set ChecksSheet = GetSheet(SH_CHECKS)
        TopRow = OutputFirstRow(SH_CHECKS)
        ClearChecksBlock ChecksSheet, TopRow
        If mLogCount = 0 Then
            ReDim OutputBlock(1 To 1, 1 To CK_NCOLS)
            OutputBlock(1, 1) = SEV_INFO
            OutputBlock(1, 5) = "No issues found."
            OutputBlock(1, CK_ORIGIN_COL) = ORIGIN_RUN
            OutputBlock(1, CK_CODE_COL) = DIAG_RUN_CLEAN
            WriteBlock ChecksSheet, TopRow, OutputBlock, 1, CK_NCOLS
            WriteChecks = True
            Exit Function
        End If
        ReDim OutputBlock(1 To mLogCount, 1 To CK_NCOLS)
        For i = 1 To mLogCount
            For j = 1 To CK_NCOLS
                OutputBlock(i, j) = mLog(j, i)
            Next j
        Next i
        WriteBlock ChecksSheet, TopRow, OutputBlock, mLogCount, CK_NCOLS
        For i = 1 To mLogCount
            If OutputBlock(i, 1) = SEV_ERROR Then
                TableCell(ChecksSheet, TopRow + i - 1, 1).Font.Bold = True
            End If
        Next i
        WriteChecks = True
        Exit Function

'------------------------------------------------------------------------------
' REPORT FAILURE
'------------------------------------------------------------------------------
Failed:
        Failure = "error " & Err.Number & ": " & Err.Description

End Function


Private Sub WriteRunInfo( _
    ByVal RunSeconds As Double, _
    ByVal Completed As Boolean, _
    ByVal WroteOutputs As Boolean, _
    ByVal Failure As String)
'
'==============================================================================
'                                 WriteRunInfo
'------------------------------------------------------------------------------
' PURPOSE
'   Write a one-line run summary (RunInfoText) to cell C4 (RUNINFO_CELL) of
'   the Results sheet.
'
' INPUTS
'   RunSeconds: run duration in seconds.
'   Completed: the result of Calculate.
'   WroteOutputs: False for a validation-only run, whose outputs were
'   cleared rather than written.
'   Failure: why the run failed after it started writing, for example the
'   Checks sheet could not be written; "" otherwise.
'
' ERROR POLICY
'   Never raises: the summary is informative, and Calculate reports the
'   run's outcome itself, also from its error handler. A summary that
'   cannot be composed is replaced by a line saying so, never left empty
'   or partial. Only the write to C4 runs under On Error Resume Next: a
'   protected or missing Results sheet keeps its earlier summary, which
'   the run error or Checks then explains (#36, #60).
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Summary   As String    'Summary line

'------------------------------------------------------------------------------
' COMPOSE
'------------------------------------------------------------------------------
        On Error GoTo NoText
        If gEngineFault = "runinfo" Then
            Err.Raise ERR_INJECTED_FAULT, "CORE_Engine.WriteRunInfo", "Injected run-summary failure."
        End If
        Summary = RunInfoText(RunSeconds, Completed, WroteOutputs, Failure)

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
WriteText:
        On Error Resume Next
        GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value = Summary
        On Error GoTo 0
        Exit Sub

'------------------------------------------------------------------------------
' HANDLE A SUMMARY THAT CANNOT BE COMPOSED
'------------------------------------------------------------------------------
NoText:
        Summary = "Last run " & Format$(Now, "yyyy-mm-dd hh:mm:ss") & " - run summary unavailable (error " & _
              Err.Number & ": " & Err.Description & "); see Checks"
        Resume WriteText

End Sub


Private Function RunInfoText( _
    ByVal RunSeconds As Double, _
    ByVal Completed As Boolean, _
    ByVal WroteOutputs As Boolean, _
    ByVal Failure As String) _
    As String
'
'==============================================================================
'                                 RunInfoText
'------------------------------------------------------------------------------
' PURPOSE
'   Compose the run summary written by WriteRunInfo: a failure, a
'   validation-only run, a completed run with its counts, run class, day
'   count and calendar (#721), source of the FX rates (#745), input
'   fingerprint and duration, or a run stopped by input errors.
'
' INPUTS
'   As WriteRunInfo.
'
' ERROR POLICY
'   Raises any error to WriteRunInfo, which writes a fallback line.
'
' UPDATED
'   2026-11-22
'==============================================================================
'
        If Len(Failure) > 0 Then
            RunInfoText = "Last run " & Format$(Now, "yyyy-mm-dd hh:mm:ss") & " FAILED - " & Failure
        ElseIf Not WroteOutputs Then
            RunInfoText = "Last validation " & Format$(Now, "yyyy-mm-dd hh:mm:ss") & _
                          " | errors " & mErrCount & ", warnings " & mWarnCount & _
                          RunClassText() & _
                          " | outputs cleared: press Run SA-CCR to calculate"
        ElseIf Completed Then
            RunInfoText = "Last run " & Format$(Now, "yyyy-mm-dd hh:mm:ss") & _
                          " | reporting date " & Format$(CDate(pAsOf), "yyyy-mm-dd") & _
                          " | ccy " & pRepCcy & _
                          " | economic trades used " & mEconUsed & " of " & mEconRead & _
                          ", legs " & mTradesUsed & " of " & mTradesRead & _
                          " | errors " & mErrCount & ", warnings " & mWarnCount & _
                          RunClassText() & _
                          ConventionSummary() & _
                          " | inputs " & mRunInputs & _
                          " | " & CORE_Export.NumberText(Round(RunSeconds, 2)) & " s"
            If mIncomplete > 0 Then
                RunInfoText = RunInfoText & " | EAD withheld for " & mIncomplete & " netting set(s): " & _
                              WithheldByRegimeText()
            End If
        Else
            RunInfoText = "Last run " & Format$(Now, "yyyy-mm-dd hh:mm:ss") & _
                          " FAILED - see Checks sheet (" & mErrCount & " errors)"
        End If

End Function


Private Function ConventionSummary() As String
'
'==============================================================================
'                              ConventionSummary
'------------------------------------------------------------------------------
' PURPOSE
'   The part of the run summary that says how the dates became years and
'   where the rates came from, so that two results are never compared
'   without it (#721, #745), e.g. " | year 250 days, calendar TARGET | FX
'   ECB reference rate of 2026-09-30". A table of closing days in use adds
'   its entries and fingerprint after the calendar.
'
' ERROR POLICY
'   Never raises: the functions it reads never raise.
'
' UPDATED
'   2026-11-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Holidays   As String    'HolidayTableText

'------------------------------------------------------------------------------
' COMPOSE
'------------------------------------------------------------------------------
        Holidays = HolidayTableText()
        ConventionSummary = " | year " & YearConventionText() & " days, calendar " & CalendarText() & _
                            IIf(Holidays = "unused" Or Holidays = "empty", vbNullString, " (" & Holidays & ")") & _
                            " | FX " & FxSourceText()

End Function


Private Function RunClassText() As String
'
'==============================================================================
'                                 RunClassText
'------------------------------------------------------------------------------
' PURPOSE
'   The run class for the run summary (#41): the regulatory set's identity,
'   or WHAT-IF with the number of parameters that differ from it; "" when
'   the run was not classified.
'
' UPDATED
'   2026-10-11
'==============================================================================
'
        If mRunClass = RUN_REGULATORY Then
            RunClassText = " | regulatory parameters " & REF_SET_ID
        ElseIf mRunClass = RUN_WHATIF Then
            RunClassText = " | WHAT-IF: " & mDeviations & " parameter(s) differ from " & REF_SET_ID
        End If

End Function


Public Function DashboardBlocks( _
    ByVal ResultsRows As Variant, _
    ByVal LegRows As Variant, _
    ByVal CheckRows As Variant, _
    ByVal InputRows As Variant, _
    ByVal ReconRows As Variant, _
    ByVal TradeReconRows As Variant, _
    ByVal RunInfo As Variant) _
    As Variant
'
'==============================================================================
'                               DashboardBlocks
'------------------------------------------------------------------------------
' PURPOSE
'   The facade's entry to CORE_Dashboard (#675): the values of every
'   Dashboard block, computed from the rows M_Main read, in the order of
'   DashboardBlockNames. See CORE_Dashboard.DashboardBlocks.
'
' UPDATED
'   2026-11-23
'==============================================================================
'
        DashboardBlocks = CORE_Dashboard.DashboardBlocks(ResultsRows, LegRows, CheckRows, InputRows, _
                                                         ReconRows, TradeReconRows, RunInfo)

End Function


Public Function DashboardBlockNames() As Variant
'
'==============================================================================
'                             DashboardBlockNames
'------------------------------------------------------------------------------
' PURPOSE
'   The workbook names of the Dashboard's blocks (CORE_Dashboard.BlockNames).
'
' UPDATED
'   2026-11-23
'==============================================================================
'
        DashboardBlockNames = CORE_Dashboard.BlockNames()

End Function


Public Function ReportOverview( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal Current As Variant, _
    ByVal History As Variant, _
    ByVal HistoryCount As Long, _
    ByVal MaxPoints As Long) _
    As Variant
'
'==============================================================================
'                                ReportOverview
'------------------------------------------------------------------------------
' PURPOSE
'   The facade's entry to CORE_Reports (#834): the figures of the Overview
'   of the Reports sheet, from the run's totals and the rows of
'   RunHistory M_Main read. See CORE_Reports.OverviewFigures.
'
' UPDATED
'   2026-12-15
'==============================================================================
'
        ReportOverview = CORE_Reports.OverviewFigures(Regime, ReferenceDate, Current, History, _
                                                      HistoryCount, MaxPoints)

End Function


Public Function ReportCounterpartyType( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long) _
    As Variant
'
'==============================================================================
'                            ReportCounterpartyType
'------------------------------------------------------------------------------
' PURPOSE
'   The facade's entry to CORE_Reports (#835): the RC, PFE, EAD and share
'   of each counterparty type of a run, from its netting-set rows M_Main
'   read. See CORE_Reports.CounterpartyTypeFigures.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        ReportCounterpartyType = CORE_Reports.CounterpartyTypeFigures(Regime, ReferenceDate, Detail, DetailCount)

End Function


Public Function ReportCounterpartyTypeChange( _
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
'                         ReportCounterpartyTypeChange
'------------------------------------------------------------------------------
' PURPOSE
'   The facade's entry to CORE_Reports (#835): the change of the EAD of
'   each counterparty type against the previous period on ResultsHistory.
'   See CORE_Reports.CounterpartyTypeChange.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        ReportCounterpartyTypeChange = CORE_Reports.CounterpartyTypeChange(Regime, ReferenceDate, Current, _
                                                                           Totals, TotalCount, Detail, DetailCount)

End Function


Public Property Get LimitRowCount() As Long
'
'==============================================================================
'                               LimitRowCount
'------------------------------------------------------------------------------
' PURPOSE
'   The counterparties on the Limits sheet after the last run (#837); 0
'   before a run or when no counterparty was accepted.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
        LimitRowCount = mLimRowCount

End Property


Public Property Get LimitRegime() As String
'
'==============================================================================
'                                LimitRegime
'------------------------------------------------------------------------------
' PURPOSE
'   The regime whose netting sets the Limits sheet shows (#837); empty
'   before a run.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
        LimitRegime = mLimRegime

End Property


Public Function LimitInfoText() As String
'
'==============================================================================
'                               LimitInfoText
'------------------------------------------------------------------------------
' PURPOSE
'   The line under the title of Limits after a run (#837): the regime whose
'   netting sets it shows and the three levels, or why no status is shown.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
        If Len(mLimRegime) = 0 Then
            LimitInfoText = OV_NO_RESULTS
        ElseIf Not pLimitsOk Then
            LimitInfoText = mLimRegime & " netting sets. The limit levels on Params are not valid, so no " & _
                            "status is shown: see PRM-LIMITS on Checks."
        Else
            LimitInfoText = mLimRegime & " netting sets. EARLY WARNING from " & CStr(Round(100# * pLimEarly, 1)) & _
                            "% of the limit, BREACH above " & CStr(Round(100# * pLimBreach, 1)) & _
                            "%, ESCALATION above " & CStr(Round(100# * pLimEscal, 1)) & "%."
        End If

End Function


Public Function LimitReport() As Variant
'
'==============================================================================
'                                LimitReport
'------------------------------------------------------------------------------
' PURPOSE
'   The table of the Limits view of the Reports sheet (#837) for the last
'   run: the most critical counterparties with a limit, how many are shown
'   and how many have a limit. See CORE_Reports.LimitsReportRows.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
        LimitReport = CORE_Reports.LimitsReportRows(mLimRows, mLimRowCount)

End Function


Public Function LimitRows() As Variant
'
'==============================================================================
'                                 LimitRows
'------------------------------------------------------------------------------
' PURPOSE
'   The rows of the Limits sheet of the last run (#837): LimitRowCount rows
'   of LM_NCOLS columns, most critical first, or Empty without a row. A
'   copy: the caller may keep or change it.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
        If mLimRowCount > 0 Then LimitRows = mLimRows

End Function


Public Function LimitSummary( _
    ByVal Amounts As Boolean) _
    As Variant
'
'==============================================================================
'                                LimitSummary
'------------------------------------------------------------------------------
' PURPOSE
'   The summary of the Limits sheet of the last run (#837): LM_SUMMARY_ITEMS
'   numbers, or their EAD when Amounts is True, from 1; Empty before a run.
'
' UPDATED
'   2026-12-17
'==============================================================================
'
    Dim Counts()       As Long       'The numbers
    Dim Sums()         As Double     'The amounts
    Dim Item           As Long       'Item of the summary

        If Len(mLimRegime) = 0 Then Exit Function
        If Amounts Then
            ReDim Sums(1 To LM_SUMMARY_ITEMS)
            For Item = 1 To LM_SUMMARY_ITEMS
                Sums(Item) = mLimAmounts(Item)
            Next Item
            LimitSummary = Sums
        Else
            ReDim Counts(1 To LM_SUMMARY_ITEMS)
            For Item = 1 To LM_SUMMARY_ITEMS
                Counts(Item) = mLimCounts(Item)
            Next Item
            LimitSummary = Counts
        End If

End Function


Public Function ReportTop10( _
    ByVal Regime As String, _
    ByVal ReferenceDate As Double, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long, _
    ByVal Sets As Variant, _
    ByVal Parties As Variant) _
    As Variant
'
'==============================================================================
'                                 ReportTop10
'------------------------------------------------------------------------------
' PURPOSE
'   The facade's entry to CORE_Reports (#836): the counterparties of a run
'   ranked by EAD, the summary under the ten largest and the rows of the
'   Overview's table Exposure concentration, from the netting-set rows,
'   NettingSets and Counterparties M_Main read. See
'   CORE_Reports.Top10Figures.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        ReportTop10 = CORE_Reports.Top10Figures(Regime, ReferenceDate, Detail, DetailCount, Sets, Parties)

End Function


Public Function ReportTop10Change( _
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
'                              ReportTop10Change
'------------------------------------------------------------------------------
' PURPOSE
'   The facade's entry to CORE_Reports (#836): the EAD and rank of each
'   counterparty of the Top 10 in the previous period on ResultsHistory.
'   See CORE_Reports.Top10Change.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        ReportTop10Change = CORE_Reports.Top10Change(Regime, ReferenceDate, CurrentIds, CurrentEad, Totals, _
                                                     TotalCount, Detail, DetailCount, Sets, Parties)

End Function


Public Function ResultsHistoryCheck( _
    ByVal Totals As Variant, _
    ByVal TotalCount As Long, _
    ByVal Detail As Variant, _
    ByVal DetailCount As Long, _
    ByVal EveryTotal As Boolean) _
    As String
'
'==============================================================================
'                             ResultsHistoryCheck
'------------------------------------------------------------------------------
' PURPOSE
'   The facade's entry to the check of ResultsHistory against RunHistory
'   (#1011): "" when the netting-set rows add up to the totals, else why
'   not. See CORE_Reports.HistoryDetailCheck.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        ResultsHistoryCheck = CORE_Reports.HistoryDetailCheck(Totals, TotalCount, Detail, DetailCount, EveryTotal)

End Function


Public Function ResultsHistoryKey( _
    ByVal ReferenceDate As Variant, _
    ByVal Regime As Variant) _
    As String
'
'==============================================================================
'                              ResultsHistoryKey
'------------------------------------------------------------------------------
' PURPOSE
'   The key of a row of RunHistory or ResultsHistory (#1011). See
'   CORE_Reports.HistoryKey.
'
' UPDATED
'   2026-12-16
'==============================================================================
'
        ResultsHistoryKey = CORE_Reports.HistoryKey(ReferenceDate, Regime)

End Function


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
'   The facade's entry to CORE_Corep (#666): every cell of the COREP C 34
'   sheets that a run fills, computed from the rows M_Main read, as
'   (sheet, row code, column code, value). See CORE_Corep.CorepValues.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        CorepValues = CORE_Corep.CorepValues(ResultsRows, LegRows, HedgingRows, NettingSetRows, _
                                             TradeRows, CounterpartyRows)

End Function


Public Function CorepTargets() As Variant
'
'==============================================================================
'                                 CorepTargets
'------------------------------------------------------------------------------
' PURPOSE
'   The COREP C 34 cells a run fills, with Empty values
'   (CORE_Corep.CorepTargets): what every operation and Clear outputs empty.
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        CorepTargets = CORE_Corep.CorepTargets()

End Function


Public Function CorepCompleteness( _
    ByVal ResultsRows As Variant) _
    As String
'
'==============================================================================
'                              CorepCompleteness
'------------------------------------------------------------------------------
' PURPOSE
'   The completeness indicator of the COREP sheets
'   (CORE_Corep.CorepCompleteness).
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        CorepCompleteness = CORE_Corep.CorepCompleteness(ResultsRows)

End Function


Public Function CorepSheetNames() As Variant
'
'==============================================================================
'                               CorepSheetNames
'------------------------------------------------------------------------------
' PURPOSE
'   The eight COREP sheets and the workbook name over the value cells of
'   each (CORE_Corep.CorepSheetNames).
'
' UPDATED
'   2026-12-04
'==============================================================================
'
        CorepSheetNames = CORE_Corep.CorepSheetNames()

End Function


Public Function DiagnosticCodes() As String
'
'==============================================================================
' PURPOSE
'   Return distinct ERROR/WARNING codes in encounter order, comma-separated.
'   Uses the current run log, never an earlier Checks sheet after a failed run.
'==============================================================================
'
    Dim i       As Long      'Log row
    Dim Code    As String    'Stable code
    Dim Seen    As String    'Delimited membership set
        Seen = ","
        For i = 1 To mLogCount
            If mLog(1, i) = SEV_ERROR Or mLog(1, i) = SEV_WARN Then
                Code = CStr(mLog(CK_CODE_COL, i))
                If InStr(1, Seen, "," & Code & ",", vbBinaryCompare) = 0 Then
                    If Len(DiagnosticCodes) > 0 Then DiagnosticCodes = DiagnosticCodes & ","
                    DiagnosticCodes = DiagnosticCodes & Code
                    Seen = Seen & Code & ","
                End If
            End If
        Next i
End Function
