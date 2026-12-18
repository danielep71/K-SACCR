Attribute VB_Name = "TEST_InputValidation"
'==============================================================================
' MODULE: TEST_InputValidation
'------------------------------------------------------------------------------
' PURPOSE
'   Check that malformed inputs are rejected instead of silently changing the
'   trade population, the netting-set terms or the parameters (#35): trade
'   rows with data but no ID, duplicate trade and netting-set IDs, a missing
'   MtM, an unreadable date, netting-set fields that cannot be read, an Excel
'   error value (#N/A) in a trade, netting set or parameter, a moved or
'   renamed column, a broken parameter or layout name, a parameter,
'   supervisory factor or currency listed twice with different values, and a
'   factor or rate the table loader would not read because of a blank row or
'   key; and, for aggregation (#37), a credit reference given two sub-classes
'   in either order, a basis trade without a hedging-set label, a reserved
'   character in a reference, and an interest-rate risk factor that is not a
'   currency; and, for the CRR scope (#33), the sum of absolute IR bucket
'   values in a CRR netting set and an IR risk factor with a suffix other
'   than -INFL; and, for the netting-set terms (#39), VM on an unmargined
'   netting set, a clearing role or margin-agreement structure that is not a
'   code, and the structures the engine does not model. For a trade
'   exposure to a CCP (#112): QCCP and CCP retains VM missing, not a code or
'   filled for another role, and retained VM on an unmargined set, are
'   rejected; the MPOR floor of 10 business days in both regimes, with
'   weekly remargining, disputes, the large flag and an override below and
'   above it, the per-trade horizon with retained VM, the INFO lines and the
'   per-regime subtotal are checked. A blank optional field, a duplicate
'   with the same values, an inflation risk factor such as EUR-INFL, the sum
'   of absolutes in a BCBS netting set and VM posted on an unmargined BCBS
'   netting set must still be accepted. The same section checks the MPOR of
'   each clearing role and regime, also with a large flag, disputes or an
'   MPOR override (#359), and with disputes or a large netting set and weekly
'   remargining, against the rules recorded in the methodology, and the
'   warning for a margined netting set of more than 5,000 trades whose large
'   or illiquid flag is N. Values outside the ranges of the data validation
'   (#147), written by VBA so that validation does not stop them, must also
'   be rejected: a multiplier floor of 1, a correlation above 1, correlations
'   that do not form a correlation matrix, an MPOR floor of 0, a fractional
'   business-day count, a negative supervisory factor, a negative threshold
'   or MTA, a remargining frequency or MPOR override that is not a whole
'   number of business days in range (0.5 and 10001 rejected, 10000
'   accepted), a reporting currency that is not three letters A to Z, and an
'   alpha override at or below zero; a remargining frequency of 0 is raised
'   to daily with a warning. A run with the regulatory parameter set is
'   REGULATORY, and one with a different alpha, a zero factor or an alpha
'   override is WHAT-IF with the difference on Checks (#41); a day-count
'   convention of 360 keeps it regulatory; a reporting-currency FX rate other than 1 stops
'   the run. For the input conventions (#40): a text date is read only as
'   yyyy-mm-dd, a workbook in the 1904 date system stops the run, the IR
'   maturity buckets split at exactly 1 and 5 years with the regime's edge at
'   1 year, which changes the IR add-on of offsetting swaps (#191), a trade
'   or option ending on the reporting date is rejected, an option expiring
'   after its maturity is rejected, both currencies of an FX pair need an FX
'   rate, the notional must be in one of them, and a pair entered the other
'   way round offsets the same pair entered in order. An Excel error value in
'   an optional text field of a trade, in a netting set's regime or in the
'   Params regime is an input error, not a blank that takes a default (#194),
'   and a Currency or Accounting number format does not round an input
'   (#196). A swaption needs the start date of its underlying and a Bermudan
'   one takes its earliest and latest exercise dates (#40), and an FX option
'   must be entered in market quote order (#40). For economic trades (#38):
'   legs sharing an Economic trade ID form one trade with exactly one MtM
'   leg, legs in different risk categories are accepted, legs in one asset
'   class must be options, and an error value in either leg column is
'   rejected. For settled-to-market trades (#360): the next reset date must
'   be after the reporting date and not after the maturity, a reset on the
'   maturity is accepted, blank or N with a reset date, STM without one,
'   another code and a reset that is not a date are rejected, an STM trade
'   in a margined netting set makes it INVALID, and the legs of one
'   economic trade share the settlement type and reset date. Results has
'   one TOTAL row per regime, after the netting sets, with the number of
'   VALID and withheld netting sets it covers, and a netting set may not
'   take the label of a TOTAL row (#198). For the COREP C 34 inputs
'   (#903): a BANK counterparty without an LEI, a ranked counterparty
'   without a code or a single sector, and a VALID CRR netting set that
'   cannot be ranked give WARNING lines and leave every netting set VALID.
'
' PUBLIC SURFACE
'   RunInputValidationTests is the entry point. Option Private Module keeps
'   it out of the external workbook automation API.
'
' DEPENDENCIES
'   TEST_CaseRunner, which writes the inputs, runs the engine, restores the
'   workbook and reports; CORE_Engine for the run class, the trade
'   counters and the total EAD, CORE_Util for the sheet and cell helpers
'   and CORE_Config for the sheet, column, name and error constants, used
'   here directly as well. These inputs cannot be expressed as JSON
'   fixtures, so they are written here directly, as TEST_CASES.md allows
'   for invalid inputs. The table cases find their rows on Params by key
'   (CO_OTHER, EQ_INDEX, OT, EUR, USD, JPY, CHF), so they need the
'   template's Params sheet.
'
' WORKSHEET SAFETY
'   As TEST_CaseRunner: inputs, outputs, and the headers, Params cells and
'   workbook name a case patches are rewritten during the run and
'   restored. Use a development workbook.
'
' USAGE
'   Run TEST_InputValidation.RunInputValidationTests from the Immediate
'   window.
'
' UPDATED
'   2026-12-04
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
        Private Const VALUATION   As String = "2026-09-30"    'Valuation date of every case
        Private Const CASES       As Long = 221               'Cases in a complete run
        Private Const CHECKS      As Long = 421               'Checks in a complete run
        Private Const CPTY_ROWS   As Long = 200               'Counterparties rows saved and restored (#831)

'------------------------------------------------------------------------------
' MODULE STATE
'------------------------------------------------------------------------------
        Private mSavedCpty        As Variant                  'Counterparties rows before the counterparty cases
        Private mCptySaved        As Boolean                  'mSavedCpty holds rows to restore
        Private mCptyEvents       As Boolean                  'EnableEvents before the counterparty cases


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub RunInputValidationTests()
'
'==============================================================================
'                           RunInputValidationTests
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case and print the TEST_CaseRunner report.
'
' UPDATED
'   2026-10-22
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PatchedRow    As Long       'Params or Trades row a case patches
    Dim UsdRate       As Variant    'The rate of USD on Params, read before a row becomes USD (#887)
    Dim i             As Long       'Trade number in the large netting set
    Dim TextFields    As Variant    'Trades column and field name, in pairs
    Dim f             As Long       'Index of a column in TextFields
    Dim SavedFormat   As String     'Number format of a cell a case changes
    Dim EadUnlinked   As Double     'Total EAD with no counterparty input (#831)
    Dim FailureText   As String     'The unexpected error, kept before the restore clears Err

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
        If Not TEST_CaseRunner.BeginSuite("TEST_InputValidation", CASES, CHECKS) Then Exit Sub
        On Error GoTo Failed

    'Trade rows.
        StartCase "trade-middle-row-without-id", "N"
        AddSwap "T1"
        AddSwap "T2"
        AddSwap "T3"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_ID, Empty
        ExpectStatus "INCOMPLETE: 1 of 3 trade(s) rejected"

        StartCase "trade-trailing-row-without-id", "N"
        AddSwap "T1"
        AddSwap "T2"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_ID, Empty
        ExpectStatus "INCOMPLETE: 1 of 2 trade(s) rejected"

        StartCase "trade-duplicate-id", "N"
        AddSwap "T1"
        AddSwap "T1"
        ExpectStatus "INCOMPLETE: 1 of 2 trade(s) rejected"

        StartCase "trade-missing-mtm", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MTM, Empty
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

    'A zero notional is accepted, as the CSV contract accepts it: the leg
    'adds nothing to the add-on, but its MtM still counts in V. A negative
    'notional is rejected; Direction gives the sign (#561).
        StartCase "trade-zero-notional", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_NOTIONAL, 0#
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "adjusted-notional", "T1", "adjusted_notional", "0", "0", "0", "illustrative"
        TEST_CaseRunner.ExpectNumber "add-on-ir", "", "add_on.interest_rate", "0", "0", "0", "illustrative"
        TEST_CaseRunner.ExpectNumber "replacement-cost", "", "replacement_cost", "30", "0.000001", "0", _
                                     "illustrative"

        StartCase "trade-negative-notional", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_NOTIONAL, -1#
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "negative-notional", SEV_ERROR, DIAG_TR_NOTIONAL_NEGATIVE, "illustrative"

        StartCase "trade-unreadable-date", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MAT, "next year"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

    'Netting-set fields.
        StartCase "netting-set-unrecognised-flag", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_MARGINED, "Maybe"
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-non-numeric-amount", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_NICA, "abc"
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-unknown-regime", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_REGIME, "EU"
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-blank-flags-take-defaults", ""
        AddSwap "T1"
        ExpectStatus "VALID"

    'Counterparty sector (#674): a FINREP code or blank; any other value
    'makes the netting set INVALID. No figure depends on it.
        StartCase "netting-set-sector", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_SECTOR, "OFC"
        AddSwap "T1"
        ExpectStatus "VALID"

        StartCase "netting-set-unknown-sector", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_SECTOR, "BANK"
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"
        TEST_CaseRunner.ExpectChecksCode "unknown-sector", SEV_ERROR, DIAG_NS_CODE, "illustrative", "Counterparty sector"

        StartCase "netting-set-duplicate-id", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_ID, "NS1"
        ExpectStatus "INVALID: 1 input error(s)"

    'Counterparty input (#831): an empty Counterparties sheet gives no line;
    'every invalid field of a row is an ERROR and a netting set naming an
    'unknown counterparty a WARNING, but no figure, status or run class
    'changes, in a run and in Validate inputs.
        SaveCounterparties
        StartCase "counterparties-empty", "N"
        EmptyCounterpartyRows
        AddSwap "T1"
        ExpectStatus "VALID"
        EadUnlinked = CORE_Engine.TotalEAD("CRR")
        TEST_CaseRunner.ExpectTrue "no-counterparty-lines", _
                                   ChecksCodeCount("", "CP-") + ChecksCodeCount("", DIAG_NS_CPTY_UNKNOWN) = 0, _
                                   "an empty Counterparties sheet gave Checks lines", "illustrative"

        StartCase "counterparty-invalid-rows", "N"
        EmptyCounterpartyRows
        SetCounterparty 1, Array("CP-A", "Bank A", "BANK", "N", 100, "K5ACCR0ALPHA0BANK057", "", "GB")
        SetCounterparty 2, Array("cp-a", "Bank A again", "", "", "", "", "", "")
        SetCounterparty 3, Array("CP-B", "", "BANKS", "Maybe", -5, "K5ACCR0ALPHA0BANK058", "", "gbr", "Perhaps")
        SetCounterparty 4, Array("", "No ID", "", "", "", "", "", "")
        SetCounterparty 5, Array("CP|X", "Bad ID", "", "", "", "", "", "")
        SetCounterparty 6, Array("CP-C", "Limit as text", "", "", "abc", "", "", "ZZ")
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CPTY_ID, "cp-a"
        AddSwap "T1"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectChecksCode "id", SEV_ERROR, DIAG_CP_ID, "illustrative", "Counterparty ID"
        TEST_CaseRunner.ExpectChecksCode "id-duplicate", SEV_ERROR, DIAG_CP_DUP_ID, "illustrative", "Counterparty ID"
        TEST_CaseRunner.ExpectChecksCode "name", SEV_ERROR, DIAG_CP_NAME, "illustrative", "Counterparty name"
        TEST_CaseRunner.ExpectChecksCode "category", SEV_ERROR, DIAG_CP_CATEGORY, "illustrative", "Report category"
        TEST_CaseRunner.ExpectChecksCode "intragroup", SEV_ERROR, DIAG_CP_INTRAGROUP, "illustrative", "Intragroup"
        TEST_CaseRunner.ExpectChecksCode "investment-firm", SEV_ERROR, DIAG_CP_INV_FIRM, "illustrative", _
                                         "Investment firm"
        TEST_CaseRunner.ExpectChecksCode "limit", SEV_ERROR, DIAG_CP_LIMIT, "illustrative", "Internal EAD limit"
        TEST_CaseRunner.ExpectChecksCode "lei", SEV_ERROR, DIAG_CP_LEI, "illustrative", "LEI"
        TEST_CaseRunner.ExpectChecksCode "country", SEV_ERROR, DIAG_CP_COUNTRY, "illustrative", "Country"
        TEST_CaseRunner.ExpectTrue "country-unassigned", ChecksCodeCount(SEV_ERROR, DIAG_CP_COUNTRY) = 2, _
                                   "ZZ, well formed but not assigned, and gbr give " & _
                                   ChecksCodeCount(SEV_ERROR, DIAG_CP_COUNTRY) & " country lines, not 2", "illustrative"
        TEST_CaseRunner.ExpectTrue "known-id-any-case", ChecksCodeCount("", DIAG_NS_CPTY_UNKNOWN) = 0, _
                                   "cp-a was not found as CP-A", "illustrative"
        TEST_CaseRunner.ExpectTrue "ead-unchanged", Abs(CORE_Engine.TotalEAD("CRR") - EadUnlinked) < 0.000001, _
                                   "EAD " & CORE_Engine.TotalEAD("CRR") & ", without counterparties " & EadUnlinked, _
                                   "illustrative"
        ExpectRunClass RUN_REGULATORY
        M_Main.ValidateInputs_Silent
        TEST_CaseRunner.ExpectChecksCode "validate-only", SEV_ERROR, DIAG_CP_NAME, "illustrative", "Counterparty name"

        StartCase "counterparty-unknown-id", "N"
        EmptyCounterpartyRows
        SetCounterparty 1, Array("CP-A", "Bank A", "BANK", "N", "", "", "", "")
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CPTY_ID, "CP-NONE"
        AddSwap "T1"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectChecksCode "unknown-id", SEV_WARN, DIAG_NS_CPTY_UNKNOWN, "illustrative", "Counterparty ID"
        TEST_CaseRunner.ExpectTrue "no-counterparty-errors", ChecksCodeCount(SEV_ERROR, "CP-") = 0, _
                                   "a valid Counterparties row gave an ERROR", "illustrative"
        TEST_CaseRunner.ExpectTrue "ead-unchanged", Abs(CORE_Engine.TotalEAD("CRR") - EadUnlinked) < 0.000001, _
                                   "EAD " & CORE_Engine.TotalEAD("CRR") & ", without counterparties " & EadUnlinked, _
                                   "illustrative"

    'An Excel error value is invalid, never blank, in every field and in a
    'netting set's Counterparty ID; a row with a comment only is not a
    'counterparty and gives no line (Codex on #855).
        StartCase "counterparty-error-values", "N"
        EmptyCounterpartyRows
        SetCounterparty 1, Array("CP-E", "Error values", CVErr(xlErrNA), "", CVErr(xlErrNA), CVErr(xlErrNA), "", _
                                 CVErr(xlErrNA), CVErr(xlErrNA))
        TEST_CaseRunner.SetInputCell SH_CPTY, 2, CP_COMMENT, "a comment only"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CPTY_ID, CVErr(xlErrNA)
        AddSwap "T1"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectChecksCode "category-error", SEV_ERROR, DIAG_CP_CATEGORY, "illustrative", "Report category"
        TEST_CaseRunner.ExpectChecksCode "limit-error", SEV_ERROR, DIAG_CP_LIMIT, "illustrative", "Internal EAD limit"
        TEST_CaseRunner.ExpectChecksCode "lei-error", SEV_ERROR, DIAG_CP_LEI, "illustrative", "LEI"
        TEST_CaseRunner.ExpectChecksCode "country-error", SEV_ERROR, DIAG_CP_COUNTRY, "illustrative", "Country"
        TEST_CaseRunner.ExpectChecksCode "investment-firm-error", SEV_ERROR, DIAG_CP_INV_FIRM, "illustrative", _
                                         "Investment firm"
        TEST_CaseRunner.ExpectChecksCode "id-error", SEV_WARN, DIAG_NS_CPTY_UNKNOWN, "illustrative", "Counterparty ID"
        TEST_CaseRunner.ExpectTrue "comment-only-row", ChecksCodeCount("", DIAG_CP_ID) = 0, _
                                   "a row with a comment only gave a CP-ID line", "illustrative"

        StartCase "counterparty-valid-rows", "N"
        EmptyCounterpartyRows
        SetCounterparty 1, Array("CP-A", "Bank A", "BANK", "N", 0, "K5ACCR0ALPHA0BANK057", "", "GB", "N")
        SetCounterparty 2, Array("CP-G", "Group bank", "BANK", "Y", "", "", "", "IT")
        SetCounterparty 3, Array("CP-S", "Treasury", "", "", "", "", "NAT-0001", "", "Y")
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CPTY_ID, "CP-S"
        AddSwap "T1"
        ExpectStatus "VALID"
    'CP-G is a bank without an LEI: a WARNING, since COREP C 34.06 reports
    'an institution by its LEI (#903); no other counterparty line.
        TEST_CaseRunner.ExpectChecksCode "bank-without-lei", SEV_WARN, DIAG_CP_LEI_REQUIRED, "illustrative", "LEI"
        TEST_CaseRunner.ExpectTrue "no-counterparty-lines", _
                                   ChecksCodeCount("", "CP-") - ChecksCodeCount("", DIAG_CP_LEI_REQUIRED) - _
                                   ChecksCodeCount("", DIAG_CP_NO_NS) + _
                                   ChecksCodeCount("", DIAG_NS_CPTY_UNKNOWN) = 0, _
                                   "valid counterparty rows gave Checks lines", "illustrative"
    'CP-A and CP-G are named by no netting set: an INFO line each (#864).
        TEST_CaseRunner.ExpectTrue "unlinked-counterparties", ChecksCodeCount(SEV_INFO, DIAG_CP_NO_NS) = 2, _
                                   ChecksCodeCount(SEV_INFO, DIAG_CP_NO_NS) & " CP-NO-NETTING-SET lines, not 2", _
                                   "illustrative"

    'The references between the sheets that the CSV contract declares
    '(#864). T2 names NS9, which is not on NettingSets, and NS2 has no
    'trade; NS2 names CP-X, which is not on Counterparties, and CP-B is
    'named by no netting set. Each is a line with its sheet and row, and
    'each reference one REF-SUMMARY line with the counts; Validate inputs
    'writes the same lines. " cp-a" is CP-A, as every ID compares.
        StartCase "references-orphans", "N"
        EmptyCounterpartyRows
        SetCounterparty 1, Array("CP-A", "Bank A", "BANK", "N", "", "K5ACCR0ALPHA0BANK057", "", "GB")
        SetCounterparty 2, Array("CP-B", "Corporate B", "CORPORATE", "N", "", "", "", "")
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CPTY_ID, " cp-a"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_ID, "NS2"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_CPTY_ID, "CP-X"
        AddSwap "T1"
        AddSwap "T2"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_NS, "NS9"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectChecksCode "leg-orphan", SEV_ERROR, DIAG_TR_NETTING_SET, "illustrative", "Netting set ID"
        TEST_CaseRunner.ExpectChecksCode "counterparty-orphan", SEV_WARN, DIAG_NS_CPTY_UNKNOWN, "illustrative", _
                                         "Counterparty ID"
        TEST_CaseRunner.ExpectTrue "netting-set-without-legs", _
                                   ChecksPlace(DIAG_NS_NO_TRADES, "NS2") = SH_NS & "|" & (TableFirstRow(SH_NS) + 1), _
                                   "NS-NO-TRADES of NS2 at " & ChecksPlace(DIAG_NS_NO_TRADES, "NS2"), "illustrative"
        TEST_CaseRunner.ExpectTrue "counterparty-without-netting-sets", _
                                   ChecksPlace(DIAG_CP_NO_NS, "CP-B") = SH_CPTY & "|" & (TableFirstRow(SH_CPTY) + 1), _
                                   "CP-NO-NETTING-SET of CP-B at " & ChecksPlace(DIAG_CP_NO_NS, "CP-B"), "illustrative"
        TEST_CaseRunner.ExpectTrue "linked-in-any-case", Len(ChecksPlace(DIAG_CP_NO_NS, "CP-A")) = 0, _
                                   "' cp-a' did not link CP-A", "illustrative"
        TEST_CaseRunner.ExpectTrue "summary-of-the-legs", ChecksMessageHas(DIAG_REF_SUMMARY, _
                                   "Trades netting_set_id refers to NettingSets: 1 orphan(s) (ERROR TR-NETTING-SET), " & _
                                   "1 row(s) of NettingSets that no row names (INFO NS-NO-TRADES)."), _
                                   "no REF-SUMMARY line of trade-netting-set with 1 and 1", "illustrative"
        TEST_CaseRunner.ExpectTrue "summary-of-the-netting-sets", ChecksMessageHas(DIAG_REF_SUMMARY, _
                                   "NettingSets counterparty_id refers to Counterparties: 1 orphan(s) (WARNING " & _
                                   "NS-COUNTERPARTY-UNKNOWN), 1 row(s) of Counterparties that no row names (INFO " & _
                                   "CP-NO-NETTING-SET)."), _
                                   "no REF-SUMMARY line of netting-set-counterparty with 1 and 1", "illustrative"
        TEST_CaseRunner.ExpectTrue "summary-lines", ChecksCodeCount(SEV_INFO, DIAG_REF_SUMMARY) = 2, _
                                   ChecksCodeCount(SEV_INFO, DIAG_REF_SUMMARY) & " REF-SUMMARY lines, not 2", "illustrative"
        M_Main.ValidateInputs_Silent
        TEST_CaseRunner.ExpectTrue "validate-only", ChecksCodeCount(SEV_INFO, DIAG_REF_SUMMARY) = 2 And _
                                   Len(ChecksPlace(DIAG_CP_NO_NS, "CP-B")) > 0 And _
                                   Len(ChecksPlace(DIAG_NS_NO_TRADES, "NS2")) > 0, _
                                   "Validate inputs did not write the reference lines", "illustrative"

    'References that hold together give no line, so that a clean run still
    'reads "No issues found." (#864).
        StartCase "references-hold-together", "N"
        EmptyCounterpartyRows
        SetCounterparty 1, Array("CP-A", "Bank A", "BANK", "N", "", "K5ACCR0ALPHA0BANK057", "", "GB")
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CPTY_ID, "CP-A"
        AddSwap "T1"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectTrue "no-reference-lines", ChecksCodeCount("", DIAG_REF_SUMMARY) + _
                                   ChecksCodeCount("", DIAG_CP_NO_NS) + ChecksCodeCount("", DIAG_NS_NO_TRADES) = 0, _
                                   "references that hold together gave Checks lines", "illustrative"

    'An INVALID netting set that no trade names is reported as one without
    'trades too, so that the summary counts every such set (#864).
        StartCase "references-invalid-netting-set", "N"
        EmptyCounterpartyRows
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_ID, "NS2"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_SECTOR, "BANK"
        AddSwap "T1"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectTrue "invalid-without-legs", _
                                   ChecksPlace(DIAG_NS_NO_TRADES, "NS2") = SH_NS & "|" & (TableFirstRow(SH_NS) + 1), _
                                   "NS-NO-TRADES of the INVALID NS2 at " & ChecksPlace(DIAG_NS_NO_TRADES, "NS2"), _
                                   "illustrative"

    'The drop-downs of the referring columns (#864): NettingSetID on Trades
    'and Counterparty ID on NettingSets offer the IDs of the sheet referred
    'to, through workbook names that follow its rows, gaps included; a
    'value outside the list is a warning only, and a value written by an
    'import or a macro is kept.
        StartCase "references-drop-downs", "N"
        EmptyCounterpartyRows
        TEST_CaseRunner.ExpectTrue "trades-list", _
                                   ListOf(SH_TRADES, TR_NS) = "=NettingSets_IDs|" & xlValidAlertWarning, _
                                   "NettingSetID on Trades: " & ListOf(SH_TRADES, TR_NS), "illustrative"
        TEST_CaseRunner.ExpectTrue "netting-sets-list", _
                                   ListOf(SH_NS, NS_CPTY_ID) = "=Counterparties_IDs|" & xlValidAlertWarning, _
                                   "Counterparty ID on NettingSets: " & ListOf(SH_NS, NS_CPTY_ID), "illustrative"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_ID, "NS2"
        TEST_CaseRunner.SetInputCell SH_NS, 3, NS_ID, "NS3"
        TEST_CaseRunner.ExpectTrue "ids-follow-the-rows", NamedIds("NettingSets_IDs") = "3|NS3", _
                                   "NettingSets_IDs: " & NamedIds("NettingSets_IDs"), "illustrative"
        TEST_CaseRunner.SetInputCell SH_NS, 5, NS_ID, "NS5"
        TEST_CaseRunner.ExpectTrue "ids-follow-a-gap", NamedIds("NettingSets_IDs") = "5|NS5", _
                                   "NettingSets_IDs: " & NamedIds("NettingSets_IDs"), "illustrative"
        SetCounterparty 1, Array("CP-A", "Bank A", "BANK", "N", "", "", "", "")
        SetCounterparty 2, Array("CP-B", "Corporate B", "CORPORATE", "N", "", "", "", "")
        TEST_CaseRunner.ExpectTrue "counterparty-ids", NamedIds("Counterparties_IDs") = "2|CP-B", _
                                   "Counterparties_IDs: " & NamedIds("Counterparties_IDs"), "illustrative"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_NS, "NS-NOT-LISTED"
        TEST_CaseRunner.ExpectTrue "value-not-listed-kept", _
                                   SafeStr(TableCell(GetSheet(SH_TRADES), TableFirstRow(SH_TRADES), TR_NS).Value2) = _
                                   "NS-NOT-LISTED", "a value outside the list was not kept", "illustrative"


    'The COREP C 34 run checks (#903). NS1 is linked to CP-N, which has no
    'code, and has no sector; NS2 has no Counterparty ID, so C 34.06 cannot
    'rank it. Each finding is a WARNING and both netting sets stay VALID.
        StartCase "c34-run-checks", "N"
        EmptyCounterpartyRows
        SetCounterparty 1, Array("CP-N", "No code", "CORPORATE", "N", "", "", "", "")
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CPTY_ID, "CP-N"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_ID, "NS2"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_REGIME, "CRR"
        AddSwap "T1"
        AddSwap "T2"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_NS, "NS2"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectChecksCode "code-missing", SEV_WARN, DIAG_C34_CODE_MISSING, "illustrative", "LEI"
        TEST_CaseRunner.ExpectChecksCode "no-sector", SEV_WARN, DIAG_C34_SECTOR, "illustrative", "Counterparty sector"
        TEST_CaseRunner.ExpectChecksCode "unranked", SEV_WARN, DIAG_C34_UNRANKED, "illustrative", "Counterparty ID"
        TEST_CaseRunner.ExpectTrue "unranked-names-one-set", _
                                   ChecksMessageHas(DIAG_C34_UNRANKED, "1 VALID CRR netting set"), _
                                   "the C34-UNRANKED line does not name one netting set", "illustrative"

    'Two netting sets of one counterparty with a national code and the same
    'sector give no C 34 line; the ID matches in any case.
        StartCase "c34-run-checks-clean", "N"
        EmptyCounterpartyRows
        SetCounterparty 1, Array("CP-S", "Treasury", "", "", "", "", "NAT-0001", "")
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CPTY_ID, "CP-S"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_SECTOR, "GG"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_ID, "NS2"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_REGIME, "CRR"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_CPTY_ID, "cp-s"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_SECTOR, "GG"
        AddSwap "T1"
        AddSwap "T2"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_NS, "NS2"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectTrue "no-c34-lines", ChecksCodeCount("", "C34-") + ChecksCodeCount("", "CP-") = 0, _
                                   "a linked counterparty with a code and one sector gave a C 34 line", "illustrative"

    'A counterparty of sector OFC is reported in C 34.06 as an investment
    'firm or as another financial corporation (#873): without its
    'investment-firm flag the run writes C34-INVESTMENT-FIRM, not
    'C34-SECTOR, and the netting set stays VALID.
        StartCase "c34-investment-firm", "N"
        EmptyCounterpartyRows
        SetCounterparty 1, Array("CP-F", "Fund manager", "NBFI", "", "", "", "NAT-0002", "")
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CPTY_ID, "CP-F"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_SECTOR, "OFC"
        AddSwap "T1"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectChecksCode "flag-missing", SEV_WARN, DIAG_C34_INV_FIRM, "illustrative", "Investment firm"
        TEST_CaseRunner.ExpectTrue "no-sector-line", ChecksCodeCount("", DIAG_C34_SECTOR) = 0, _
                                   "an OFC counterparty without its flag gave a C34-SECTOR line", "illustrative"
        RestoreCounterparties

    'Excel error values are invalid, never blank.
        StartCase "trade-error-value-mtm", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MTM, CVErr(xlErrNA)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

        StartCase "netting-set-error-value-amount", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_NICA, CVErr(xlErrNA)
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "params-error-value", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_ALPHA), ParamsValueCol(), CVErr(xlErrNA)
        ExpectStop DIAG_PRM_NUMBER

    'Sheet layout: a header that differs means a column moved.
        StartCase "layout-trades-header-renamed", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_TRADES, TableHeaderRow(SH_TRADES), TR_NOTIONAL, "Nominal"
        ExpectStop DIAG_LAYOUT_HEADER

        StartCase "layout-netting-sets-column-shifted", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_NS, TableHeaderRow(SH_NS), NS_NICA, "Threshold (TH)"
        ExpectStop DIAG_LAYOUT_HEADER

        StartCase "layout-params-value-header-renamed", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsHeaderRow(), ParamsValueCol(), "Amount"
        ExpectStop DIAG_LAYOUT_HEADER

        StartCase "layout-broken-parameter-name", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchName PRM_ALPHA, "=#REF!"
        ExpectStop DIAG_PRM_NAME

    'A broken WeekendMask name stops the run, not read as the default 96 (#894)
        StartCase "layout-broken-weekend-mask-name", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchName PRM_WEEKEND, "=#REF!"
        ExpectStop DIAG_PRM_NAME

    'Params is located through workbook names; a broken one stops the run.
        StartCase "layout-params-name-broken", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchName NM_PRM_CODE, "=#REF!"
        ExpectStop DIAG_LAYOUT_PARAM_NAME

    'NettingSets and Trades are located through the workbook name of their
    'first header cell; a broken one stops the run.
        StartCase "layout-trades-name-broken", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchName NM_TR_HEADER, "=#REF!"
        ExpectStop DIAG_LAYOUT_HEADER_NAME

        StartCase "layout-netting-sets-name-broken", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchName NM_NS_HEADER, "=#REF!"
        ExpectStop DIAG_LAYOUT_HEADER_NAME

    'Duplicates: the same values are accepted, different values stop the run.
        StartCase "params-duplicate-different-value", "N"
        AddSwap "T1"
        AddParamRow PRM_ALPHA, 1.2
        ExpectStop DIAG_PRM_DUP

        StartCase "params-alpha-zero", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_ALPHA), ParamsValueCol(), 0#
        ExpectStop DIAG_PRM_ALPHA

        StartCase "params-alpha-negative", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_ALPHA), ParamsValueCol(), -1#
        ExpectStop DIAG_PRM_ALPHA

    'Ranges of the data validation, checked by the engine for values that
    'bypass it (#147): a floor of 1 would divide by zero, correlations that
    'are no correlation matrix would make the IR effective notional undefined.
        StartCase "params-floor-one", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_FLOOR), ParamsValueCol(), 1#
        ExpectStop DIAG_PRM_RANGE

        StartCase "params-correlation-above-one", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_RHO13), ParamsValueCol(), 1.5
        ExpectStop DIAG_PRM_RANGE

        StartCase "params-correlations-not-a-matrix", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_RHO12), ParamsValueCol(), 0.95
        ExpectStop DIAG_PRM_IR_CORRELATION

        StartCase "params-mpor-floor-zero", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_MPOR_BIL), ParamsValueCol(), 0#
        ExpectStop DIAG_PRM_RANGE

        StartCase "params-business-days-not-whole", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_BDYEAR), ParamsValueCol(), 250.5
        ExpectStop DIAG_PRM_RANGE

        StartCase "params-day-count-unknown", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 361#
        ExpectStop DIAG_PRM_DAYCOUNT

    'ACTUAL, the ACT/ACT ISDA convention, is a denominator too (#885).
        StartCase "params-day-count-actual-valid", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), "ACTUAL"
        ExpectStatus "VALID"

    'The weekend mask (#892): Friday and Saturday by number or by day names,
    'and a blank cell for the default, are valid; a weekend of every day and
    'Excel's seven 0s and 1s stop the run. The apostrophe keeps the 0s and 1s
    'text, as a pasted value would be.
        StartCase "params-weekend-mask-friday-saturday-valid", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "WEEKENDS"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_WEEKEND), ParamsValueCol(), 48#
        ExpectStatus "VALID"

        StartCase "params-weekend-mask-day-names-valid", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_WEEKEND), ParamsValueCol(), "FRI,SAT"
        ExpectStatus "VALID"

        StartCase "params-weekend-mask-blank-valid", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_WEEKEND), ParamsValueCol(), Empty
        ExpectStatus "VALID"

        StartCase "params-weekend-mask-every-day", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_WEEKEND), ParamsValueCol(), 127#
        ExpectStop DIAG_PRM_WEEKEND

        StartCase "params-weekend-mask-excel-form", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_WEEKEND), ParamsValueCol(), "'0000011"
        ExpectStop DIAG_PRM_WEEKEND

        StartCase "params-day-count-numerator", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYNUM), ParamsValueCol(), "30/360"
        ExpectStop DIAG_PRM_DAYCOUNT

        StartCase "params-calendar-unknown", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "NATIONAL"
        ExpectStop DIAG_PRM_CALENDAR

    'The TARGET calendar starts on 1 January 1999 (31 December 1998 is 36160).
        StartCase "params-target-reporting-date-before-1999", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "TARGET"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_ASOF), ParamsValueCol(), 36160#
        ExpectStop DIAG_PRM_CALENDAR

        StartCase "params-holiday-not-a-date", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "TARGET+TABLE"
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 1, NamedTableCol(NM_HOLIDAY_TABLE), "soon"
        ExpectStop DIAG_PRM_HOLIDAY

        StartCase "params-business-days-valid", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 250#
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "TARGET"
        ExpectStatus "VALID"

    'A table with a closing day (8 December 2026 is 46364) and the rule.
        StartCase "params-business-days-table-valid", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 250#
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "TARGET+TABLE"
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 1, NamedTableCol(NM_HOLIDAY_TABLE), 46364#
        ExpectStatus "VALID"

    'The calendar TABLE, the default, with a closing day: every day counts
    'except that one.
        StartCase "params-table-calendar-valid", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 1, NamedTableCol(NM_HOLIDAY_TABLE), 46364#
        ExpectStatus "VALID"

    'With a calendar of business days two dates apart can be the same number
    'of days: the order is that of the dates. 3 and 4 October 2026 are a
    'Saturday and a Sunday, both two business days after the reporting date.
        StartCase "target-start-end-same-business-days", "N"
        AddSwapTo "T1", "2026-10-04"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 250#
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "TARGET"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_START, DateSerial(2026, 10, 3)
        ExpectStatus "VALID"

        StartCase "target-end-before-start", "N"
        AddSwapTo "T1", "2026-10-03"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 250#
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "TARGET"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_START, DateSerial(2026, 10, 4)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "date-order", SEV_ERROR, DIAG_TR_DATE_ORDER, "illustrative"

    'With 1 and 2 October 2026 closed, an option expiring on Saturday 3
    'October has no business day left: it is rejected, not priced.
        StartCase "target-option-no-business-day-left", "N"
        AddEquityCall "T1", "Long", "100", "30"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 250#
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "TARGET+TABLE"
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 1, NamedTableCol(NM_HOLIDAY_TABLE), 46296#
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 2, NamedTableCol(NM_HOLIDAY_TABLE), 46297#
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_EXPIRY, DateSerial(2026, 10, 3)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "expired", SEV_ERROR, DIAG_TR_EXPIRED, "illustrative"

    'NONE and WEEKENDS read no table (#884): an entry that is not a date
    'does not stop the run; WEEKENDS+TABLE reads it and stops.
        StartCase "params-none-ignores-the-table", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "NONE"
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 1, NamedTableCol(NM_HOLIDAY_TABLE), "soon"
        ExpectStatus "VALID"

        StartCase "params-weekends-ignores-the-table", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 250#
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "WEEKENDS"
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 1, NamedTableCol(NM_HOLIDAY_TABLE), "soon"
        ExpectStatus "VALID"

        StartCase "params-weekends-table-holiday-not-a-date", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "WEEKENDS+TABLE"
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 1, NamedTableCol(NM_HOLIDAY_TABLE), "soon"
        ExpectStop DIAG_PRM_HOLIDAY

    'WEEKENDS counts the weekend as TARGET does: Saturday 3 and Sunday 4
    'October 2026 are both two business days after the reporting date.
        StartCase "weekends-start-end-same-business-days", "N"
        AddSwapTo "T1", "2026-10-04"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 250#
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "WEEKENDS"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_START, DateSerial(2026, 10, 3)
        ExpectStatus "VALID"

    'With 1 and 2 October 2026 in the table, an option expiring on Saturday 3
    'October has no business day left on WEEKENDS+TABLE either.
        StartCase "weekends-table-option-no-business-day-left", "N"
        AddEquityCall "T1", "Long", "100", "30"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 250#
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_CALENDAR), ParamsValueCol(), "WEEKENDS+TABLE"
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 1, NamedTableCol(NM_HOLIDAY_TABLE), 46296#
        TEST_CaseRunner.PatchCell SH_PARAMS, NamedRow(NM_HOLIDAY_TABLE) + 2, NamedTableCol(NM_HOLIDAY_TABLE), 46297#
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_EXPIRY, DateSerial(2026, 10, 3)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "expired", SEV_ERROR, DIAG_TR_EXPIRED, "illustrative"

        StartCase "factor-table-negative-factor", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("EQ_INDEX"), TableCol(NM_SF_TABLE, 4), -0.2
        ExpectStop DIAG_SF_RANGE

        StartCase "params-duplicate-below-fx", "N"
        AddSwap "T1"
        PatchedRow = UsedLastRow(GetSheet(SH_PARAMS)) + 2
        TEST_CaseRunner.PatchCell SH_PARAMS, PatchedRow, ParamsCodeCol(), PRM_ALPHA
        TEST_CaseRunner.PatchCell SH_PARAMS, PatchedRow, ParamsValueCol(), ParamsValue(PRM_ALPHA, ParamsValueCol())
        ExpectStatus "VALID"

        StartCase "params-duplicate-same-value", "N"
        AddSwap "T1"
        AddParamRow PRM_ALPHA, ParamsValue(PRM_ALPHA, ParamsValueCol())
        ExpectStatus "VALID"

    'CO_OTHER becomes a second CO_METALS row: it differs in category and
    'hedging set, unless those are patched too.
        StartCase "factor-table-duplicate-different-values", "N"
        AddSwap "T1"
        PatchedRow = ParamsRow("CO_OTHER")
        TEST_CaseRunner.PatchCell SH_PARAMS, PatchedRow, TableCol(NM_SF_TABLE, 1), "CO_METALS"
        ExpectStop DIAG_SF_DUP

        StartCase "factor-table-duplicate-same-values", "N"
        AddSwap "T1"
        PatchedRow = ParamsRow("CO_OTHER")
        TEST_CaseRunner.PatchCell SH_PARAMS, PatchedRow, TableCol(NM_SF_TABLE, 1), "CO_METALS"
        TEST_CaseRunner.PatchCell SH_PARAMS, PatchedRow, TableCol(NM_SF_TABLE, 3), "METALS"
        TEST_CaseRunner.PatchCell SH_PARAMS, PatchedRow, TableCol(NM_SF_TABLE, 7), "METALS"
        ExpectStatus "VALID"

    'CHF becomes a second USD row, at CHF's rate or at USD's.
        StartCase "fx-table-duplicate-different-rates", "N"
        AddSwap "T1"
        PatchedRow = ParamsRow("CHF")
        TEST_CaseRunner.PatchCell SH_PARAMS, PatchedRow, TableCol(NM_FX_TABLE, 1), "USD"
        ExpectStop DIAG_FX_DUP

    'USD's rate is read before CHF becomes USD: the table is in order of the
    'code (#887), so CHF comes first and would then be found as USD.
        StartCase "fx-table-duplicate-same-rate", "N"
        AddSwap "T1"
        PatchedRow = ParamsRow("CHF")
        UsdRate = ParamsValue("USD", TableCol(NM_FX_TABLE, 3))
        TEST_CaseRunner.PatchCell SH_PARAMS, PatchedRow, TableCol(NM_FX_TABLE, 1), "USD"
        TEST_CaseRunner.PatchCell SH_PARAMS, PatchedRow, TableCol(NM_FX_TABLE, 3), UsdRate
        ExpectStatus "VALID"

    'Gaps: a table ends at its first blank key, so a row below a blank row,
    'or a value without a key, would not be read.
        StartCase "factor-table-blank-row-inside", "N"
        AddSwap "T1"
        ClearParamsRow ParamsRow("CO_OTHER"), TableCol(NM_SF_TABLE, 1), 8
        ExpectStop DIAG_TABLE_GAP

        StartCase "factor-table-value-without-key", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("OT"), TableCol(NM_SF_TABLE, 1), Empty
        ExpectStop DIAG_TABLE_KEY

        StartCase "fx-table-blank-row-inside", "N"
        AddSwap "T1"
        ClearParamsRow ParamsRow("JPY"), TableCol(NM_FX_TABLE, 1), 3
        ExpectStop DIAG_TABLE_GAP

        StartCase "fx-table-rate-without-currency", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("CHF"), TableCol(NM_FX_TABLE, 1), Empty
        ExpectStop DIAG_TABLE_KEY

    'Aggregation (#37): one reference, one sub-class, whatever the order.
        StartCase "aggregation-reference-two-sub-classes", "N"
        AddCredit "C1", "CQS1", "FIRM A"
        AddCredit "C2", "CQS3", "FIRM A"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "aggregation-reference-two-sub-classes-reversed", "N"
        AddCredit "C2", "CQS3", "FIRM A"
        AddCredit "C1", "CQS1", "FIRM A"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "aggregation-basis-without-label", "N"
        TEST_CaseRunner.AddTrade "B1", "IR", "", "EUR", "Linear", "Long", "", "Basis", "", _
                                 "10000", "0", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

        StartCase "aggregation-reserved-character", "N"
        AddCredit "C1", "CQS1", "FIRM|A"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

    'Credit scale (#659): each regime has its own; a rating under CRR or a
    'credit quality step under BCBS has no factor in the netting set's
    'regime, and the trade is rejected on its sub-class.
        StartCase "credit-rating-under-crr", "N"
        AddCredit "C1", "BBB", "FIRM A"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "factor-regime", SEV_ERROR, DIAG_TR_FACTOR_REGIME, "illustrative", "Sub-class"

        StartCase "credit-step-under-bcbs", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_REGIME, "BCBS"
        AddCredit "C1", "CQS3", "FIRM A"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "factor-regime", SEV_ERROR, DIAG_TR_FACTOR_REGIME, "illustrative", "Sub-class"

        StartCase "aggregation-ir-risk-factor-not-currency", "N"
        TEST_CaseRunner.AddTrade "T1", "IR", "", "EURO", "Linear", "Long", "", "Standard", "", _
                                 "10000", "0", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

    'Interest-rate aggregation (#33): the CRR has only the formula with
    'offsets across maturity buckets [Art. 280a(3)]; Basel also allows the
    'sum of absolute bucket values [CRE52.57(5)].
        StartCase "params-ir-sum-of-absolutes-crr", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_IRFULL), ParamsValueCol(), False
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "params-ir-sum-of-absolutes-bcbs", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_REGIME, "BCBS"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_IRFULL), ParamsValueCol(), False
        ExpectStatus "VALID"

    'Inflation is interest rate, entered as a currency code with -INFL
    '[CRR Art. 277(4)(a), 277a(1)]; any other suffix is rejected.
        StartCase "trade-ir-inflation-risk-factor", "N"
        TEST_CaseRunner.AddTrade "T1", "IR", "", "EUR-INFL", "Linear", "Long", "", "Standard", "", _
                                 "10000", "0", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""
        ExpectStatus "VALID"

        StartCase "trade-ir-risk-factor-unknown-suffix", "N"
        TEST_CaseRunner.AddTrade "T1", "IR", "", "EUR-CPI", "Linear", "Long", "", "Standard", "", _
                                 "10000", "0", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

    'Collateral (#39). VM received means the counterparty posts VM, so the
    'set is margined [CRE52.2; CRR Art. 272(7)]. VM posted on an
    'unmargined set is a one-way agreement: BCBS includes it in C with a
    'negative sign [CRE52.10 footnote 2], so RC = 30 - (-1000); under CRR
    'the set is margined [Art. 272(7a)].
        StartCase "netting-set-unmargined-vm-received", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_VM, 1000#
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-unmargined-vm-received-bcbs", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_REGIME, "BCBS"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_VM, 1000#
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-unmargined-vm-posted-crr", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_VM, -1000#
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-unmargined-vm-posted-bcbs", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_REGIME, "BCBS"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_VM, -1000#
        AddSwap "T1"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "rc", "", "replacement_cost", "1030", "0.000001", "0", "illustrative"

    'Client clearing role (#39): the 5-day floor for the clearing member in
    'both regimes [CRE54.12; CRR Art. 279c(1)], for the client only under
    'CRR; the BCBS client keeps the 10-day floor [CRE54.8, CRE54.14]. Each
    'CM and CLIENT netting set has an INFO line naming its role, floor and
    'rule, also when it is unmargined and no floor applies (#359).
        StartCase "netting-set-clearing-role-not-a-code", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CLEARED, "Y"
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

    'A clearing member's trade exposure to a CCP (#112). QCCP (R) and CCP
    'retains VM (S) are required for role CCP and blank for every other
    'role, and retained VM needs a margined netting set; a value that breaks
    'this makes the netting set INVALID. A margined CCP set has a floor of
    '10 business days in both regimes, plus N - 1, doubled with disputes,
    'raised by the large or illiquid flag (a conservative limitation) and by
    'an override that is not below it. With retained VM, a five-year swap's
    'horizon is capped at a year: MF 1.5 sqrt(250/250) = 1.5. Checks names
    'the role, floor, rule and risk weight, and the CCP share of the total.
        StartMarginedCase "netting-set-ccp-qccp-missing", "CRR", CL_CCP, "1", "N", "N"
        SetCcp "", "N"
        ExpectStatus "INVALID: 1 input error(s)"
        TEST_CaseRunner.ExpectChecksCode "qccp-missing", SEV_ERROR, DIAG_NS_CCP_FLAG_REQUIRED, "illustrative", "QCCP"
        TEST_CaseRunner.ExpectChecksLine "qccp-unknown", SEV_INFO, _
                                         "Trade exposure to a CCP of unknown QCCP status: MPOR floor 10 BD", "illustrative"
        TEST_CaseRunner.ExpectChecksLine "weight-unknown", SEV_INFO, "risk weight not stated", "illustrative"

        StartMarginedCase "netting-set-ccp-retained-vm-missing", "CRR", CL_CCP, "1", "N", "N"
        SetCcp "Y", ""
        ExpectStatus "INVALID: 1 input error(s)"
        TEST_CaseRunner.ExpectChecksCode "retained-missing", SEV_ERROR, DIAG_NS_CCP_FLAG_REQUIRED, "illustrative", "CCP retains VM"

        StartMarginedCase "netting-set-ccp-qccp-not-a-code", "CRR", CL_CCP, "1", "N", "N"
        SetCcp "X", "N"
        ExpectStatus "INVALID: 1 input error(s)"
        TEST_CaseRunner.ExpectChecksCode "qccp-code", SEV_ERROR, DIAG_NS_FLAG, "illustrative", "QCCP"
        TEST_CaseRunner.ExpectChecksLine "qccp-unknown", SEV_INFO, "Trade exposure to a CCP of unknown QCCP status", _
                                         "illustrative"

        StartCase "netting-set-ccp-retained-vm-unmargined", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CLEARED, CL_CCP
        AddSwap "T1"
        SetCcp "Y", "Y"
        ExpectStatus "INVALID: 1 input error(s)"
        TEST_CaseRunner.ExpectChecksCode "retained-unmargined", SEV_ERROR, DIAG_NS_RETAINS_UNMARGINED, "illustrative"

        StartCase "netting-set-qccp-on-role-n", "N"
        AddSwap "T1"
        SetCcp "Y", ""
        ExpectStatus "INVALID: 1 input error(s)"
        TEST_CaseRunner.ExpectChecksCode "qccp-role-n", SEV_ERROR, DIAG_NS_QCCP_ROLE, "illustrative"

        StartMarginedCase "netting-set-retained-vm-on-role-cm", "CRR", CL_CM, "1", "N", "N"
        SetCcp "", "N"
        ExpectStatus "INVALID: 1 input error(s)"
        TEST_CaseRunner.ExpectChecksCode "retained-role-cm", SEV_ERROR, DIAG_NS_RETAINS_ROLE, "illustrative"

        StartMarginedCase "netting-set-ccp-crr", "CRR", CL_CCP, "1", "N", "N"
        SetCcp "Y", "N"
        ExpectMPOR 10
        TEST_CaseRunner.ExpectChecksLine "info", SEV_INFO, "Trade exposure to a QCCP: MPOR floor 10 BD", "illustrative"
        TEST_CaseRunner.ExpectChecksLine "risk-weight", SEV_INFO, "risk weight 2% (CRE54.7; CRR Art. 306(1)(a)), not applied", _
                                         "illustrative"
        TEST_CaseRunner.ExpectChecksLine "subtotal", SEV_INFO, _
                                         "Trade exposures to CCPs in this total: 1 of 1 CCP netting set(s) VALID", _
                                         "illustrative"

        StartMarginedCase "netting-set-ccp-bcbs", "BCBS", CL_CCP, "1", "N", "N"
        SetCcp "Y", "N"
        ExpectMPOR 10

        StartMarginedCase "netting-set-ccp-weekly", "CRR", CL_CCP, "5", "N", "N"
        SetCcp "Y", "N"
        ExpectMPOR 14

        StartMarginedCase "netting-set-ccp-disputes", "CRR", CL_CCP, "1", "N", "Y"
        SetCcp "Y", "N"
        ExpectMPOR 20

        StartMarginedCase "netting-set-ccp-large", "CRR", CL_CCP, "1", "Y", "N"
        SetCcp "Y", "N"
        ExpectMPOR 20
        TEST_CaseRunner.ExpectChecksLine "large", SEV_INFO, "raised to 20 BD by the large or illiquid flag", "illustrative"

        StartMarginedCase "netting-set-ccp-override-below-floor", "CRR", CL_CCP, "1", "N", "N"
        SetCcp "Y", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_MPOR, 5#
        ExpectMPOR 10
        TEST_CaseRunner.ExpectChecksCode "override", SEV_WARN, DIAG_NS_MPOR_FLOOR, "illustrative"

        StartMarginedCase "netting-set-ccp-override-above-floor", "CRR", CL_CCP, "1", "N", "N"
        SetCcp "Y", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_MPOR, 15#
        ExpectMPOR 15

        StartMarginedCase "netting-set-ccp-non-qualifying", "CRR", CL_CCP, "1", "N", "N"
        SetCcp "N", "N"
        ExpectMPOR 10
        TEST_CaseRunner.ExpectChecksLine "info", SEV_INFO, "Trade exposure to a non-qualifying CCP: MPOR floor 10 BD", _
                                         "illustrative"
        TEST_CaseRunner.ExpectChecksLine "risk-weight", SEV_INFO, "to be determined outside K-SACCR", "illustrative"

        StartMarginedCase "netting-set-ccp-retained-vm", "CRR", CL_CCP, "1", "N", "N"
        SetCcp "Y", "Y"
        ExpectMPOR 10
        TEST_CaseRunner.ExpectChecksLine "retained", SEV_INFO, "the CCP retains VM and the collateral is not protected", _
                                         "illustrative"
        TEST_CaseRunner.ExpectNumber "horizon", "T1", "maturity_factor_margined", "1.5", "0.000000000001", "0", _
                                     "illustrative"

        StartCase "netting-set-ccp-unmargined", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CLEARED, CL_CCP
        AddSwap "T1"
        SetCcp "Y", "N"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectChecksLine "unmargined", SEV_INFO, _
                                         "Trade exposure to a QCCP on an unmargined netting set: no MPOR floor applies", _
                                         "illustrative"

    'A declared multi-level client structure is rejected: its conditions
    'apply at every level and are not modelled (#359).
        StartCase "netting-set-clearing-role-multi-level", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CLEARED, CL_MULTI
        AddSwap "T1"
        ExpectStatus "INVALID: multi-level client structure, not supported"
        TEST_CaseRunner.ExpectChecksCode "error", SEV_ERROR, DIAG_NS_MULTILEVEL, "illustrative"

        StartMarginedCase "netting-set-clearing-member-crr", "CRR", "CM", "1", "N", "N"
        ExpectMPOR 5
        TEST_CaseRunner.ExpectChecksLine "info", SEV_INFO, "Clearing member facing its client: MPOR floor 5 BD", "illustrative"

        StartMarginedCase "netting-set-clearing-member-bcbs", "BCBS", "CM", "1", "N", "N"
        ExpectMPOR 5
        TEST_CaseRunner.ExpectChecksLine "info", SEV_INFO, "Clearing member facing its client: MPOR floor 5 BD", "illustrative"

        StartMarginedCase "netting-set-clearing-client-crr", "CRR", "CLIENT", "1", "N", "N"
        ExpectMPOR 5
        TEST_CaseRunner.ExpectChecksLine "info", SEV_INFO, "Client facing its clearing member under CRR: MPOR floor 5 BD", "illustrative"

        StartMarginedCase "netting-set-clearing-client-bcbs", "BCBS", "CLIENT", "1", "N", "N"
        ExpectMPOR 10
        TEST_CaseRunner.ExpectChecksLine "info", SEV_INFO, "Client facing its clearing member under BCBS: MPOR floor 10 BD", "illustrative"

        StartCase "netting-set-clearing-member-unmargined", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_CLEARED, CL_CM
        AddSwap "T1"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectChecksLine "info", SEV_INFO, "on an unmargined netting set: no MPOR floor applies", "illustrative"

    'The client-clearing floors combined with the other MPOR rules (#359).
    'One large or illiquid flag sets 20 days for the clearing member in both
    'regimes, a conservative limitation: CRR Art. 304(3)(c) would let it
    'disregard the trade-count floor towards its clients (decision 3 of the
    'clearing coverage). Disputes double the client's floor, 5 under CRR and
    '10 under BCBS [Art. 285(4); CRE52.51(3)]. An override below the
    'clearing member's floor is replaced by the floor with a warning; one
    'above it is applied.
        StartMarginedCase "netting-set-clearing-member-large-crr", "CRR", "CM", "1", "Y", "N"
        ExpectMPOR 20
        TEST_CaseRunner.ExpectChecksLine "info", SEV_INFO, "MPOR floor 5 BD (CRE54.12; CRR Art. 279c(1)), raised to 20 BD", "illustrative"

        StartMarginedCase "netting-set-clearing-member-large-bcbs", "BCBS", "CM", "1", "Y", "N"
        ExpectMPOR 20
        TEST_CaseRunner.ExpectChecksLine "info", SEV_INFO, "MPOR floor 5 BD (CRE54.12; CRR Art. 279c(1)), raised to 20 BD", "illustrative"

        StartMarginedCase "netting-set-clearing-client-disputes-crr", "CRR", "CLIENT", "1", "N", "Y"
        ExpectMPOR 10

        StartMarginedCase "netting-set-clearing-client-disputes-bcbs", "BCBS", "CLIENT", "1", "N", "Y"
        ExpectMPOR 20

        StartMarginedCase "netting-set-clearing-member-override-below-floor", "CRR", "CM", "1", "N", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_MPOR, 3#
        ExpectMPOR 5
        TEST_CaseRunner.ExpectChecksCode "warning", SEV_WARN, DIAG_NS_MPOR_FLOOR, "illustrative"

        StartMarginedCase "netting-set-clearing-member-override-above-floor", "CRR", "CM", "1", "N", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_MPOR, 7#
        ExpectMPOR 7

    'MPOR rules recorded in #39: disputes double F + N - 1, which is the
    'BCBS rule [CRE52.50-.51] and above the CRR minimum [Art. 285(4)-(5)];
    'a large or illiquid set takes 20 + N - 1 [Art. 285(3), (5)], also
    'under BCBS [CRE52.51].
        StartMarginedCase "netting-set-mpor-disputes-weekly", "CRR", "N", "5", "N", "Y"
        ExpectMPOR 28

        StartMarginedCase "netting-set-mpor-large-weekly-bcbs", "BCBS", "N", "5", "Y", "N"
        ExpectMPOR 24

    'A margined netting set over 5,000 trades whose large or illiquid flag
    'is N stays VALID with a warning: the 20-day floor depends on the count
    'in the previous quarter [CRE52.51(1); CRR Art. 285(3)(a)].
        StartMarginedCase "netting-set-over-5000-trades", "CRR", "N", "1", "N", "N"
        For i = 2 To LARGE_NS_TRADES + 1
            AddSwap "T" & i
        Next i
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectChecksCode "warning", SEV_WARN, DIAG_NS_LARGE, "illustrative"

    'Margin-agreement structures the engine does not model (#39) are
    'declared and rejected [CRE52.74, CRE52.75; CRR Art. 274(4), 275(3)].
        StartCase "netting-set-margin-agreements-mixed", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_STRUCT, "MIXED"
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-margin-agreements-shared", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_STRUCT, "SHARED"
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-margin-agreements-not-a-code", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_STRUCT, "TWO"
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

    'Netting-set terms outside their range (#147): a negative TH or MTA, a
    'negative or fractional remargining frequency or MPOR override and an
    'alpha override of zero make the set INVALID; a frequency of 0 is
    'raised to daily (1 business day) with a warning.
        StartCase "netting-set-negative-threshold", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_TH, -100#
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-negative-mta", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_MTA, -100#
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartCase "netting-set-alpha-override-zero", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_ALPHA, 0#
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"

        StartMarginedCase "netting-set-mpor-override-negative", "CRR", "N", "1", "N", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_MPOR, -5#
        ExpectStatus "INVALID: 1 input error(s)"

        StartMarginedCase "netting-set-remargin-negative", "CRR", "N", "-1", "N", "N"
        ExpectStatus "INVALID: 1 input error(s)"

        StartMarginedCase "netting-set-remargin-not-whole", "CRR", "N", "1.5", "N", "N"
        ExpectStatus "INVALID: 1 input error(s)"

        StartMarginedCase "netting-set-mpor-override-not-whole", "CRR", "N", "1", "N", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_MPOR, 10.5
        ExpectStatus "INVALID: 1 input error(s)"

        StartMarginedCase "netting-set-remargin-zero", "CRR", "N", "0", "N", "N"
        ExpectMPOR 10
        TEST_CaseRunner.ExpectChecksCode "warning", SEV_WARN, DIAG_NS_REMARGIN_FLOOR, "illustrative"

    'Remargining boundaries (#147): half a day is not a whole number, 10000
    'is the highest accepted frequency (MPOR 10 + 10000 - 1), 10001 is above
    'it.
        StartMarginedCase "netting-set-remargin-half-day", "CRR", "N", "0.5", "N", "N"
        ExpectStatus "INVALID: 1 input error(s)"

        StartMarginedCase "netting-set-remargin-upper-bound", "CRR", "N", "10000", "N", "N"
        ExpectMPOR 10009

        StartMarginedCase "netting-set-remargin-above-bound", "CRR", "N", "10001", "N", "N"
        ExpectStatus "INVALID: 1 input error(s)"

    'Regulatory or what-if run (#41): a run whose parameters, factor table
    'and alpha overrides equal the regulatory set is REGULATORY and names
    'the set in the run summary; any difference makes it WHAT-IF and is
    'listed on Checks. The day-count convention does not change it. The reporting
    'currency's FX rate must be 1.
        StartCase "run-class-regulatory", "N"
        AddSwap "T1"
        ExpectStatus "VALID"
        ExpectRunClass RUN_REGULATORY
        TEST_CaseRunner.ExpectTrue "run-summary", _
                                   InStr(SafeStr(GetSheet(SH_RESULTS).Range(RUNINFO_CELL).Value), REF_SET_ID) > 0, _
                                   "run summary does not name " & REF_SET_ID, "illustrative"

        StartCase "run-class-day-count-convention", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_DAYCOUNT), ParamsValueCol(), 360#
        ExpectStatus "VALID"
        ExpectRunClass RUN_REGULATORY

        StartCase "run-class-what-if-alpha", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_ALPHA), ParamsValueCol(), 1.5
        ExpectStatus "VALID"
        ExpectRunClass RUN_WHATIF
        TEST_CaseRunner.ExpectChecksCode "what-if", SEV_WARN, DIAG_RUN_WHATIF, "illustrative"

        StartCase "run-class-what-if-zero-factor", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("EQ_INDEX"), TableCol(NM_SF_TABLE, 4), 0#
        ExpectStatus "VALID"
        ExpectRunClass RUN_WHATIF
        TEST_CaseRunner.ExpectChecksCode "what-if", SEV_WARN, DIAG_RUN_WHATIF, "illustrative"

        StartCase "run-class-what-if-alpha-override", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_ALPHA, 1.2
        AddSwap "T1"
        ExpectStatus "VALID"
        ExpectRunClass RUN_WHATIF
        TEST_CaseRunner.ExpectChecksCode "what-if", SEV_WARN, DIAG_RUN_WHATIF, "illustrative"

        StartCase "fx-reporting-currency-rate-not-one", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("EUR"), TableCol(NM_FX_TABLE, 3), 0.9
        ExpectStop DIAG_FX_REPORTING_RATE

    'FX rates are quoted as the market does (#725): units of the currency per
    '1 unit of the reporting currency, so 10,000 USD at 1.25 USD per EUR is
    '8,000 EUR. The five-year swap's adjusted notional is 44,261.18 for
    '10,000 EUR and 44,261.18 / 1.25 = 35,408.94 for 10,000 USD.
        StartCase "fx-rate-market-quote", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_NCCY, "USD"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("USD"), TableCol(NM_FX_TABLE, 3), 1.25
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "adjusted-notional", "T1", "adjusted_notional", "35408.9431456818", _
                                     "0.000001", "0", "illustrative"

    'The rate the old convention gave for the same market, 0.80 EUR per USD,
    'is read now as 0.80 USD per EUR (#725): the same 10,000 USD becomes
    '12,500 EUR, and the adjusted notional 44,261.18 / 0.80 = 55,326.47, not
    '35,408.94. A rate kept from before #725 is a wrong input, not a
    'rounding: tools/test_fx_quote.py derives both values.
        StartCase "fx-rate-old-convention-value", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_NCCY, "USD"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("USD"), TableCol(NM_FX_TABLE, 3), 0.8
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "adjusted-notional", "T1", "adjusted_notional", "55326.4736651278", _
                                     "0.000001", "0", "illustrative"

    'A netting set in four currencies under the market quote (#725): a USD
    'swap with its MtM in USD, a EUR swap with its MtM in GBP, and a EUR/JPY
    'forward with its notional in JPY, at 1.25 USD, 160 JPY and 0.85 GBP per
    'EUR. Every amount is divided by its rate: MtM 500 USD + -300 GBP is
    '47.06 EUR, the forward 10,000 EUR. tools/test_fx_quote.py derives every
    'expected value independently of the engine.
        StartCase "fx-rate-multi-currency", "N"
        TEST_CaseRunner.AddTrade "T1", "IR", "", "USD", "Linear", "Long", "", "Standard", "", _
                                 "10000", "500", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_NCCY, "USD"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MCCY, "USD"
        TEST_CaseRunner.AddTrade "T2", "IR", "", "EUR", "Linear", "Long", "", "Standard", "", _
                                 "20000", "-300", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_NCCY, "EUR"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_MCCY, "GBP"
        TEST_CaseRunner.AddTrade "T3", "FX", "", "EUR/JPY", "Linear", "Long", "", "Standard", "", _
                                 "1600000", "0", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""
        TEST_CaseRunner.SetInputCell SH_TRADES, 3, TR_NCCY, "JPY"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("USD"), TableCol(NM_FX_TABLE, 3), 1.25
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("JPY"), TableCol(NM_FX_TABLE, 3), 160
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow("GBP"), TableCol(NM_FX_TABLE, 3), 0.85
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "adjusted-notional", "T1", "adjusted_notional", "35408.9431456818", _
                                     "0.000001", "0", "illustrative"
        TEST_CaseRunner.ExpectNumber "fx-adjusted-notional", "T3", "adjusted_notional", "10000", _
                                     "0.000001", "0", "illustrative"
        TEST_CaseRunner.ExpectNumber "replacement-cost", "", "replacement_cost", "47.0588235294118", _
                                     "0.000001", "0", "illustrative"
        TEST_CaseRunner.ExpectNumber "ir-add-on", "", "add_on.interest_rate", "619.656505049432", _
                                     "0.000001", "0", "illustrative"
        TEST_CaseRunner.ExpectNumber "fx-add-on", "", "add_on.foreign_exchange", "400", _
                                     "0.000001", "0", "illustrative"
        TEST_CaseRunner.ExpectNumber "exposure-value", "", "exposure_value", "1493.40146001038", _
                                     "0.000001", "0", "illustrative"

    'Reporting currency format (#147): three letters A to Z, case and
    'surrounding spaces ignored. Written by VBA, so the worksheet validation
    'does not stop them; the format is checked, not ISO membership.
        StartReportingCcyCase "reporting-currency-digit", "E1R"
        ExpectStop DIAG_PRM_CURRENCY

        StartReportingCcyCase "reporting-currency-punctuation", "EU-"
        ExpectStop DIAG_PRM_CURRENCY

        StartReportingCcyCase "reporting-currency-four-letters", "EURO"
        ExpectStop DIAG_PRM_CURRENCY

        StartReportingCcyCase "reporting-currency-two-letters", "EU"
        ExpectStop DIAG_PRM_CURRENCY

        StartReportingCcyCase "reporting-currency-blank", ""
        ExpectStop DIAG_PRM_CURRENCY_MISSING

        StartReportingCcyCase "reporting-currency-lower-case", " eur "
        ExpectStatus "VALID"

    'Economic trades and legs (#38). Legs sharing an Economic trade ID form
    'one economic trade; exactly one leg, the MtM leg, carries its MtM and
    'every other leg holds 0. Legs in different asset classes map one
    'transaction to several risk categories [CRE52.28; CRR Art. 277(3)];
    'legs in one asset class must be options [CRE52.42-43; CRR Art.
    '274(6)]. Worked example, illustrative: an equity forward with an FX
    'driver, L1 EQ single name 10,000 with the MtM 30, L2 EUR/USD 10,000
    'with MtM 0. Add-ons 32% x 10,000 = 3,200 and 4% x 10,000 = 400, RC =
    '30, multiplier 1, EAD = 1.4 x (30 + 3,600) = 5,082. Entered as two
    'trades each with MtM 30, V would be 60 and EAD 5,124.
        StartCase "legs-two-risk-categories", "N"
        AddEquityForward "L1", "30"
        AddFxForward "L2", "0"
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "N"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "replacement-cost", "", "replacement_cost", "30", "0.000001", "0.000000001", _
                                     "illustrative"
        TEST_CaseRunner.ExpectNumber "add-on-equity", "", "add_on.equity", "3200", "0.000001", "0.000000001", _
                                     "illustrative"
        TEST_CaseRunner.ExpectNumber "add-on-fx", "", "add_on.foreign_exchange", "400", "0.000001", _
                                     "0.000000001", "illustrative"
        TEST_CaseRunner.ExpectNumber "exposure-value", "", "exposure_value", "5082", "0.000001", "0.000000001", _
                                     "illustrative"
        TEST_CaseRunner.ExpectTrue "counts", CORE_Engine.EconomicTradesRead = 1 And CORE_Engine.TradesRead = 2 _
                                   And CORE_Engine.EconomicTradesUsed = 1 And CORE_Engine.TradesUsed = 2, _
                                   "economic trades " & CORE_Engine.EconomicTradesUsed & " of " & _
                                   CORE_Engine.EconomicTradesRead & ", legs " & CORE_Engine.TradesUsed & " of " & _
                                   CORE_Engine.TradesRead, "illustrative"

        StartCase "legs-two-mtm-legs", "N"
        AddEquityForward "L1", "30"
        AddFxForward "L2", "0"
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "Y"
        ExpectStatus "INCOMPLETE: 2 of 2 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "two-mtm-legs", SEV_ERROR, DIAG_ECON_MTM_COUNT, "illustrative"

        StartCase "legs-repeated-mtm", "N"
        AddEquityForward "L1", "30"
        AddFxForward "L2", "30"
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "N"
        ExpectStatus "INCOMPLETE: 2 of 2 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "repeated-mtm", SEV_ERROR, DIAG_ECON_MTM_VALUE, "illustrative"

        StartCase "legs-no-mtm-leg", "N"
        AddEquityForward "L1", "30"
        AddFxForward "L2", "0"
        SetLeg 1, "E1", "N"
        SetLeg 2, "E1", "N"
        ExpectStatus "INCOMPLETE: 2 of 2 trade(s) rejected"

        StartCase "legs-different-netting-sets", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_ID, "NS2"
        AddEquityForward "L1", "30"
        AddFxForward "L2", "0"
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "N"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_NS, "NS2"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "netting-sets", SEV_ERROR, DIAG_ECON_NETTING_SET, "illustrative"

        StartCase "legs-linear-product-split", "N"
        AddSwap "L1"
        AddSwap "L2"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_MTM, 0#
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "N"
        ExpectStatus "INCOMPLETE: 2 of 2 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "linear-split", SEV_ERROR, DIAG_ECON_ASSET_CLASS, "illustrative"

        StartCase "legs-option-structure", "N"
        AddEquityCall "L1", "Long", "100", "30"
        AddEquityCall "L2", "Short", "110", "0"
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "N"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectTrue "counts", CORE_Engine.EconomicTradesRead = 1 And CORE_Engine.TradesRead = 2, _
                                   "economic trades " & CORE_Engine.EconomicTradesRead & ", legs " & _
                                   CORE_Engine.TradesRead, "illustrative"

        StartCase "legs-whole-trade-flagged-n", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MTMLEG, "N"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

        StartCase "legs-mtm-flag-not-a-code", "N"
        AddSwap "T1"
        SetLeg 1, "E1", "X"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

    'An error value in either column is rejected, not read as blank: as
    'blank, an Economic trade ID error would make a leg a whole trade
    'and an MtM leg error would pass as a non-MtM leg.
        StartCase "legs-economic-id-error", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_ECON, CVErr(xlErrNA)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "economic-id-error", SEV_ERROR, DIAG_ECON_ID, "illustrative"

        StartCase "legs-mtm-flag-error", "N"
        AddEquityForward "L1", "30"
        AddFxForward "L2", "0"
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "N"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_MTMLEG, CVErr(xlErrNA)
        ExpectStatus "INCOMPLETE: 2 of 2 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "mtm-flag-error", SEV_ERROR, DIAG_ECON_MTM_FLAG, "illustrative"

    'Settled-to-market trades (#360). The next reset date must be after the
    'reporting date and not after the maturity as entered; a reset on the
    'maturity date is accepted. Blank or N with a reset date, STM without
    'one, another code and a reset that is not a date are rejected. Lower
    'case stm is read as STM; a daily reset gives M = 1/365, floored at 10
    'business days in the maturity factor: sqrt(10/250) = 0.2.
        StartCase "stm-reset-on-reporting-date", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, "STM", DateSerial(2026, 9, 30)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "reset-on-date", SEV_ERROR, DIAG_TR_RESET_PAST, "illustrative"

        StartCase "stm-reset-before-reporting-date", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, "STM", DateSerial(2026, 9, 29)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

        StartCase "stm-reset-after-maturity", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, "STM", DateSerial(2031, 10, 1)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "reset-after-maturity", SEV_ERROR, DIAG_TR_RESET_MATURITY, "illustrative"

        StartCase "stm-reset-on-maturity", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, "STM", DateSerial(2031, 9, 30)
        ExpectStatus "VALID"

    'With M blank, the reset is compared with the end date that fills it.
        StartCase "stm-reset-after-end-date", "N"
        AddEquityForward "T1", "0"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MAT, Empty
        SetSettlement 1, "STM", DateSerial(2031, 10, 1)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

        StartCase "stm-without-reset", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, "STM", Empty
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "no-reset", SEV_ERROR, DIAG_TR_RESET_MISSING, "illustrative"

        StartCase "settlement-blank-with-reset", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, Empty, DateSerial(2026, 10, 30)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "blank-with-reset", SEV_ERROR, DIAG_TR_RESET_NONSTM, "illustrative"

        StartCase "settlement-n-with-reset", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, ST_NONE, DateSerial(2026, 10, 30)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"

        StartCase "settlement-type-not-a-code", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, "X", Empty
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "not-a-code", SEV_ERROR, DIAG_TR_SETTLEMENT, "illustrative"

        StartCase "settlement-type-error", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, CVErr(xlErrNA), DateSerial(2026, 10, 1)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "type-error", SEV_ERROR, DIAG_TR_TEXT, "illustrative", "Settlement type"

        StartCase "stm-reset-not-a-date", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, "STM", "soon"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "reset-not-a-date", SEV_ERROR, DIAG_TR_DATE, "illustrative", "next reset date"

        StartCase "stm-daily-lower-case", "N"
        AddEquityForward "T1", "0"
        SetSettlement 1, "stm", DateSerial(2026, 10, 1)
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "remaining-maturity", "T1", "remaining_maturity", "0.0027397260273972603", _
                                     "0.000000000001", "0", "illustrative"
        TEST_CaseRunner.ExpectNumber "maturity-factor", "T1", "maturity_factor", "0.2", "0.000000000001", "0", _
                                     "illustrative"

    'A settled trade is unmargined (Basel FAQ to CRE52.31-32): in a margined
    'netting set, whether all its trades are STM (an inconsistent
    'classification) or only some (a mixed set, whose CRE52.74 treatment is
    'not implemented), the netting set is INVALID, and another invalid field
    'is counted after the reason.
        StartMarginedCase "stm-margined-all-crr", "CRR", "N", "1", "N", "N"
        SetSettlement 1, "STM", DateSerial(2026, 10, 1)
        ExpectStatus "INVALID: STM requires unmargined treatment; mixed margined/unmargined netting sets are " & _
                     "not supported"
        TEST_CaseRunner.ExpectChecksCode "margined-stm", SEV_ERROR, DIAG_NS_STM_MARGINED, "illustrative"

        StartMarginedCase "stm-margined-all-bcbs", "BCBS", "N", "1", "N", "N"
        SetSettlement 1, "STM", DateSerial(2026, 10, 1)
        ExpectStatus "INVALID: STM requires unmargined treatment; mixed margined/unmargined netting sets are " & _
                     "not supported"

        StartMarginedCase "stm-margined-mixed", "CRR", "N", "1", "N", "N"
        AddSwap "T2"
        SetSettlement 1, "STM", DateSerial(2026, 10, 1)
        ExpectStatus "INVALID: STM requires unmargined treatment; mixed margined/unmargined netting sets are " & _
                     "not supported"

        StartMarginedCase "stm-margined-other-error", "CRR", "N", "1", "N", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_TH, -1#
        SetSettlement 1, "STM", DateSerial(2026, 10, 1)
        ExpectStatus "INVALID: STM requires unmargined treatment; mixed margined/unmargined netting sets are " & _
                     "not supported; 1 other input error(s)"

    'The legs of one economic trade share its settlement arrangement, blank
    'and N alike; separately contracted trades may differ.
        StartCase "legs-settlement-blank-and-n", "N"
        AddEquityCall "L1", "Long", "100", "30"
        AddEquityCall "L2", "Short", "110", "0"
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "N"
        SetSettlement 2, ST_NONE, Empty
        ExpectStatus "VALID"

        StartCase "legs-settlement-differ", "N"
        AddEquityCall "L1", "Long", "100", "30"
        AddEquityCall "L2", "Short", "110", "0"
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "N"
        SetSettlement 1, "STM", DateSerial(2026, 10, 30)
        ExpectStatus "INCOMPLETE: 2 of 2 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "settlement-differ", SEV_ERROR, DIAG_ECON_SETTLEMENT, "illustrative"

        StartCase "legs-reset-differ", "N"
        AddEquityCall "L1", "Long", "100", "30"
        AddEquityCall "L2", "Short", "110", "0"
        SetLeg 1, "E1", "Y"
        SetLeg 2, "E1", "N"
        SetSettlement 1, "STM", DateSerial(2026, 10, 30)
        SetSettlement 2, "STM", DateSerial(2026, 11, 30)
        ExpectStatus "INCOMPLETE: 2 of 2 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "reset-differ", SEV_ERROR, DIAG_ECON_RESET, "illustrative"

        StartCase "separate-trades-settlement-differ", "N"
        AddEquityForward "T1", "0"
        AddSwap "T2"
        SetSettlement 1, "STM", DateSerial(2026, 10, 1)
        ExpectStatus "VALID"

    'Dates (#40). Text is read as a date only in the ISO form yyyy-mm-dd,
    'whatever the regional settings; 30/09/2031, a serial written as text
    'and an impossible day are rejected. The text dates are written with a
    'leading apostrophe, so that Excel keeps them as text. ISO text gives
    'the same adjusted notional as a date: 10,000 x (1 - exp(-0.05 x
    '1826/365)) / 0.05.
        StartCase "date-text-forms", "N"
        TEST_CaseRunner.ExpectTrue "to-serial", _
            CORE_Util.ToSerial("2031-09-30") = CDbl(DateSerial(2031, 9, 30)) And _
            CORE_Util.ToSerial(" 2031-09-30 ") = CDbl(DateSerial(2031, 9, 30)) And _
            CORE_Util.ToSerial(DateSerial(2031, 9, 30)) = CDbl(DateSerial(2031, 9, 30)) And _
            CORE_Util.ToSerial(47756#) = 47756# And CORE_Util.ToSerial("47756") = -1# And _
            CORE_Util.ToSerial("30/09/2031") = -1# And CORE_Util.ToSerial("09/30/2031") = -1# And _
            CORE_Util.ToSerial("2031-9-30") = -1# And CORE_Util.ToSerial("2031-02-30") = -1# And _
            CORE_Util.ToSerial("30 September 2031") = -1#, _
            "ToSerial read a text date other than yyyy-mm-dd, or misread one", "illustrative"

        StartCase "date-iso-text", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_END, "'2031-09-30"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MAT, "'2031-09-30"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "adjusted-notional", "T1", "adjusted_notional", "44261.1789321023", _
                                     "0.000001", "0.000000001", "illustrative"

        StartCase "date-locale-text", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_END, "'30/09/2031"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_MAT, "'30/09/2031"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "not-a-date", SEV_ERROR, DIAG_TR_DATE, "illustrative", "maturity date"

        StartCase "reporting-date-iso-text", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_ASOF), ParamsValueCol(), "'2026-09-30"
        ExpectStatus "VALID"

        StartCase "reporting-date-locale-text", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_ASOF), ParamsValueCol(), "'30/09/2026"
        ExpectStop DIAG_PRM_ASOF

    'The 1904 date system stops the run; the workbook is set back at once.
        StartCase "date-system-1904", "N"
        AddSwap "T1"
        ExpectStopIn1904 DIAG_LAYOUT_DATE_SYSTEM

    'Dates on the reporting date and the IR maturity buckets (#40, #191).
    'E is the end date in years of 365 days from 2026-09-30: 364 days is
    'under 1 year, 365 days exactly 1 year, 1,825 days exactly 5 years and
    '1,826 days (2031-09-30) over 5 years. Under CRR bucket 1 includes
    'exactly 1 year [Art. 280a(3), Table 2: > 0 and <= 1]; under BCBS it
    'does not [CRE52.57(3): less than one year]. Exactly 5 years is in
    'bucket 2 in both. A trade or option ending on the reporting date is
    'rejected; a start on it is S = 0.
        StartCase "ir-bucket-boundaries-crr", "N"
        AddBucketSwaps
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectText "bucket-364", "B364", "bucket", "<1Y", "illustrative"
        TEST_CaseRunner.ExpectText "bucket-365", "B365", "bucket", "<1Y", "illustrative"
        TEST_CaseRunner.ExpectText "bucket-1825", "B1825", "bucket", "1-5Y", "illustrative"
        TEST_CaseRunner.ExpectText "bucket-1826", "B1826", "bucket", ">5Y", "illustrative"

        StartCase "ir-bucket-boundaries-bcbs", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_REGIME, "BCBS"
        AddBucketSwaps
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectText "bucket-364", "B364", "bucket", "<1Y", "illustrative"
        TEST_CaseRunner.ExpectText "bucket-365", "B365", "bucket", "1-5Y", "illustrative"
        TEST_CaseRunner.ExpectText "bucket-1825", "B1825", "bucket", "1-5Y", "illustrative"
        TEST_CaseRunner.ExpectText "bucket-1826", "B1826", "bucket", ">5Y", "illustrative"

    'The edge changes the add-on, not only the label (#191). A long swap
    'ending at exactly 1 year and a short one ending at 2 years, notional
    '10,000 each, MF 1: D1 = 10,000 x SD(1) = 9,754.12 and D2 = -10,000 x
    'SD(2) = -19,032.52, SD(E) = (1 - exp(-0.05 E)) / 0.05. Under CRR they
    'are in buckets 1 and 2: add-on = 0.5% x sqrt(D1^2 + D2^2 + 1.4 D1 D2)
    '= 70.2631. Under BCBS both are in bucket 2: 0.5% x |D1 + D2| = 46.3920.
        StartCase "ir-bucket-offset-crr", "N"
        AddOffsetSwaps
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "add-on-ir", "", "add_on.interest_rate", "70.2630670897333", _
                                     "0.000001", "0.000000001", "illustrative"

        StartCase "ir-bucket-offset-bcbs", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_REGIME, "BCBS"
        AddOffsetSwaps
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "add-on-ir", "", "add_on.interest_rate", "46.3920064647545", _
                                     "0.000001", "0.000000001", "illustrative"

        StartCase "trade-maturing-on-reporting-date", "N"
        AddSwapTo "T1", VALUATION
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "matured", SEV_ERROR, DIAG_TR_MATURED, "illustrative"

        StartCase "trade-starting-on-reporting-date", "N"
        AddSwap "T1"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_START, DateSerial(2026, 9, 30)
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "adjusted-notional", "T1", "adjusted_notional", "44261.1789321023", _
                                     "0.000001", "0.000000001", "illustrative"

        StartCase "option-expiring-on-reporting-date", "N"
        AddEquityCall "T1", "Long", "100", "30"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_EXPIRY, DateSerial(2026, 9, 30)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "expired", SEV_ERROR, DIAG_TR_EXPIRED, "illustrative"

        StartCase "option-expiry-after-maturity", "N"
        AddEquityCall "T1", "Long", "100", "30"
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_EXPIRY, DateSerial(2028, 9, 30)
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "expiry-after-maturity", SEV_ERROR, DIAG_TR_EXPIRY_MATURITY, "illustrative"

    'Option dates of a swaption (#40): S is the start of the underlying, so
    'an IR option without a start date is rejected instead of taking S = 0.
    'A Bermudan swaption exercisable yearly from 2027-09-30 to 2029-09-30
    'into a swap ending 2036-09-30 takes S = 1 (the earliest exercise date)
    'for the duration and T = 3.0027 (the latest) for the delta
    '[CRE52.42(1)-(2)]: d = 10000 * (exp(-0.05) - exp(-0.05 * 10.0082)) /
    '0.05 = 68989.59, not the 78743.71 that S = 0 would give, and with P =
    'K the delta is N(0.5 * 0.5 * sqrt(3.0027)) = 0.66757.
        StartCase "ir-option-start-required", "N"
        AddSwaption "T1", ""
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "start-required", SEV_ERROR, DIAG_TR_START_REQUIRED, "illustrative"

        StartCase "ir-option-bermudan-dates", "N"
        AddSwaption "T1", "2027-09-30"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "bermudan-duration", "T1", "adjusted_notional", "68989.5945505363", _
                                     "0.000001", "0.000000001", "illustrative"
        TEST_CaseRunner.ExpectNumber "bermudan-delta", "T1", "supervisory_delta", "0.667569030490699", _
                                     "0.000001", "0", "illustrative"

    'Currency pairs (#40): both currencies need an FX rate on Params, and
    'the notional is in one of them. USD/EUR long is EUR/USD short in the
    'EUR/USD hedging set, so it offsets a EUR/USD long of the same
    'notional: FX add-on 0.
        StartCase "fx-pair-unknown-currency", "N"
        AddFxForwardOn "T1", "EUR/XYZ", "Long"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "unknown-currency", SEV_ERROR, DIAG_TR_FX_PAIR_RATE, "illustrative"

        StartCase "fx-notional-outside-pair", "N"
        AddFxForwardOn "T1", "USD/JPY", "Long"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "notional-outside-pair", SEV_ERROR, DIAG_TR_FX_NOTIONAL, "illustrative"

        StartCase "fx-reversed-pair-linear", "N"
        AddFxForwardOn "T1", "EUR/USD", "Long"
        AddFxForwardOn "T2", "USDEUR", "Long"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectText "hedging-set", "T2", "hedging_set", "FX|EUR/USD|STD", "illustrative"
        TEST_CaseRunner.ExpectNumber "delta", "T2", "supervisory_delta", "-1", "0", "0", "illustrative"
        TEST_CaseRunner.ExpectNumber "add-on-fx", "", "add_on.foreign_exchange", "0", "0.000001", "0", _
                                     "illustrative"

    'FX option quote order (#40): an FX option must be entered in market
    'quote order (FX_QUOTE_ORDER), because a call on EUR/USD and the put on
    'USD/EUR give different deltas (CRE52.59 FAQ1). A one-year EUR/USD call
    'at the money has delta N(0.5 * 0.15) = 0.529893. A USD/JPY call, in
    'market order but not in alphabetical order, sits in the JPY/USD
    'hedging set with its delta reversed: -N((ln(148.5 / 150) + 0.5 *
    '0.15^2) / 0.15) = -0.503191.
        StartCase "fx-option-reversed-pair", "N"
        AddFxOption "T1", "USD/EUR", "1.1", "1.1", "EUR"
        ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
        TEST_CaseRunner.ExpectChecksCode "quote-order", SEV_ERROR, DIAG_TR_FX_QUOTE, "illustrative"

        StartCase "fx-option-market-order", "N"
        AddFxOption "T1", "EUR/USD", "1.1", "1.1", "EUR"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "delta", "T1", "supervisory_delta", "0.529892644052895", _
                                     "0.000001", "0", "illustrative"

        StartCase "fx-option-market-order-not-alphabetical", "N"
        AddFxOption "T1", "USD/JPY", "148.5", "150", "USD"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectText "hedging-set", "T1", "hedging_set", "FX|JPY/USD|STD", "illustrative"
        TEST_CaseRunner.ExpectNumber "delta", "T1", "supervisory_delta", "-0.503190610987961", _
                                     "0.000001", "0", "illustrative"

    'An Excel error value, such as #N/A from a broken lookup, in an optional
    'text field is an input error, not a blank that takes the field's
    'default (#194): Instrument would become Linear, Nature Standard, the
    'notional currency the reporting currency, the MtM currency the
    'notional currency, and a netting-set or Params regime the default.
        TextFields = Array(TR_INSTR, "Instrument", TR_NATURE, "Nature", TR_SUB, "Sub-class", _
                       TR_LABEL, "Hedging-set label", TR_NCCY, "Notional currency", TR_MCCY, "MtM currency")
        For f = LBound(TextFields) To UBound(TextFields) Step 2
            StartCase "text-error-" & LCase$(Replace(CStr(TextFields(f + 1)), " ", "-")), "N"
            AddSwap "T1"
            TEST_CaseRunner.SetInputCell SH_TRADES, 1, CLng(TextFields(f)), CVErr(xlErrNA)
            ExpectStatus "INCOMPLETE: 1 of 1 trade(s) rejected"
            TEST_CaseRunner.ExpectChecksCode "error-value", SEV_ERROR, DIAG_TR_TEXT, "illustrative", CStr(TextFields(f + 1))
        Next f

        StartCase "text-error-netting-set-regime", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_REGIME, CVErr(xlErrNA)
        AddSwap "T1"
        ExpectStatus "INVALID: 1 input error(s)"
        TEST_CaseRunner.ExpectChecksCode "error-value", SEV_ERROR, DIAG_NS_REGIME, "illustrative"

        StartCase "text-error-params-regime", "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_REGIME), ParamsValueCol(), CVErr(xlErrNA)
        ExpectStop DIAG_PRM_REGIME

    'Number formats do not change what is read (#196): with a Currency
    'format, Range.Value rounds to four decimals. A one-year single-name
    'equity call, price 0.012345, strike 0.0123, volatility 120%, has delta
    'N(d1) = 0.72676 with d1 = (ln(P/K) + 0.5 x 1.2^2) / 1.2; read as
    '0.0123 the price would give 0.72575. General, Currency and Accounting
    'must all give 0.72676. The Currency and Accounting cases also check
    'that Range.Value returns the VBA Currency type for the formatted cell,
    'so that each is a format that would have rounded the input. The cell
    'formats are put back at the end of each case.
        StartCase "number-format-general", "N"
        AddSmallOption
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "delta", "T1", "supervisory_delta", "0.726760030216713", _
                                     "0.000001", "0", "illustrative"

        StartCase "number-format-currency", "N"
        AddSmallOption
        PatchedRow = TableFirstRow(SH_TRADES)
        SavedFormat = TableCell(GetSheet(SH_TRADES), PatchedRow, TR_PRICE).NumberFormat
        TableCell(GetSheet(SH_TRADES), PatchedRow, TR_PRICE).NumberFormat = "$#,##0.00"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "delta", "T1", "supervisory_delta", "0.726760030216713", _
                                     "0.000001", "0", "illustrative"
        TEST_CaseRunner.ExpectTrue "value-type", _
                                   VarType(TableCell(GetSheet(SH_TRADES), PatchedRow, TR_PRICE).Value) = vbCurrency, _
                                   "the Currency format did not make Range.Value return Currency", "illustrative"
        TableCell(GetSheet(SH_TRADES), PatchedRow, TR_PRICE).NumberFormat = SavedFormat

        StartCase "number-format-accounting", "N"
        AddSmallOption
        PatchedRow = TableFirstRow(SH_TRADES)
        SavedFormat = TableCell(GetSheet(SH_TRADES), PatchedRow, TR_PRICE).NumberFormat
        TableCell(GetSheet(SH_TRADES), PatchedRow, TR_PRICE).NumberFormat = "_($* #,##0.00_);_($* (#,##0.00);_($* ""-""??_);_(@_)"
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "delta", "T1", "supervisory_delta", "0.726760030216713", _
                                     "0.000001", "0", "illustrative"
        TEST_CaseRunner.ExpectTrue "value-type", _
                                   VarType(TableCell(GetSheet(SH_TRADES), PatchedRow, TR_PRICE).Value) = vbCurrency, _
                                   "the Accounting format did not make Range.Value return Currency", "illustrative"
        TableCell(GetSheet(SH_TRADES), PatchedRow, TR_PRICE).NumberFormat = SavedFormat

    'Totals per regime (#198): one TOTAL row for each regime with netting
    'sets, CRR first, after the netting-set rows; each sums the regime's
    'VALID netting sets and says how many it covers and how many were
    'withheld. NS1 (CRR) and NS2 (BCBS) hold one swap each; NS3 (CRR) holds
    'a swap without MtM, so its EAD is withheld.
        StartCase "totals-per-regime", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_ID, "NS2"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_REGIME, "BCBS"
        TEST_CaseRunner.SetInputCell SH_NS, 3, NS_ID, "NS3"
        TEST_CaseRunner.SetInputCell SH_NS, 3, NS_REGIME, "CRR"
        AddSwap "T1"
        AddSwap "T2"
        AddSwap "T3"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_NS, "NS2"
        TEST_CaseRunner.SetInputCell SH_TRADES, 3, TR_NS, "NS3"
        TEST_CaseRunner.SetInputCell SH_TRADES, 3, TR_MTM, Empty
        TEST_CaseRunner.RunCase
        ExpectTotal RG_CRR, "1 of 2 netting set(s) VALID; 1 withheld", "NS1"
        ExpectTotal RG_BCBS, "1 of 1 netting set(s) VALID; 0 withheld", "NS2"
        TEST_CaseRunner.ExpectTrue "totals-last", ResultsRow("TOTAL CRR") = ResultsRow("NS3") + 1 And _
                                   ResultsRow("TOTAL BCBS") = ResultsRow("TOTAL CRR") + 1 And _
                                   ResultsRow("TOTAL") = 0, _
                                   "the TOTAL rows are not TOTAL CRR then TOTAL BCBS after the netting sets", _
                                   "illustrative"

        StartCase "totals-single-regime", "N"
        AddSwap "T1"
        TEST_CaseRunner.RunCase
        ExpectTotal RG_CRR, "1 of 1 netting set(s) VALID; 0 withheld", "NS1"
        TEST_CaseRunner.ExpectTrue "one-total", ResultsRow("TOTAL BCBS") = 0 And ResultsRow("TOTAL") = 0, _
                                   "a TOTAL row other than TOTAL CRR was written", "illustrative"

    'A netting set may not take the label of a TOTAL row: its row is
    'ignored with an error, and TOTAL CRR still covers NS1 alone.
        StartCase "netting-set-reserved-id", "N"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_ID, "total crr"
        TEST_CaseRunner.SetInputCell SH_NS, 2, NS_REGIME, "CRR"
        AddSwap "T1"
        TEST_CaseRunner.RunCase
        TEST_CaseRunner.ExpectChecksCode "reserved-id", SEV_ERROR, DIAG_NS_ID_RESERVED, "illustrative"
        ExpectTotal RG_CRR, "1 of 1 netting set(s) VALID; 0 withheld", "NS1"

        TEST_CaseRunner.EndSuite ""
        Exit Sub

Failed:
        FailureText = "unexpected error " & Err.Number & ": " & Err.Description
        RestoreCounterparties
        TEST_CaseRunner.EndSuite FailureText

End Sub


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub StartCase( _
    ByVal CaseId As String, _
    ByVal FlagValue As String)
'
'==============================================================================
'                                  StartCase
'------------------------------------------------------------------------------
' PURPOSE
'   Start a CRR case with one unmargined netting set NS1. FlagValue is
'   written to the margined, clearing-role, large-or-illiquid and disputes
'   fields: "N", or "" to leave them blank.
'
' INPUTS
'   CaseId: the case ID; the log prints it behind "input-", which
'   tools/check_excel_evidence.py reads from the BeginCase line below.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.BeginCase "input-" & CaseId, "CRR", VALUATION, "EUR"
        TEST_CaseRunner.AddNettingSet "NS1", FlagValue, FlagValue, "", FlagValue, FlagValue, "", _
                                 "0", "0", "0", "0", ""

End Sub


Private Sub StartMarginedCase( _
    ByVal CaseId As String, _
    ByVal RegimeCode As String, _
    ByVal RoleCode As String, _
    ByVal RemarginDays As String, _
    ByVal LargeFlag As String, _
    ByVal DisputesFlag As String)
'
'==============================================================================
'                              StartMarginedCase
'------------------------------------------------------------------------------
' PURPOSE
'   Start a case with one margined netting set NS1, without collateral,
'   threshold or MTA, in RegimeCode, with the clearing role, remargining
'   frequency and large-or-illiquid and disputes flags given, and add a
'   swap.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.BeginCase "input-" & CaseId, RegimeCode, VALUATION, "EUR"
        TEST_CaseRunner.AddNettingSet "NS1", "Y", RoleCode, RemarginDays, LargeFlag, DisputesFlag, "", _
                                 "0", "0", "0", "0", ""
        AddSwap "T1"

End Sub


Private Sub ExpectMPOR( _
    ByVal ExpectedDays As Long)
'
'==============================================================================
'                                  ExpectMPOR
'------------------------------------------------------------------------------
' PURPOSE
'   Run the case and check that the netting set is VALID with the expected
'   MPOR in business days.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        ExpectStatus "VALID"
        TEST_CaseRunner.ExpectNumber "mpor", "", "margin_period_of_risk", CStr(ExpectedDays), "0", "0", _
                                     "illustrative"

End Sub


Private Sub AddSwap( _
    ByVal TradeId As String)
'
'==============================================================================
'                                   AddSwap
'------------------------------------------------------------------------------
' PURPOSE
'   Add a valid five-year EUR interest-rate swap to NS1.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        AddSwapTo TradeId, "2031-09-30"

End Sub


Private Sub AddSwapTo( _
    ByVal TradeId As String, _
    ByVal EndDate As String)
'
'==============================================================================
'                                  AddSwapTo
'------------------------------------------------------------------------------
' PURPOSE
'   Add a EUR interest-rate swap to NS1 with no start date (S = 0), ending
'   on EndDate (yyyy-mm-dd), which is also its maturity (#40).
'
' UPDATED
'   2026-10-21
'==============================================================================
'
        TEST_CaseRunner.AddTrade TradeId, "IR", "", "EUR", "Linear", "Long", "", "Standard", "", _
                            "10000", "30", "", EndDate, EndDate, "", "", "", "", "", ""

End Sub


Private Sub ExpectRunClass( _
    ByVal ExpectedClass As String)
'
'==============================================================================
'                                ExpectRunClass
'------------------------------------------------------------------------------
' PURPOSE
'   Check the class of the case's run: RUN_REGULATORY or RUN_WHATIF (#41).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.ExpectTrue "run-class", CORE_Engine.RunClass = ExpectedClass, _
                                   "run class " & CORE_Engine.RunClass & ", expected " & ExpectedClass, "illustrative"

End Sub


Private Sub StartReportingCcyCase( _
    ByVal CaseId As String, _
    ByVal CurrencyCode As String)
'
'==============================================================================
'                            StartReportingCcyCase
'------------------------------------------------------------------------------
' PURPOSE
'   Start a CRR case with one swap and the reporting currency written as
'   CurrencyCode, bypassing the worksheet validation.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        StartCase CaseId, "N"
        AddSwap "T1"
        TEST_CaseRunner.PatchCell SH_PARAMS, ParamsRow(PRM_REPCCY), ParamsValueCol(), CurrencyCode

End Sub


Private Sub ExpectStop( _
    ByVal DiagnosticCode As String)
'
'==============================================================================
'                                  ExpectStop
'------------------------------------------------------------------------------
' PURPOSE
'   Run the case and check that the run stopped with an ERROR on Checks
'   with DiagnosticCode.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.RunCaseExpectingStop "stop", DiagnosticCode, "illustrative"

End Sub


Private Function ParamsRow( _
    ByVal ParamsKey As String) _
    As Long
'
'==============================================================================
'                                  ParamsRow
'------------------------------------------------------------------------------
' PURPOSE
'   Return the Params row that holds ParamsKey: a parameter code in the code
'   column, a supervisory-factor key or a currency in its table's first
'   column, as the workbook names locate them.
'
' ERROR POLICY
'   Raises ERR_TEST_SETUP when the key is not on Params, so that a changed
'   template fails the suite instead of patching the wrong row.
'
' UPDATED
'   2026-10-11
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FoundRow        As Long       'Row found; 0 when absent
    Dim SearchColumns   As Variant    'Columns searched, as table columns
    Dim i               As Long       'Index into SearchColumns

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
        SearchColumns = Array(ParamsCodeCol(), TableCol(NM_SF_TABLE, 1), TableCol(NM_FX_TABLE, 1))
        For i = LBound(SearchColumns) To UBound(SearchColumns)
            FoundRow = FindHeaderRow(GetSheet(SH_PARAMS), CLng(SearchColumns(i)), ParamsKey)
            If FoundRow > 0 Then
                Exit For
            End If
        Next i
        If FoundRow = 0 Then
            Err.Raise ERR_TEST_SETUP, "TEST_InputValidation.ParamsRow", "'" & ParamsKey & "' not found on Params."
        End If
        ParamsRow = FoundRow

End Function


Private Function ParamsValue( _
    ByVal ParamsKey As String, _
    ByVal ColumnNumber As Long) _
    As Variant
'
'==============================================================================
'                                 ParamsValue
'------------------------------------------------------------------------------
' PURPOSE
'   Return a value from the Params row that holds ParamsKey (see
'   ParamsRow), at table column ColumnNumber.
'
' UPDATED
'   2026-10-11
'==============================================================================
'
        ParamsValue = TableCell(GetSheet(SH_PARAMS), ParamsRow(ParamsKey), ColumnNumber).Value

End Function


Private Sub AddParamRow( _
    ByVal ParamCode As String, _
    ByVal NewValue As Variant)
'
'==============================================================================
'                                 AddParamRow
'------------------------------------------------------------------------------
' PURPOSE
'   Add a second Params row for a parameter in the blank row directly below
'   the parameter list (LimitEscalation is the last), where a user would
'   add one. A separate case covers a parameter row below the FX table.
'
' ERROR POLICY
'   Raises ERR_TEST_SETUP when that row is not blank, so that a changed
'   template fails the suite instead of overwriting a row.
'
' UPDATED
'   2026-12-01
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim NewRow   As Long    'The new row

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
        NewRow = ParamsRow(PRM_LIM_ESCAL) + 1   'The row below the last parameter
        If Not IsBlankCell(TableCell(GetSheet(SH_PARAMS), NewRow, ParamsCodeCol()).Value) Or _
           Not IsBlankCell(TableCell(GetSheet(SH_PARAMS), NewRow, ParamsValueCol()).Value) Then
            Err.Raise ERR_TEST_SETUP, "TEST_InputValidation.AddParamRow", "Params row " & NewRow & " is not blank."
        End If
        TEST_CaseRunner.PatchCell SH_PARAMS, NewRow, ParamsCodeCol(), ParamCode
        TEST_CaseRunner.PatchCell SH_PARAMS, NewRow, ParamsValueCol(), NewValue

End Sub


Private Sub ClearParamsRow( _
    ByVal RowNumber As Long, _
    ByVal FirstColumn As Long, _
    ByVal ColumnCount As Long)
'
'==============================================================================
'                                ClearParamsRow
'------------------------------------------------------------------------------
' PURPOSE
'   Blank ColumnCount table columns from FirstColumn of one Params row, as
'   if a blank row had been inserted in a table there. Restored with the
'   case's other patches.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim c   As Long    'Column being cleared

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
        For c = FirstColumn To FirstColumn + ColumnCount - 1
            TEST_CaseRunner.PatchCell SH_PARAMS, RowNumber, c, Empty
        Next c

End Sub


Private Function TableCol( _
    ByVal NameText As String, _
    ByVal ColumnIndex As Long) _
    As Long
'
'==============================================================================
'                                   TableCol
'------------------------------------------------------------------------------
' PURPOSE
'   Return the table column of column ColumnIndex of a Params lookup
'   table, counted from the top-left cell of its workbook name (1 for the
'   keys).
'
' UPDATED
'   2026-10-11
'==============================================================================
'
        TableCol = NamedTableCol(NameText) + ColumnIndex - 1

End Function


Private Sub AddEquityForward( _
    ByVal TradeId As String, _
    ByVal MarketValue As String)
'
'==============================================================================
'                               AddEquityForward
'------------------------------------------------------------------------------
' PURPOSE
'   Add a five-year single-name equity forward, long, notional 10,000, to
'   NS1 (#38).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.AddTrade TradeId, "EQ", "SINGLE", "ACME", "Linear", "Long", "", "Standard", "", _
                                 "10000", MarketValue, "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""

End Sub


Private Sub AddFxForward( _
    ByVal TradeId As String, _
    ByVal MarketValue As String)
'
'==============================================================================
'                                AddFxForward
'------------------------------------------------------------------------------
' PURPOSE
'   Add a five-year EUR/USD forward, long, notional 10,000, to NS1 (#38).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.AddTrade TradeId, "FX", "", "EUR/USD", "Linear", "Long", "", "Standard", "", _
                                 "10000", MarketValue, "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""

End Sub


Private Sub AddBucketSwaps()
'
'==============================================================================
'                                AddBucketSwaps
'------------------------------------------------------------------------------
' PURPOSE
'   Add four EUR swaps to NS1 ending 364, 365, 1,825 and 1,826 days after
'   the reporting date, at the IR maturity-bucket edges (#40, #191).
'
' UPDATED
'   2026-10-13
'==============================================================================
'
        AddSwapTo "B364", "2027-09-29"
        AddSwapTo "B365", "2027-09-30"
        AddSwapTo "B1825", "2031-09-29"
        AddSwapTo "B1826", "2031-09-30"

End Sub


Private Sub AddOffsetSwaps()
'
'==============================================================================
'                                AddOffsetSwaps
'------------------------------------------------------------------------------
' PURPOSE
'   Add to NS1 a long EUR swap ending exactly 1 year after the reporting
'   date and a short one ending 2 years after it (730 days), notional
'   10,000 each (#191).
'
' UPDATED
'   2026-10-13
'==============================================================================
'
        AddSwapTo "L365", "2027-09-30"
        AddSwapTo "S730", "2028-09-29"
        TEST_CaseRunner.SetInputCell SH_TRADES, 2, TR_DIR, "Short"

End Sub


Private Sub AddSmallOption()
'
'==============================================================================
'                                AddSmallOption
'------------------------------------------------------------------------------
' PURPOSE
'   Add to NS1 a bought one-year single-name equity call, notional 10,000,
'   underlying price 0.012345 and strike 0.0123, values with more than
'   four decimals (#196).
'
' UPDATED
'   2026-10-13
'==============================================================================
'
        TEST_CaseRunner.AddTrade "T1", "EQ", "SINGLE", "ACME", "Option", "Long", "Call", "Standard", "", _
                                 "10000", "0", "", "2027-09-30", "2027-09-30", "2027-09-30", "0.012345", _
                                 "0.0123", "", "", ""

End Sub


Private Sub AddSwaption( _
    ByVal TradeId As String, _
    ByVal StartDate As String)
'
'==============================================================================
'                                 AddSwaption
'------------------------------------------------------------------------------
' PURPOSE
'   Add a bought EUR payer swaption on 10,000, struck at the money (P = K
'   = 5%), with its latest exercise date on 2029-09-30 and the underlying
'   swap ending on 2036-09-30; StartDate is the start of the underlying,
'   "" for none (#40).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.AddTrade TradeId, "IR", "", "EUR", "Option", "Long", "Call", "Standard", "", _
                                 "10000", "0", StartDate, "2036-09-30", "2036-09-30", "2029-09-30", "0.05", _
                                 "0.05", "", "", ""

End Sub


Private Sub AddFxOption( _
    ByVal TradeId As String, _
    ByVal Pair As String, _
    ByVal Price As String, _
    ByVal Strike As String, _
    ByVal NotionalCurrency As String)
'
'==============================================================================
'                                 AddFxOption
'------------------------------------------------------------------------------
' PURPOSE
'   Add a bought FX call on 10,000 of NotionalCurrency on Pair as given,
'   expiring and maturing on 2027-09-30, one year after the valuation
'   date (#40). The notional currency is written on Trades row 1, so the
'   option must be the case's first trade.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.AddTrade TradeId, "FX", "", Pair, "Option", "Long", "Call", "Standard", "", _
                                 "10000", "0", "", "", "2027-09-30", "2027-09-30", Price, Strike, "", "", ""
        TEST_CaseRunner.SetInputCell SH_TRADES, 1, TR_NCCY, NotionalCurrency

End Sub


Private Sub AddFxForwardOn( _
    ByVal TradeId As String, _
    ByVal Pair As String, _
    ByVal Direction As String)
'
'==============================================================================
'                                AddFxForwardOn
'------------------------------------------------------------------------------
' PURPOSE
'   Add a five-year FX forward on Pair as written, notional 10,000 in the
'   case currency (EUR), MtM 0, to NS1 (#40).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.AddTrade TradeId, "FX", "", Pair, "Linear", Direction, "", "Standard", "", _
                                 "10000", "0", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""

End Sub


Private Sub AddEquityCall( _
    ByVal TradeId As String, _
    ByVal Direction As String, _
    ByVal StrikePrice As String, _
    ByVal MarketValue As String)
'
'==============================================================================
'                                AddEquityCall
'------------------------------------------------------------------------------
' PURPOSE
'   Add a one-year single-name equity call, notional 10,000, underlying
'   price 100, to NS1: two of them with different strikes make a call
'   spread (#38).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.AddTrade TradeId, "EQ", "SINGLE", "ACME", "Option", Direction, "Call", "Standard", "", _
                                 "10000", MarketValue, "", "2027-09-30", "2027-09-30", "2027-09-30", "100", _
                                 StrikePrice, "", "", ""

End Sub


Private Sub SetLeg( _
    ByVal DataRow As Long, _
    ByVal EconomicTradeId As String, _
    ByVal MtmLegFlag As String)
'
'==============================================================================
'                                    SetLeg
'------------------------------------------------------------------------------
' PURPOSE
'   Make a trade row a leg: its Economic trade ID and its MtM leg flag (#38).
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.SetInputCell SH_TRADES, DataRow, TR_ECON, EconomicTradeId
        TEST_CaseRunner.SetInputCell SH_TRADES, DataRow, TR_MTMLEG, MtmLegFlag

End Sub


Private Sub SetCcp( _
    ByVal QccpFlag As String, _
    ByVal RetainedVmFlag As String)
'
'==============================================================================
'                                    SetCcp
'------------------------------------------------------------------------------
' PURPOSE
'   Write NS1's QCCP and CCP-retains-VM flags (#112); empty leaves a cell
'   blank.
'
' UPDATED
'   2026-10-22
'==============================================================================
'
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_QCCP, IIf(Len(QccpFlag) = 0, Empty, QccpFlag)
        TEST_CaseRunner.SetInputCell SH_NS, 1, NS_RETAINVM, IIf(Len(RetainedVmFlag) = 0, Empty, RetainedVmFlag)

End Sub


Private Sub SetSettlement( _
    ByVal DataRow As Long, _
    ByVal SettlementType As Variant, _
    ByVal NextResetDate As Variant)
'
'==============================================================================
'                                SetSettlement
'------------------------------------------------------------------------------
' PURPOSE
'   Write a trade row's settlement type and next reset date (#360). Empty
'   leaves a cell blank; a date is passed as a Date, so that Excel does not
'   read text in the regional format.
'
' UPDATED
'   2026-10-20
'==============================================================================
'
        TEST_CaseRunner.SetInputCell SH_TRADES, DataRow, TR_SETTLE, SettlementType
        TEST_CaseRunner.SetInputCell SH_TRADES, DataRow, TR_RESET, NextResetDate

End Sub


Private Sub AddCredit( _
    ByVal TradeId As String, _
    ByVal SubClass As String, _
    ByVal ReferenceName As String)
'
'==============================================================================
'                                  AddCredit
'------------------------------------------------------------------------------
' PURPOSE
'   Add a five-year single-name credit default swap, protection bought, to
'   NS1.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.AddTrade TradeId, "CR", SubClass, ReferenceName, "Linear", "Long", "", "Standard", "", _
                                 "10000", "0", "", "2031-09-30", "2031-09-30", "", "", "", "", "", ""

End Sub


Private Sub ExpectStopIn1904( _
    ByVal DiagnosticCode As String)
'
'==============================================================================
'                               ExpectStopIn1904
'------------------------------------------------------------------------------
' PURPOSE
'   Set the workbook to the 1904 date system, run the case expecting it to
'   stop with DiagnosticCode, and set the workbook back to the 1900 system
'   (#40). The case's dates shift by 1,462 days while the setting is on;
'   they return when it is cleared.
'
' ERROR POLICY
'   The setting is cleared before any error is raised again, so that a
'   failure cannot leave the workbook in the 1904 system.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ErrorNumber   As Long      'Error raised while the setting was on
    Dim ErrorText     As String    'Its description

'------------------------------------------------------------------------------
' RUN IN THE 1904 SYSTEM
'------------------------------------------------------------------------------
        If ThisWorkbook.Date1904 Then
            Err.Raise ERR_TEST_SETUP, "TEST_InputValidation.ExpectStopIn1904", _
                      "The workbook already uses the 1904 date system."
        End If
        ThisWorkbook.Date1904 = True
        On Error Resume Next
        ExpectStop DiagnosticCode
        ErrorNumber = Err.Number
        ErrorText = Err.Description
        On Error GoTo 0
        ThisWorkbook.Date1904 = False
        If ErrorNumber <> 0 Then
            Err.Raise ErrorNumber, "TEST_InputValidation.ExpectStopIn1904", ErrorText
        End If

End Sub


Private Function ResultsRow( _
    ByVal FirstColumnText As String) _
    As Long
'
'==============================================================================
'                                  ResultsRow
'------------------------------------------------------------------------------
' PURPOSE
'   Find a Results row by the exact text of its first column: a netting
'   set's ID or a TOTAL row's label (#198).
'
' RETURNS
'   The sheet row; 0 when no row has that label.
'
' UPDATED
'   2026-10-13
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ResultsSheet   As Worksheet    'Results sheet
    Dim r              As Long         'Row being read

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
        Set ResultsSheet = GetSheet(SH_RESULTS)
        r = OutputFirstRow(SH_RESULTS)
        Do While Not IsBlankCell(TableCell(ResultsSheet, r, 1).Value)
            If SafeStr(TableCell(ResultsSheet, r, 1).Value) = FirstColumnText Then
                ResultsRow = r
                Exit Function
            End If
            r = r + 1
        Loop

End Function


Private Sub ExpectTotal( _
    ByVal RegimeCode As String, _
    ByVal StatusText As String, _
    ByVal ExpectedNettingSet As String)
'
'==============================================================================
'                                 ExpectTotal
'------------------------------------------------------------------------------
' PURPOSE
'   Check the TOTAL row of a regime (#198): it exists, its status is
'   StatusText, its EAD (column 22) equals the EAD of the regime's one
'   VALID netting set ExpectedNettingSet, and CORE_Engine.TotalEAD reports
'   the same figure.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ResultsSheet    As Worksheet    'Results sheet
    Dim TotalRow        As Long         'Row of the TOTAL row
    Dim NettingSetRow   As Long         'Row of the netting set
    Dim AllHold         As Boolean      'All conditions hold
    Dim Detail          As String       'Diagnostic

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        Set ResultsSheet = GetSheet(SH_RESULTS)
        TotalRow = ResultsRow("TOTAL " & RegimeCode)
        NettingSetRow = ResultsRow(ExpectedNettingSet)
        If TotalRow = 0 Or NettingSetRow = 0 Then
            Detail = "TOTAL " & RegimeCode & " or " & ExpectedNettingSet & " is missing from Results"
        Else
            AllHold = (SafeStr(TableCell(ResultsSheet, TotalRow, RS_STATUS_COL).Value) = StatusText) And _
                      (Abs(ToDbl(TableCell(ResultsSheet, TotalRow, 22).Value) - _
                           ToDbl(TableCell(ResultsSheet, NettingSetRow, 22).Value)) < 0.000001) And _
                      (Abs(CORE_Engine.TotalEAD(RegimeCode) - _
                           ToDbl(TableCell(ResultsSheet, NettingSetRow, 22).Value)) < 0.000001)
            Detail = "TOTAL " & RegimeCode & " status """ & _
                     SafeStr(TableCell(ResultsSheet, TotalRow, RS_STATUS_COL).Value) & _
                     """, EAD " & TableCell(ResultsSheet, TotalRow, 22).Value & "; expected """ & StatusText & _
                     """ and the EAD of " & ExpectedNettingSet & ", " & _
                     TableCell(ResultsSheet, NettingSetRow, 22).Value
        End If
        TEST_CaseRunner.ExpectTrue "total-" & LCase$(RegimeCode), AllHold, Detail, "illustrative"

End Sub


Private Sub ExpectStatus( _
    ByVal ExpectedStatus As String)
'
'==============================================================================
'                                 ExpectStatus
'------------------------------------------------------------------------------
' PURPOSE
'   Run the case and check the netting set's status on Results.
'
' UPDATED
'   2026-10-17
'==============================================================================
'
        TEST_CaseRunner.RunCase
        TEST_CaseRunner.ExpectText "status", "", "netting_set_status", ExpectedStatus, "illustrative"

End Sub


Private Sub SaveCounterparties()
'
'==============================================================================
'                              SaveCounterparties
'------------------------------------------------------------------------------
' PURPOSE
'   Keep the values of the first CPTY_ROWS rows of Counterparties before
'   the counterparty cases change them (#831), for RestoreCounterparties,
'   and switch Excel's events off until then, so that the cases' writes
'   to Counterparties and NettingSets raise no Workbook_SheetChange and
'   leave no refresh of the Ribbon scheduled.
'
' UPDATED
'   2026-11-28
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
'                            RestoreCounterparties
'------------------------------------------------------------------------------
' PURPOSE
'   Put back the Counterparties rows kept by SaveCounterparties, and
'   Excel's events as they were, once; a restore without a save does
'   nothing. The Failed handler of RunInputValidationTests calls it too.
'
' UPDATED
'   2026-11-28
'==============================================================================
'
        If Not mCptySaved Then Exit Sub
        mCptySaved = False
        On Error GoTo Done
        CounterpartyRows().Value2 = mSavedCpty

Done:
        Application.EnableEvents = mCptyEvents

End Sub


Private Sub EmptyCounterpartyRows()
'
'==============================================================================
'                            EmptyCounterpartyRows
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the first CPTY_ROWS rows of Counterparties for a case (#831).
'   Not named ClearCounterparties: that is the workbook's macro behind the
'   sheet's Clear counterparties button ([0]!ClearCounterparties), and a
'   second procedure of that name made Excel's lookup of macros ambiguous,
'   failing a later recalculation with error 1004 "Cannot run Visual Basic
'   macro because of a syntax error" (#855).
'
' UPDATED
'   2026-11-28
'==============================================================================
'
        CounterpartyRows().ClearContents

End Sub


Private Sub SetCounterparty( _
    ByVal DataRow As Long, _
    ByVal Fields As Variant)
'
'==============================================================================
'                               SetCounterparty
'------------------------------------------------------------------------------
' PURPOSE
'   Write one Counterparties row (#831): Fields holds the ID, name,
'   category, intragroup, limit, LEI, national code and country, and may
'   add the investment-firm flag (#873); "" leaves a field blank. Each
'   field goes to the column its CORE_Config constant names.
'
' UPDATED
'   2026-12-05
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim f            As Long       'Index into Fields
    Dim BlankField   As Boolean    'The field is "", written as a blank cell
    Dim FieldColumns As Variant    'The sheet column of each field

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'The fields in the order of the arrays of the cases
        FieldColumns = Array(CP_ID, CP_NAME, CP_CATEGORY, CP_INTRAGROUP, CP_LIMIT, CP_LEI, CP_NATIONAL, _
                             CP_COUNTRY, CP_INV_FIRM)
    'VBA evaluates both sides of And: an error value is never passed to Len
        For f = 0 To UBound(Fields)
            BlankField = False
            If VarType(Fields(f)) = vbString Then
                BlankField = (Len(Fields(f)) = 0)
            End If
            If BlankField Then
                TEST_CaseRunner.SetInputCell SH_CPTY, DataRow, FieldColumns(f), Empty
            Else
                TEST_CaseRunner.SetInputCell SH_CPTY, DataRow, FieldColumns(f), Fields(f)
            End If
        Next f

End Sub


Private Function ChecksPlace( _
    ByVal Code As String, _
    ByVal Reference As String) _
    As String
'
'==============================================================================
'                                 ChecksPlace
'------------------------------------------------------------------------------
' PURPOSE
'   The sheet and row of the first Checks line with Code and Reference, as
'   "sheet|row"; "" when there is none (#864).
'
' UPDATED
'   2026-12-13
'==============================================================================
'

    Dim Sheet   As Worksheet    'Checks
    Dim r       As Long         'Data row

        Set Sheet = GetSheet(SH_CHECKS)
        For r = OutputFirstRow(SH_CHECKS) To UsedLastRow(Sheet)
            If SafeStr(TableCell(Sheet, r, CK_CODE_COL).Value2) = Code And _
               SafeStr(TableCell(Sheet, r, 4).Value2) = Reference Then
                ChecksPlace = SafeStr(TableCell(Sheet, r, 2).Value2) & "|" & SafeStr(TableCell(Sheet, r, 3).Value2)
                Exit Function
            End If
        Next r

End Function


Private Function ListOf( _
    ByVal SheetName As String, _
    ByVal TableColumn As Long) _
    As String
'
'==============================================================================
'                                    ListOf
'------------------------------------------------------------------------------
' PURPOSE
'   The list of the first data cell of a column and its alert style, as
'   "formula|style"; "none" when the cell has no list (#864).
'
' UPDATED
'   2026-12-13
'==============================================================================
'

    Dim Cell    As Range    'First data cell of the column

        Set Cell = TableCell(GetSheet(SheetName), TableFirstRow(SheetName), TableColumn)
        ListOf = "none"
        On Error Resume Next
        If Cell.Validation.Type = xlValidateList Then
            ListOf = Cell.Validation.Formula1 & "|" & Cell.Validation.AlertStyle
        End If
        On Error GoTo 0

End Function


Private Function NamedIds( _
    ByVal NameText As String) _
    As String
'
'==============================================================================
'                                   NamedIds
'------------------------------------------------------------------------------
' PURPOSE
'   The rows of the range a dynamic workbook name returns and the value of
'   its last cell, as "rows|value"; "none" when it returns no range (#864).
'   The name's formula is evaluated on the NettingSets sheet: RefersToRange
'   works only for a name that refers to a fixed range.
'
' UPDATED
'   2026-12-13
'==============================================================================
'

    Dim Ids     As Range    'The range the name returns

        NamedIds = "none"
        On Error Resume Next
        Set Ids = GetSheet(SH_NS).Evaluate(ThisWorkbook.Names(NameText).RefersTo)
        On Error GoTo 0
        If Not Ids Is Nothing Then
            NamedIds = Ids.Rows.Count & "|" & SafeStr(Ids.Cells(Ids.Rows.Count, 1).Value2)
        End If

End Function


Private Function CounterpartyRows() As Range
'
'==============================================================================
'                               CounterpartyRows
'------------------------------------------------------------------------------
' PURPOSE
'   The first CPTY_ROWS data rows of the Counterparties table (#831).
'
' UPDATED
'   2026-11-28
'==============================================================================
'
        Set CounterpartyRows = TableRange(GetSheet(SH_CPTY), TableFirstRow(SH_CPTY), 1, _
                                          TableFirstRow(SH_CPTY) + CPTY_ROWS - 1, CP_NCOLS)

End Function


Private Function ChecksCodeCount( _
    ByVal Severity As String, _
    ByVal CodePrefix As String) _
    As Long
'
'==============================================================================
'                               ChecksCodeCount
'------------------------------------------------------------------------------
' PURPOSE
'   Count the Checks lines whose code starts with CodePrefix, of Severity,
'   or of any severity when Severity is "" (#831).
'
' UPDATED
'   2026-11-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Sheet   As Worksheet    'Checks
    Dim r       As Long         'Data row

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
        Set Sheet = GetSheet(SH_CHECKS)
        For r = OutputFirstRow(SH_CHECKS) To UsedLastRow(Sheet)
            If Left$(SafeStr(TableCell(Sheet, r, CK_CODE_COL).Value2), Len(CodePrefix)) = CodePrefix Then
                If Len(Severity) = 0 Or SafeStr(TableCell(Sheet, r, 1).Value2) = Severity Then
                    ChecksCodeCount = ChecksCodeCount + 1
                End If
            End If
        Next r

End Function


Private Function ChecksMessageHas( _
    ByVal Code As String, _
    ByVal Text As String) _
    As Boolean
'
'==============================================================================
'                               ChecksMessageHas
'------------------------------------------------------------------------------
' PURPOSE
'   True when a Checks line with this code has Text in its message (#903).
'
' UPDATED
'   2026-12-04
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Sheet   As Worksheet    'Checks
    Dim r       As Long         'Data row

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
        Set Sheet = GetSheet(SH_CHECKS)
        For r = OutputFirstRow(SH_CHECKS) To UsedLastRow(Sheet)
            If SafeStr(TableCell(Sheet, r, CK_CODE_COL).Value2) = Code And _
               InStr(1, SafeStr(TableCell(Sheet, r, 5).Value2), Text, vbBinaryCompare) > 0 Then
                ChecksMessageHas = True
                Exit Function
            End If
        Next r

End Function
