Attribute VB_Name = "CORE_CsvReader"
'==============================================================================
' MODULE: CORE_CsvReader
'------------------------------------------------------------------------------
' PURPOSE
'   Read a CSV file of the CSV input contract (Trades, NettingSets,
'   Counterparties or a bank file) under the contract
'   (docs/csv/CSV_CONTRACT.md, #206) without Excel converting anything
'   (#207): decode its bytes as UTF-8, split it into records, check the
'   header, every field and the rules between fields, and report every
'   finding with its code, physical line, record and column. A file is
'   accepted or rejected whole; the records of an accepted file are
'   returned as their raw text, in contract column order. For staging
'   (#208), a file whose findings are all about values can be read with
'   its records kept, so that they can be corrected on a staging sheet.
'   CheckStagedRecords checks the rows of a staging sheet as records,
'   CheckPortfolio judges the rules between Trades records (#209): each
'   leg's netting set and the legs of each economic trade, and
'   CheckContext the rules that depend on Params: the reporting date, the
'   FX table, the supervisory-factor table and the regime.
'   A caller can pass an object told how far the reading and the checks
'   are (#807), so that the workbook shows it in the status bar.
'
' PUBLIC SURFACE
'   None outside this VBA project. ReadCsvFile reads a file;
'   ReadCsvBytes reads bytes already in memory. Both fill a
'   CsvReadResult and the arrays of values, lines and findings it counts.
'   CheckStagedRecords checks rows already split into values, as a staging
'   sheet holds them. CheckPortfolio checks Trades records against each
'   other and the netting sets they refer to, and CheckContext against a
'   CORE_Engine.RunContext. FindingText formats one finding for a
'   message or a test.
'
' DEPENDENCIES
'   CORE_CsvSchema for the contract, generated from docs/csv/contract.json;
'   CORE_Config for the error number, the regime codes and the CSV_
'   diagnostic codes of the findings (#81); CORE_Engine for
'   RunContext and the rules CheckContext shares with a run (#209).
'   tools/csv_contract.py is the reference implementation: for every
'   fixture and case in tests/csv this module must report exactly its
'   findings (TEST_CsvReader).
'
' STATE OWNERSHIP
'   None. Nothing is written to a sheet, a file or module state; the
'   progress goes to the caller's object, late bound, so that this module
'   depends on no other layer.
'
' ERROR POLICY
'   A file that does not conform to the contract is not an error: it gives
'   findings. A file that cannot be found or read, and an unknown kind,
'   raise ERR_CSV_READ.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults. The result does not
'   depend on the Windows locale: the bytes are decoded here, numbers are
'   checked as text and converted with Val, which always reads a "."
'   decimal point, and dates are checked digit by digit. CDbl, IsNumeric,
'   IsDate and Excel's own CSV import are never used.
'
' UPDATED
'   2026-11-28
'
' AUTHOR
'   Daniele Penza
'==============================================================================

'------------------------------------------------------------------------------
' MODULE SETTINGS
'------------------------------------------------------------------------------
    'Require explicit declarations; keep the reader off the external API.
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' MODULE CONSTANTS
'------------------------------------------------------------------------------
    'Finding codes (docs/csv/CSV_CONTRACT.md#-findings).

    'Findings that leave a file unreadable as records, between bars, as
    'STRUCTURAL in tools/csv_contract.py. The others are about values, and
    'a file with only those can be staged and corrected (#208).
        Private Const STRUCTURAL_CODES      As String = "|CSV-ENCODING|CSV-SYNTAX|CSV-EMPTY|CSV-DELIMITER|" & _
                                                        "CSV-HEADER-DUPLICATE|CSV-HEADER-MISSING|CSV-HEADER-UNKNOWN|" & _
                                                        "CSV-FIELD-COUNT|CSV-TOO-MANY-RECORDS|CSV-TOO-LARGE|"

    'Characters a value of a type other than text may not start or end
    'with: those Python's str.strip removes, as the reference does.
        Private Const SPACE_CODES   As String = "|9|10|11|12|13|28|29|30|31|32|133|160|5760|8192|8193|8194|8195|8196|8197|8198|8199|8200|8201|8202|8232|8233|8239|8287|12288|"

    'The digits of the smallest magnitude a cell holds, 2.2250738585072014e-308,
    'cut to CSV_MAX_DIGITS: a value of exponent -308 whose digits are not
    'above them is smaller.
        Private Const SMALLEST_DIGITS    As String = "222507385850720"
        Private Const SMALLEST_EXPONENT  As Long = -308
        Private Const LARGEST_EXPONENT   As Long = 308

    'How often the reader tells its caller how far it is (#807): every so
    'many records, so that the progress costs nothing on a small file.
        Private Const PROGRESS_EVERY     As Long = 250

'------------------------------------------------------------------------------
' TYPES
'------------------------------------------------------------------------------
    'One finding; record 0 is the header.
        Public Type CsvFinding
            Code            As String     'Stable finding code
            LineNumber      As Long       'Physical line the record starts on; 0 for the whole file
            RecordNumber    As Long       'Record number, the header being 0
            ColumnName      As String     'CSV column name; "" when none applies
            Message         As String     'What is wrong, for the user
        End Type

    'What a read found. The records and findings are separate arrays:
    'Values(1 To RecordCount, 1 To ColumnCount), the raw text in contract
    'order, and Lines(1 To RecordCount), the physical line of each record,
    'both filled only when the file is accepted, or when it is readable and
    'was read with KeepRecords; Findings(1 To FindingCount), sorted by
    'record, line, column and code. A file is readable when no finding is
    'structural (STRUCTURAL_CODES): every record was read, with the
    'header's fields, and only values are wrong. Blank records are never
    'kept.
        Public Type CsvReadResult
            Kind            As String         'Trades or NettingSets
            Accepted        As Boolean        'No finding: every record can be used
            Readable        As Boolean        'No structural finding: the records can be staged
            RecordCount     As Long           'Records kept; 0 when none are
            ColumnCount     As Long           'Columns of the contract
            FindingCount    As Long           'Number of findings
        End Type

    'The Trades columns CheckContext reads, by contract position.
        Private Type ContextColumns
            ID              As Long    'trade_id
            NS              As Long    'netting_set_id
            AssetClass      As Long    'asset_class
            SubClass        As Long    'sub_class
            RiskFactor      As Long    'risk_factor
            Instrument      As Long    'instrument
            NotionalCcy     As Long    'notional_currency
            MtmCcy          As Long    'market_value_currency
            EndDate         As Long    'end_date
            Maturity        As Long    'maturity_date
            Expiry          As Long    'option_expiry_date
            Settlement      As Long    'settlement_type
            Reset           As Long    'next_reset_date
        End Type

    'The Params context CheckContext judges against, as SlotOf tables in
    'upper case, with the regime of each factor and netting set in its
    'slot.
        Private Type ContextTables
            CurrencyKeys()  As String     'Currencies with a rate
            CurrencyUsed()  As Boolean    'The slot holds one
            FactorKeys()    As String     'Factor keys
            FactorUsed()    As Boolean    'The slot holds one
            FactorRegimes() As String     'Blank for both, BCBS or CRR
            SetKeys()       As String     'Netting sets
            SetUsed()       As Boolean    'The slot holds one
            SetRegimes()    As String     'Regime override; blank for none
        End Type


'
'------------------------------------------------------------------------------
'
'                                  READING
'
'------------------------------------------------------------------------------
'

Public Sub ReadCsvFile( _
    ByVal FilePath As String, _
    ByVal Kind As String, _
    ByRef Result As CsvReadResult, _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByRef Findings() As CsvFinding, _
    Optional ByVal MaxBytes As Long = 0, _
    Optional ByVal KeepRecords As Boolean = False, _
    Optional ByVal Progress As Object = Nothing)
'
'------------------------------------------------------------------------------
'                     READ A CSV FILE UNDER ITS CONTRACT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the CSV file FilePath as a file of Kind. A file larger than the
'   contract allows is rejected from its size alone, before any of it is
'   read
'
' WHY THIS EXISTS
'   The file is read as bytes, so that Excel converts nothing (#207); the
'   bytes are then read as ReadCsvBytes reads them
'
' INPUTS
'   FilePath
'     An existing local file
'   Kind
'     "Trades", "NettingSets" or another kind of the contract
'   MaxBytes
'     Replaces the contract's size limit when above 0, for tests
'   KeepRecords
'     Keep the records of a readable file, as ReadCsvBytes
'   Progress
'     An object told how far the reading is (#807), as ReadCsvBytes;
'     Nothing for none
'
' RETURNS
'   Result, with Values, Lines and Findings: see CsvReadResult
'
' BEHAVIOR
'   - Refuses an unknown kind and an empty path
'   - A file above the size limit gives one finding, CSV_TOO_LARGE
'   - Otherwise reads the whole file and reads its bytes (ReadCsvBytes)
'
' ERROR POLICY
'   Raises ERR_CSV_READ for an unknown kind and for a file that does not
'   exist or cannot be read whole, a malformed path included; the file
'   number is closed first
'
' DEPENDENCIES
'   CsvSpecOf (CORE_CsvSchema), StartResult, AddFinding, ReadCsvBytes
'
' NOTES
'   Dir$ itself raises for a malformed or inaccessible path, so the
'   handler is in place before it (#446)
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_CsvReader.ReadCsvFile"

    Dim Spec            As CsvSpec      'The file's contract
    Dim Columns()       As CsvColumn    'Its columns
    Dim Rules()         As CsvRule      'Its rules
    Dim ByteCount       As Long         'Size of the file, in bytes
    Dim Bytes()         As Byte         'Its content
    Dim FileNumber      As Integer      'File number; 0 while none is open
    Dim ErrorNumber     As Long         'First error
    Dim ErrorText       As String       'Its description

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A known kind and a path
        If Not CsvSpecOf(Kind, Spec, Columns, Rules) Then
            Err.Raise ERR_CSV_READ, PROC_NAME, "unknown CSV kind '" & Kind & "'"
        End If
        If Len(FilePath) = 0 Then
            Err.Raise ERR_CSV_READ, PROC_NAME, "no file given"
        End If
    'The contract's size limit unless a test gives another
        If MaxBytes <= 0 Then
            MaxBytes = CSV_MAX_BYTES
        End If

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Dir$ itself raises for a malformed or inaccessible path (#446)
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' READ THE FILE
'------------------------------------------------------------------------------
    'The file must exist
        If Len(Dir$(FilePath, vbHidden Or vbSystem Or vbReadOnly)) = 0 Then
            Err.Raise ERR_CSV_READ, PROC_NAME, "the file does not exist: " & FilePath
        End If
    'A file too large is rejected from its size alone
        ByteCount = FileLen(FilePath)
        If ByteCount < 0 Or ByteCount > MaxBytes Then
            On Error GoTo 0
            StartResult Result, Spec, Values, Lines, Findings
            AddFinding Result, Findings, CSV_TOO_LARGE, 0, 0, "", "the file has more than " & MaxBytes & " bytes"
            Exit Sub
        End If
    'Read it whole, as bytes
        If ByteCount > 0 Then
            ReDim Bytes(0 To ByteCount - 1)
            FileNumber = FreeFile
            Open FilePath For Binary Access Read Shared As #FileNumber
            If LOF(FileNumber) <> ByteCount Then
                Err.Raise ERR_CSV_READ, PROC_NAME, "the file changed while it was read"
            End If
            Get #FileNumber, 1, Bytes
            Close #FileNumber
            FileNumber = 0
        End If
        On Error GoTo 0

'------------------------------------------------------------------------------
' READ THE BYTES
'------------------------------------------------------------------------------
    'Decode, split and check them
        ReadCsvBytes Bytes, ByteCount, Kind, Result, Values, Lines, Findings, 0, MaxBytes, KeepRecords, Progress

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error, then close the file
        ErrorNumber = Err.Number
        ErrorText = Err.Description
        If FileNumber <> 0 Then
            Close #FileNumber
        End If
        On Error GoTo 0
    'Raise it as a read error, with the path when Excel raised it
        If ErrorNumber = ERR_CSV_READ Then
            Err.Raise ERR_CSV_READ, PROC_NAME, ErrorText
        End If
        Err.Raise ERR_CSV_READ, PROC_NAME, _
                  "Could not read " & FilePath & ": " & ErrorText & " (error " & ErrorNumber & ")"

End Sub


Public Sub ReadCsvBytes( _
    ByRef Bytes() As Byte, _
    ByVal ByteCount As Long, _
    ByVal Kind As String, _
    ByRef Result As CsvReadResult, _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByRef Findings() As CsvFinding, _
    Optional ByVal MaxRecords As Long = 0, _
    Optional ByVal MaxBytes As Long = 0, _
    Optional ByVal KeepRecords As Boolean = False, _
    Optional ByVal Progress As Object = Nothing)
'
'------------------------------------------------------------------------------
'                     READ CSV BYTES UNDER THEIR CONTRACT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the first ByteCount bytes of Bytes as a CSV file of Kind, as
'   tools/csv_contract.py validates it: size, encoding, records, header,
'   record count, fields, rules between fields and keys, in that order
'
' WHY THIS EXISTS
'   One reader for a file and for bytes already in memory, so that the
'   tests read the fixtures of tests/csv as a file would be read
'
' INPUTS
'   Bytes
'     The file's content, from index 0; unallocated when ByteCount is 0
'   ByteCount
'     Bytes to read, 0 or more
'   Kind
'     "Trades", "NettingSets" or another kind of the contract
'   MaxRecords, MaxBytes
'     Replace the contract's limits when above 0, for tests
'   KeepRecords
'     Keep the records of a file that is readable but not accepted, for
'     staging (#208); a file that is not readable keeps none
'   Progress
'     An object told how far the reading is (#807): its method
'     ReportProgress(Fraction As Double, Detail As String) is called as
'     the records are split and checked, Fraction from 0 to 1; Nothing
'     for none
'
' RETURNS
'   Result, with Values, Lines and Findings: see CsvReadResult
'
' BEHAVIOR
'   - A header error, a record limit exceeded, a file too large or not
'     valid UTF-8 stops reading; every other finding is reported
'   - Splitting the records counts for the first 30% of Progress, checking
'     them for the rest
'
' ERROR POLICY
'   Raises ERR_CSV_READ for an unknown kind; an error of Progress
'   propagates
'
' DEPENDENCIES
'   CsvSpecOf (CORE_CsvSchema), StartResult, AddFinding, DecodeUtf8,
'   CountLineFeeds, ParseRecords, HeaderAccepted, CheckBody,
'   SortFindings, HasStructuralFinding
'
' NOTES
'   Progress is late bound, so that this module depends on no other
'   layer: the workbook passes ThisWorkbook, whose ReportProgress writes
'   the status bar (M_Main)
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_CsvReader.ReadCsvBytes"
    Const PARSE_SHARE   As Double = 0.3   'Share of Progress for splitting the records

    Dim Spec            As CsvSpec      'The file's contract
    Dim Columns()       As CsvColumn    'Its columns
    Dim Rules()         As CsvRule      'Its rules
    Dim Text            As String       'The decoded text
    Dim NulAt           As Long         'Position of a NUL character; 0 for none
    Dim RecordFields()  As Variant      'Fields of each record, as String arrays; 1 is the header
    Dim RecordLines()   As Long         'Physical line each record starts on
    Dim RecordTotal     As Long         'Records parsed, the header included
    Dim SyntaxLine      As Long         'Line of the record with a syntax error; 0 for none
    Dim SyntaxMessage   As String       'What the syntax error is
    Dim Limit           As Long         'Records allowed after the header

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A known kind
        If Not CsvSpecOf(Kind, Spec, Columns, Rules) Then
            Err.Raise ERR_CSV_READ, PROC_NAME, "unknown CSV kind '" & Kind & "'"
        End If
        StartResult Result, Spec, Values, Lines, Findings

'------------------------------------------------------------------------------
' SIZE AND ENCODING
'------------------------------------------------------------------------------
    'At most the size limit
        If MaxBytes <= 0 Then
            MaxBytes = CSV_MAX_BYTES
        End If
        If ByteCount > MaxBytes Then
            AddFinding Result, Findings, CSV_TOO_LARGE, 0, 0, "", ByteCount & " bytes, at most " & MaxBytes
            Exit Sub
        End If
    'Valid UTF-8, without a NUL character
        If Not DecodeUtf8(Bytes, ByteCount, Text) Then
            AddFinding Result, Findings, CSV_ENCODING, 0, 0, "", "not valid UTF-8"
            Exit Sub
        End If
        NulAt = InStr(1, Text, vbNullChar, vbBinaryCompare)
        If NulAt > 0 Then
            AddFinding Result, Findings, CSV_ENCODING, CountLineFeeds(Text, NulAt - 1) + 1, 0, "", _
                       "contains a NUL character"
            Exit Sub
        End If

'------------------------------------------------------------------------------
' RECORDS AND HEADER
'------------------------------------------------------------------------------
    'Split the records; the header and one record past the limit are all a
    'rejected file needs, so the parser counts the others without keeping
    'them
        Limit = IIf(MaxRecords > 0, MaxRecords, Spec.MaxRecords)
        ParseRecords Text, Limit + 2, RecordFields, RecordLines, RecordTotal, SyntaxLine, SyntaxMessage, _
                     Progress, 0#, PARSE_SHARE
    'A file without a header record
        If RecordTotal = 0 Then
            If SyntaxLine > 0 Then
                AddFinding Result, Findings, CSV_SYNTAX, SyntaxLine, 0, "", SyntaxMessage
            Else
                AddFinding Result, Findings, CSV_EMPTY, 1, 0, "", "the file has no header record"
            End If
            Exit Sub
        End If
    'The header must be accepted before any record is read
        If Not HeaderAccepted(RecordFields(1), RecordLines(1), Spec, Columns, Result, Findings) Then
            Exit Sub
        End If
    'A syntax error is reported with the records read before it
        If SyntaxLine > 0 Then
            AddFinding Result, Findings, CSV_SYNTAX, SyntaxLine, RecordTotal, "", SyntaxMessage
        End If
    'Too many records stops reading
        If RecordTotal - 1 > Limit Then
            AddFinding Result, Findings, CSV_TOO_MANY_RECORDS, RecordLines(Limit + 2), Limit + 1, "", _
                       (RecordTotal - 1) & " records, at most " & Limit
            SortFindings Result, Findings
            Exit Sub
        End If

'------------------------------------------------------------------------------
' CHECK THE RECORDS
'------------------------------------------------------------------------------
    'Every field, the rules between fields and the keys
        CheckBody RecordFields, RecordLines, RecordTotal, Spec, Columns, Rules, Result, Values, Lines, Findings, _
                  Progress, PARSE_SHARE, 1# - PARSE_SHARE
        SortFindings Result, Findings

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Accepted without findings; the records of a file that is not accepted
    'are kept only when asked and the file is readable
        Result.Accepted = (Result.FindingCount = 0)
        Result.Readable = Not HasStructuralFinding(Result, Findings)
        If Not Result.Accepted And Not (KeepRecords And Result.Readable) Then
            Result.RecordCount = 0
            Erase Values
            Erase Lines
        End If

End Sub


Public Function FindingText( _
    ByRef Finding As CsvFinding) _
    As String
'
'==============================================================================
'                                 FindingText
'------------------------------------------------------------------------------
' PURPOSE
'   One finding as "CODE|line|record|column", the form the tests compare.
'
' UPDATED
'   2026-10-23
'==============================================================================
'
        FindingText = Finding.Code & "|" & Finding.LineNumber & "|" & Finding.RecordNumber & "|" & Finding.ColumnName

End Function


'
'------------------------------------------------------------------------------
'
'                                   STAGING
'
'------------------------------------------------------------------------------
'

Public Sub CheckStagedRecords( _
    ByVal Kind As String, _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByVal RowCount As Long, _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding, _
    Optional ByVal MaxRecords As Long = 0, _
    Optional ByVal Progress As Object = Nothing)
'
'------------------------------------------------------------------------------
'                   CHECK THE ROWS OF A STAGING SHEET AS RECORDS
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the rows of a staging sheet (#209) as the records of a file are
'   checked, and as tools/csv_contract.check_staged checks them: each
'   field, the rules between fields and the keys
'
' WHY THIS EXISTS
'   Rows corrected on a staging sheet are judged by the same rules as the
'   file they came from
'
' INPUTS
'   Kind
'     "Trades" or "NettingSets"
'   Values
'     Values(1 To RowCount, 1 To column count): the rows in contract
'     column order, as text
'   Lines
'     Lines(1 To RowCount): the CSV line of each row, 0 for a row added by
'     hand
'   RowCount
'     Rows, 0 or more
'   MaxRecords
'     Replaces the contract's limit when above 0, for tests
'   Progress
'     An object told how far the checks are (#807), as ReadCsvBytes;
'     Nothing for none
'
' RETURNS
'   Result (RowCount records, Readable, Accepted when there is no finding)
'   and Findings sorted by record, line, column and code. A finding's
'   record is the row's position in Values, its line the row's CSV line
'
' BEHAVIOR
'   - A row whose fields are all blank is one finding
'   - More rows than the contract allows is one finding, and nothing else
'     is checked
'   - Tells Progress the share of the rows checked, every PROGRESS_EVERY
'     rows
'
' ERROR POLICY
'   Raises ERR_CSV_READ for an unknown kind; an error of Progress
'   propagates
'
' DEPENDENCIES
'   CsvSpecOf (CORE_CsvSchema), AddFinding, CheckRecord, CheckKeys,
'   SortFindings, ReportProgress
'
' NOTES
'   None
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_CsvReader.CheckStagedRecords"

    Dim Spec            As CsvSpec      'The file's contract
    Dim Columns()       As CsvColumn    'Its columns
    Dim Rules()         As CsvRule      'Its rules
    Dim Limit           As Long         'Rows allowed
    Dim Row()           As String       'One row
    Dim Kept()          As String       'Rows that are not blank, for the keys
    Dim KeptLines()     As Long         'Their lines
    Dim KeptRecord()    As Long         'Their positions
    Dim KeptCount       As Long         'How many there are
    Dim r               As Long         'Row counter
    Dim c               As Long         'Contract column counter

'------------------------------------------------------------------------------
' PREPARE
'------------------------------------------------------------------------------
    'A known kind and an empty result
        If Not CsvSpecOf(Kind, Spec, Columns, Rules) Then
            Err.Raise ERR_CSV_READ, PROC_NAME, "unknown CSV kind '" & Kind & "'"
        End If
        Result.Kind = Spec.Kind
        Result.Accepted = False
        Result.Readable = True
        Result.RecordCount = RowCount
        Result.ColumnCount = Spec.ColumnCount
        Result.FindingCount = 0
        ReDim Findings(1 To 16)
    'Too many rows is one finding and nothing else is checked
        Limit = IIf(MaxRecords > 0, MaxRecords, Spec.MaxRecords)
        If RowCount > Limit Then
            AddFinding Result, Findings, CSV_TOO_MANY_RECORDS, Lines(Limit + 1), Limit + 1, "", _
                       RowCount & " rows, at most " & Limit
            Exit Sub
        End If
    'No row is accepted as it is
        If RowCount = 0 Then
            Result.Accepted = True
            Exit Sub
        End If

'------------------------------------------------------------------------------
' CHECK EACH ROW
'------------------------------------------------------------------------------
        ReDim Row(1 To Spec.ColumnCount)
        ReDim Kept(1 To RowCount, 1 To Spec.ColumnCount)
        ReDim KeptLines(1 To RowCount)
        ReDim KeptRecord(1 To RowCount)
        For r = 1 To RowCount
        'Say how far the checks are
            If (r - 1) Mod PROGRESS_EVERY = 0 Then
                ReportProgress Progress, (r - 1) / RowCount, "checking row " & r & " of " & RowCount
            End If
        'Check the row and keep it for the keys unless it is blank
            For c = 1 To Spec.ColumnCount
                Row(c) = Values(r, c)
            Next c
            If CheckRecord(Row, Lines(r), r, Spec, Columns, Rules, Result, Findings) Then
                KeptCount = KeptCount + 1
                For c = 1 To Spec.ColumnCount
                    Kept(KeptCount, c) = Row(c)
                Next c
                KeptLines(KeptCount) = Lines(r)
                KeptRecord(KeptCount) = r
            End If
        Next r

'------------------------------------------------------------------------------
' CHECK THE KEYS
'------------------------------------------------------------------------------
    'The keys across the rows kept, then the findings in order
        If KeptCount > 0 Then
            ReportProgress Progress, 1#, "checking the keys"
            CheckKeys Spec, Columns, KeptCount, KeptRecord, Result, Kept, KeptLines, Findings
        End If
        SortFindings Result, Findings
        Result.Accepted = (Result.FindingCount = 0)

End Sub


'
'------------------------------------------------------------------------------
'
'                                  PORTFOLIO
'
'------------------------------------------------------------------------------
'

Public Sub CheckPortfolio( _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByVal RowCount As Long, _
    ByRef NettingSetIDs() As String, _
    ByVal NettingSetCount As Long, _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding, _
    Optional ByVal NettingSetsName As String = "NettingSets")
'
'==============================================================================
'                               CheckPortfolio
'------------------------------------------------------------------------------
' PURPOSE
'   Judge the rules between Trades records (#209), as CORE_Engine judges
'   the live Trades sheet and as tools/csv_contract.check_portfolio does:
'   - each leg's netting set is among NettingSetIDs (CSV-NETTING-SET-
'     UNKNOWN), compared in upper case as the engine compares IDs;
'   - in an economic trade (legs sharing an Economic trade ID), exactly
'     one leg has MtM leg Y (CSV-ECON-MTM-LEG, on every leg), every other
'     leg has a MtM of 0 (CSV-ECON-MTM-VALUE), every leg has the first
'     leg's netting set (CSV-ECON-NETTING-SET), settlement type, blank
'     read as N, and next reset date (CSV-ECON-SETTLEMENT), and two legs
'     in one asset class are both options (CSV-ECON-ASSET-CLASS, on each
'     of them), the rules of CORE_Engine.CheckEconomicTrades;
'   - a whole trade, with no Economic trade ID, is not flagged N
'     (CSV-ECON-MTM-LEG).
'   A row with a blank Trade ID is left out, as the engine leaves it out.
'
' INPUTS
'   Values(1 To RowCount, 1 To column count): Trades records in contract
'   column order, as ReadCsvBytes keeps them or as a staging sheet holds
'   them. Lines(1 To RowCount): the CSV line of each record, 0 for a row
'   added by hand. NettingSetIDs(1 To NettingSetCount): the netting sets
'   the legs may refer to. RowCount and NettingSetCount >= 0.
'   NettingSetsName: the sheet they come from, for the message of an
'   unknown netting set.
'
' RETURNS
'   Result (kind Trades, RowCount records, Accepted when there is no
'   finding) and Findings sorted by record, line, column and code. A
'   finding's record is the row's position in Values, its line the row's
'   CSV line.
'
' ERROR POLICY
'   None expected: the inputs are checked only as text.
'
' UPDATED
'   2026-10-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Spec                As CsvSpec      'The Trades contract
    Dim Columns()           As CsvColumn    'Its columns
    Dim Rules()             As CsvRule      'Its rules, unused here
    Dim ColID               As Long         'Column of the Trade ID
    Dim ColNS               As Long         'Column of the netting set
    Dim ColClass            As Long         'Column of the asset class
    Dim ColInstrument       As Long         'Column of the instrument
    Dim ColMtm              As Long         'Column of the MtM
    Dim ColEconomic         As Long         'Column of the Economic trade ID
    Dim ColMtmLeg           As Long         'Column of the MtM leg flag
    Dim ColSettlement       As Long         'Column of the settlement type
    Dim ColReset            As Long         'Column of the next reset date
    Dim KnownKeys()         As String       'Netting sets in upper case, by slot
    Dim KnownUsed()         As Boolean      'Slot holds a netting set
    Dim GroupKeys()         As String       'Group key of each slot
    Dim GroupSlot()         As Long         'Group number of each slot; 0 when empty
    Dim ClassKeys()         As String       'Group and asset class of each slot
    Dim ClassSlot()         As Long         'Class entry of each slot; 0 when empty
    Dim RowGroup()          As Long         'Group of each row; 0 for a row left out
    Dim RowClass()          As Long         'Class entry of each row
    Dim GroupFirst()        As Long         'First row of each group
    Dim GroupMtmLegs()      As Long         'Legs flagged Y in each group
    Dim GroupEconomic()     As Boolean      'The group has an Economic trade ID
    Dim ClassLegs()         As Long         'Legs of each class entry
    Dim ClassOthers()       As Long         'Legs that are not options in each class entry
    Dim GroupCount          As Long         'Groups found
    Dim ClassCount          As Long         'Class entries found
    Dim TableSize           As Long         'Slots of the row tables, a power of two
    Dim KnownSize           As Long         'Slots of the netting-set table, a power of two
    Dim Key                 As String       'Key looked up
    Dim Slot                As Long         'Slot found
    Dim First               As Long         'First row of the current group
    Dim GroupName           As String       'Economic trade ID of the current group
    Dim Settlement          As String       'Settlement type of a row, blank read as N
    Dim g                   As Long         'Group counter
    Dim n                   As Long         'Netting-set counter
    Dim r                   As Long         'Row counter

'------------------------------------------------------------------------------
' PREPARE
'------------------------------------------------------------------------------
        If Not CsvSpecOf("Trades", Spec, Columns, Rules) Then
            Err.Raise ERR_CSV_READ, "CORE_CsvReader.CheckPortfolio", "the contract has no Trades file"
        End If
        Result.Kind = Spec.Kind
        Result.Accepted = False
        Result.Readable = True
        Result.RecordCount = RowCount
        Result.ColumnCount = Spec.ColumnCount
        Result.FindingCount = 0
        ReDim Findings(1 To 16)
        ColID = ColumnIndex(Spec, Columns, "trade_id")
        ColNS = ColumnIndex(Spec, Columns, "netting_set_id")
        ColClass = ColumnIndex(Spec, Columns, "asset_class")
        ColInstrument = ColumnIndex(Spec, Columns, "instrument")
        ColMtm = ColumnIndex(Spec, Columns, "market_value_amount")
        ColEconomic = ColumnIndex(Spec, Columns, "economic_trade_id")
        ColMtmLeg = ColumnIndex(Spec, Columns, "mtm_leg")
        ColSettlement = ColumnIndex(Spec, Columns, "settlement_type")
        ColReset = ColumnIndex(Spec, Columns, "next_reset_date")
        KnownSize = TableSizeFor(NettingSetCount)
        ReDim KnownKeys(0 To KnownSize - 1)
        ReDim KnownUsed(0 To KnownSize - 1)
        For n = 1 To NettingSetCount
            Key = UCase$(NettingSetIDs(n))
            Slot = SlotOf(KnownKeys, KnownUsed, Key)
            KnownKeys(Slot) = Key
            KnownUsed(Slot) = True
        Next n
        If RowCount = 0 Then
            Result.Accepted = True
            Exit Sub
        End If
        TableSize = TableSizeFor(RowCount)
        ReDim GroupKeys(0 To TableSize - 1)
        ReDim GroupSlot(0 To TableSize - 1)
        ReDim ClassKeys(0 To TableSize - 1)
        ReDim ClassSlot(0 To TableSize - 1)
        ReDim RowGroup(1 To RowCount)
        ReDim RowClass(1 To RowCount)
        ReDim GroupFirst(1 To RowCount)
        ReDim GroupMtmLegs(1 To RowCount)
        ReDim GroupEconomic(1 To RowCount)
        ReDim ClassLegs(1 To RowCount)
        ReDim ClassOthers(1 To RowCount)

'------------------------------------------------------------------------------
' GROUP THE LEGS
'------------------------------------------------------------------------------
    'Each leg's netting set, and each leg compared with its group's first
    'leg, as CheckEconomicTrades compares them.
        For r = 1 To RowCount
            If Len(Values(r, ColID)) > 0 Then
                If Len(Values(r, ColNS)) > 0 Then
                    If Not KnownUsed(SlotOf(KnownKeys, KnownUsed, UCase$(Values(r, ColNS)))) Then
                        AddFinding Result, Findings, CSV_NS_UNKNOWN, Lines(r), r, "netting_set_id", _
                                   "netting set '" & Values(r, ColNS) & "' is not on " & NettingSetsName
                    End If
                End If
                If Len(Values(r, ColEconomic)) > 0 Then
                    Key = "E|" & UCase$(Values(r, ColEconomic))
                Else
                    Key = "L|" & UCase$(Values(r, ColID))
                End If
                Slot = GroupTableSlot(GroupKeys, GroupSlot, Key)
                If GroupSlot(Slot) = 0 Then
                    GroupCount = GroupCount + 1
                    GroupKeys(Slot) = Key
                    GroupSlot(Slot) = GroupCount
                    GroupFirst(GroupCount) = r
                    GroupEconomic(GroupCount) = (Len(Values(r, ColEconomic)) > 0)
                Else
                    g = GroupSlot(Slot)
                    First = GroupFirst(g)
                    If GroupEconomic(g) Then
                        GroupName = Values(First, ColEconomic)
                        If StrComp(UCase$(Values(r, ColNS)), UCase$(Values(First, ColNS)), vbBinaryCompare) <> 0 Then
                            AddFinding Result, Findings, CSV_ECON_NS, Lines(r), r, "netting_set_id", _
                                       "economic trade " & GroupName & ": its legs are in different netting sets"
                        End If
                        Settlement = SettlementOf(Values(First, ColSettlement))
                        If StrComp(SettlementOf(Values(r, ColSettlement)), Settlement, vbBinaryCompare) <> 0 Then
                            AddFinding Result, Findings, CSV_ECON_SETTLEMENT, Lines(r), r, "settlement_type", _
                                       "economic trade " & GroupName & ": its legs have different settlement types"
                        ElseIf StrComp(Values(r, ColReset), Values(First, ColReset), vbBinaryCompare) <> 0 Then
                            AddFinding Result, Findings, CSV_ECON_SETTLEMENT, Lines(r), r, "next_reset_date", _
                                       "economic trade " & GroupName & ": its legs have different next reset dates"
                        End If
                    End If
                End If
                g = GroupSlot(Slot)
                RowGroup(r) = g
                If UCase$(Values(r, ColMtmLeg)) = "Y" Then
                    GroupMtmLegs(g) = GroupMtmLegs(g) + 1
                End If
                Key = g & "|" & UCase$(Values(r, ColClass))
                Slot = GroupTableSlot(ClassKeys, ClassSlot, Key)
                If ClassSlot(Slot) = 0 Then
                    ClassCount = ClassCount + 1
                    ClassKeys(Slot) = Key
                    ClassSlot(Slot) = ClassCount
                End If
                RowClass(r) = ClassSlot(Slot)
                ClassLegs(RowClass(r)) = ClassLegs(RowClass(r)) + 1
                If UCase$(Values(r, ColInstrument)) <> "OPTION" Then
                    ClassOthers(RowClass(r)) = ClassOthers(RowClass(r)) + 1
                End If
            End If
        Next r

'------------------------------------------------------------------------------
' JUDGE EACH LEG
'------------------------------------------------------------------------------
        For r = 1 To RowCount
            g = RowGroup(r)
            If g > 0 Then
                If Not GroupEconomic(g) Then
                    If UCase$(Values(r, ColMtmLeg)) = "N" Then
                        AddFinding Result, Findings, CSV_ECON_MTM_LEG, Lines(r), r, "mtm_leg", _
                                   "a trade without an Economic trade ID carries its own MtM, so MtM leg must be Y or blank"
                    End If
                Else
                    GroupName = Values(GroupFirst(g), ColEconomic)
                    If GroupMtmLegs(g) <> 1 Then
                        AddFinding Result, Findings, CSV_ECON_MTM_LEG, Lines(r), r, "mtm_leg", _
                                   "economic trade " & GroupName & ": exactly one leg must be the MtM leg " & _
                                   "(MtM leg = Y), found " & GroupMtmLegs(g)
                    End If
                    If UCase$(Values(r, ColMtmLeg)) <> "Y" And IsNonZeroNumber(Values(r, ColMtm)) Then
                        AddFinding Result, Findings, CSV_ECON_MTM_VALUE, Lines(r), r, "market_value_amount", _
                                   "economic trade " & GroupName & ": leg " & Values(r, ColID) & _
                                   " is not the MtM leg, so its MtM must be 0"
                    End If
                    If ClassLegs(RowClass(r)) > 1 And ClassOthers(RowClass(r)) > 0 Then
                        AddFinding Result, Findings, CSV_ECON_ASSET_CLASS, Lines(r), r, "asset_class", _
                                   "economic trade " & GroupName & ": " & ClassLegs(RowClass(r)) & _
                                   " legs in asset class " & UCase$(Values(r, ColClass)) & _
                                   " that are not all options"
                    End If
                End If
            End If
        Next r
        SortFindings Result, Findings
        Result.Accepted = (Result.FindingCount = 0)

End Sub


Public Sub CheckContext( _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByVal RowCount As Long, _
    ByRef Context As RunContext, _
    ByRef NettingSetIDs() As String, _
    ByRef NettingSetRegimes() As String, _
    ByVal NettingSetCount As Long, _
    ByVal FactorOnly As Boolean, _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding)
'
'==============================================================================
'                                 CheckContext
'------------------------------------------------------------------------------
' PURPOSE
'   Judge the Trades records against what a run reads from Params (#209),
'   with the rules CORE_Engine applies in a run, as
'   tools/csv_contract.check_context does:
'   - the maturity, or else the end date, or else the option expiry, is
'     after the reporting date (CSV-CONTEXT-MATURED, on that date);
'   - an option that has not matured expires after it
'     (CSV-CONTEXT-EXPIRED); an STM trade's next reset is after it
'     (CSV-CONTEXT-RESET);
'   - the notional and MtM currencies have a rate (CSV-CONTEXT-CURRENCY),
'     a blank one being the reporting currency, or the notional currency
'     for the MtM, which has one; so do both currencies of an FX pair
'     (CSV-CONTEXT-PAIR), and once they do, the notional currency, or the
'     reporting currency for a blank one, is one of them
'     (CSV-CONTEXT-FX-NOTIONAL);
'   - the factor table has the trade's key (CSV-CONTEXT-FACTOR), and
'     under the netting set's regime, its override or else the Params
'     regime, OT is CRR-only and a factor row limited to a regime is that
'     regime (CSV-CONTEXT-REGIME).
'   A field that is blank or not of its type is not judged: its own
'   finding comes from CheckStagedRecords. A row with a blank Trade ID is
'   left out, and so are the regime rules for a leg whose netting set is
'   not among NettingSetIDs.
'
' INPUTS
'   Values, Lines, RowCount: as for CheckPortfolio. Context: from
'   CORE_Engine.LoadRunContext. NettingSetIDs and NettingSetRegimes(1 To
'   NettingSetCount): the netting sets the legs may refer to and their
'   regime overrides, blank for none; an override other than CRR or BCBS
'   reads as the Params regime, as in a run. FactorOnly: only the factor
'   and regime rules, for the live legs when only netting sets are
'   staged.
'
' RETURNS
'   Result and Findings, as CheckPortfolio returns them.
'
' ERROR POLICY
'   None expected: the dates judged have passed DateProblem.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Spec            As CsvSpec            'The Trades contract
    Dim Columns()       As CsvColumn          'Its columns
    Dim Rules()         As CsvRule            'Its rules, unused here
    Dim Cols            As ContextColumns     'The columns the rules read
    Dim Known           As ContextTables      'Currencies, factors and netting sets, hashed
    Dim AsOfText        As String             'The reporting date as yyyy-mm-dd
    Dim r               As Long               'Row counter

'------------------------------------------------------------------------------
' PREPARE
'------------------------------------------------------------------------------
        If Not CsvSpecOf("Trades", Spec, Columns, Rules) Then
            Err.Raise ERR_CSV_READ, "CORE_CsvReader.CheckContext", "the contract has no Trades file"
        End If
        Result.Kind = Spec.Kind
        Result.Accepted = False
        Result.Readable = True
        Result.RecordCount = RowCount
        Result.ColumnCount = Spec.ColumnCount
        Result.FindingCount = 0
        ReDim Findings(1 To 16)
        Cols.ID = ColumnIndex(Spec, Columns, "trade_id")
        Cols.NS = ColumnIndex(Spec, Columns, "netting_set_id")
        Cols.AssetClass = ColumnIndex(Spec, Columns, "asset_class")
        Cols.SubClass = ColumnIndex(Spec, Columns, "sub_class")
        Cols.RiskFactor = ColumnIndex(Spec, Columns, "risk_factor")
        Cols.Instrument = ColumnIndex(Spec, Columns, "instrument")
        Cols.NotionalCcy = ColumnIndex(Spec, Columns, "notional_currency")
        Cols.MtmCcy = ColumnIndex(Spec, Columns, "market_value_currency")
        Cols.EndDate = ColumnIndex(Spec, Columns, "end_date")
        Cols.Maturity = ColumnIndex(Spec, Columns, "maturity_date")
        Cols.Expiry = ColumnIndex(Spec, Columns, "option_expiry_date")
        Cols.Settlement = ColumnIndex(Spec, Columns, "settlement_type")
        Cols.Reset = ColumnIndex(Spec, Columns, "next_reset_date")
        HashContext Context, NettingSetIDs, NettingSetRegimes, NettingSetCount, Known
        AsOfText = Format$(Context.AsOf, "yyyy-mm-dd")

'------------------------------------------------------------------------------
' JUDGE EACH RECORD
'------------------------------------------------------------------------------
        For r = 1 To RowCount
            If Len(Values(r, Cols.ID)) > 0 Then
                If Not FactorOnly Then
                    CheckContextDates Values, Lines, r, Columns, Cols, Context.AsOf, AsOfText, Result, Findings
                    CheckContextCurrencies Values, Lines, r, Columns, Cols, Known, UCase$(Context.ReportingCcy), _
                                           Result, Findings
                End If
                CheckContextFactor Values, Lines, r, Columns, Cols, Known, UCase$(Context.Regime), Result, Findings
            End If
        Next r
        SortFindings Result, Findings
        Result.Accepted = (Result.FindingCount = 0)

End Sub


Private Sub HashContext( _
    ByRef Context As RunContext, _
    ByRef NettingSetIDs() As String, _
    ByRef NettingSetRegimes() As String, _
    ByVal NettingSetCount As Long, _
    ByRef Known As ContextTables)
'
'==============================================================================
' PURPOSE
'   The currencies of Context and its reporting currency, its factor keys
'   and the netting sets, in upper case, in tables SlotOf looks up, with
'   the regime of each factor and netting set in the slot's position.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Slot    As Long    'Slot of a key
    Dim n       As Long    'Entry counter

'------------------------------------------------------------------------------
' HASH
'------------------------------------------------------------------------------
        ReDim Known.CurrencyKeys(0 To TableSizeFor(Context.CurrencyCount + 1) - 1)
        ReDim Known.CurrencyUsed(0 To UBound(Known.CurrencyKeys))
        For n = 1 To Context.CurrencyCount
            AddKey Known.CurrencyKeys, Known.CurrencyUsed, UCase$(Context.Currencies(n))
        Next n
        AddKey Known.CurrencyKeys, Known.CurrencyUsed, UCase$(Context.ReportingCcy)
        ReDim Known.FactorKeys(0 To TableSizeFor(Context.FactorCount) - 1)
        ReDim Known.FactorUsed(0 To UBound(Known.FactorKeys))
        ReDim Known.FactorRegimes(0 To UBound(Known.FactorKeys))
        For n = 1 To Context.FactorCount
            Slot = AddKey(Known.FactorKeys, Known.FactorUsed, UCase$(Context.FactorKeys(n)))
            Known.FactorRegimes(Slot) = UCase$(Context.FactorRegimes(n))
        Next n
        ReDim Known.SetKeys(0 To TableSizeFor(NettingSetCount) - 1)
        ReDim Known.SetUsed(0 To UBound(Known.SetKeys))
        ReDim Known.SetRegimes(0 To UBound(Known.SetKeys))
        For n = 1 To NettingSetCount
            Slot = AddKey(Known.SetKeys, Known.SetUsed, UCase$(NettingSetIDs(n)))
            Known.SetRegimes(Slot) = UCase$(NettingSetRegimes(n))
        Next n

End Sub


Private Function AddKey( _
    ByRef Keys() As String, _
    ByRef Used() As Boolean, _
    ByVal Key As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   Put Key in its slot unless it is there already; return the slot.
'==============================================================================
'
        AddKey = SlotOf(Keys, Used, Key)
        Keys(AddKey) = Key
        Used(AddKey) = True

End Function


Private Function UsableField( _
    ByRef Values() As String, _
    ByVal r As Long, _
    ByVal c As Long, _
    ByRef Columns() As CsvColumn) _
    As String
'
'==============================================================================
' PURPOSE
'   The field of row r and column c when it is filled and of its type,
'   else "": a field with a problem has its own finding.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Code        As String    'Its problem's code, unused
    Dim Message     As String    'Its problem, unused

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        If Len(Values(r, c)) > 0 Then
            If Not FieldProblem(Values(r, c), Columns(c), Code, Message) Then
                UsableField = Values(r, c)
            End If
        End If

End Function


Private Function IsoSerial( _
    ByVal DateText As String) _
    As Double
'
'==============================================================================
' PURPOSE
'   The serial of a yyyy-mm-dd date that DateProblem accepted.
'==============================================================================
'
        IsoSerial = CDbl(DateSerial(CLng(Left$(DateText, 4)), CLng(Mid$(DateText, 6, 2)), CLng(Right$(DateText, 2))))

End Function


Private Sub CheckContextDates( _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByVal r As Long, _
    ByRef Columns() As CsvColumn, _
    ByRef Cols As ContextColumns, _
    ByVal AsOf As Double, _
    ByVal AsOfText As String, _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding)
'
'==============================================================================
'                              CheckContextDates
'------------------------------------------------------------------------------
' PURPOSE
'   The maturity, an option's expiry and an STM trade's next reset against
'   the reporting date, with CORE_Engine's MaturedText, ExpiredText and
'   ResetText. The maturity is the first of the maturity date, the end
'   date and the option expiry that can be read, as ReadTradeDates fills
'   it; the expiry is judged only when the trade has not matured, as a
'   run judges it only then.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Dates       As Variant    'The columns that may give the maturity, in order
    Dim Field       As String     'A field that can be read
    Dim Problem     As String     'Why a rule rejects the trade
    Dim Matured     As Boolean    'The trade has matured
    Dim i           As Long       'Index into Dates

'------------------------------------------------------------------------------
' MATURITY
'------------------------------------------------------------------------------
        Dates = Array(Cols.Maturity, Cols.EndDate, Cols.Expiry)
        For i = 0 To 2
            Field = UsableField(Values, r, CLng(Dates(i)), Columns)
            If Len(Field) > 0 Then
                Problem = CORE_Engine.MaturedText(IsoSerial(Field), AsOf)
                If Len(Problem) > 0 Then
                    Matured = True
                    AddFinding Result, Findings, CSV_CONTEXT_MATURED, Lines(r), r, Columns(Dates(i)).ColumnName, _
                               Problem & ": " & Columns(Dates(i)).ColumnName & " " & Field & ", reporting date " & AsOfText
                End If
                Exit For
            End If
        Next i

'------------------------------------------------------------------------------
' OPTION EXPIRY AND NEXT RESET
'------------------------------------------------------------------------------
        Field = UsableField(Values, r, Cols.Expiry, Columns)
        If Not Matured And UCase$(UsableField(Values, r, Cols.Instrument, Columns)) = "OPTION" And Len(Field) > 0 Then
            Problem = CORE_Engine.ExpiredText(IsoSerial(Field), AsOf)
            If Len(Problem) > 0 Then
                AddFinding Result, Findings, CSV_CONTEXT_EXPIRED, Lines(r), r, "option_expiry_date", _
                           Problem & ": option_expiry_date " & Field & ", reporting date " & AsOfText
            End If
        End If
        Field = UsableField(Values, r, Cols.Reset, Columns)
        If UCase$(UsableField(Values, r, Cols.Settlement, Columns)) = "STM" And Len(Field) > 0 Then
            Problem = CORE_Engine.ResetText(IsoSerial(Field), AsOf)
            If Len(Problem) > 0 Then
                AddFinding Result, Findings, CSV_CONTEXT_RESET, Lines(r), r, "next_reset_date", _
                           Problem & ": next_reset_date " & Field & ", reporting date " & AsOfText
            End If
        End If

End Sub


Private Sub CheckContextCurrencies( _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByVal r As Long, _
    ByRef Columns() As CsvColumn, _
    ByRef Cols As ContextColumns, _
    ByRef Known As ContextTables, _
    ByVal ReportingCcy As String, _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding)
'
'==============================================================================
'                            CheckContextCurrencies
'------------------------------------------------------------------------------
' PURPOSE
'   The notional and MtM currencies, and the two currencies of an FX pair
'   as CORE_Engine.NormalizePair orders them, against the FX table, with
'   CORE_Engine's NoRateText and NoPairRateText. A blank currency is the
'   reporting currency, or the notional currency for the MtM, and gives
'   no finding of its own. Once both currencies of the pair have a rate,
'   the notional currency, or ReportingCcy (upper case) for a blank one,
'   is one of them, as CORE_Engine requires (TR-FX-NOTIONAL, #678); a
'   notional currency that is not of its type is left to its own finding.
'
' UPDATED
'   2026-11-11
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Code        As String    'A currency, upper case
    Dim Notional    As String    'The notional currency, else ReportingCcy
    Dim Pair        As String    'The FX pair as NormalizePair writes it
    Dim OrderSign   As Double    'From NormalizePair: 0 when not a pair

'------------------------------------------------------------------------------
' NOTIONAL AND MTM
'------------------------------------------------------------------------------
        Code = UCase$(UsableField(Values, r, Cols.NotionalCcy, Columns))
        If Len(Code) > 0 Then
            If Not Known.CurrencyUsed(SlotOf(Known.CurrencyKeys, Known.CurrencyUsed, Code)) Then
                AddFinding Result, Findings, CSV_CONTEXT_CURRENCY, Lines(r), r, "notional_currency", _
                           CORE_Engine.NoRateText("notional", Code)
            End If
            Notional = Code
        ElseIf Len(Values(r, Cols.NotionalCcy)) = 0 Then
            Notional = ReportingCcy
        End If
        Code = UCase$(UsableField(Values, r, Cols.MtmCcy, Columns))
        If Len(Code) > 0 Then
            If Not Known.CurrencyUsed(SlotOf(Known.CurrencyKeys, Known.CurrencyUsed, Code)) Then
                AddFinding Result, Findings, CSV_CONTEXT_CURRENCY, Lines(r), r, "market_value_currency", _
                           CORE_Engine.NoRateText("MtM", Code)
            End If
        End If

'------------------------------------------------------------------------------
' FX PAIR
'------------------------------------------------------------------------------
        If UCase$(UsableField(Values, r, Cols.AssetClass, Columns)) <> "FX" Then
            Exit Sub
        End If
        Pair = UsableField(Values, r, Cols.RiskFactor, Columns)
        If Len(Pair) = 0 Then
            Exit Sub
        End If
        Pair = CORE_Engine.NormalizePair(Pair, OrderSign)
        If OrderSign = 0# Then
            Exit Sub
        End If
        If Not Known.CurrencyUsed(SlotOf(Known.CurrencyKeys, Known.CurrencyUsed, Left$(Pair, 3))) Then
            AddFinding Result, Findings, CSV_CONTEXT_PAIR, Lines(r), r, "risk_factor", _
                       CORE_Engine.NoPairRateText(Left$(Pair, 3), Pair)
        ElseIf Not Known.CurrencyUsed(SlotOf(Known.CurrencyKeys, Known.CurrencyUsed, Right$(Pair, 3))) Then
            AddFinding Result, Findings, CSV_CONTEXT_PAIR, Lines(r), r, "risk_factor", _
                       CORE_Engine.NoPairRateText(Right$(Pair, 3), Pair)
        ElseIf Len(Notional) > 0 And Notional <> Left$(Pair, 3) And Notional <> Right$(Pair, 3) Then
            AddFinding Result, Findings, CSV_CONTEXT_FX_NOTIONAL, Lines(r), r, "notional_currency", _
                       CORE_Engine.FxNotionalText(Notional, Pair)
        End If

End Sub


Private Sub CheckContextFactor( _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByVal r As Long, _
    ByRef Columns() As CsvColumn, _
    ByRef Cols As ContextColumns, _
    ByRef Known As ContextTables, _
    ByVal ParamsRegime As String, _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding)
'
'==============================================================================
'                              CheckContextFactor
'------------------------------------------------------------------------------
' PURPOSE
'   The trade's key in the factor table (CORE_Engine.FactorKey and
'   MissingFactorText), then, when its netting set is known, OT and the
'   factor row's regime against the netting set's (OtherRisksRegimeText,
'   or else FactorRegimeText). A finding is on the asset class for IR, FX
'   and OT, and on the sub-class otherwise. A blank sub-class gives a key
'   such as CR_, which no row has, as in a run.
'
' UPDATED
'   2026-10-31
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim AssetClass      As String    'Asset class, upper case
    Dim SubClass        As String    'Sub-class, upper case
    Dim Key             As String    'Factor key
    Dim ColumnName      As String    'Column of a finding
    Dim FactorSlot      As Long      'Slot of the key in the factor table
    Dim SetSlot         As Long      'Slot of the netting set
    Dim Regime          As String    'The netting set's regime
    Dim Problem         As String    'Why a rule rejects the trade

'------------------------------------------------------------------------------
' FACTOR
'------------------------------------------------------------------------------
        AssetClass = UCase$(UsableField(Values, r, Cols.AssetClass, Columns))
        If Len(AssetClass) = 0 Then
            Exit Sub
        End If
        SubClass = UCase$(UsableField(Values, r, Cols.SubClass, Columns))
        If AssetClass = "IR" Or AssetClass = "FX" Or AssetClass = "OT" Then
            ColumnName = "asset_class"
        ElseIf Len(SubClass) = 0 And Len(Values(r, Cols.SubClass)) > 0 Then
            Exit Sub
        Else
            ColumnName = "sub_class"
        End If
        Key = CORE_Engine.FactorKey(AssetClass, SubClass)
        FactorSlot = SlotOf(Known.FactorKeys, Known.FactorUsed, Key)
        If Not Known.FactorUsed(FactorSlot) Then
            AddFinding Result, Findings, CSV_CONTEXT_FACTOR, Lines(r), r, ColumnName, CORE_Engine.MissingFactorText(Key)
        End If

'------------------------------------------------------------------------------
' REGIME
'------------------------------------------------------------------------------
        SetSlot = SlotOf(Known.SetKeys, Known.SetUsed, UCase$(UsableField(Values, r, Cols.NS, Columns)))
        If Not Known.SetUsed(SetSlot) Then
            Exit Sub
        End If
        Regime = Known.SetRegimes(SetSlot)
        If Regime <> RG_CRR And Regime <> RG_BCBS Then
            Regime = ParamsRegime
        End If
        If AssetClass = "OT" Then
            Problem = CORE_Engine.OtherRisksRegimeText(Regime)
        End If
        If Len(Problem) > 0 Then
            AddFinding Result, Findings, CSV_CONTEXT_REGIME, Lines(r), r, "asset_class", Problem
        ElseIf Known.FactorUsed(FactorSlot) Then
            Problem = CORE_Engine.FactorRegimeText(Key, Known.FactorRegimes(FactorSlot), Regime)
            If Len(Problem) > 0 Then
                AddFinding Result, Findings, CSV_CONTEXT_REGIME, Lines(r), r, ColumnName, Problem
            End If
        End If

End Sub


Private Function SettlementOf( _
    ByRef Value As String) _
    As String
'
'==============================================================================
' PURPOSE
'   A settlement type in upper case, blank read as N as the engine reads it.
'==============================================================================
'
        SettlementOf = UCase$(Value)
        If Len(SettlementOf) = 0 Then
            SettlementOf = "N"
        End If

End Function


Private Function TableSizeFor( _
    ByVal Entries As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   A power of two of at least 16 slots and twice Entries, for the
'   open-addressing tables of CheckPortfolio.
'==============================================================================
'
        TableSizeFor = 16
        Do While TableSizeFor < 2 * Entries
            TableSizeFor = TableSizeFor * 2
        Loop

End Function


Private Function SlotOf( _
    ByRef Keys() As String, _
    ByRef Used() As Boolean, _
    ByRef Key As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   The slot of Key in an open-addressing table, or the empty slot where it
'   goes; keys are compared as binary strings, as CheckKeys compares them.
'==============================================================================
'
        SlotOf = HashOf(Key, UBound(Keys) + 1)
        Do While Used(SlotOf)
            If StrComp(Keys(SlotOf), Key, vbBinaryCompare) = 0 Then
                Exit Function
            End If
            SlotOf = (SlotOf + 1) And UBound(Keys)
        Loop

End Function


Private Function GroupTableSlot( _
    ByRef Keys() As String, _
    ByRef Numbers() As Long, _
    ByRef Key As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   As SlotOf, for a table whose slots hold an entry number, 0 when empty.
'==============================================================================
'
        GroupTableSlot = HashOf(Key, UBound(Keys) + 1)
        Do While Numbers(GroupTableSlot) > 0
            If StrComp(Keys(GroupTableSlot), Key, vbBinaryCompare) = 0 Then
                Exit Function
            End If
            GroupTableSlot = (GroupTableSlot + 1) And UBound(Keys)
        Loop

End Function


Private Function IsNonZeroNumber( _
    ByRef Value As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether Value is a number with a non-zero digit before its exponent,
'   as tools/csv_contract.is_nonzero_number tests it, without converting.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Mantissa        As String     'Digits before the exponent
    Dim ExponentText    As String     'The exponent, unused here
    Dim i               As Long       'Character counter

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
        If IsNumberForm(Value, True, Mantissa, ExponentText) Then
            For i = 1 To Len(Mantissa)
                If InStr(1, "123456789", Mid$(Mantissa, i, 1), vbBinaryCompare) > 0 Then
                    IsNonZeroNumber = True
                    Exit Function
                End If
            Next i
        End If

End Function


'
'------------------------------------------------------------------------------
'
'                                  DECODING
'
'------------------------------------------------------------------------------
'

Private Function DecodeUtf8( _
    ByRef Bytes() As Byte, _
    ByVal ByteCount As Long, _
    ByRef Text As String) _
    As Boolean
'
'==============================================================================
'                                 DecodeUtf8
'------------------------------------------------------------------------------
' PURPOSE
'   Decode the first ByteCount bytes as strict UTF-8, as Python's
'   bytes.decode("utf-8") does, after skipping a byte-order mark: an
'   overlong form, a surrogate, a code point above U+10FFFF, a stray or
'   missing continuation byte and a truncated sequence are all invalid.
'   Code points above U+FFFF become surrogate pairs.
'
' RETURNS
'   True and Text when the bytes are valid; False otherwise.
'
' UPDATED
'   2026-10-23
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Units()         As Byte       'UTF-16LE code units being written
    Dim UnitBytes       As Long       'Bytes of Units written
    Dim i               As Long       'Position in Bytes
    Dim Lead            As Long       'Lead byte of a sequence
    Dim Needed          As Long       'Continuation bytes the lead byte announces
    Dim Lowest          As Long       'Smallest valid second byte
    Dim Highest         As Long       'Largest valid second byte
    Dim CodePoint       As Long       'Code point decoded
    Dim k               As Long       'Continuation byte counter
    Dim Follower        As Long       'A continuation byte

'------------------------------------------------------------------------------
' DECODE
'------------------------------------------------------------------------------
        Text = vbNullString
        If ByteCount >= 3 Then
            If Bytes(0) = &HEF And Bytes(1) = &HBB And Bytes(2) = &HBF Then
                i = 3
            End If
        End If
        If i >= ByteCount Then
            DecodeUtf8 = True
            Exit Function
        End If
        ReDim Units(0 To 2 * (ByteCount - i) - 1)
        Do While i < ByteCount
            Lead = Bytes(i)
            Lowest = &H80
            Highest = &HBF
            Select Case Lead
                Case Is < &H80
                    Needed = 0
                    CodePoint = Lead
                Case &HC2 To &HDF
                    Needed = 1
                    CodePoint = Lead And &H1F
                Case &HE0 To &HEF
                    Needed = 2
                    CodePoint = Lead And &HF
                    If Lead = &HE0 Then Lowest = &HA0
                    If Lead = &HED Then Highest = &H9F
                Case &HF0 To &HF4
                    Needed = 3
                    CodePoint = Lead And &H7
                    If Lead = &HF0 Then Lowest = &H90
                    If Lead = &HF4 Then Highest = &H8F
                Case Else
                    Exit Function
            End Select
            If i + Needed >= ByteCount And Needed > 0 Then
                Exit Function
            End If
            For k = 1 To Needed
                Follower = Bytes(i + k)
                If k = 1 Then
                    If Follower < Lowest Or Follower > Highest Then Exit Function
                ElseIf Follower < &H80 Or Follower > &HBF Then
                    Exit Function
                End If
                CodePoint = CodePoint * 64 + (Follower And &H3F)
            Next k
            i = i + Needed + 1
            If CodePoint >= &H10000 Then
                CodePoint = CodePoint - &H10000
                WriteUnit Units, UnitBytes, &HD800& + CodePoint \ 1024
                WriteUnit Units, UnitBytes, &HDC00& + (CodePoint And &H3FF)
            Else
                WriteUnit Units, UnitBytes, CodePoint
            End If
        Loop
        ReDim Preserve Units(0 To UnitBytes - 1)
        Text = Units
        DecodeUtf8 = True

End Function


Private Sub WriteUnit( _
    ByRef Units() As Byte, _
    ByRef UnitBytes As Long, _
    ByVal CodeUnit As Long)
'
'==============================================================================
' PURPOSE
'   Append one UTF-16 code unit, low byte first.
'==============================================================================
'
        Units(UnitBytes) = CodeUnit And &HFF
        Units(UnitBytes + 1) = CodeUnit \ 256
        UnitBytes = UnitBytes + 2

End Sub


Private Function CountLineFeeds( _
    ByRef Text As String, _
    ByVal LastPosition As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   The number of line feeds in the first LastPosition characters of Text.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Found   As Long    'Position of the next line feed

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
        Found = InStr(1, Text, vbLf, vbBinaryCompare)
        Do While Found > 0 And Found <= LastPosition
            CountLineFeeds = CountLineFeeds + 1
            Found = InStr(Found + 1, Text, vbLf, vbBinaryCompare)
        Loop

End Function


'
'------------------------------------------------------------------------------
'
'                                  PARSING
'
'------------------------------------------------------------------------------
'

Private Sub ParseRecords( _
    ByRef Text As String, _
    ByVal MaxKept As Long, _
    ByRef RecordFields() As Variant, _
    ByRef RecordLines() As Long, _
    ByRef RecordTotal As Long, _
    ByRef SyntaxLine As Long, _
    ByRef SyntaxMessage As String, _
    ByVal Progress As Object, _
    ByVal ProgressFrom As Double, _
    ByVal ProgressSpan As Double)
'
'------------------------------------------------------------------------------
'                     SPLIT THE TEXT INTO RECORDS OF FIELDS
'------------------------------------------------------------------------------
' PURPOSE
'   Splits Text into records of fields: ";" between fields, CRLF or LF
'   between records, double quotes around a whole field, two of them for
'   one inside it
'
' WHY THIS EXISTS
'   The contract's syntax (docs/csv/CSV_CONTRACT.md), read without Excel;
'   parsing stops at the first syntax error, as tools/csv_contract.py does
'
' INPUTS
'   Text
'     The decoded file
'   MaxKept
'     The records kept, the header included; later records are parsed
'     and counted but not kept, so that a file of many short records
'     cannot exhaust memory before its record limit is reported
'   Progress, ProgressFrom, ProgressSpan
'     The object told how far the reading is (ReadCsvBytes), and the part
'     of its fraction the splitting covers; Progress Nothing for none
'
' RETURNS
'   RecordTotal, the records parsed; RecordFields(1 To the smaller of
'   RecordTotal and MaxKept), each a String array from 0, and the physical
'   line each kept record starts on; SyntaxLine and SyntaxMessage for a
'   syntax error, SyntaxLine 0 when there is none
'
' BEHAVIOR
'   - A syntax error is a quote inside an unquoted field, text after a
'     closing quote, a carriage return that does not end a line, or a
'     quoted field still open at the end
'   - Tells Progress the share of the text read, every PROGRESS_EVERY
'     records
'
' ERROR POLICY
'   None of its own; an error of Progress propagates
'
' DEPENDENCIES
'   NextOf, LineFeedsBetween, Earliest, LineEndLength, AddRecord,
'   ReportProgress
'
' NOTES
'   Each delimiter's next position is found with InStr and kept until the
'   parser passes it, so the text is scanned once per delimiter however
'   far apart they are. A quoted field is taken whole once its closing
'   quote is found, its doubled quotes replaced in one pass
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TextLength      As Long         'Characters of Text
    Dim Position        As Long         'Next character to read
    Dim CurrentLine     As Long         'Physical line of Position
    Dim StartLine       As Long         'Line the record starts on
    Dim QuoteLine       As Long         'Line a quoted field opens on
    Dim NextQuote       As Long         'Next double quote; 0 to look again, -1 for none
    Dim NextSemicolon   As Long         'Next ";"
    Dim NextLineFeed    As Long         'Next line feed
    Dim NextReturn      As Long         'Next carriage return
    Dim CloseAt         As Long         'Closing quote of a quoted field
    Dim FieldStart      As Long         'First character inside a quoted field
    Dim StopAt          As Long         'End of an unquoted field
    Dim Value           As String       'The field being read
    Dim Fields()        As String       'Fields of the record being read
    Dim FieldCount      As Long         'Fields read
    Dim Following       As String       'Character after a closing quote
    Dim Ending          As Long         'Length of the line end at Position

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Nothing read yet
        TextLength = Len(Text)
        Position = 1
        CurrentLine = 1
        RecordTotal = 0
        ReDim RecordFields(1 To 16)
        ReDim RecordLines(1 To 16)
        ReDim Fields(0 To 31)

'------------------------------------------------------------------------------
' READ RECORD BY RECORD
'------------------------------------------------------------------------------
        Do While Position <= TextLength
        'Say how far the reading is
            If RecordTotal Mod PROGRESS_EVERY = 0 Then
                ReportProgress Progress, ProgressFrom + ProgressSpan * (Position - 1) / TextLength, _
                               "splitting line " & CurrentLine
            End If
        'Read the fields of one record
            StartLine = CurrentLine
            FieldCount = 0
            Do
                If Mid$(Text, Position, 1) = """" Then
                'A quoted field, up to the quote that is not doubled
                    QuoteLine = CurrentLine
                    Position = Position + 1
                    FieldStart = Position
                    Do
                        CloseAt = NextOf(Text, """", Position, NextQuote)
                        If CloseAt = 0 Then
                            SyntaxLine = StartLine
                            SyntaxMessage = "quoted field opened on line " & QuoteLine & " is not closed"
                            Exit Sub
                        End If
                        CurrentLine = CurrentLine + LineFeedsBetween(Text, Position, CloseAt - 1, NextLineFeed)
                        If Mid$(Text, CloseAt + 1, 1) = """" Then
                            Position = CloseAt + 2
                        Else
                            Position = CloseAt + 1
                            Exit Do
                        End If
                    Loop
                    Value = Replace(Mid$(Text, FieldStart, CloseAt - FieldStart), """""", """", 1, -1, vbBinaryCompare)
                    Following = Mid$(Text, Position, 1)
                    If Len(Following) > 0 And Following <> CSV_DELIMITER And LineEndLength(Text, Position) = 0 Then
                        SyntaxLine = StartLine
                        SyntaxMessage = "text after a closing quote"
                        Exit Sub
                    End If
                Else
                'An unquoted field, up to the first delimiter, line end or quote
                    StopAt = TextLength + 1
                    StopAt = Earliest(StopAt, NextOf(Text, CSV_DELIMITER, Position, NextSemicolon))
                    StopAt = Earliest(StopAt, NextOf(Text, vbLf, Position, NextLineFeed))
                    StopAt = Earliest(StopAt, NextOf(Text, vbCr, Position, NextReturn))
                    StopAt = Earliest(StopAt, NextOf(Text, """", Position, NextQuote))
                    If StopAt <= TextLength Then
                        If Mid$(Text, StopAt, 1) = """" Then
                            SyntaxLine = StartLine
                            SyntaxMessage = "quote inside an unquoted field"
                            Exit Sub
                        End If
                        If Mid$(Text, StopAt, 1) = vbCr And Mid$(Text, StopAt + 1, 1) <> vbLf Then
                            SyntaxLine = StartLine
                            SyntaxMessage = "carriage return that does not end a line"
                            Exit Sub
                        End If
                    End If
                    Value = Mid$(Text, Position, StopAt - Position)
                    Position = StopAt
                End If
            'Keep the field; a delimiter means another follows
                If FieldCount > UBound(Fields) Then
                    ReDim Preserve Fields(0 To 2 * FieldCount - 1)
                End If
                Fields(FieldCount) = Value
                FieldCount = FieldCount + 1
                If Mid$(Text, Position, 1) = CSV_DELIMITER Then
                    Position = Position + 1
                Else
                    Exit Do
                End If
            Loop
        'Pass the line end and keep the record
            Ending = LineEndLength(Text, Position)
            Position = Position + Ending
            If Ending > 0 Then
                CurrentLine = CurrentLine + 1
            End If
            AddRecord RecordFields, RecordLines, RecordTotal, MaxKept, Fields, FieldCount, StartLine
        Loop

End Sub


Private Function NextOf( _
    ByRef Text As String, _
    ByVal Character As String, _
    ByVal Position As Long, _
    ByRef Cached As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   The position of the next Character at or after Position, 0 when there
'   is none. Cached keeps the last position found: 0 to look again, -1 when
'   the text holds no more.
'==============================================================================
'
        If Cached = -1 Then
            Exit Function
        End If
        If Cached < Position Then
            Cached = InStr(Position, Text, Character, vbBinaryCompare)
            If Cached = 0 Then
                Cached = -1
                Exit Function
            End If
        End If
        NextOf = Cached

End Function


Private Function LineFeedsBetween( _
    ByRef Text As String, _
    ByVal FirstPosition As Long, _
    ByVal LastPosition As Long, _
    ByRef Cached As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   The number of line feeds from FirstPosition to LastPosition, through
'   the line-feed position kept by the parser.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Found   As Long    'Position of the next line feed

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
        Found = NextOf(Text, vbLf, FirstPosition, Cached)
        Do While Found > 0 And Found <= LastPosition
            LineFeedsBetween = LineFeedsBetween + 1
            Found = NextOf(Text, vbLf, Found + 1, Cached)
        Loop

End Function


Private Function Earliest( _
    ByVal Current As Long, _
    ByVal Candidate As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   The smaller of two positions, a Candidate of 0 meaning none.
'==============================================================================
'
        Earliest = Current
        If Candidate > 0 And Candidate < Current Then
            Earliest = Candidate
        End If

End Function


Private Function LineEndLength( _
    ByRef Text As String, _
    ByVal Position As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   The length of the line end at Position: 2 for CRLF, 1 for LF, 0 for
'   none.
'==============================================================================
'
        If Mid$(Text, Position, 2) = vbCrLf Then
            LineEndLength = 2
        ElseIf Mid$(Text, Position, 1) = vbLf Then
            LineEndLength = 1
        End If

End Function


Private Sub AddRecord( _
    ByRef RecordFields() As Variant, _
    ByRef RecordLines() As Long, _
    ByRef RecordTotal As Long, _
    ByVal MaxKept As Long, _
    ByRef Fields() As String, _
    ByVal FieldCount As Long, _
    ByVal StartLine As Long)
'
'==============================================================================
' PURPOSE
'   Count a record of FieldCount fields and keep it while fewer than
'   MaxKept are kept, doubling the arrays when full.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Copy()  As String    'The record's fields
    Dim c       As Long      'Field counter

'------------------------------------------------------------------------------
' APPEND
'------------------------------------------------------------------------------
        RecordTotal = RecordTotal + 1
        If RecordTotal > MaxKept Then
            Exit Sub
        End If
        If RecordTotal > UBound(RecordLines) Then
            ReDim Preserve RecordFields(1 To 2 * UBound(RecordLines))
            ReDim Preserve RecordLines(1 To 2 * UBound(RecordLines))
        End If
        ReDim Copy(0 To FieldCount - 1)
        For c = 0 To FieldCount - 1
            Copy(c) = Fields(c)
        Next c
        RecordFields(RecordTotal) = Copy
        RecordLines(RecordTotal) = StartLine

End Sub


'
'------------------------------------------------------------------------------
'
'                                  CHECKING
'
'------------------------------------------------------------------------------
'

Private Function HeaderAccepted( _
    ByRef Header As Variant, _
    ByVal HeaderLine As Long, _
    ByRef Spec As CsvSpec, _
    ByRef Columns() As CsvColumn, _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding) _
    As Boolean
'
'==============================================================================
'                               HeaderAccepted
'------------------------------------------------------------------------------
' PURPOSE
'   Check that the header names every contract column exactly once, in
'   any order, with no other column; names are case-sensitive. Reports a
'   repeated or unknown name in header order, then each missing column in
'   contract order. A header of one field that contains a comma or a tab
'   is a file of another CSV dialect: it gets one CSV-DELIMITER finding
'   instead. A header that is exactly the column set of an earlier
'   version of the file, each column once in any order, is accepted
'   (#674): the version is told by the whole set, never by guessing.
'
' RETURNS
'   True when the header has no finding.
'
' UPDATED
'   2026-11-11
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Seen()      As Boolean    'Contract columns already named
    Dim h           As Long       'Header field counter
    Dim c           As Long       'Contract column counter
    Dim Earlier     As Long       'Earlier header field counter
    Dim Repeated    As Boolean    'The name was already in the header

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        If UBound(Header) = 0 Then
            If InStr(1, Header(0), ",", vbBinaryCompare) > 0 Then
                AddFinding Result, Findings, CSV_OTHER_DELIMITER, HeaderLine, 0, "", _
                           "the header is one field that contains ','; the delimiter is ';'"
                HeaderAccepted = False
                Exit Function
            ElseIf InStr(1, Header(0), vbTab, vbBinaryCompare) > 0 Then
                AddFinding Result, Findings, CSV_OTHER_DELIMITER, HeaderLine, 0, "", _
                           "the header is one field that contains a tab; the delimiter is ';'"
                HeaderAccepted = False
                Exit Function
            End If
        End If
        If IsEarlierHeader(Header, Spec) Then
            HeaderAccepted = True
            Exit Function
        End If
        ReDim Seen(1 To Spec.ColumnCount)
        For h = 0 To UBound(Header)
            Repeated = False
            For Earlier = 0 To h - 1
                If StrComp(Header(Earlier), Header(h), vbBinaryCompare) = 0 Then
                    Repeated = True
                    Exit For
                End If
            Next Earlier
            c = ColumnIndex(Spec, Columns, Header(h))
            If Repeated Then
                AddFinding Result, Findings, CSV_HEADER_DUPLICATE, HeaderLine, 0, Header(h), _
                           "column '" & Header(h) & "' repeats"
            ElseIf c = 0 Then
                AddFinding Result, Findings, CSV_HEADER_UNKNOWN, HeaderLine, 0, Header(h), _
                           "column '" & Header(h) & "' is not in the contract"
            End If
            If c > 0 Then
                Seen(c) = True
            End If
        Next h
        For c = 1 To Spec.ColumnCount
            If Not Seen(c) Then
                AddFinding Result, Findings, CSV_HEADER_MISSING, HeaderLine, 0, Columns(c).ColumnName, _
                           "column '" & Columns(c).ColumnName & "' is missing"
            End If
        Next c
        HeaderAccepted = (Result.FindingCount = 0)

End Function


Private Function IsEarlierHeader( _
    ByRef Header As Variant, _
    ByRef Spec As CsvSpec) _
    As Boolean
'
'==============================================================================
'                               IsEarlierHeader
'------------------------------------------------------------------------------
' PURPOSE
'   Whether the header names exactly the columns of an earlier version of
'   the file (Spec.EarlierColumns), each once, in any order (#674).
'
' UPDATED
'   2026-11-11
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Versions    As Variant    'The column sets of the earlier versions
    Dim Names       As Variant    'The columns of one of them
    Dim v           As Long       'Version counter
    Dim h           As Long       'Header field counter
    Dim Other       As Long       'Header field or name counter
    Dim Matched     As Boolean    'Every field so far is one of Names, once

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
        If Len(Spec.EarlierColumns) = 0 Then
            Exit Function
        End If
        Versions = Split(Spec.EarlierColumns, " ")
        For v = 0 To UBound(Versions)
            Names = Split(Versions(v), "|")
            Matched = (UBound(Names) = UBound(Header))
            For h = 0 To UBound(Header)
                If Not Matched Then
                    Exit For
                End If
                For Other = 0 To h - 1
                    If StrComp(Header(Other), Header(h), vbBinaryCompare) = 0 Then
                        Matched = False
                    End If
                Next Other
                If Matched Then
                    Matched = False
                    For Other = 0 To UBound(Names)
                        If StrComp(Names(Other), Header(h), vbBinaryCompare) = 0 Then
                            Matched = True
                            Exit For
                        End If
                    Next Other
                End If
            Next h
            If Matched Then
                IsEarlierHeader = True
                Exit Function
            End If
        Next v

End Function


Private Sub CheckBody( _
    ByRef RecordFields() As Variant, _
    ByRef RecordLines() As Long, _
    ByVal RecordTotal As Long, _
    ByRef Spec As CsvSpec, _
    ByRef Columns() As CsvColumn, _
    ByRef Rules() As CsvRule, _
    ByRef Result As CsvReadResult, _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByRef Findings() As CsvFinding, _
    ByVal Progress As Object, _
    ByVal ProgressFrom As Double, _
    ByVal ProgressSpan As Double)
'
'------------------------------------------------------------------------------
'                    CHECK EVERY RECORD AFTER THE HEADER
'------------------------------------------------------------------------------
' PURPOSE
'   Checks every record after the header: an empty line, the field count,
'   then each field and the rules between fields (CheckRecord); then the
'   keys across the records
'
' WHY THIS EXISTS
'   A file is accepted or rejected whole, with every finding about its
'   records reported at once
'
' INPUTS
'   RecordFields, RecordLines, RecordTotal
'     The records ParseRecords split, the header first
'   Spec, Columns, Rules
'     The file's contract
'   Progress, ProgressFrom, ProgressSpan
'     The object told how far the reading is (ReadCsvBytes), and the part
'     of its fraction the checks cover; Progress Nothing for none
'
' RETURNS
'   Values and Lines: each record with the header's field count, in
'   contract column order, except a record whose fields are all blank
'   (#467); Result.RecordCount, and the findings added to Result and
'   Findings
'
' BEHAVIOR
'   - A column the header of an earlier version lacks is blank in every
'     record (#674)
'   - Tells Progress the share of the records checked, every
'     PROGRESS_EVERY records
'
' ERROR POLICY
'   None of its own; an error of Progress propagates
'
' DEPENDENCIES
'   AddFinding, CheckRecord, CheckKeys, ReportProgress
'
' NOTES
'   None
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Header          As Variant    'Header fields
    Dim Position()      As Long       'Header position of each contract column; -1 when absent
    Dim Fields          As Variant    'Fields of a record
    Dim Row()           As String     'One record in contract order
    Dim RowCount        As Long       'Records kept
    Dim RowRecord()     As Long       'Record number of each kept record
    Dim r               As Long       'Record counter, the header being 1
    Dim c               As Long       'Contract column counter

'------------------------------------------------------------------------------
' MAP THE HEADER
'------------------------------------------------------------------------------
    'Find each contract column in the header; -1 when it is absent
        Header = RecordFields(1)
        ReDim Position(1 To Spec.ColumnCount)
        For c = 1 To Spec.ColumnCount
            Position(c) = -1
            For r = 0 To UBound(Header)
                If StrComp(Header(r), Columns(c).ColumnName, vbBinaryCompare) = 0 Then
                    Position(c) = r
                    Exit For
                End If
            Next r
        Next c
    'Room for every record
        If RecordTotal > 1 Then
            ReDim Values(1 To RecordTotal - 1, 1 To Spec.ColumnCount)
            ReDim Lines(1 To RecordTotal - 1)
            ReDim RowRecord(1 To RecordTotal - 1)
        End If
        ReDim Row(1 To Spec.ColumnCount)

'------------------------------------------------------------------------------
' CHECK EACH RECORD
'------------------------------------------------------------------------------
        For r = 2 To RecordTotal
        'Say how far the checks are
            If (r - 2) Mod PROGRESS_EVERY = 0 Then
                ReportProgress Progress, ProgressFrom + ProgressSpan * (r - 2) / (RecordTotal - 1), _
                               "checking record " & (r - 1) & " of " & (RecordTotal - 1)
            End If
        'An empty line, a wrong field count, or a record to check and keep
            Fields = RecordFields(r)
            If UBound(Fields) = 0 And Len(Fields(0)) = 0 Then
                AddFinding Result, Findings, CSV_BLANK_RECORD, RecordLines(r), r - 1, "", "empty line"
            ElseIf UBound(Fields) <> UBound(Header) Then
                AddFinding Result, Findings, CSV_FIELD_COUNT, RecordLines(r), r - 1, "", _
                           (UBound(Fields) + 1) & " fields, the header has " & (UBound(Header) + 1)
            Else
                For c = 1 To Spec.ColumnCount
                    If Position(c) < 0 Then
                        Row(c) = ""
                    Else
                        Row(c) = Fields(Position(c))
                    End If
                Next c
                If CheckRecord(Row, RecordLines(r), r - 1, Spec, Columns, Rules, Result, Findings) Then
                    RowCount = RowCount + 1
                    For c = 1 To Spec.ColumnCount
                        Values(RowCount, c) = Row(c)
                    Next c
                    Lines(RowCount) = RecordLines(r)
                    RowRecord(RowCount) = r - 1
                End If
            End If
        Next r

'------------------------------------------------------------------------------
' CHECK THE KEYS
'------------------------------------------------------------------------------
    'The keys across the records kept
        Result.RecordCount = RowCount
        If RowCount > 0 Then
            ReportProgress Progress, ProgressFrom + ProgressSpan, "checking the keys"
            CheckKeys Spec, Columns, RowCount, RowRecord, Result, Values, Lines, Findings
        End If

End Sub


Private Sub ReportProgress( _
    ByVal Progress As Object, _
    ByVal Fraction As Double, _
    ByVal Detail As String)
'
'------------------------------------------------------------------------------
'                      SAY HOW FAR THE READING IS
'------------------------------------------------------------------------------
' PURPOSE
'   Tells Progress, when there is one, the fraction of the reading done
'   and what is being done (#807)
'
' WHY THIS EXISTS
'   The reader runs inside Excel but writes nothing to it: the caller
'   decides what to do with the progress (ReadCsvBytes)
'
' INPUTS
'   Progress
'     An object with a method ReportProgress(Fraction, Detail); Nothing
'     for none
'   Fraction
'     The fraction done, from 0 to 1
'   Detail
'     What is being done
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing when Progress is Nothing
'
' ERROR POLICY
'   An error of Progress propagates
'
' DEPENDENCIES
'   Progress.ReportProgress, late bound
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
        If Progress Is Nothing Then Exit Sub
        Progress.ReportProgress Fraction, Detail

End Sub


Private Function CheckRecord( _
    ByRef Row() As String, _
    ByVal LineNumber As Long, _
    ByVal RecordNumber As Long, _
    ByRef Spec As CsvSpec, _
    ByRef Columns() As CsvColumn, _
    ByRef Rules() As CsvRule, _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding) _
    As Boolean
'
'==============================================================================
'                                 CheckRecord
'------------------------------------------------------------------------------
' PURPOSE
'   Check one record in contract order: a record whose fields are all
'   blank is one finding; otherwise each required field must be filled,
'   each filled field must be of its column's type, and each rule between
'   fields must hold. A rule that reads a field with a finding is not
'   judged.
'
' RETURNS
'   False for a blank record, which is not kept (#467); True otherwise.
'
' UPDATED
'   2026-10-26
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Flawed()    As Boolean    'Columns with a finding
    Dim Blank       As Boolean    'Every field is blank
    Dim Code        As String     'Finding code of a field
    Dim Message     As String     'Its message
    Dim c           As Long       'Contract column counter

'------------------------------------------------------------------------------
' BLANK RECORD
'------------------------------------------------------------------------------
        Blank = True
        For c = 1 To Spec.ColumnCount
            If Len(Row(c)) > 0 Then
                Blank = False
                Exit For
            End If
        Next c
        If Blank Then
            AddFinding Result, Findings, CSV_BLANK_RECORD, LineNumber, RecordNumber, "", "every field is blank"
            Exit Function
        End If

'------------------------------------------------------------------------------
' FIELDS
'------------------------------------------------------------------------------
        ReDim Flawed(1 To Spec.ColumnCount)
        For c = 1 To Spec.ColumnCount
            If Len(Row(c)) = 0 Then
                If Columns(c).Required Then
                    AddFinding Result, Findings, CSV_REQUIRED, LineNumber, RecordNumber, Columns(c).ColumnName, _
                               "required field is blank"
                    Flawed(c) = True
                End If
            ElseIf FieldProblem(Row(c), Columns(c), Code, Message) Then
                AddFinding Result, Findings, Code, LineNumber, RecordNumber, Columns(c).ColumnName, Message
                Flawed(c) = True
            End If
        Next c

'------------------------------------------------------------------------------
' RULES BETWEEN FIELDS
'------------------------------------------------------------------------------
        For c = 1 To Spec.RuleCount
            If Not RuleReadsFlawed(Spec, Columns, Rules(c), Flawed) Then
                CheckRule Row, Spec, Columns, Rules(c), LineNumber, RecordNumber, Result, Findings
            End If
        Next c
        CheckRecord = True

End Function


Private Function RuleReadsFlawed( _
    ByRef Spec As CsvSpec, _
    ByRef Columns() As CsvColumn, _
    ByRef Rule As CsvRule, _
    ByRef Flawed() As Boolean) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether any column the rule reads has a finding.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Names   As Variant    'Columns the rule reads
    Dim n       As Long       'Name counter

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        Names = Split(Rule.Columns, "|")
        For n = 0 To UBound(Names)
            If Flawed(ColumnIndex(Spec, Columns, CStr(Names(n)))) Then
                RuleReadsFlawed = True
                Exit Function
            End If
        Next n

End Function


Private Sub CheckRule( _
    ByRef Row() As String, _
    ByRef Spec As CsvSpec, _
    ByRef Columns() As CsvColumn, _
    ByRef Rule As CsvRule, _
    ByVal LineNumber As Long, _
    ByVal RecordNumber As Long, _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding)
'
'==============================================================================
'                                  CheckRule
'------------------------------------------------------------------------------
' PURPOSE
'   Judge one rule between fields of a record whose fields it reads have
'   no finding. "when": while the condition holds, each Required field must
'   be filled; otherwise each OtherwiseBlank field must be blank. "after"
'   and "above": when both fields are filled, the Later date or number
'   must be after or above the Earlier one.
'
' UPDATED
'   2026-10-23
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WhenNames   As Variant    'Condition columns
    Dim WhenValues  As Variant    'Their values
    Dim Names       As Variant    'Columns the rule constrains
    Dim Active      As Boolean    'The condition holds
    Dim LaterText   As String     'Later field
    Dim EarlierText As String     'Earlier field
    Dim Ordered     As Boolean    'Later is after or above Earlier
    Dim n           As Long       'Name counter

'------------------------------------------------------------------------------
' JUDGE
'------------------------------------------------------------------------------
        If Rule.Kind = "when" Then
            WhenNames = Split(Rule.WhenColumns, "|")
            WhenValues = Split(Rule.WhenValues, "|")
            Active = True
            For n = 0 To UBound(WhenNames)
                If StrComp(Row(ColumnIndex(Spec, Columns, CStr(WhenNames(n)))), CStr(WhenValues(n)), vbBinaryCompare) <> 0 Then
                    Active = False
                End If
            Next n
            Names = Split(IIf(Active, Rule.Required, Rule.OtherwiseBlank), "|")
            For n = 0 To UBound(Names)
                If Active And Len(Row(ColumnIndex(Spec, Columns, CStr(Names(n))))) = 0 Then
                    AddFinding Result, Findings, CSV_ROW_RULE, LineNumber, RecordNumber, CStr(Names(n)), _
                               Rule.Id & ": required when " & Rule.WhenColumns & " is " & Rule.WhenValues
                ElseIf Not Active And Len(Row(ColumnIndex(Spec, Columns, CStr(Names(n))))) > 0 Then
                    AddFinding Result, Findings, CSV_ROW_RULE, LineNumber, RecordNumber, CStr(Names(n)), _
                               Rule.Id & ": must be blank unless " & Rule.WhenColumns & " is " & Rule.WhenValues
                End If
            Next n
        Else
            LaterText = Row(ColumnIndex(Spec, Columns, Rule.Later))
            EarlierText = Row(ColumnIndex(Spec, Columns, Rule.Earlier))
            If Len(LaterText) > 0 And Len(EarlierText) > 0 Then
                If Rule.Kind = "after" Then
                    Ordered = (StrComp(LaterText, EarlierText, vbBinaryCompare) > 0)
                Else
                    Ordered = (Val(LaterText) > Val(EarlierText))
                End If
                If Not Ordered Then
                    AddFinding Result, Findings, CSV_ROW_RULE, LineNumber, RecordNumber, Rule.Later, _
                               Rule.Id & ": " & Rule.Later & " must be " & Rule.Kind & " " & Rule.Earlier
                End If
            End If
        End If

End Sub


Private Sub CheckKeys( _
    ByRef Spec As CsvSpec, _
    ByRef Columns() As CsvColumn, _
    ByVal RowCount As Long, _
    ByRef RowRecord() As Long, _
    ByRef Result As CsvReadResult, _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByRef Findings() As CsvFinding)
'
'==============================================================================
'                                  CheckKeys
'------------------------------------------------------------------------------
' PURPOSE
'   Report a reserved key and a key that repeats an earlier record. Keys
'   are compared in upper case, as the engine compares IDs with UCase$;
'   blank keys are left to the required-field check. A key of several
'   columns (Spec.Key "|"-joined, #832) is their values joined by a space,
'   judged only when every one is filled; its findings name the first
'   column, as the reference's do.
'
' METHOD
'   An open-addressing hash table of the upper-case keys, compared as
'   binary strings, so that no locale rule makes two keys equal.
'
' UPDATED
'   2026-12-11
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim KeyNames        As Variant    'Columns of the key
    Dim KeyColumns()    As Long       'Contract column of each
    Dim KeyName         As String     'First column of the key: the column of a finding
    Dim Part            As String     'Value of one key column
    Dim k               As Long       'Key column counter
    Dim Reserved        As Variant    'Reserved keys
    Dim TableSize       As Long       'Slots of the hash table, a power of two
    Dim TableKeys()     As String     'Upper-case key in each slot
    Dim TableRecord()   As Long       'Record of the first use; 0 for an empty slot
    Dim Key             As String     'The key, as written
    Dim Folded          As String     'The key in upper case
    Dim Slot            As Long       'Slot probed
    Dim IsReserved      As Boolean    'The key is reserved
    Dim r               As Long       'Kept record counter
    Dim n               As Long       'Reserved key counter

'------------------------------------------------------------------------------
' PREPARE
'------------------------------------------------------------------------------
        KeyNames = Split(Spec.Key, "|")
        ReDim KeyColumns(0 To UBound(KeyNames))
        For k = 0 To UBound(KeyNames)
            KeyColumns(k) = ColumnIndex(Spec, Columns, CStr(KeyNames(k)))
        Next k
        KeyName = CStr(KeyNames(0))
        Reserved = Split(Spec.ReservedKeys, "|")
        TableSize = 16
        Do While TableSize < 2 * RowCount
            TableSize = TableSize * 2
        Loop
        ReDim TableKeys(0 To TableSize - 1)
        ReDim TableRecord(0 To TableSize - 1)

'------------------------------------------------------------------------------
' CHECK EACH KEY
'------------------------------------------------------------------------------
        For r = 1 To RowCount
            Key = vbNullString
            For k = 0 To UBound(KeyColumns)
                Part = Values(r, KeyColumns(k))
                If Len(Part) = 0 Then
                    Key = vbNullString
                    Exit For
                End If
                Key = Key & IIf(k > 0, " ", vbNullString) & Part
            Next k
            If Len(Key) > 0 Then
                Folded = UCase$(Key)
                IsReserved = False
                For n = 0 To UBound(Reserved)
                    If StrComp(Folded, UCase$(CStr(Reserved(n))), vbBinaryCompare) = 0 Then
                        IsReserved = True
                    End If
                Next n
                If IsReserved Then
                    AddFinding Result, Findings, CSV_RESERVED_KEY, Lines(r), RowRecord(r), KeyName, _
                               "'" & Key & "' is reserved"
                Else
                    Slot = HashOf(Folded, TableSize)
                    Do While TableRecord(Slot) > 0
                        If StrComp(TableKeys(Slot), Folded, vbBinaryCompare) = 0 Then
                            Exit Do
                        End If
                        Slot = (Slot + 1) And (TableSize - 1)
                    Loop
                    If TableRecord(Slot) > 0 Then
                        AddFinding Result, Findings, CSV_DUPLICATE_KEY, Lines(r), RowRecord(r), KeyName, _
                                   "'" & Key & "' repeats record " & TableRecord(Slot)
                    Else
                        TableKeys(Slot) = Folded
                        TableRecord(Slot) = RowRecord(r)
                    End If
                End If
            End If
        Next r

End Sub


Private Function HashOf( _
    ByRef Key As String, _
    ByVal TableSize As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   A slot from 0 to TableSize - 1 for Key; TableSize is a power of two up
'   to 2^24, so that no intermediate value overflows a Long.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim i       As Long    'Character counter

'------------------------------------------------------------------------------
' HASH
'------------------------------------------------------------------------------
        For i = 1 To Len(Key)
            HashOf = (HashOf * 31 + (AscW(Mid$(Key, i, 1)) And &HFFFF&)) And (TableSize - 1)
        Next i

End Function


'
'------------------------------------------------------------------------------
'
'                                   FIELDS
'
'------------------------------------------------------------------------------
'

Private Function FieldProblem( _
    ByRef Value As String, _
    ByRef Column As CsvColumn, _
    ByRef Code As String, _
    ByRef Message As String) _
    As Boolean
'
'==============================================================================
'                                FieldProblem
'------------------------------------------------------------------------------
' PURPOSE
'   Check one filled field against its column, in the reference's order:
'   leading or trailing spaces (all types but text), a formula character
'   at the start (all types but numbers), the length (identifiers and
'   text, in characters), "|" and "#" (identifiers), control characters
'   (line breaks are allowed in text), then the type's own form, allowed
'   values and range; an LEI's check digits after its form (#831).
'
' RETURNS
'   True with Code and Message for the first problem; False when none.
'
' UPDATED
'   2026-11-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Kind        As String     'The column's type
    Dim Limit       As Long       'Length limit; 0 for none
    Dim First       As String     'First character

'------------------------------------------------------------------------------
' CHECKS COMMON TO THE TYPES
'------------------------------------------------------------------------------
        Code = vbNullString
        Message = vbNullString
        Kind = Column.Kind
        First = Left$(Value, 1)
        If Kind <> "text" And (IsSpace(First) Or IsSpace(Right$(Value, 1))) Then
            Code = CSV_TYPE
            Message = "leading or trailing spaces"
        ElseIf Kind <> "number" And Kind <> "integer" And _
               (First = "=" Or First = "+" Or First = "-" Or First = "@" Or First = vbTab Or First = vbCr) Then
            Code = CSV_FORMULA
            Message = "text starts with a formula character"
        Else
            If Kind = "id" Then Limit = CSV_ID_MAX_LENGTH
            If Kind = "text" Then Limit = CSV_TEXT_MAX_LENGTH
            If Limit > 0 And CharacterCount(Value) > Limit Then
                Code = CSV_LENGTH
                Message = CharacterCount(Value) & " characters, at most " & Limit
            ElseIf Kind = "id" And HasAnyOf(Value, CSV_ID_FORBIDDEN) Then
                Code = CSV_TYPE
                Message = "identifier contains | or #"
            ElseIf HasControl(Value, Kind = "text") Then
                Code = CSV_TYPE
                Message = "control character"
            End If
        End If
        If Len(Code) > 0 Then
            FieldProblem = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' THE TYPE'S OWN CHECKS
'------------------------------------------------------------------------------
        Select Case Kind
            Case "code", "flag"
                If Not IsAllowed(Value, Column.Allowed) Then
                    Code = CSV_ALLOWED
                    Message = "'" & Value & "' is not one of " & Replace(Column.Allowed, "|", ", ")
                End If
            Case "currency"
                If Not IsCurrencyCode(Value) Then
                    Code = CSV_TYPE
                    Message = "not a 3-letter code"
                End If
            Case "country"
                If Not IsCountryCode(Value) Then
                    Code = CSV_TYPE
                    Message = "not an assigned ISO 3166-1 alpha-2 code"
                End If
            Case "lei"
                If Not IsLeiForm(Value) Then
                    Code = CSV_TYPE
                    Message = "not 18 upper-case letters or digits and 2 check digits"
                ElseIf Not LeiChecksumOk(Value) Then
                    Code = CSV_TYPE
                    Message = "the LEI check digits do not pass ISO 7064 MOD 97-10"
                End If
            Case "integer", "number"
                NumberProblem Value, Column, Code, Message
            Case "date"
                DateProblem Value, Code, Message
            Case "datetime"
                DateTimeProblem Value, Code, Message
        End Select
        FieldProblem = (Len(Code) > 0)

End Function


Private Sub NumberProblem( _
    ByRef Value As String, _
    ByRef Column As CsvColumn, _
    ByRef Code As String, _
    ByRef Message As String)
'
'==============================================================================
'                                NumberProblem
'------------------------------------------------------------------------------
' PURPOSE
'   Check an integer or number: its form (an optional "-", no leading
'   zero, an optional fraction and, for a number, an optional exponent),
'   at most CSV_MAX_DIGITS significant digits, a magnitude a worksheet cell
'   holds, then the column's bounds. The magnitude is judged from the
'   digits and the exponent as text, so that no value overflows. Zeros
'   are skipped by position, never by shortening a string, so that a long
'   run of them costs one pass (#446).
'
' RETURNS
'   Code and Message for the first problem; unchanged when none.
'
' UPDATED
'   2026-10-23
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Mantissa        As String     'The digits and point before any exponent, without the sign
    Dim ExponentText    As String     'The exponent's digits and sign; "" for none
    Dim Digits          As String     'Mantissa without the point
    Dim IntegerDigits   As Long       'Digits before the point
    Dim FirstSignificant As Long      'Position of the first non-zero digit in Digits
    Dim LastSignificant As Long       'Position of the last non-zero digit in Digits
    Dim Significant     As String     'Significant digits, without leading or trailing zeros
    Dim Exponent        As Double     'Power of ten of the first significant digit
    Dim Number          As Double     'The value

'------------------------------------------------------------------------------
' FORM AND DIGITS
'------------------------------------------------------------------------------
        If Not IsNumberForm(Value, Column.Kind = "number", Mantissa, ExponentText) Then
            Code = CSV_TYPE
            Message = "'" & Value & "' is not " & IIf(Column.Kind = "integer", "an integer", "a number")
            Exit Sub
        End If
        Digits = Replace(Mantissa, ".", "")
        IntegerDigits = InStr(1, Mantissa & ".", ".", vbBinaryCompare) - 1
        FirstSignificant = FirstNonZero(Digits)
        If FirstSignificant > 0 Then
            LastSignificant = Len(Digits)
            Do While Mid$(Digits, LastSignificant, 1) = "0"
                LastSignificant = LastSignificant - 1
            Loop
            Significant = Mid$(Digits, FirstSignificant, LastSignificant - FirstSignificant + 1)
        End If
        If Len(Significant) > CSV_MAX_DIGITS Then
            Code = CSV_TYPE
            Message = "more than " & CSV_MAX_DIGITS & " significant digits"
            Exit Sub
        End If

'------------------------------------------------------------------------------
' MAGNITUDE
'------------------------------------------------------------------------------
        If Len(Significant) > 0 Then
            Exponent = IntegerDigits - FirstSignificant + ExponentValue(ExponentText)
            If Exponent >= LARGEST_EXPONENT Or Exponent < SMALLEST_EXPONENT Or _
               (Exponent = SMALLEST_EXPONENT And _
                StrComp(Left$(Significant & String$(CSV_MAX_DIGITS, "0"), CSV_MAX_DIGITS), _
                        SMALLEST_DIGITS, vbBinaryCompare) <= 0) Then
                Code = CSV_RANGE
                Message = "outside the magnitudes a worksheet cell can hold"
                Exit Sub
            End If
        End If

'------------------------------------------------------------------------------
' BOUNDS
'------------------------------------------------------------------------------
        Number = Val(Value)
        If Column.HasMin And Number < Column.MinValue Then
            Code = CSV_RANGE
            Message = "below " & Column.MinValue
        ElseIf Column.HasMinExclusive And Number <= Column.MinExclusive Then
            Code = CSV_RANGE
            Message = "not above " & Column.MinExclusive
        ElseIf Column.HasMax And Number > Column.MaxValue Then
            Code = CSV_RANGE
            Message = "above " & Column.MaxValue
        End If

End Sub


Private Function IsNumberForm( _
    ByRef Value As String, _
    ByVal AllowFraction As Boolean, _
    ByRef Mantissa As String, _
    ByRef ExponentText As String) _
    As Boolean
'
'==============================================================================
'                                IsNumberForm
'------------------------------------------------------------------------------
' PURPOSE
'   Whether Value is -?(0|[1-9][0-9]*), followed for a number by an
'   optional .[0-9]+ and an optional [eE][+-]?[0-9]+, with ASCII digits
'   only.
'
' RETURNS
'   True with the mantissa without its sign and the exponent's sign and
'   digits.
'
' UPDATED
'   2026-10-23
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position    As Long    'Next character
    Dim Start       As Long    'Start of the mantissa
    Dim Length      As Long    'Characters of Value

'------------------------------------------------------------------------------
' SIGN AND INTEGER PART
'------------------------------------------------------------------------------
        Length = Len(Value)
        Position = 1
        If Mid$(Value, Position, 1) = "-" Then
            Position = Position + 1
        End If
        Start = Position
        If Mid$(Value, Position, 1) = "0" Then
            Position = Position + 1
        ElseIf IsDigit(Mid$(Value, Position, 1)) Then
            Position = SkipDigits(Value, Position)
        Else
            Exit Function
        End If

'------------------------------------------------------------------------------
' FRACTION AND EXPONENT
'------------------------------------------------------------------------------
        If AllowFraction And Mid$(Value, Position, 1) = "." Then
            If Not IsDigit(Mid$(Value, Position + 1, 1)) Then
                Exit Function
            End If
            Position = SkipDigits(Value, Position + 1)
        End If
        Mantissa = Mid$(Value, Start, Position - Start)
        If AllowFraction And (Mid$(Value, Position, 1) = "e" Or Mid$(Value, Position, 1) = "E") Then
            Position = Position + 1
            Start = Position
            If Mid$(Value, Position, 1) = "+" Or Mid$(Value, Position, 1) = "-" Then
                Position = Position + 1
            End If
            If Not IsDigit(Mid$(Value, Position, 1)) Then
                Exit Function
            End If
            Position = SkipDigits(Value, Position)
            ExponentText = Mid$(Value, Start, Position - Start)
        End If
        IsNumberForm = (Position = Length + 1)

End Function


Private Function SkipDigits( _
    ByRef Value As String, _
    ByVal Position As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   The position after the ASCII digits that start at Position.
'==============================================================================
'
        SkipDigits = Position
        Do While IsDigit(Mid$(Value, SkipDigits, 1))
            SkipDigits = SkipDigits + 1
        Loop

End Function


Private Function IsDigit( _
    ByVal Character As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether Character is one ASCII digit; "" is not.
'==============================================================================
'
        If Len(Character) = 1 Then
            IsDigit = (AscW(Character) >= 48 And AscW(Character) <= 57)
        End If

End Function


Private Function FirstNonZero( _
    ByRef Digits As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   The position of the first digit other than 0; 0 when there is none.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim i       As Long    'Digit counter

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
        For i = 1 To Len(Digits)
            If Mid$(Digits, i, 1) <> "0" Then
                FirstNonZero = i
                Exit Function
            End If
        Next i

End Function


Private Function ExponentValue( _
    ByVal ExponentText As String) _
    As Double
'
'==============================================================================
' PURPOSE
'   The exponent of a number, "" being 0; any exponent of more than nine
'   digits counts as +/-1E9, which is beyond every limit, so that no
'   exponent overflows.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Negative    As Boolean    'The exponent is negative
    Dim Digits      As String     'Its digits without leading zeros
    Dim Start       As Long       'Position of the first digit other than 0

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
        Negative = (Left$(ExponentText, 1) = "-")
        Start = 1
        If Left$(ExponentText, 1) = "-" Or Left$(ExponentText, 1) = "+" Then
            Start = 2
        End If
        Do While Mid$(ExponentText, Start, 1) = "0"
            Start = Start + 1
        Loop
        Digits = Mid$(ExponentText, Start)
        If Len(Digits) > 9 Then
            ExponentValue = 1000000000#
        ElseIf Len(Digits) > 0 Then
            ExponentValue = Val(Digits)
        End If
        If Negative Then
            ExponentValue = -ExponentValue
        End If

End Function


Private Sub DateProblem( _
    ByRef Value As String, _
    ByRef Code As String, _
    ByRef Message As String)
'
'==============================================================================
'                                 DateProblem
'------------------------------------------------------------------------------
' PURPOSE
'   Check a yyyy-mm-dd date: ASCII digits in that form, a real day of the
'   Gregorian calendar from year 1, then the contract's range, compared as
'   text, which orders yyyy-mm-dd dates correctly.
'
' RETURNS
'   Code and Message for the problem; unchanged when none.
'
' UPDATED
'   2026-10-23
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim YearNumber      As Long       'Year
    Dim MonthNumber     As Long       'Month
    Dim DayNumber       As Long       'Day
    Dim i               As Long       'Character counter
    Dim WellFormed      As Boolean    'Digits and dashes in place

'------------------------------------------------------------------------------
' FORM
'------------------------------------------------------------------------------
        WellFormed = (Len(Value) = 10)
        For i = 1 To Len(Value)
            If i = 5 Or i = 8 Then
                If Mid$(Value, i, 1) <> "-" Then WellFormed = False
            ElseIf Not IsDigit(Mid$(Value, i, 1)) Then
                WellFormed = False
            End If
        Next i
        If Not WellFormed Then
            Code = CSV_TYPE
            Message = "'" & Value & "' is not a yyyy-mm-dd date"
            Exit Sub
        End If

'------------------------------------------------------------------------------
' CALENDAR AND RANGE
'------------------------------------------------------------------------------
        YearNumber = Val(Left$(Value, 4))
        MonthNumber = Val(Mid$(Value, 6, 2))
        DayNumber = Val(Mid$(Value, 9, 2))
        If YearNumber < 1 Or MonthNumber < 1 Or MonthNumber > 12 Or DayNumber < 1 Or _
           DayNumber > DaysInMonth(YearNumber, MonthNumber) Then
            Code = CSV_TYPE
            Message = "'" & Value & "' is not a calendar date"
        ElseIf StrComp(Value, CSV_DATE_MIN, vbBinaryCompare) < 0 Or _
               StrComp(Value, CSV_DATE_MAX, vbBinaryCompare) > 0 Then
            Code = CSV_RANGE
            Message = "outside " & CSV_DATE_MIN & " to " & CSV_DATE_MAX
        End If

End Sub


Private Sub DateTimeProblem( _
    ByRef Value As String, _
    ByRef Code As String, _
    ByRef Message As String)
'
'==============================================================================
'                               DateTimeProblem
'------------------------------------------------------------------------------
' PURPOSE
'   Check a yyyy-mm-dd hh:mm:ss local time (#832): ASCII digits in that
'   form, the date as DateProblem judges it, then a time of day from
'   00:00:00 to 23:59:59.
'
' RETURNS
'   Code and Message for the problem; unchanged when none.
'
' UPDATED
'   2026-12-11
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim DayText         As String     'The first ten characters
    Dim CharIndex       As Long       'Character counter
    Dim WellFormed      As Boolean    'Digits, dashes, the space and colons in place

'------------------------------------------------------------------------------
' FORM
'------------------------------------------------------------------------------
        WellFormed = (Len(Value) = 19)
        For CharIndex = 1 To Len(Value)
            Select Case CharIndex
                Case 5, 8
                    If Mid$(Value, CharIndex, 1) <> "-" Then WellFormed = False
                Case 11
                    If Mid$(Value, CharIndex, 1) <> " " Then WellFormed = False
                Case 14, 17
                    If Mid$(Value, CharIndex, 1) <> ":" Then WellFormed = False
                Case Else
                    If Not IsDigit(Mid$(Value, CharIndex, 1)) Then WellFormed = False
            End Select
        Next CharIndex
        If Not WellFormed Then
            Code = CSV_TYPE
            Message = "'" & Value & "' is not a yyyy-mm-dd hh:mm:ss date and time"
            Exit Sub
        End If

'------------------------------------------------------------------------------
' DATE, THEN TIME OF DAY
'------------------------------------------------------------------------------
        DayText = Left$(Value, 10)
        DateProblem DayText, Code, Message
        If Len(Code) > 0 Then Exit Sub
        If Val(Mid$(Value, 12, 2)) > 23 Or Val(Mid$(Value, 15, 2)) > 59 Or Val(Mid$(Value, 18, 2)) > 59 Then
            Code = CSV_TYPE
            Message = "'" & Value & "' is not a time of day"
        End If

End Sub


Private Function DaysInMonth( _
    ByVal YearNumber As Long, _
    ByVal MonthNumber As Long) _
    As Long
'
'==============================================================================
' PURPOSE
'   The days of a month of the proleptic Gregorian calendar.
'==============================================================================
'
        Select Case MonthNumber
            Case 4, 6, 9, 11
                DaysInMonth = 30
            Case 2
                If (YearNumber Mod 4 = 0 And YearNumber Mod 100 <> 0) Or YearNumber Mod 400 = 0 Then
                    DaysInMonth = 29
                Else
                    DaysInMonth = 28
                End If
            Case Else
                DaysInMonth = 31
        End Select

End Function


'
'------------------------------------------------------------------------------
'
'                                 CHARACTERS
'
'------------------------------------------------------------------------------
'

Private Function IsSpace( _
    ByVal Character As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether Character is one Python removes with str.strip; "" is not.
'==============================================================================
'
        If Len(Character) = 1 Then
            IsSpace = (InStr(1, SPACE_CODES, "|" & (AscW(Character) And &HFFFF&) & "|", vbBinaryCompare) > 0)
        End If

End Function


Private Function HasControl( _
    ByRef Value As String, _
    ByVal AllowLineBreaks As Boolean) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether Value holds a control character (Unicode category Cc: U+0000
'   to U+001F and U+007F to U+009F), a line feed or carriage return
'   excepted when AllowLineBreaks.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CodeUnit    As Long    'A UTF-16 code unit
    Dim i           As Long    'Character counter

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        For i = 1 To Len(Value)
            CodeUnit = AscW(Mid$(Value, i, 1)) And &HFFFF&
            If CodeUnit <= &H1F Or (CodeUnit >= &H7F And CodeUnit <= &H9F) Then
                If Not (AllowLineBreaks And (CodeUnit = 10 Or CodeUnit = 13)) Then
                    HasControl = True
                    Exit Function
                End If
            End If
        Next i

End Function


Private Function CharacterCount( _
    ByRef Value As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   The number of characters (code points) of Value: a surrogate pair is
'   one character, as in the reference.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CodeUnit    As Long    'A UTF-16 code unit
    Dim i           As Long    'Code unit counter

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
        CharacterCount = Len(Value)
        For i = 1 To Len(Value)
            CodeUnit = AscW(Mid$(Value, i, 1)) And &HFFFF&
            If CodeUnit >= &HDC00& And CodeUnit <= &HDFFF& Then
                CharacterCount = CharacterCount - 1
            End If
        Next i

End Function


Private Function HasAnyOf( _
    ByRef Value As String, _
    ByVal Characters As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether Value holds any of Characters.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim i       As Long    'Character counter

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        For i = 1 To Len(Characters)
            If InStr(1, Value, Mid$(Characters, i, 1), vbBinaryCompare) > 0 Then
                HasAnyOf = True
                Exit Function
            End If
        Next i

End Function


Private Function IsAllowed( _
    ByRef Value As String, _
    ByVal Allowed As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether Value is exactly one of the "|"-separated Allowed values.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Values  As Variant    'Allowed values
    Dim n       As Long       'Value counter

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        Values = Split(Allowed, "|")
        For n = 0 To UBound(Values)
            If StrComp(Value, CStr(Values(n)), vbBinaryCompare) = 0 Then
                IsAllowed = True
                Exit Function
            End If
        Next n

End Function


Private Function IsCurrencyCode( _
    ByRef Value As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether Value is three ASCII capital letters.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CodeUnit    As Long    'A UTF-16 code unit
    Dim i           As Long    'Character counter

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        If Len(Value) <> 3 Then
            Exit Function
        End If
        For i = 1 To 3
            CodeUnit = AscW(Mid$(Value, i, 1)) And &HFFFF&
            If CodeUnit < 65 Or CodeUnit > 90 Then
                Exit Function
            End If
        Next i
        IsCurrencyCode = True

End Function


Private Function IsCountryCode( _
    ByRef Value As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether Value is two ASCII capital letters (#831) and one of the
'   assigned ISO 3166-1 alpha-2 codes of CSV_COUNTRY_CODES (#863).
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CodeUnit    As Long    'A UTF-16 code unit
    Dim i           As Long    'Character counter

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        If Len(Value) <> 2 Then
            Exit Function
        End If
        For i = 1 To 2
            CodeUnit = AscW(Mid$(Value, i, 1)) And &HFFFF&
            If CodeUnit < 65 Or CodeUnit > 90 Then
                Exit Function
            End If
        Next i
    'One of the assigned codes, each listed between two bars
        IsCountryCode = VBA.InStr(1, CSV_COUNTRY_CODES, "|" & Value & "|", vbBinaryCompare) > 0

End Function


Private Function IsLeiForm( _
    ByRef Value As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether Value has the form of an LEI (ISO 17442, #831): 18 ASCII
'   capital letters or digits, then 2 digits.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CodeUnit    As Long    'A UTF-16 code unit
    Dim i           As Long    'Character counter

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        If Len(Value) <> 20 Then
            Exit Function
        End If
        For i = 1 To 20
            CodeUnit = AscW(Mid$(Value, i, 1)) And &HFFFF&
            If CodeUnit >= 48 And CodeUnit <= 57 Then
                'A digit is allowed everywhere
            ElseIf CodeUnit < 65 Or CodeUnit > 90 Or i > 18 Then
                Exit Function
            End If
        Next i
        IsLeiForm = True

End Function


Private Function LeiChecksumOk( _
    ByRef Value As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether an LEI of the right form passes ISO 7064 MOD 97-10 (#831):
'   each letter becomes its number from 10 (A) to 35 (Z), and the whole
'   number, check digits included, leaves 1 when divided by 97. The
'   remainder is carried digit by digit, so no number grows beyond a Long,
'   as tools/csv_contract.py computes it.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CodeUnit    As Long      'A UTF-16 code unit
    Dim Digits      As String    'The digits of one character
    Dim Remainder   As Long      'Remainder so far
    Dim i           As Long      'Character counter
    Dim j           As Long      'Digit counter

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        For i = 1 To Len(Value)
            CodeUnit = AscW(Mid$(Value, i, 1)) And &HFFFF&
            If CodeUnit >= 65 Then
                Digits = CStr(CodeUnit - 55)
            Else
                Digits = CStr(CodeUnit - 48)
            End If
            For j = 1 To Len(Digits)
                Remainder = (Remainder * 10 + (AscW(Mid$(Digits, j, 1)) - 48)) Mod 97
            Next j
        Next i
        LeiChecksumOk = (Remainder = 1)

End Function


Public Function IsValidLei( _
    ByVal Value As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                         TELL WHETHER A TEXT IS AN LEI
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether Value is an LEI (ISO 17442) as the CSV contract checks
'   one (#831): 18 capital letters or digits, then 2 check digits that
'   pass ISO 7064 MOD 97-10
'
' WHY THIS EXISTS
'   The run checks the LEIs on the Counterparties sheet with the rule the
'   CSV reader applies to a file, so that a typed and a loaded LEI are
'   judged alike
'
' INPUTS
'   Value
'     The text to check, as entered; leading or trailing spaces fail
'
' RETURNS
'   True for a well-formed LEI whose check digits pass; False otherwise
'
' BEHAVIOR
'   - Checks the form (IsLeiForm), then the check digits (LeiChecksumOk)
'
' ERROR POLICY
'   None: nothing it does can raise
'
' DEPENDENCIES
'   IsLeiForm, LeiChecksumOk
'
' NOTES
'   Whether the LEI is assigned to an entity is not checked
'
' UPDATED
'   2026-11-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'The form first: the check digits are computed over a valid form only
        If IsLeiForm(Value) Then
            IsValidLei = LeiChecksumOk(Value)
        End If

End Function


Public Function IsValidCountry( _
    ByVal Value As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                      TELL WHETHER A TEXT IS A COUNTRY CODE
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether Value is an assigned ISO 3166-1 alpha-2 country code,
'   as the CSV contract checks one (#831, #863)
'
' WHY THIS EXISTS
'   The run checks the countries on the Counterparties sheet with the rule
'   the CSV reader applies to a file
'
' INPUTS
'   Value
'     The text to check, as entered
'
' RETURNS
'   True for two ASCII capital letters that CSV_COUNTRY_CODES lists;
'   False otherwise
'
' BEHAVIOR
'   - Checks the form and the list of assigned codes (IsCountryCode)
'
' ERROR POLICY
'   None: nothing it does can raise
'
' DEPENDENCIES
'   IsCountryCode
'
' NOTES
'   The list is docs/csv/iso3166-1.csv, which the Lists sheet holds too
'
' UPDATED
'   2026-11-30
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Two capital letters
        IsValidCountry = IsCountryCode(Value)

End Function


'
'------------------------------------------------------------------------------
'
'                                  RESULTS
'
'------------------------------------------------------------------------------
'

Private Function ColumnIndex( _
    ByRef Spec As CsvSpec, _
    ByRef Columns() As CsvColumn, _
    ByVal ColumnName As String) _
    As Long
'
'==============================================================================
' PURPOSE
'   The contract column named ColumnName, case-sensitive; 0 when none.
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim c       As Long    'Column counter

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
        For c = 1 To Spec.ColumnCount
            If StrComp(Columns(c).ColumnName, ColumnName, vbBinaryCompare) = 0 Then
                ColumnIndex = c
                Exit Function
            End If
        Next c

End Function


Private Sub StartResult( _
    ByRef Result As CsvReadResult, _
    ByRef Spec As CsvSpec, _
    ByRef Values() As String, _
    ByRef Lines() As Long, _
    ByRef Findings() As CsvFinding)
'
'==============================================================================
' PURPOSE
'   Empty Result and its arrays for a read of Spec's kind.
'==============================================================================
'
        Result.Kind = Spec.Kind
        Result.Accepted = False
        Result.Readable = False
        Result.RecordCount = 0
        Result.ColumnCount = Spec.ColumnCount
        Result.FindingCount = 0
        Erase Values
        Erase Lines
        ReDim Findings(1 To 16)

End Sub


Private Function HasStructuralFinding( _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding) _
    As Boolean
'
'==============================================================================
'                             HasStructuralFinding
'------------------------------------------------------------------------------
' PURPOSE
'   Tell whether any finding is one of STRUCTURAL_CODES.
'
' UPDATED
'   2026-10-26
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim f   As Long    'Finding counter

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
        For f = 1 To Result.FindingCount
            If InStr(1, STRUCTURAL_CODES, "|" & Findings(f).Code & "|", vbBinaryCompare) > 0 Then
                HasStructuralFinding = True
                Exit Function
            End If
        Next f

End Function


Private Sub AddFinding( _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding, _
    ByVal Code As String, _
    ByVal LineNumber As Long, _
    ByVal RecordNumber As Long, _
    ByVal ColumnName As String, _
    ByVal Message As String)
'
'==============================================================================
' PURPOSE
'   Append one finding, doubling the array when full.
'==============================================================================
'
        Result.FindingCount = Result.FindingCount + 1
        If Result.FindingCount > UBound(Findings) Then
            ReDim Preserve Findings(1 To 2 * UBound(Findings))
        End If
        With Findings(Result.FindingCount)
            .Code = Code
            .LineNumber = LineNumber
            .RecordNumber = RecordNumber
            .ColumnName = ColumnName
            .Message = Message
        End With

End Sub


Private Sub SortFindings( _
    ByRef Result As CsvReadResult, _
    ByRef Findings() As CsvFinding)
'
'==============================================================================
'                                SortFindings
'------------------------------------------------------------------------------
' PURPOSE
'   Sort the findings by record, line, column and code, as the reference
'   does, and trim the array to them. A merge sort keeps equal findings in
'   the order they were found.
'
' UPDATED
'   2026-10-23
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Order()         As Long       'Finding indices in sorted order
    Dim Spare()         As Long       'Work array of the merge
    Dim Codes()         As String     'Codes in sorted order
    Dim LineNumbers()   As Long       'Lines in sorted order
    Dim RecordNumbers() As Long       'Records in sorted order
    Dim ColumnNames()   As String     'Columns in sorted order
    Dim Messages()      As String     'Messages in sorted order
    Dim RunWidth        As Long       'Length of the runs being merged
    Dim Low             As Long       'Start of the left run
    Dim Middle          As Long       'End of the left run
    Dim High            As Long       'End of the right run
    Dim i               As Long       'Left run position
    Dim j               As Long       'Right run position
    Dim k               As Long       'Merged position
    Dim n               As Long       'Number of findings
    Dim TakeLeft        As Boolean    'The next finding comes from the left run

'------------------------------------------------------------------------------
' MERGE RUNS OF GROWING WIDTH
'------------------------------------------------------------------------------
        n = Result.FindingCount
        If n = 0 Then
            Erase Findings
            Exit Sub
        End If
        ReDim Order(1 To n)
        ReDim Spare(1 To n)
        For k = 1 To n
            Order(k) = k
        Next k
        RunWidth = 1
        Do While RunWidth < n
            Low = 1
            Do While Low <= n
                Middle = Low + RunWidth - 1
                If Middle > n Then Middle = n
                High = Low + 2 * RunWidth - 1
                If High > n Then High = n
                i = Low
                j = Middle + 1
                For k = Low To High
                    'VBA evaluates both sides of And and Or, so each index is
                    'tested before it is used.
                    If i > Middle Then
                        TakeLeft = False
                    ElseIf j > High Then
                        TakeLeft = True
                    Else
                        TakeLeft = Not FindingBefore(Findings(Order(j)), Findings(Order(i)))
                    End If
                    If TakeLeft Then
                        Spare(k) = Order(i)
                        i = i + 1
                    Else
                        Spare(k) = Order(j)
                        j = j + 1
                    End If
                Next k
                Low = High + 1
            Loop
            For k = 1 To n
                Order(k) = Spare(k)
            Next k
            RunWidth = RunWidth * 2
        Loop

'------------------------------------------------------------------------------
' REORDER
'------------------------------------------------------------------------------
    'Field by field, through copies, so that no finding is overwritten
    'before it is read.
        ReDim Codes(1 To n)
        ReDim LineNumbers(1 To n)
        ReDim RecordNumbers(1 To n)
        ReDim ColumnNames(1 To n)
        ReDim Messages(1 To n)
        For k = 1 To n
            Codes(k) = Findings(Order(k)).Code
            LineNumbers(k) = Findings(Order(k)).LineNumber
            RecordNumbers(k) = Findings(Order(k)).RecordNumber
            ColumnNames(k) = Findings(Order(k)).ColumnName
            Messages(k) = Findings(Order(k)).Message
        Next k
        For k = 1 To n
            Findings(k).Code = Codes(k)
            Findings(k).LineNumber = LineNumbers(k)
            Findings(k).RecordNumber = RecordNumbers(k)
            Findings(k).ColumnName = ColumnNames(k)
            Findings(k).Message = Messages(k)
        Next k

End Sub


Private Function FindingBefore( _
    ByRef First As CsvFinding, _
    ByRef Second As CsvFinding) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Whether First sorts strictly before Second: by record, line, column and
'   code, the texts compared as binary strings.
'==============================================================================
'
        If First.RecordNumber <> Second.RecordNumber Then
            FindingBefore = (First.RecordNumber < Second.RecordNumber)
        ElseIf First.LineNumber <> Second.LineNumber Then
            FindingBefore = (First.LineNumber < Second.LineNumber)
        ElseIf StrComp(First.ColumnName, Second.ColumnName, vbBinaryCompare) <> 0 Then
            FindingBefore = (StrComp(First.ColumnName, Second.ColumnName, vbBinaryCompare) < 0)
        Else
            FindingBefore = (StrComp(First.Code, Second.Code, vbBinaryCompare) < 0)
        End If

End Function
