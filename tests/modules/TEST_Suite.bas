Attribute VB_Name = "TEST_Suite"
'==============================================================================
' MODULE: TEST_Suite
'------------------------------------------------------------------------------
' PURPOSE
'   Run every test suite in one go and print only a summary: one line per
'   suite with its verdict, counts and duration, the failure lines of any
'   suite that failed, and a final RESULT line. The suites still print
'   their full logs when they are run on their own. Certify runs the
'   harness and every suite once each, on its own, and then Test_RunAll,
'   writing each report to its own log file of an evidence bundle, first
'   line CANDIDATE= (#535). Verify runs Test_RunAll once into summary.log,
'   for the quick check of a pull request, which is no evidence bundle
'   (#618). Smoke runs Test_RunSmoke, the harness and the calculation
'   suites, once into summary.log, for the smoke check of a pull request
'   (#801).
'
' PUBLIC SURFACE
'   Test_RunAll runs the suites; Test_RunSmoke the smoke test. Say is the print routine of every suite,
'   of TEST_CaseRunner and of TEST_Benchmark: it writes to the Immediate
'   window, or during Test_RunAll records the RESULT and FAILURE lines
'   instead; while Certify runs, every printed line is also written to
'   the open log file. Certify, CertificationReady and
'   CertificationReferences are called by tools\Certify-SACCR.ps1 through
'   Application.Run, Verify by tools\Verify-SACCR-Branch.ps1 -Quick and
'   Smoke by tools\Verify-SACCR-Branch.ps1 -Smoke; Benchmark and
'   ReportsAtScale (#839) by -Quick after the sheet review; Phases by
'   -Benchmark, once per portfolio (#917).
'   Option Private Module keeps them out of the external workbook
'   automation API.
'
' DEPENDENCIES
'   CORE_Export.Utf8Bytes, to write the log files as UTF-8; TEST_Harness, TEST_Formulas, TEST_MainState, TEST_Cases,
'   TEST_InputValidation, TEST_Aggregation, TEST_Invariants,
'   TEST_Reconcile, TEST_CsvReader, TEST_Import and TEST_FormulaRandom, with TEST_CaseRunner
'   for TEST_Cases, TEST_InputValidation, TEST_Aggregation and
'   TEST_Invariants, TEST_ReportViews.RunAtScale for ReportsAtScale,
'   TEST_Benchmark.MeasurePhases for Phases,
'   and TEST_Kit, the lifecycle every suite shares
'   (#536), which prints through Say;
'   M_Main.gQuietLog, set while a suite runs, so that the macros'
'   silent-mode messages are not printed either.
'
' WORKSHEET SAFETY
'   As the suites it runs: they rewrite inputs, outputs and Params and
'   restore them. Use a development workbook.
'
' ERROR POLICY
'   An error raised by a suite is recorded as that suite's failure and the
'   remaining suites still run; a suite that raised leaves its run mark,
'   so each later suite refuses the dirty workbook (TEST_Kit) and fails
'   with the reason. Certify writes it to the suite's log as an
'   ERROR= line, without a RESULT line, and goes on; a log line it cannot
'   write is counted and reported in its result.
'
' USAGE
'   Import with the test modules, compile, then type Test_RunAll in the
'   Immediate window. For an evidence bundle, run tools\Certify-SACCR.ps1,
'   which calls Certify (docs/EXCEL_EVIDENCE.md); for a pull request,
'   tools\Verify-SACCR-Branch.ps1 -Smoke, which calls Smoke, or -Quick,
'   which calls Verify.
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
    'Require explicit declarations; keep the tests out of the external API.
    Option Explicit
    Option Private Module

'------------------------------------------------------------------------------
' MODULE CONSTANTS
'------------------------------------------------------------------------------
        Private Const SUITE_COUNT   As Long = 17    'Suites run by Test_RunAll

'------------------------------------------------------------------------------
' MODULE STATE
'------------------------------------------------------------------------------
        Private mQuiet      As Boolean       'True while Test_RunAll runs a suite
        Private mResult     As String        'Last RESULT line of the running suite
        Private mFailures   As Collection    'FAILURE lines of the running suite
        Private mLogPath    As String        'Log file being written by Certify; "" for none
        Private mLogErrors  As Long          'Lines Certify could not write


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub Test_RunAll()
'
'==============================================================================
'                                 Test_RunAll
'------------------------------------------------------------------------------
' PURPOSE
'   Run the harness and every suite in turn and print the summary.
'
' UPDATED
'   2026-11-26
'==============================================================================
'
        RunSuiteList SuiteEntries(), SUITE_COUNT, "SACCR TEST SUMMARY "

End Sub


Public Sub Test_RunSmoke()
'
'==============================================================================
'                                Test_RunSmoke
'------------------------------------------------------------------------------
' PURPOSE
'   Run the smoke test of a pull request (#801): the harness and the
'   calculation suites, TEST_Formulas, TEST_Cases, TEST_Aggregation and
'   TEST_Invariants, which run in seconds, and print their summary as
'   Test_RunAll does. Every suite, the sheet review and the protection
'   checks run in the full quick check and in certification, before a
'   release.
'
' UPDATED
'   2026-11-26
'==============================================================================
'
    Dim Suites      As Variant    'Entry points, as Module.Procedure

        Suites = SmokeEntries()
        RunSuiteList Suites, UBound(Suites) - LBound(Suites) + 1, "SACCR SMOKE SUMMARY "

End Sub


Private Sub RunSuiteList( _
    ByVal Suites As Variant, _
    ByVal SuiteCount As Long, _
    ByVal Title As String)
'
'==============================================================================
'                                RunSuiteList
'------------------------------------------------------------------------------
' PURPOSE
'   Run the suites of a list in turn and print the summary: the title with
'   the time, one line per suite and the RESULT line, which counts
'   SuiteCount suites. Test_RunAll and Test_RunSmoke share it.
'
' UPDATED
'   2026-11-26
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim i              As Long       'Index into Suites
    Dim FailedCount    As Long       'Suites that did not pass
    Dim StartTime      As Single     'Start of the whole run
    Dim TotalSeconds   As Single     'Seconds for the whole run

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
        Emit Title & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        StartTime = Timer
        For i = LBound(Suites) To UBound(Suites)
            If Not RunOneSuite(CStr(Suites(i))) Then
                FailedCount = FailedCount + 1
            End If
        Next i

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
        TotalSeconds = Timer - StartTime
        If TotalSeconds < 0 Then
            TotalSeconds = TotalSeconds + 86400!
        End If
        Emit "RESULT=" & IIf(FailedCount = 0, "PASS", "FAIL") & "; suites=" & SuiteCount & _
                    "; passed=" & (SuiteCount - FailedCount) & "; failed=" & FailedCount & _
                    "; seconds=" & Format$(TotalSeconds, "0.0")

End Sub


Public Sub Say( _
    ByVal Text As String)
'
'==============================================================================
'                                     Say
'------------------------------------------------------------------------------
' PURPOSE
'   Print one line of a suite's log. During Test_RunAll the line is not
'   printed: the RESULT line is kept, and the FAILURE= and FAILURE_DETAILS=
'   lines are collected for the summary; a count such as FAILURES= is not.
'   A printed line is also written to the log that Certify has open.
'
' UPDATED
'   2026-11-04
'==============================================================================
'
        If Not mQuiet Then
            Emit Text
        ElseIf Left$(Text, 7) = "RESULT=" Then
            mResult = Text
        ElseIf Left$(Text, 8) = "FAILURE=" Or Left$(Text, 16) = "FAILURE_DETAILS=" Then
            mFailures.Add Text
        End If

End Sub


Public Function Certify( _
    ByVal Folder As String, _
    ByVal Candidate As String) _
    As String
'
'==============================================================================
'                                   Certify
'------------------------------------------------------------------------------
' PURPOSE
'   Write the test logs of an Excel evidence bundle (#535). Run the harness
'   and every suite once each, on its own and in the order Test_RunAll
'   runs them, each into its own log file in Folder: harness.log for
'   TEST_Harness, then TEST_Formulas.log and so on. Then run the harness's
'   two negative controls, which must fail (NegativeEntries):
'   harness-injected.log with a wrong expectation and harness-skipped.log
'   without its last case. Then run Test_RunAll into summary.log. Each log
'   starts with the line CANDIDATE=Candidate,
'   written here, not typed, followed by every line the run prints, as the
'   Immediate window shows it. The files are UTF-8, with CRLF line ends.
'
' INPUTS
'   Folder: the bundle folder; it must exist.
'   Candidate: the full 40-character lowercase SHA of the checked-out
'      commit, as tools\Certify-SACCR.ps1 reads it from Git.
'
' RETURNS
'   "RESULT=DONE; logs=14; write_errors=0" once every run has ended, the
'   count of lines that could not be written last. "RESULT=REFUSED;
'   reason=..." when the candidate is not a full lowercase SHA, the folder
'   does not exist, or one of the logs exists already: a log is never
'   replaced, so that a failing report cannot be overwritten by a later
'   one.
'
' ERROR POLICY
'   An error raised by a suite is printed and written to its log as an
'   ERROR= line, and the next suite runs: a negative control's suite error
'   is its expected outcome, and its ERROR= line shows that the failure
'   reached the caller. A line that cannot be written is counted in
'   write_errors; the validator then rejects the log.
'
' UPDATED
'   2026-11-23
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Suites      As Variant    'Entry points, as Module.Procedure
    Dim Negatives   As Variant    'The negative controls, as Module.Procedure
    Dim Base        As String     'Folder with one path separator at its end
    Dim i           As Long       'Index into Suites or Negatives

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        Certify = Refusal(Folder, Candidate, Base)
        If Len(Certify) > 0 Then
            Exit Function
        End If
        Suites = SuiteEntries()
        Negatives = NegativeEntries()
        For i = LBound(Suites) To UBound(Suites)
            If FileExists(Base & LogNameOf(CStr(Suites(i)))) Then
                Certify = "RESULT=REFUSED; reason=a log exists already: " & LogNameOf(CStr(Suites(i)))
                Exit Function
            End If
        Next i
        For i = LBound(Negatives) To UBound(Negatives)
            If FileExists(Base & LogNameOf(CStr(Negatives(i)))) Then
                Certify = "RESULT=REFUSED; reason=a log exists already: " & LogNameOf(CStr(Negatives(i)))
                Exit Function
            End If
        Next i

'------------------------------------------------------------------------------
' RUN EACH SUITE ON ITS OWN, THEN THE SUMMARY
'------------------------------------------------------------------------------
        mLogErrors = 0
        For i = LBound(Suites) To UBound(Suites)
            RunLogged Base & LogNameOf(CStr(Suites(i))), Candidate, CStr(Suites(i))
        Next i
        For i = LBound(Negatives) To UBound(Negatives)
            RunLogged Base & LogNameOf(CStr(Negatives(i))), Candidate, CStr(Negatives(i))
        Next i
        mLogPath = Base & "summary.log"
        WriteLogLine "CANDIDATE=" & Candidate
        Test_RunAll
        mLogPath = ""
        Certify = "RESULT=DONE; logs=" & (UBound(Suites) - LBound(Suites) + UBound(Negatives) - LBound(Negatives) + 3) & _
                  "; write_errors=" & mLogErrors

End Function


Public Function Verify( _
    ByVal Folder As String, _
    ByVal Candidate As String) _
    As String
'
'==============================================================================
'                                    Verify
'------------------------------------------------------------------------------
' PURPOSE
'   Write the summary of a quick pull-request check (#618): Test_RunAll
'   once, into summary.log in Folder, with the line CANDIDATE=Candidate
'   first, as Certify writes it. Nothing else is written: the suites do
'   not run on their own, so the folder is not an evidence bundle and
'   tools\check_excel_evidence.py cannot validate it.
'   tools\Verify-SACCR-Branch.ps1 -Quick calls it through Application.Run.
'
' INPUTS
'   As Certify.
'
' RETURNS
'   "RESULT=DONE; logs=1; write_errors=0" once the run has ended, the
'   count of lines that could not be written last; "RESULT=REFUSED;
'   reason=..." as Certify refuses: the candidate is not a full lowercase
'   SHA, the folder does not exist, or summary.log exists already.
'
' ERROR POLICY
'   As Certify: Test_RunAll reports a suite's error in the summary, and a
'   line that cannot be written is counted.
'
' UPDATED
'   2026-11-07
'==============================================================================
'
    Dim Base        As String     'Folder with one path separator at its end

        Verify = Refusal(Folder, Candidate, Base)
        If Len(Verify) > 0 Then
            Exit Function
        End If
        mLogErrors = 0
        mLogPath = Base & "summary.log"
        WriteLogLine "CANDIDATE=" & Candidate
        Test_RunAll
        mLogPath = ""
        Verify = "RESULT=DONE; logs=1; write_errors=" & mLogErrors

End Function


Public Function Smoke( _
    ByVal Folder As String, _
    ByVal Candidate As String) _
    As String
'
'==============================================================================
'                                    Smoke
'------------------------------------------------------------------------------
' PURPOSE
'   Write the summary of the smoke check of a pull request (#801):
'   Test_RunSmoke once, into summary.log in Folder, with the line
'   CANDIDATE=Candidate first, as Verify writes Test_RunAll's.
'   tools\Verify-SACCR-Branch.ps1 -Smoke calls it through Application.Run.
'
' INPUTS
'   As Verify.
'
' RETURNS
'   As Verify: "RESULT=DONE; logs=1; write_errors=0" once the run has
'   ended, or "RESULT=REFUSED; reason=...".
'
' ERROR POLICY
'   As Verify.
'
' UPDATED
'   2026-11-26
'==============================================================================
'
    Dim Base        As String     'Folder with one path separator at its end

        Smoke = Refusal(Folder, Candidate, Base)
        If Len(Smoke) > 0 Then
            Exit Function
        End If
        mLogErrors = 0
        mLogPath = Base & "summary.log"
        WriteLogLine "CANDIDATE=" & Candidate
        Test_RunSmoke
        mLogPath = ""
        Smoke = "RESULT=DONE; logs=1; write_errors=" & mLogErrors

End Function

Public Function Benchmark( _
    ByVal Folder As String, _
    ByVal Candidate As String, _
    ByVal SizesText As String) _
    As String
'
'------------------------------------------------------------------------------
'                     RUN THE BENCHMARK INTO BENCHMARK.LOG
'------------------------------------------------------------------------------
' PURPOSE
'   Runs TEST_Benchmark.RunBenchmark once, into benchmark.log in Folder,
'   with the line CANDIDATE=Candidate first
'
' WHY THIS EXISTS
'   The benchmark's timings depend on the machine, so Test_RunAll does not
'   run it; a quick check started by hand with benchmark sizes runs it on
'   the self-hosted runner (#771), and its BENCH lines reach the artifact
'   through this log
'
' INPUTS
'   Folder
'     The folder of the quick check; it must exist
'
'   Candidate
'     The full lowercase SHA of the commit the workbook was built from
'
'   SizesText
'     The sizes of the benchmark, as TEST_Benchmark.RunBenchmark reads them
'
' RETURNS
'   "RESULT=DONE; logs=1; write_errors=0" once the benchmark has ended, the
'   count of lines that could not be written last; "RESULT=REFUSED;
'   reason=..." when the candidate is not a full lowercase SHA, the folder
'   does not exist or benchmark.log exists already
'
' BEHAVIOR
'   - Refuses, writing nothing, as described under RETURNS
'   - Writes every line the benchmark prints, its BENCH lines and its
'     RESULT line among them, to the Immediate window and to the log
'
' ERROR POLICY
'   The benchmark contains its own errors and reports them in its RESULT
'   line; a line that cannot be written is counted
'
' DEPENDENCIES
'   IsCandidate, FolderExists, FileExists, WriteLogLine,
'   TEST_Benchmark.RunBenchmark
'
' NOTES
'   tools\Verify-SACCR-Branch.ps1 -Quick -BenchmarkSizes calls it through
'   Application.Run, after the sheet review. Its result never changes the
'   verdict of the quick check
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Suite.Benchmark"
    Const LOG_NAME      As String = "benchmark.log"

    Dim Base            As String    'Folder with one path separator at its end

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Refuse a candidate that is not a full lowercase SHA
        If Not IsCandidate(Candidate) Then
            Benchmark = "RESULT=REFUSED; reason=the candidate is not a full lowercase commit SHA"
            Exit Function
        End If
    'Refuse a folder that does not exist
        Base = Folder
        If VBA.Right$(Base, 1) <> Application.PathSeparator Then
            Base = Base & Application.PathSeparator
        End If
        If Not FolderExists(Base) Then
            Benchmark = "RESULT=REFUSED; reason=the folder does not exist: " & Folder
            Exit Function
        End If
    'Refuse to write over an earlier log
        If FileExists(Base & LOG_NAME) Then
            Benchmark = "RESULT=REFUSED; reason=a log exists already: " & LOG_NAME
            Exit Function
        End If

'------------------------------------------------------------------------------
' RUN THE BENCHMARK
'------------------------------------------------------------------------------
    'Every line the benchmark prints goes to the log while it runs
        mLogErrors = 0
        mLogPath = Base & LOG_NAME
        WriteLogLine "CANDIDATE=" & Candidate
        TEST_Benchmark.RunBenchmark SizesText
        mLogPath = vbNullString
    'Say that it ran, and how many lines were lost
        Benchmark = "RESULT=DONE; logs=1; write_errors=" & mLogErrors

End Function


Public Function ReportsAtScale( _
    ByVal Folder As String, _
    ByVal Candidate As String, _
    ByVal DataFolder As String) _
    As String
'
'------------------------------------------------------------------------------
'                RUN THE REPORTS AT SCALE INTO REPORTS-SCALE.LOG
'------------------------------------------------------------------------------
' PURPOSE
'   Runs TEST_ReportViews.RunAtScale once, into reports-scale.log in
'   Folder, with the line CANDIDATE=Candidate first
'
' WHY THIS EXISTS
'   The views of the Reports sheet must hold on a portfolio of a bank's
'   size, and their switch times depend on the machine (#839); the quick
'   check on the self-hosted runner runs them on the pseudo-real portfolio,
'   and its STEP, RECON and SWITCH lines reach the artifact through this
'   log
'
' INPUTS
'   Folder
'     The folder of the quick check; it must exist
'
'   Candidate
'     The full lowercase SHA of the commit the workbook was built from
'
'   DataFolder
'     The folder of the pseudo-real files, examples\pseudo-real
'
' RETURNS
'   The RESULT line of TEST_ReportViews.RunAtScale, "RESULT=PASS; ..." or
'   "RESULT=FAIL; ...", followed by "; write_errors=N", the count of lines
'   that could not be written; "RESULT=REFUSED; reason=..." when the
'   candidate is not a full lowercase SHA, a folder does not exist or
'   reports-scale.log exists already
'
' BEHAVIOR
'   - Refuses, writing nothing, as described under RETURNS
'   - Writes every line RunAtScale prints to the Immediate window and to
'     the log
'
' ERROR POLICY
'   RunAtScale contains its own errors and reports them in its RESULT
'   line; a line that cannot be written is counted
'
' DEPENDENCIES
'   IsCandidate, FolderExists, FileExists, WriteLogLine,
'   TEST_ReportViews.RunAtScale
'
' NOTES
'   tools\Verify-SACCR-Branch.ps1 -Quick calls it through Application.Run,
'   after the sheet review. It replaces the inputs of the workbook, which
'   the quick check closes without saving
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Suite.ReportsAtScale"
    Const LOG_NAME      As String = "reports-scale.log"

    Dim Base            As String    'Folder with one path separator at its end
    Dim Outcome         As String    'The RESULT line of RunAtScale

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Refuse a candidate that is not a full lowercase SHA
        If Not IsCandidate(Candidate) Then
            ReportsAtScale = "RESULT=REFUSED; reason=the candidate is not a full lowercase commit SHA"
            Exit Function
        End If
    'Refuse a folder that does not exist
        Base = Folder
        If VBA.Right$(Base, 1) <> Application.PathSeparator Then
            Base = Base & Application.PathSeparator
        End If
        If Not FolderExists(Base) Then
            ReportsAtScale = "RESULT=REFUSED; reason=the folder does not exist: " & Folder
            Exit Function
        End If
        If Not FolderExists(DataFolder) Then
            ReportsAtScale = "RESULT=REFUSED; reason=the data folder does not exist: " & DataFolder
            Exit Function
        End If
    'Refuse to write over an earlier log
        If FileExists(Base & LOG_NAME) Then
            ReportsAtScale = "RESULT=REFUSED; reason=a log exists already: " & LOG_NAME
            Exit Function
        End If

'------------------------------------------------------------------------------
' RUN THE REPORTS AT SCALE
'------------------------------------------------------------------------------
    'Every line RunAtScale prints goes to the log while it runs
        mLogErrors = 0
        mLogPath = Base & LOG_NAME
        WriteLogLine "CANDIDATE=" & Candidate
        Outcome = TEST_ReportViews.RunAtScale(DataFolder)
        mLogPath = vbNullString
    'Its result, and how many lines were lost
        ReportsAtScale = Outcome & "; write_errors=" & mLogErrors

End Function


Public Function Phases( _
    ByVal Folder As String, _
    ByVal Candidate As String, _
    ByVal DataFolder As String, _
    ByVal Label As String) _
    As String
'
'------------------------------------------------------------------------------
'                TIME THE PHASES OF ONE PORTFOLIO INTO ITS LOG
'------------------------------------------------------------------------------
' PURPOSE
'   Runs TEST_Benchmark.MeasurePhases once on the portfolio of DataFolder,
'   into phases-Label.log in Folder, with the line CANDIDATE=Candidate
'   first
'
' WHY THIS EXISTS
'   The time of each phase of the workbook on a portfolio of a bank's size
'   depends on the machine (#917); the benchmark mode of the quick check
'   runs it on the self-hosted runner, once per portfolio and each in its
'   own Excel session, and its STEP, PHASES and SCALE lines reach the
'   artifact through this log
'
' INPUTS
'   Folder
'     The folder of the quick check; it must exist
'
'   Candidate
'     The full lowercase SHA of the commit the workbook was built from
'
'   DataFolder
'     The folder of the portfolio's K-SACCR_<file>_example.csv files
'
'   Label
'     The name of the portfolio, 1 to 20 letters, digits or hyphens, such
'     as pseudo-real or 10000
'
' RETURNS
'   The RESULT line of TEST_Benchmark.MeasurePhases, "RESULT=PASS; ..."
'   or "RESULT=FAIL; ...", followed by "; write_errors=N", the count of
'   lines that could not be written; "RESULT=REFUSED; reason=..." when
'   the candidate is not a full lowercase SHA, the label is not one, a
'   folder does not exist or the log exists already
'
' BEHAVIOR
'   - Refuses, writing nothing, as described under RETURNS
'   - Writes every line MeasurePhases prints to the Immediate window and
'     to the log
'
' ERROR POLICY
'   MeasurePhases contains its own errors and reports them in its RESULT
'   line; a line that cannot be written is counted
'
' DEPENDENCIES
'   IsCandidate, FolderExists, FileExists, WriteLogLine,
'   TEST_Benchmark.MeasurePhases
'
' NOTES
'   tools\Verify-SACCR-Branch.ps1 -Benchmark calls it through
'   Application.Run and reads the memory of the Excel process after it. It
'   replaces the inputs of the workbook, which the benchmark closes
'   without saving
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Suite.Phases"

    Dim Base            As String    'Folder with one path separator at its end
    Dim LogName         As String    'phases-Label.log
    Dim Outcome         As String    'The RESULT line of MeasurePhases

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Refuse a candidate that is not a full lowercase SHA, and a label that
    'is not a short name
        If Not IsCandidate(Candidate) Then
            Phases = "RESULT=REFUSED; reason=the candidate is not a full lowercase commit SHA"
            Exit Function
        End If
        If VBA.Len(Label) = 0 Or VBA.Len(Label) > 20 Or Label Like "*[!A-Za-z0-9-]*" Then
            Phases = "RESULT=REFUSED; reason=the label is not 1 to 20 letters, digits or hyphens"
            Exit Function
        End If
    'Refuse a folder that does not exist
        Base = Folder
        If VBA.Right$(Base, 1) <> Application.PathSeparator Then
            Base = Base & Application.PathSeparator
        End If
        If Not FolderExists(Base) Then
            Phases = "RESULT=REFUSED; reason=the folder does not exist: " & Folder
            Exit Function
        End If
        If Not FolderExists(DataFolder) Then
            Phases = "RESULT=REFUSED; reason=the data folder does not exist: " & DataFolder
            Exit Function
        End If
    'Refuse to write over an earlier log
        LogName = "phases-" & Label & ".log"
        If FileExists(Base & LogName) Then
            Phases = "RESULT=REFUSED; reason=a log exists already: " & LogName
            Exit Function
        End If

'------------------------------------------------------------------------------
' TIME THE PHASES
'------------------------------------------------------------------------------
    'Every line MeasurePhases prints goes to the log while it runs
        mLogErrors = 0
        mLogPath = Base & LogName
        WriteLogLine "CANDIDATE=" & Candidate
        Outcome = TEST_Benchmark.MeasurePhases(DataFolder, Label, Base)
        mLogPath = vbNullString
    'Its result, and how many lines were lost
        Phases = Outcome & "; write_errors=" & mLogErrors

End Function


Public Function CertificationReady() As String
'
'==============================================================================
'                              CertificationReady
'------------------------------------------------------------------------------
' PURPOSE
'   Return "READY". tools\Certify-SACCR.ps1 calls it through
'   Application.Run before Certify: the call succeeds only when the
'   workbook's macros may run, so the script can ask the operator to enable
'   content instead of changing any macro setting.
'
' UPDATED
'   2026-11-04
'==============================================================================
'
        CertificationReady = "READY"

End Function


Public Function CertificationReferences() As String
'
'==============================================================================
'                            CertificationReferences
'------------------------------------------------------------------------------
' PURPOSE
'   Return the description of every reference of this VBA project, one per
'   line, in the order of Tools > References. tools\Certify-SACCR.ps1 calls
'   it through Application.Run once the macros run and records the list in
'   session.json; reading the project from PowerShell before the macros
'   are enabled can fail.
'
' DEPENDENCIES
'   "Trust access to the VBA project object model", which the build needs
'   as well. The project is read through late binding, so no reference to
'   the VBA extensibility library is added.
'
' ERROR POLICY
'   None: an error reaches Certify-SACCR.ps1, which stops the run.
'
' UPDATED
'   2026-11-04
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Item        As Object    'One reference of the project
    Dim Text        As String    'The descriptions read so far

'------------------------------------------------------------------------------
' LIST
'------------------------------------------------------------------------------
        For Each Item In ThisWorkbook.VBProject.References
            If Len(Text) > 0 Then Text = Text & vbLf
            Text = Text & Item.Description
        Next Item
        CertificationReferences = Text

End Function


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function Refusal( _
    ByVal Folder As String, _
    ByVal Candidate As String, _
    ByRef Base As String) _
    As String
'
'==============================================================================
'                                   Refusal
'------------------------------------------------------------------------------
' PURPOSE
'   The check Certify and Verify share: the candidate is a full lowercase
'   SHA, the folder exists and holds no summary.log yet. Base receives
'   Folder with one path separator at its end.
'
' RETURNS
'   "" when the folder can take the logs; otherwise the RESULT=REFUSED
'   line to return.
'
' UPDATED
'   2026-11-07
'==============================================================================
'
        If Not IsCandidate(Candidate) Then
            Refusal = "RESULT=REFUSED; reason=the candidate is not a full lowercase commit SHA"
            Exit Function
        End If
        Base = Folder
        If Right$(Base, 1) <> Application.PathSeparator Then
            Base = Base & Application.PathSeparator
        End If
        If Not FolderExists(Base) Then
            Refusal = "RESULT=REFUSED; reason=the folder does not exist: " & Folder
            Exit Function
        End If
        If FileExists(Base & "summary.log") Then
            Refusal = "RESULT=REFUSED; reason=a log exists already: summary.log"
        End If

End Function


Private Function RunOneSuite( _
    ByVal EntryPoint As String) _
    As Boolean
'
'==============================================================================
'                                 RunOneSuite
'------------------------------------------------------------------------------
' PURPOSE
'   Run one suite quietly and print its summary line, followed by its
'   failure lines, or the error it raised, when it did not pass.
'
' RETURNS
'   True when the suite printed RESULT=PASS and raised no error.
'
' ERROR POLICY
'   An error raised by the suite is contained and reported as a failure.
'
' UPDATED
'   2026-10-17
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim StartTime      As Single     'Start of the suite
    Dim SuiteSeconds   As Single     'Duration of the suite
    Dim RaisedError    As String     'Error raised by the suite; "" when none
    Dim Passed         As Boolean    'RESULT=PASS and no error
    Dim Detail         As String     'The RESULT line after its verdict
    Dim FailureLine    As Variant    'One failure line

'------------------------------------------------------------------------------
' RUN QUIETLY
'------------------------------------------------------------------------------
    'M_Main.gQuietLog also drops the messages the macros print in silent
    'mode, one per engine run.
        mResult = ""
        Set mFailures = New Collection
        mQuiet = True
        M_Main.gQuietLog = True
        StartTime = Timer
        On Error GoTo Raised
        RunEntry EntryPoint

Report:
        On Error GoTo 0
        mQuiet = False
        M_Main.gQuietLog = False
        SuiteSeconds = Timer - StartTime
        If SuiteSeconds < 0 Then
            SuiteSeconds = SuiteSeconds + 86400!
        End If

'------------------------------------------------------------------------------
' PRINT THE SUITE LINE
'------------------------------------------------------------------------------
    'The RESULT line without its verdict, which the first column shows.
        Passed = (Left$(mResult, 11) = "RESULT=PASS") And Len(RaisedError) = 0
        Detail = mResult
        If InStr(Detail, "; ") > 0 Then
            Detail = Mid$(Detail, InStr(Detail, "; ") + 2)
        ElseIf Len(Detail) = 0 Then
            Detail = "no RESULT line"
        End If
        Emit "  " & IIf(Passed, "PASS", "FAIL") & "  " & Left$(Split(EntryPoint, ".")(0) & Space$(22), 22) & _
                    Detail & "  (" & Format$(SuiteSeconds, "0.0") & " s)"
        If Not Passed Then
            For Each FailureLine In mFailures
                Emit "        " & FailureLine
            Next FailureLine
            If Len(RaisedError) > 0 Then
                Emit "        ERROR=" & RaisedError
            End If
        End If
        RunOneSuite = Passed
        Exit Function

'------------------------------------------------------------------------------
' HANDLE A RAISED ERROR
'------------------------------------------------------------------------------
Raised:
        RaisedError = Err.Number & ": " & Err.Description
        Resume Report

End Function


Private Function SuiteEntries() As Variant
'
'==============================================================================
'                                 SuiteEntries
'------------------------------------------------------------------------------
' PURPOSE
'   The entry points of the harness and the sixteen suites, in the order
'   of .github/excel-evidence-policy.json, as Module.Procedure. The policy
'   gate reads this list.
'
' UPDATED
'   2026-12-28
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Suites      As Variant    'Entry points, as Module.Procedure

'------------------------------------------------------------------------------
' LIST
'------------------------------------------------------------------------------
        Suites = Array("TEST_Harness.RunTests", "TEST_Formulas.RunFormulaTests", _
                       "TEST_MainState.RunMainStateTests", "TEST_Cases.RunCaseTests", _
                       "TEST_InputValidation.RunInputValidationTests", _
                       "TEST_Aggregation.RunAggregationTests", "TEST_Invariants.RunInvariantTests", _
                       "TEST_Calculator.RunCalculatorTests", "TEST_Reconcile.RunReconcileTests", "TEST_CsvReader.RunCsvReaderTests", _
                       "TEST_Import.RunImportTests", "TEST_FormulaRandom.RunFormulaRandomTests", _
                       "TEST_Dashboard.RunDashboardTests", "TEST_Corep.RunCorepTests", _
                       "TEST_Report.RunReportTests", "TEST_ReportViews.RunReportViewTests", _
                       "TEST_Buttons.RunButtonTests")
        SuiteEntries = Suites

End Function


Private Function SmokeEntries() As Variant
'
'==============================================================================
'                                 SmokeEntries
'------------------------------------------------------------------------------
' PURPOSE
'   The entry points of the smoke test of a pull request (#801), as
'   Module.Procedure: the harness and the calculation suites, which run in
'   seconds. Each is one of SuiteEntries, which RunEntry dispatches.
'
' UPDATED
'   2026-12-28
'==============================================================================
'
        SmokeEntries = Array("TEST_Harness.RunTests", "TEST_Formulas.RunFormulaTests", _
                             "TEST_Cases.RunCaseTests", "TEST_Aggregation.RunAggregationTests", _
                             "TEST_Invariants.RunInvariantTests", "TEST_Calculator.RunCalculatorTests")

End Function


Private Function NegativeEntries() As Variant
'
'==============================================================================
'                               NegativeEntries
'------------------------------------------------------------------------------
' PURPOSE
'   The harness's negative controls, in the order of negative_runs in
'   .github/excel-evidence-policy.json, as Module.Procedure: a run with one
'   deliberately wrong expectation and a run without its last case. Each must
'   fail as designed and reach Certify as the suite failure error. The
'   policy gate reads this list.
'
' UPDATED
'   2026-11-23
'==============================================================================
'
        NegativeEntries = Array("TEST_Harness.RunTestsWithInjectedFailure", "TEST_Harness.RunTestsWithSkippedCase")

End Function


Private Sub RunEntry( _
    ByVal EntryPoint As String)
'
'==============================================================================
'                                   RunEntry
'------------------------------------------------------------------------------
' PURPOSE
'   Run one entry point of SuiteEntries or NegativeEntries. An error it
'   raises goes to the caller, and so does an entry point with no branch
'   here, which would otherwise be skipped without a RESULT line.
'
' UPDATED
'   2026-12-28
'==============================================================================
'
        Select Case EntryPoint
            Case "TEST_Harness.RunTests"
                TEST_Harness.RunTests
            Case "TEST_Harness.RunTestsWithInjectedFailure"
                TEST_Harness.RunTestsWithInjectedFailure
            Case "TEST_Harness.RunTestsWithSkippedCase"
                TEST_Harness.RunTestsWithSkippedCase
            Case "TEST_Formulas.RunFormulaTests"
                TEST_Formulas.RunFormulaTests
            Case "TEST_MainState.RunMainStateTests"
                TEST_MainState.RunMainStateTests
            Case "TEST_Cases.RunCaseTests"
                TEST_Cases.RunCaseTests
            Case "TEST_InputValidation.RunInputValidationTests"
                TEST_InputValidation.RunInputValidationTests
            Case "TEST_Aggregation.RunAggregationTests"
                TEST_Aggregation.RunAggregationTests
            Case "TEST_Invariants.RunInvariantTests"
                TEST_Invariants.RunInvariantTests
            Case "TEST_Calculator.RunCalculatorTests"
                TEST_Calculator.RunCalculatorTests
            Case "TEST_Reconcile.RunReconcileTests"
                TEST_Reconcile.RunReconcileTests
            Case "TEST_CsvReader.RunCsvReaderTests"
                TEST_CsvReader.RunCsvReaderTests
            Case "TEST_Import.RunImportTests"
                TEST_Import.RunImportTests
            Case "TEST_FormulaRandom.RunFormulaRandomTests"
                TEST_FormulaRandom.RunFormulaRandomTests
            Case "TEST_Dashboard.RunDashboardTests"
                TEST_Dashboard.RunDashboardTests
            Case "TEST_Corep.RunCorepTests"
                TEST_Corep.RunCorepTests
            Case "TEST_Report.RunReportTests"
                TEST_Report.RunReportTests
            Case "TEST_ReportViews.RunReportViewTests"
                TEST_ReportViews.RunReportViewTests
            Case "TEST_Buttons.RunButtonTests"
                TEST_Buttons.RunButtonTests
            Case Else
                Err.Raise vbObjectError + 513, "TEST_Suite.RunEntry", _
                    "No branch runs " & EntryPoint
        End Select

End Sub


Private Sub RunLogged( _
    ByVal LogPath As String, _
    ByVal Candidate As String, _
    ByVal EntryPoint As String)
'
'==============================================================================
'                                  RunLogged
'------------------------------------------------------------------------------
' PURPOSE
'   Run one entry point in normal mode with its log open: the CANDIDATE=
'   line first, then every line the run prints. An error it raises is
'   printed and logged as an ERROR= line.
'
' UPDATED
'   2026-11-04
'==============================================================================
'
        mLogPath = LogPath
        WriteLogLine "CANDIDATE=" & Candidate
        On Error GoTo Raised
        RunEntry EntryPoint
        mLogPath = ""
        Exit Sub

Raised:
        Emit "ERROR=" & Err.Number & ": " & Err.Description
        mLogPath = ""

End Sub


Private Sub Emit( _
    ByVal Text As String)
'
'==============================================================================
'                                     Emit
'------------------------------------------------------------------------------
' PURPOSE
'   Print one line to the Immediate window and, while Certify has a log
'   open, append it to that log.
'
' UPDATED
'   2026-11-04
'==============================================================================
'
        Debug.Print Text
        If Len(mLogPath) > 0 Then
            WriteLogLine Text
        End If

End Sub


Private Sub WriteLogLine( _
    ByVal Text As String)
'
'==============================================================================
'                                 WriteLogLine
'------------------------------------------------------------------------------
' PURPOSE
'   Append one line, as UTF-8 with CRLF, to the log Certify has open.
'
' ERROR POLICY
'   Contained: a line that cannot be written is counted in mLogErrors.
'
' UPDATED
'   2026-11-04
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Buffer()     As Byte       'The line as UTF-8
    Dim FileNumber   As Integer    'Open file; 0 for none

'------------------------------------------------------------------------------
' APPEND
'------------------------------------------------------------------------------
        On Error GoTo Failed
        Buffer = CORE_Export.Utf8Bytes(Text & vbCrLf)
        FileNumber = FreeFile
        Open mLogPath For Binary Access Write As #FileNumber
        Put #FileNumber, LOF(FileNumber) + 1, Buffer
        Close #FileNumber
        Exit Sub

Failed:
        mLogErrors = mLogErrors + 1
        If FileNumber <> 0 Then
            On Error Resume Next
            Close #FileNumber
        End If

End Sub


Private Function LogNameOf( _
    ByVal EntryPoint As String) _
    As String
'
'==============================================================================
'                                   LogNameOf
'------------------------------------------------------------------------------
' PURPOSE
'   The log file of an entry point in an evidence bundle: harness.log for
'   the harness, harness-injected.log and harness-skipped.log for its two
'   negative controls, the module name with .log for a suite.
'
' UPDATED
'   2026-11-23
'==============================================================================
'
        If EntryPoint = "TEST_Harness.RunTests" Then
            LogNameOf = "harness.log"
        ElseIf EntryPoint = "TEST_Harness.RunTestsWithInjectedFailure" Then
            LogNameOf = "harness-injected.log"
        ElseIf EntryPoint = "TEST_Harness.RunTestsWithSkippedCase" Then
            LogNameOf = "harness-skipped.log"
        Else
            LogNameOf = Split(EntryPoint, ".")(0) & ".log"
        End If

End Function


Private Function IsCandidate( _
    ByVal Candidate As String) _
    As Boolean
'
'==============================================================================
'                                  IsCandidate
'------------------------------------------------------------------------------
' PURPOSE
'   Whether Candidate is a full commit SHA: 40 lowercase hexadecimal
'   characters.
'
' UPDATED
'   2026-11-04
'==============================================================================
'

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim i           As Long    'Character position

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
        If Len(Candidate) <> 40 Then
            Exit Function
        End If
        For i = 1 To 40
            If InStr(1, "0123456789abcdef", Mid$(Candidate, i, 1), vbBinaryCompare) = 0 Then
                Exit Function
            End If
        Next i
        IsCandidate = True

End Function


Private Function FolderExists( _
    ByVal Path As String) _
    As Boolean
'
'==============================================================================
'                                 FolderExists
'------------------------------------------------------------------------------
' PURPOSE
'   Whether Path names an existing folder.
'
' ERROR POLICY
'   Contained: a path that cannot be read is not a folder.
'
' UPDATED
'   2026-11-04
'==============================================================================
'
        On Error GoTo Missing
        FolderExists = (GetAttr(Path) And vbDirectory) = vbDirectory

Missing:
End Function


Private Function FileExists( _
    ByVal Path As String) _
    As Boolean
'
'==============================================================================
'                                  FileExists
'------------------------------------------------------------------------------
' PURPOSE
'   Whether Path names an existing file.
'
' ERROR POLICY
'   Contained: a path that cannot be read is not a file.
'
' UPDATED
'   2026-11-04
'==============================================================================
'
        On Error GoTo Missing
        FileExists = (GetAttr(Path) And vbDirectory) = 0

Missing:
End Function
