Attribute VB_Name = "TEST_Buttons"
'==============================================================================
' MODULE: TEST_Buttons
'------------------------------------------------------------------------------
' PURPOSE
'   Check the sheet buttons (#928): no Help button on any sheet, the help
'   of a sheet being on the Ribbon (#988), the command buttons of each
'   sheet with their macros, bound to this workbook; the pressed look of every
'   button and its release, and the saved state it gives back (#956); and
'   a simulated click of each command that
'   opens no file dialog, and of Sheet help on every sheet, which must
'   keep its promise and leave Excel's settings as they were.
'
' PUBLIC SURFACE
'   RunButtonTests is the entry point. Option Private Module keeps it out
'   of the external workbook automation API.
'
' DEPENDENCIES
'   M_Main for the button macros and ShowSheetHelp, M_Ribbon.RibbonMacro
'   for the macro of Sheet help, PressShape, ReleaseShape, ResultsStatus,
'   RunSACCR_Silent, NavigationBarShown, SetNavigationBar_Silent and its
'   flags gSilent, gQuietLog and gLastMessage; and TEST_Kit for the suite
'   lifecycle and the log lines (#536).
'
' WORKSHEET SAFETY
'   A mouse click cannot be made from VBA: a click is simulated by calling
'   the macro the shape names, with its sheet active and in silent mode,
'   so that no message box opens (ClickButton, RunMacro). The
'   suite moves and recolours every button and puts it back, runs the
'   workbook and clears its outputs, hides and shows the navigation bar,
'   draws FormulaTest inputs and restores the shipped ones and the Seed
'   cell. The Import CSV and Export buttons open a file dialog and are
'   not clicked. It never saves the workbook. Use a development workbook.
'
' STATE OWNERSHIP
'   Sets gSilent and gQuietLog for the run. At the end, also after a
'   failure, it puts back any pressed shape (M_Main.ReleaseShape), the
'   navigation bar, the Seed cell of FormulaTest, the active sheet and
'   both flags; TEST_Kit checks the Excel settings.
'
' ERROR POLICY
'   An unexpected error fails its case and the remaining cases still run.
'
' USAGE
'   Import with the production modules, compile, then run
'   TEST_Buttons.RunButtonTests from the Immediate window. It ends with
'   RESULT=PASS; cases=11; checks=32; failures=0; restore=PASS.
'
' UPDATED
'   2026-12-30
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
        Private Const EXPECTED_CASES      As Long = 11         'Cases in a complete run
        Private Const EXPECTED_CHECKS     As Long = 32         'Checks in a complete run
        Private Const PRESS_OFFSET_POINTS As Double = 1.5      'M_Main's offset of a pressed shape: 2 px at 96 dpi
        Private Const OFFSET_TOLERANCE    As Double = 0.05     'Points a pressed or released shape may differ by
        Private Const PLACE_TOLERANCE     As Double = 3        'Points a button may lie from its place
        Private Const HELP_NAME           As String = "btn_Help"       'The Help button of #926, on no sheet since #988
        Private Const HELP_MACRO          As String = "ShowSheetHelp"  'Sheet help on the Ribbon
        Private Const HELP_CONTROL        As String = "ksHelp"         'Its Ribbon control
        Private Const BUTTON_ROW          As Long = 2                  'The title row of the command buttons
        Private Const TOGGLE_MACRO        As String = "ToggleNavigationBar"
        Private Const REPORT_TAB_PREFIX   As String = "rptBar_"  'The view tabs of Reports (#833), not commands
        Private Const PRICES_SHEET        As String = "Params"  'Its button sits beside the FX table, not in row 2
        Private Const SEED_NAME           As String = "FormulaTest_Seed"
    'The command buttons of each sheet, in order from the left, as name:macro;
    'tools/test_static_buttons.py holds this table to the template's.
        Private Const COMMANDS As String = _
            "Results=btn_ClearOutputs:ClearOutputs|" & _
            "HedgingSets=btn_ClearOutputs:ClearOutputs|" & _
            "Buckets=btn_ClearOutputs:ClearOutputs|" & _
            "TradeCalc=btn_ClearOutputs:ClearOutputs|" & _
            "Checks=btn_ClearOutputs:ClearOutputs|" & _
            "Reconciliation=btn_ClearOutputs:ClearOutputs|" & _
            "TradeReconciliation=btn_ClearOutputs:ClearOutputs|" & _
            "Params=btn_DownloadClosingPrices:DownloadClosingPrices|" & _
            "FormulaTest=btn_RandomizeInputs:RandomizeFormulaTestInputs,btn_RestoreDefaults:RestoreFormulaTestDefaults|" & _
            "Import_NettingSets=btn_ImportCsv:ImportNettingSetsCsv,btn_ValidateStaging:ValidateStaging," & _
                "btn_CommitImport:CommitImport,btn_ExportImportSpecification:ExportImportSpecification," & _
                "btn_ClearStaging:ClearNettingSetsStaging|" & _
            "Import_Trades=btn_ImportCsv:ImportTradesCsv,btn_ValidateStaging:ValidateStaging," & _
                "btn_CommitImport:CommitImport,btn_ExportImportSpecification:ExportImportSpecification," & _
                "btn_ClearStaging:ClearTradesStaging|" & _
            "Counterparties=btn_ImportCsv:ImportCounterpartiesCsv,btn_ExportCsvTemplate:ExportCounterpartiesCsvTemplate," & _
                "btn_ClearCounterparties:ClearCounterparties|" & _
            "BankNettingSets=btn_ImportCsv:ImportBankNettingSetsCsv,btn_ExportCsvTemplate:ExportBankNettingSetsCsvTemplate," & _
                "btn_ClearBank:ClearBankNettingSets|" & _
            "BankTrades=btn_ImportCsv:ImportBankTradesCsv,btn_ExportCsvTemplate:ExportBankTradesCsvTemplate," & _
                "btn_ClearBank:ClearBankTrades"

'------------------------------------------------------------------------------
' MODULE STATE
'------------------------------------------------------------------------------
        Private mStartSheet       As Object     'The sheet active when the suite started
        Private mBarShown         As Boolean    'The navigation bar was shown at the start
        Private mSeed             As Variant    'The Seed cell of FormulaTest at the start
        Private mSeedKept         As Boolean    'mSeed holds it
        Private mCalculation      As Long       'Settings before a click
        Private mEvents           As Boolean
        Private mScreen           As Boolean


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub RunButtonTests()
'
'==============================================================================
'                                RunButtonTests
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case and print one CASE line per case, each failed check, and
'   a final RESULT line.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim WasSilent      As Boolean    'gSilent before the suite
    Dim WasQuiet       As Boolean    'gQuietLog before the suite
    Dim Restored       As Boolean    'The suite put back what it changed

    'Stop when another suite is running
        If Not TEST_Kit.BeginSuite("TEST_Buttons", EXPECTED_CASES, EXPECTED_CHECKS) Then Exit Sub
    'Silent and quiet for the run: no message box, no flood of messages
        WasSilent = M_Main.gSilent
        WasQuiet = M_Main.gQuietLog
        Remember
        M_Main.gSilent = True
        M_Main.gQuietLog = True
    'Every case, in order
        CaseNoHelpButton
        CaseCommandButtons
        CasePressRelease
        CasePressKeepsChanges
        CaseClickClearOutputs
        CaseClickRefusals
        CaseClickValidateStaging
        CaseClickNavigationBar
        CaseClickReports
        CaseClickFormulaTest
        CaseRibbonSheetHelp
    'Put back what the suite changed, then the flags
        Restored = PutBack()
        M_Main.gSilent = WasSilent
        M_Main.gQuietLog = WasQuiet
        TEST_Kit.EndSuite Restored

End Sub


'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseNoHelpButton()
'
'==============================================================================
' PURPOSE
'   No sheet carries a Help button any more, in a group or not, and no
'   shape runs ShowSheetHelp: the help of a sheet is on the Ribbon (#988).
'   2 checks.
'
' UPDATED
'   2026-12-12
'==============================================================================
'
    Dim Sheet       As Object     'A sheet
    Dim Item        As Variant    'A macro shape of the sheet
    Dim Named       As String     'Sheets with a shape named btn_Help
    Dim Running     As String     'Shapes that run ShowSheetHelp

        TEST_Kit.BeginCase "buttons.no-help"
        On Error GoTo Failed
        For Each Sheet In ThisWorkbook.Worksheets
            If Not AnyShape(Sheet, HELP_NAME) Is Nothing Then Named = Named & " " & Sheet.Name
            For Each Item In MacroShapes(Sheet)
                If MacroOf(Item) = HELP_MACRO Then Running = Running & " " & Sheet.Name & "!" & Item.Name
            Next Item
        Next Sheet
        TEST_Kit.Check Len(Named) = 0, "sheets with a " & HELP_NAME & " shape:" & Named
        TEST_Kit.Check Len(Running) = 0, "shapes that run " & HELP_MACRO & ":" & Running
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseCommandButtons()
'
'==============================================================================
' PURPOSE
'   The command buttons of each visible sheet, in order from the left,
'   with their macros, as COMMANDS lists them; every button bound to this
'   workbook; the commands in row 2 (Params: beside its FX table). 3
'   checks.
'
' UPDATED
'   2026-12-12
'==============================================================================
'
    Dim Sheet       As Object    'A visible sheet
    Dim Found       As String    'Its commands, as name:macro from the left
    Dim Expected    As String    'The commands COMMANDS lists
    Dim Wrong       As String    'Sheets whose commands differ
    Dim Unbound     As String    'Buttons bound elsewhere
    Dim Misplaced   As String    'Commands out of row 2
    Dim Item        As Variant   'A macro shape of the sheet

        TEST_Kit.BeginCase "buttons.commands"
        On Error GoTo Failed
        For Each Sheet In ThisWorkbook.Worksheets
            If Sheet.Visible = xlSheetVisible Then
                Found = vbNullString
                For Each Item In MacroShapes(Sheet)
                    If Not BoundHere(Item) Then Unbound = Unbound & " " & Sheet.Name & "!" & Item.Name & "(" & Item.OnAction & ")"
                    If IsCommand(Item) Then
                        Found = Found & IIf(Len(Found) = 0, vbNullString, ",") & Item.Name & ":" & MacroOf(Item)
                        If Sheet.Name <> PRICES_SHEET And _
                           (Item.Top < Sheet.Rows(BUTTON_ROW).Top - PLACE_TOLERANCE Or _
                            Item.Top >= Sheet.Rows(BUTTON_ROW + 1).Top) Then
                            Misplaced = Misplaced & " " & Sheet.Name & "!" & Item.Name & "(top " & Item.Top & ")"
                        End If
                    End If
                Next Item
                Expected = CommandsOf(Sheet.Name)
                If Found <> Expected Then
                    Wrong = Wrong & " " & Sheet.Name & "[" & Found & "] expected [" & Expected & "]"
                End If
            End If
        Next Sheet
        TEST_Kit.Check Len(Wrong) = 0, "commands differ from the table:" & Wrong
        TEST_Kit.Check Len(Unbound) = 0, "buttons bound to another workbook:" & Unbound
        TEST_Kit.Check Len(Misplaced) = 0, "commands out of place:" & Misplaced
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CasePressRelease()
'
'==============================================================================
' PURPOSE
'   Every button of every visible sheet, pressed with M_Main.PressShape,
'   moves PRESS_OFFSET_POINTS right and down and changes its fill, and
'   M_Main.ReleaseShape puts back its place and fill. The click itself is
'   not simulated: PressFeedback ignores Application.Run on purpose.
'   4 checks.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Sheet       As Object    'A visible sheet
    Dim Item        As Variant   'One of its buttons
    Dim Left0       As Double    'Its place and fill before the press
    Dim Top0        As Double
    Dim Fill0       As Long
    Dim NotMoved    As String    'Buttons not moved by the offset
    Dim SameFill    As String    'Buttons whose fill did not change
    Dim NotBack     As String    'Buttons not back at their place
    Dim FillNotBack As String    'Buttons without their fill back
    Dim Label       As String    'Sheet!shape
    Dim ErrorText   As String    'An unexpected error, kept before the release

        TEST_Kit.BeginCase "buttons.press"
        On Error GoTo Failed
        For Each Sheet In ThisWorkbook.Worksheets
            If Sheet.Visible = xlSheetVisible Then
                For Each Item In MacroShapes(Sheet)
                    Label = " " & Sheet.Name & "!" & Item.Name
                    Left0 = Item.Left
                    Top0 = Item.Top
                    Fill0 = Item.Fill.ForeColor.RGB
                    M_Main.PressShape Item
                    If Abs(Item.Left - Left0 - PRESS_OFFSET_POINTS) > OFFSET_TOLERANCE Or _
                       Abs(Item.Top - Top0 - PRESS_OFFSET_POINTS) > OFFSET_TOLERANCE Then
                        NotMoved = NotMoved & Label & "(" & (Item.Left - Left0) & "," & (Item.Top - Top0) & ")"
                    End If
                    If Item.Fill.ForeColor.RGB = Fill0 Then SameFill = SameFill & Label
                    M_Main.ReleaseShape
                    If Abs(Item.Left - Left0) > OFFSET_TOLERANCE Or Abs(Item.Top - Top0) > OFFSET_TOLERANCE Then
                        NotBack = NotBack & Label
                    End If
                    If Item.Fill.ForeColor.RGB <> Fill0 Then FillNotBack = FillNotBack & Label
                Next Item
            End If
        Next Sheet
        TEST_Kit.Check Len(NotMoved) = 0, "pressed buttons not moved by " & PRESS_OFFSET_POINTS & " pt:" & NotMoved
        TEST_Kit.Check Len(SameFill) = 0, "pressed buttons with the same fill:" & SameFill
        TEST_Kit.Check Len(NotBack) = 0, "released buttons not back at their place:" & NotBack
        TEST_Kit.Check Len(FillNotBack) = 0, "released buttons without their fill:" & FillNotBack
        Exit Sub

Failed:
        ErrorText = "unexpected error " & Err.Number & " after" & Label & ": " & Err.Description
        On Error Resume Next
        M_Main.ReleaseShape
        On Error GoTo 0
        TEST_Kit.Fail TEST_Kit.CurrentCase(), ErrorText

End Sub


Private Sub CasePressKeepsChanges()
'
'==============================================================================
' PURPOSE
'   After the pressed look of a button, M_Main.RestoreSavedAfterPress
'   marks a workbook that was saved as saved again only when no cell
'   changed during the press, as M_Main.NoteSheetChange counts the changes
'   (#956): a cell typed or pasted during the press keeps its mark, so
'   closing asks to save it. The workbook's saved state is put back.
'   3 checks.
'
' UPDATED
'   2026-12-08
'==============================================================================
'
    Dim WasSaved    As Boolean   'The workbook's saved state before the case
    Dim Before      As Long      'The count of cell changes before a press

        TEST_Kit.BeginCase "buttons.press-saved"
        WasSaved = ThisWorkbook.Saved
        On Error GoTo Failed
        Before = M_Main.SheetChangeCount()
        ThisWorkbook.Saved = False
        M_Main.RestoreSavedAfterPress True, Before
        TEST_Kit.Check ThisWorkbook.Saved, "a press with no cell change did not give the saved state back"
        Before = M_Main.SheetChangeCount()
        M_Main.NoteSheetChange
        ThisWorkbook.Saved = False
        M_Main.RestoreSavedAfterPress True, Before
        TEST_Kit.Check Not ThisWorkbook.Saved, "a cell changed during a press was marked as saved"
        Before = M_Main.SheetChangeCount()
        M_Main.RestoreSavedAfterPress False, Before
        TEST_Kit.Check Not ThisWorkbook.Saved, "a workbook not saved before the press was marked as saved"
        ThisWorkbook.Saved = WasSaved
        Exit Sub

Failed:
        ThisWorkbook.Saved = WasSaved
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseClickClearOutputs()
'
'==============================================================================
' PURPOSE
'   After a run, a click of Clear outputs on Results clears the results
'   (ResultsStatus NONE) and leaves the settings as they were. 3 checks.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Status      As String    'ResultsStatus after the run

        TEST_Kit.BeginCase "buttons.click-clear"
        On Error GoTo Failed
        M_Main.RunSACCR_Silent
        Status = M_Main.ResultsStatus()
        TEST_Kit.Check Status = "CURRENT", "the run before the click left the results " & Status
        KeepSettings
        ClickButton "Results", "btn_ClearOutputs"
        Status = M_Main.ResultsStatus()
        TEST_Kit.Check Status = "NONE", "Clear outputs left the results " & Status
        TEST_Kit.Check SettingsKept(), "Clear outputs changed the settings: " & SettingsText()
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseClickRefusals()
'
'==============================================================================
' PURPOSE
'   In silent mode, the buttons that ask first (Commit import, Clear
'   staging (#1091), Download prices, Clear counterparties, Clear bank
'   figures) say why nothing was done, raise nothing, change none of the
'   sheets they guard and leave the settings as they were. 3 checks.
'
' UPDATED
'   2026-12-30
'==============================================================================
'
    Dim Clicks      As Variant   'Sheet!button of each click
    Dim Index       As Long      'One of them
    Dim Parts       As Variant   'Its sheet and button
    Dim Before      As String    'The guarded sheets before the clicks
    Dim Silent      As String    'Clicks that said nothing or raised

        TEST_Kit.BeginCase "buttons.click-refusals"
        On Error GoTo Failed
        Clicks = Array("Import_NettingSets!btn_CommitImport", "Import_Trades!btn_CommitImport", _
                       "Import_NettingSets!btn_ClearStaging", "Import_Trades!btn_ClearStaging", _
                       "Params!btn_DownloadClosingPrices", "Counterparties!btn_ClearCounterparties", _
                       "BankNettingSets!btn_ClearBank", "BankTrades!btn_ClearBank")
        Before = GuardedSheets()
        KeepSettings
        For Index = LBound(Clicks) To UBound(Clicks)
            Parts = Split(Clicks(Index), "!")
            M_Main.gLastMessage = vbNullString
            Err.Clear
            On Error Resume Next
            ClickButton CStr(Parts(0)), CStr(Parts(1))
            If Err.Number <> 0 Then
                Silent = Silent & " " & Clicks(Index) & "(error " & Err.Number & ": " & Err.Description & ")"
            ElseIf Len(M_Main.gLastMessage) = 0 Then
                Silent = Silent & " " & Clicks(Index) & "(no message)"
            End If
            On Error GoTo Failed
        Next Index
        TEST_Kit.Check Len(Silent) = 0, "refusals that said nothing or raised:" & Silent
        TEST_Kit.Check GuardedSheets() = Before, "a refused click changed NettingSets, Trades, Params, " & _
                                                  "Counterparties, BankNettingSets or BankTrades"
        TEST_Kit.Check SettingsKept(), "the refused clicks changed the settings: " & SettingsText()
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseClickValidateStaging()
'
'==============================================================================
' PURPOSE
'   A click of Validate staging on Import_NettingSets reports its outcome
'   and leaves the settings as they were. 2 checks.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        TEST_Kit.BeginCase "buttons.click-validate"
        On Error GoTo Failed
        KeepSettings
        M_Main.gLastMessage = vbNullString
        ClickButton "Import_NettingSets", "btn_ValidateStaging"
        TEST_Kit.Check Len(M_Main.gLastMessage) > 0, "Validate staging reported nothing"
        TEST_Kit.Check SettingsKept(), "Validate staging changed the settings: " & SettingsText()
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseClickNavigationBar()
'
'==============================================================================
' PURPOSE
'   A click of the visible triangle at the left of B1 on Home hides the
'   navigation bar when it is shown, or shows it, and a click of the other
'   one puts it back. 3 checks.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Shown       As Boolean    'The bar before the clicks

        TEST_Kit.BeginCase "buttons.click-navigation"
        On Error GoTo Failed
        KeepSettings
        Shown = M_Main.NavigationBarShown()
        ClickButton "Home", IIf(Shown, "NavBarHide", "NavBarShow")
        TEST_Kit.Check M_Main.NavigationBarShown() <> Shown, "the first triangle did not toggle the bar"
        ClickButton "Home", IIf(Shown, "NavBarShow", "NavBarHide")
        TEST_Kit.Check M_Main.NavigationBarShown() = Shown, "the second triangle did not put the bar back"
        TEST_Kit.Check SettingsKept(), "the triangles changed the settings: " & SettingsText()
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseClickReports()
'
'==============================================================================
' PURPOSE
'   On Reports, a click of the Top 10 tab shows the Top 10 view and a
'   click of the Overview tab puts the Overview back (#833); the settings
'   stay as they were. 3 checks.
'
' UPDATED
'   2026-12-14
'==============================================================================
'
        TEST_Kit.BeginCase "buttons.click-reports"
        On Error GoTo Failed
        KeepSettings
        ClickButton SH_REPORTS, REPORT_TAB_PREFIX & "Top10"
        TEST_Kit.Check M_Main.ReportViewShown() = "Top10", "the Top 10 tab shows " & M_Main.ReportViewShown()
        ClickButton SH_REPORTS, REPORT_TAB_PREFIX & "Overview"
        TEST_Kit.Check M_Main.ReportViewShown() = "Overview", "the Overview tab shows " & M_Main.ReportViewShown()
        TEST_Kit.Check SettingsKept(), "the tabs changed the settings: " & SettingsText()
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseClickFormulaTest()
'
'==============================================================================
' PURPOSE
'   On FormulaTest, Randomize inputs changes the inputs and Restore
'   defaults puts the shipped ones back; the settings stay as they were.
'   3 checks.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Shipped     As String    'The sheet with the shipped inputs

        TEST_Kit.BeginCase "buttons.click-formula-test"
        On Error GoTo Failed
        ClickButton "FormulaTest", "btn_RestoreDefaults"
        Shipped = FormulaTestInputs()
        KeepSettings
        ClickButton "FormulaTest", "btn_RandomizeInputs"
        TEST_Kit.Check FormulaTestInputs() <> Shipped, "Randomize inputs changed no input"
        ClickButton "FormulaTest", "btn_RestoreDefaults"
        TEST_Kit.Check FormulaTestInputs() = Shipped, "Restore defaults did not put the shipped inputs back"
        TEST_Kit.Check SettingsKept(), "the FormulaTest buttons changed the settings: " & SettingsText()
        Exit Sub

Failed:
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


Private Sub CaseRibbonSheetHelp()
'
'==============================================================================
' PURPOSE
'   Sheet help of the Ribbon (#988) runs ShowSheetHelp; run on every
'   visible sheet, as RibbonAction runs it, it raises nothing, gives the
'   help (printed in silent mode) and keeps its sheet active; the settings
'   stay as they were. 3 checks.
'
' NOTES
'   IRibbonControl cannot be created from VBA: the case reads the macro of
'   the control from M_Ribbon.RibbonMacro, whose calls of M_Main
'   tools/test_ribbon_contract.py checks, and calls ShowSheetHelp with the
'   sheet active.
'
' UPDATED
'   2026-12-12
'==============================================================================
'
    Dim Sheet       As Object    'A visible sheet
    Dim Failed      As String    'Sheets whose help raised or gave nothing
    Dim Moved       As String    'Sheets that did not stay active

        TEST_Kit.BeginCase "ribbon.sheet-help"
        On Error GoTo Unexpected
        KeepSettings
        If M_Ribbon.RibbonMacro(HELP_CONTROL) <> HELP_MACRO Then
            Failed = " " & HELP_CONTROL & " runs " & M_Ribbon.RibbonMacro(HELP_CONTROL)
        End If
        For Each Sheet In ThisWorkbook.Worksheets
            If Sheet.Visible = xlSheetVisible Then
                M_Main.gLastMessage = vbNullString
                Err.Clear
                On Error Resume Next
                Sheet.Activate
                M_Main.ShowSheetHelp
                If Err.Number <> 0 Then
                    Failed = Failed & " " & Sheet.Name & "(error " & Err.Number & ": " & Err.Description & ")"
                ElseIf Len(M_Main.gLastMessage) = 0 Or InStr(1, M_Main.gLastMessage, "could not be shown", _
                                                           vbBinaryCompare) > 0 Then
                    Failed = Failed & " " & Sheet.Name & "(" & M_Main.gLastMessage & ")"
                End If
                On Error GoTo Unexpected
                If Not ActiveSheet Is Sheet Then Moved = Moved & " " & Sheet.Name
            End If
        Next Sheet
        TEST_Kit.Check Len(Failed) = 0, "Sheet help that raised or gave no help:" & Failed
        TEST_Kit.Check Len(Moved) = 0, "Sheet help that left its sheet:" & Moved
        TEST_Kit.Check SettingsKept(), "Sheet help changed the settings: " & SettingsText()
        Exit Sub

Unexpected:
        TEST_Kit.Fail TEST_Kit.CurrentCase(), "unexpected error " & Err.Number & ": " & Err.Description

End Sub


'
'------------------------------------------------------------------------------
'
'                               SIMULATED CLICK
'
'------------------------------------------------------------------------------
'

Private Sub ClickButton( _
    ByVal SheetName As String, _
    ByVal ButtonName As String)
'
'==============================================================================
' PURPOSE
'   Simulate a click: activate the sheet of the button, as a click does,
'   and run its macro by name in this workbook (RunMacro).
'
' ERROR POLICY
'   Raises when the button is missing or bound to another workbook: the
'   test would run this workbook's macro and pass while the real button
'   runs another one. The macro's own errors propagate.
'
' NOTES
'   OnAction of a shape from the .xlsx template reads "[0]!Macro", where
'   [0] means this workbook for a real click; running that text would take
'   [0] for a workbook named 0 and ask for 0.xlsx. So the macro runs by
'   its name (RunMacro), never by OnAction. A call from VBA sets no
'   Application.Caller of a shape: PressFeedback presses nothing.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Sheet       As Object    'The sheet of the button
    Dim Button      As Object    'The button

        Set Sheet = ThisWorkbook.Worksheets(SheetName)
        Set Button = AnyShape(Sheet, ButtonName)
        If Button Is Nothing Then
            Err.Raise vbObjectError + 5200, "TEST_Buttons.ClickButton", "No button " & ButtonName & " on " & SheetName
        End If
        If Not BoundHere(Button) Then
            Err.Raise vbObjectError + 5201, "TEST_Buttons.ClickButton", _
                "The macro of the shape is bound to another workbook: " & Button.OnAction
        End If
        Sheet.Activate
        RunMacro MacroOf(Button)

End Sub


Private Sub RunMacro( _
    ByVal MacroName As String)
'
'==============================================================================
' PURPOSE
'   Run a button macro of this workbook by its name, one Case per macro,
'   so that the compiler checks every call.
'
' ERROR POLICY
'   Raises for a name that is no button macro.
'
' UPDATED
'   2026-12-30
'==============================================================================
'
        Select Case MacroName
            Case "ClearOutputs"
                M_Main.ClearOutputs
            Case "ToggleNavigationBar"
                M_Main.ToggleNavigationBar
            Case "ValidateStaging"
                M_Main.ValidateStaging
            Case "CommitImport"
                M_Main.CommitImport
            Case "ClearNettingSetsStaging"
                M_Main.ClearNettingSetsStaging
            Case "ClearTradesStaging"
                M_Main.ClearTradesStaging
            Case "DownloadClosingPrices"
                M_Main.DownloadClosingPrices
            Case "ClearCounterparties"
                M_Main.ClearCounterparties
            Case "ClearBankNettingSets"
                M_Main.ClearBankNettingSets
            Case "ClearBankTrades"
                M_Main.ClearBankTrades
            Case "ShowReportOverview"
                M_Main.ShowReportOverview
            Case "ShowReportCounterpartyType"
                M_Main.ShowReportCounterpartyType
            Case "ShowReportTop10"
                M_Main.ShowReportTop10
            Case "ShowReportLimits"
                M_Main.ShowReportLimits
            Case "ShowReportNettingSet"
                M_Main.ShowReportNettingSet
            Case "RandomizeFormulaTestInputs"
                M_FormulaTest.RandomizeFormulaTestInputs
            Case "RestoreFormulaTestDefaults"
                M_FormulaTest.RestoreFormulaTestDefaults
            Case Else
                Err.Raise vbObjectError + 5202, "TEST_Buttons.RunMacro", _
                    "No simulated click for " & MacroName & ": it opens a file dialog or is no button macro"
        End Select

End Sub


Private Function MacroOf( _
    ByVal Button As Object) _
    As String
'
'==============================================================================
' PURPOSE
'   The macro of a shape, without workbook or module.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        MacroOf = Button.OnAction
        MacroOf = Mid$(MacroOf, InStrRev(MacroOf, "!", -1, vbBinaryCompare) + 1)
        MacroOf = Mid$(MacroOf, InStrRev(MacroOf, ".", -1, vbBinaryCompare) + 1)

End Function


Private Function BoundHere( _
    ByVal Button As Object) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True when the macro of a shape is this workbook's: a plain name,
'   "[0]!Macro" or this workbook's name before the "!".
'
' NOTES
'   Only the quotes around a workbook name are taken off; '' inside it is
'   one apostrophe.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Action      As String    'The OnAction of the shape
    Dim Position    As Long      'Its last "!"
    Dim Target      As String    'The workbook before it

        Action = Button.OnAction
        If Len(Action) = 0 Then Exit Function
        Position = InStrRev(Action, "!", -1, vbBinaryCompare)
        If Position = 0 Then
            BoundHere = True
        Else
            Target = Left$(Action, Position - 1)
            If Len(Target) >= 2 Then
                If Left$(Target, 1) = "'" And Right$(Target, 1) = "'" Then
                    Target = Replace(Mid$(Target, 2, Len(Target) - 2), "''", "'", 1, -1, vbBinaryCompare)
                End If
            End If
            BoundHere = (Target = "[0]") Or (StrComp(Target, ThisWorkbook.Name, vbTextCompare) = 0)
        End If

End Function


'
'------------------------------------------------------------------------------
'
'                                   SHAPES
'
'------------------------------------------------------------------------------
'

Private Function MacroShapes( _
    ByVal Sheet As Object) _
    As Collection
'
'==============================================================================
' PURPOSE
'   The shapes of a sheet that run a macro, members of groups included,
'   in order from the left.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Found       As Collection    'The shapes, sorted
    Dim Item        As Object        'A shape of the sheet
    Dim Member      As Object        'A member of a group

        Set Found = New Collection
        For Each Item In Sheet.Shapes
            If Item.Type = msoGroup Then
                For Each Member In Item.GroupItems
                    If Len(ActionOf(Member)) > 0 Then AddByLeft Found, Member
                Next Member
            ElseIf Len(ActionOf(Item)) > 0 Then
                AddByLeft Found, Item
            End If
        Next Item
        Set MacroShapes = Found

End Function


Private Function ActionOf( _
    ByVal Item As Object) _
    As String
'
'==============================================================================
' PURPOSE
'   The OnAction of a shape; "" for a shape that has none or cannot give
'   one, as a cell note, whose OnAction raises error 1004.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        On Error Resume Next
        ActionOf = Item.OnAction
        On Error GoTo 0

End Function


Private Sub AddByLeft( _
    ByVal Found As Collection, _
    ByVal Item As Object)
'
'==============================================================================
' PURPOSE
'   Insert a shape into Found, kept in order from the left.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Index       As Long    'A position in Found

        For Index = 1 To Found.Count
            If Item.Left < Found(Index).Left Then
                Found.Add Item, Before:=Index
                Exit Sub
            End If
        Next Index
        Found.Add Item

End Sub


Private Function TopShape( _
    ByVal Sheet As Object, _
    ByVal ShapeName As String) _
    As Object
'
'==============================================================================
' PURPOSE
'   The shape of a sheet with that name outside any group; Nothing for
'   none.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        On Error Resume Next
        Set TopShape = Sheet.Shapes(ShapeName)
        On Error GoTo 0

End Function


Private Function AnyShape( _
    ByVal Sheet As Object, _
    ByVal ShapeName As String) _
    As Object
'
'==============================================================================
' PURPOSE
'   The shape of a sheet with that name, also a member of a group; Nothing
'   for none.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Item        As Object    'A shape of the sheet
    Dim Found       As Object    'The shape found

        Set Found = TopShape(Sheet, ShapeName)
        If Found Is Nothing Then
            For Each Item In Sheet.Shapes
                If Item.Type = msoGroup Then
                    On Error Resume Next
                    Set Found = Item.GroupItems(ShapeName)
                    On Error GoTo 0
                    If Not Found Is Nothing Then Exit For
                End If
            Next Item
        End If
        Set AnyShape = Found

End Function


Private Function IsCommand( _
    ByVal Item As Object) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   True for a command button: not a triangle of the navigation bar and
'   not a view tab of Reports, whose bar sits in row 4 (#833).
'
' UPDATED
'   2026-12-14
'==============================================================================
'
        IsCommand = (MacroOf(Item) <> TOGGLE_MACRO) And _
                    (VBA.InStr(1, Item.Name, REPORT_TAB_PREFIX, vbBinaryCompare) <> 1)

End Function


Private Function CommandsOf( _
    ByVal SheetName As String) _
    As String
'
'==============================================================================
' PURPOSE
'   The commands COMMANDS lists for a sheet; "" for none.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Entry       As Variant    'One sheet of the table

        For Each Entry In Split(COMMANDS, "|")
            If Left$(Entry, Len(SheetName) + 1) = SheetName & "=" Then
                CommandsOf = Mid$(Entry, Len(SheetName) + 2)
                Exit Function
            End If
        Next Entry

End Function


'
'------------------------------------------------------------------------------
'
'                              STATE AND PROMISES
'
'------------------------------------------------------------------------------
'

Private Sub KeepSettings()
'
'==============================================================================
' PURPOSE
'   Remember the settings a click must leave as they were.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        mCalculation = Application.Calculation
        mEvents = Application.EnableEvents
        mScreen = Application.ScreenUpdating

End Sub


Private Function SettingsKept() As Boolean
'
'==============================================================================
' PURPOSE
'   True when calculation mode, events and screen updating are as
'   KeepSettings found them.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        SettingsKept = (Application.Calculation = mCalculation) And (Application.EnableEvents = mEvents) And _
                       (Application.ScreenUpdating = mScreen)

End Function


Private Function SettingsText() As String
'
'==============================================================================
' PURPOSE
'   The settings now and before, for a failure line.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        SettingsText = "calculation " & Application.Calculation & " (was " & mCalculation & "), events " & _
                       Application.EnableEvents & " (was " & mEvents & "), screen " & Application.ScreenUpdating & _
                       " (was " & mScreen & ")"

End Function


Private Function SheetText( _
    ByVal SheetName As String, _
    Optional ByVal SkipAddress As String = "") _
    As String
'
'==============================================================================
' PURPOSE
'   The values of the used range of a sheet as one text, to compare,
'   without the cell at SkipAddress when one is given.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Used        As Range      'The used range
    Dim Values      As Variant    'Its values
    Dim RowIndex    As Long       'A row of it
    Dim ColIndex    As Long       'A column of it
    Dim Text        As String     'The joined text

        Set Used = ThisWorkbook.Worksheets(SheetName).UsedRange
        If Used.Cells.CountLarge = 1 Then
            Values = Used.Value2
            If IsError(Values) Then
                SheetText = SheetName & ":#"
            Else
                SheetText = SheetName & ":" & CStr(Values)
            End If
            Set Used = Nothing
            Exit Function
        End If
        Values = Used.Value2
        For RowIndex = 1 To UBound(Values, 1)
            For ColIndex = 1 To UBound(Values, 2)
                If Used.Cells(RowIndex, ColIndex).Address <> SkipAddress Or Len(SkipAddress) = 0 Then
                    If IsError(Values(RowIndex, ColIndex)) Then
                        Text = Text & "#" & vbTab
                    Else
                        Text = Text & CStr(Values(RowIndex, ColIndex)) & vbTab
                    End If
                End If
            Next ColIndex
            Text = Text & vbLf
        Next RowIndex
        SheetText = SheetName & ":" & Text
        Set Used = Nothing

End Function


Private Function GuardedSheets() As String
'
'==============================================================================
' PURPOSE
'   The sheets a refused click must leave alone, as one text.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        GuardedSheets = SheetText("NettingSets") & vbLf & SheetText("Trades") & vbLf & SheetText("Params") & _
                        vbLf & SheetText("Counterparties") & vbLf & SheetText("BankNettingSets") & vbLf & _
                        SheetText("BankTrades")

End Function


Private Function FormulaTestInputs() As String
'
'==============================================================================
' PURPOSE
'   FormulaTest as one text, without its Seed cell, which a draw keeps.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        FormulaTestInputs = SheetText("FormulaTest", ThisWorkbook.Names(SEED_NAME).RefersToRange.Address)

End Function


Private Sub Remember()
'
'==============================================================================
' PURPOSE
'   Protect the workbook for the user interface only, so that the macros
'   may move the buttons, and remember what the suite changes and puts
'   back: the active sheet, the navigation bar and the Seed cell of
'   FormulaTest.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
        M_Main.ProtectWorkbook
        Set mStartSheet = ActiveSheet
        mBarShown = M_Main.NavigationBarShown()
        mSeedKept = False
        On Error Resume Next
        mSeed = ThisWorkbook.Names(SEED_NAME).RefersToRange.Value2
        mSeedKept = (Err.Number = 0)
        On Error GoTo 0

End Sub


Private Function PutBack() As Boolean
'
'==============================================================================
' PURPOSE
'   Put back what the suite changed: a pressed shape, the navigation bar,
'   the Seed cell and the active sheet. True when all of them held; each
'   one that fails is printed as a FAILURE line.
'
' UPDATED
'   2026-12-06
'==============================================================================
'
    Dim Restored    As Boolean    'Every restoration held

        Restored = True
        On Error Resume Next
        M_Main.ReleaseShape
        If Err.Number <> 0 Then
            TEST_Kit.Fail "restore", "the pressed shape: " & Err.Description
            Restored = False
            Err.Clear
        End If
        If M_Main.NavigationBarShown() <> mBarShown Then M_Main.SetNavigationBar_Silent mBarShown
        If Err.Number <> 0 Or M_Main.NavigationBarShown() <> mBarShown Then
            TEST_Kit.Fail "restore", "the navigation bar " & Err.Description
            Restored = False
            Err.Clear
        End If
        If mSeedKept Then
            ThisWorkbook.Names(SEED_NAME).RefersToRange.Value2 = mSeed
            If Err.Number <> 0 Then
                TEST_Kit.Fail "restore", "the Seed cell of FormulaTest: " & Err.Description
                Restored = False
                Err.Clear
            End If
        End If
        If Not mStartSheet Is Nothing Then mStartSheet.Activate
        If Err.Number <> 0 Then
            TEST_Kit.Fail "restore", "the active sheet: " & Err.Description
            Restored = False
            Err.Clear
        End If
        On Error GoTo 0
        Set mStartSheet = Nothing
        PutBack = Restored

End Function
