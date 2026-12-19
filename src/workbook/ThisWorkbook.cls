VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit


Private Sub Workbook_Activate()
    'Refresh the K-SACCR tab for this workbook's state (#216).
        M_Ribbon.RefreshRibbon

End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    'Refresh the K-SACCR tab when a sheet of this workbook is activated (#216).
        M_Ribbon.RefreshRibbon

End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    'Count the change, so that the pressed look of a button never marks it as saved (#956).
    'A new reporting currency: offer to rebase the FX table on it (#725).
    'An input edit recalculates Results C5: refresh the tab once Excel is idle (#216).
        M_Main.NoteSheetChange
        M_Main.ReportingCurrencyChanged Sh, Target
        M_Main.RibbonStateChanged

End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    'Keep the Ribbon's pointer out of the saved file (#216), save the
    'navigation bar shown even while it is hidden (#620), and the Cover's
    'macro notice too, for a reader without macros (#1038); end a lookup
    'of closing prices that waits for its data, so that no price formula is
    'saved (#721).
        M_Main.CancelPriceLookup
        M_Ribbon.HidePointer
        M_Main.NavigationBarBeforeSave
        M_Main.CoverNoticeBeforeSave

End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    'End a lookup of closing prices that waits for its data, so that the
    'look scheduled for it does not reopen the workbook (#721), and cancel
    'the scheduled selection of the K-SACCR tab for the same reason (#726).
        M_Main.CancelPriceLookup
        M_Ribbon.CancelTabActivation

End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    'Store the Ribbon's pointer again for this session (#216), and hide the
    'navigation bar again if it was hidden before the save (#620), and the
    'Cover's macro notice (#1038).
        M_Ribbon.ShowPointer
        M_Main.NavigationBarAfterSave
        M_Main.CoverNoticeAfterSave

End Sub

Public Sub ReportProgress(ByVal Fraction As Double, ByVal Detail As String)
    'The core modules tell this object, late bound, how far a CSV read, a
    'staging check or a run is; the status bar shows it (#807).
        M_Main.ProgressReport Fraction, Detail

End Sub
