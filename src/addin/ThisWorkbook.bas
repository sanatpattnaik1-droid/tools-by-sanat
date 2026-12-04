' Code for the add-in's ThisWorkbook document module.
' build.ps1 pastes this into ThisWorkbook; it is not imported as a normal module.
Option Explicit

' Keyboard shortcuts: "^+e" = Ctrl+Shift+E = Bill Script. They work in every workbook while the add-in is open.
Private Const KEY_BILL_SCRIPT As String = "^+e"

Private Sub Workbook_Open()
    On Error Resume Next
    Application.OnKey KEY_BILL_SCRIPT, "'" & ThisWorkbook.Name & "'!modRibbon.ShortcutBillScript"
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    Application.OnKey KEY_BILL_SCRIPT          ' release the key (a test showed Excel may still reopen the add-in on it until Excel is closed)
End Sub
