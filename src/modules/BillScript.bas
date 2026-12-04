Attribute VB_Name = "BillScript"
Option Explicit

' Select the invoice rows (or cells), run GenerateBillScript,
' then paste the copied script into the billing site's console.

Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dest As LongPtr, ByVal Src As LongPtr, ByVal Length As LongPtr)

Public Sub GenerateBillScript()
    Dim sel As Range, area As Range, rw As Range, cell As Range, header As Range
    Dim bills As Object

    If TypeName(Selection) <> "Range" Then
        MsgBox "Select the invoice rows first.", vbExclamation
        Exit Sub
    End If
    Set sel = Intersect(Selection, ActiveSheet.UsedRange)
    If sel Is Nothing Then
        MsgBox "The selection is empty.", vbExclamation
        Exit Sub
    End If

    Set bills = CreateObject("Scripting.Dictionary")   ' removes duplicates, keeps order
    Set header = ActiveSheet.UsedRange.Find(What:="Invoice No", LookIn:=xlValues, _
                    LookAt:=xlPart, SearchOrder:=xlByRows, MatchCase:=False)

    For Each area In sel.Areas
        If Not header Is Nothing Then
            ' Header found: read the Invoice No column of every selected, visible row
            For Each rw In area.Rows
                If rw.Row > header.Row And Not rw.EntireRow.Hidden Then
                    AddBill bills, ActiveSheet.Cells(rw.Row, header.Column).Value
                End If
            Next rw
        Else
            ' No header: use the selected cells that look like invoice numbers
            For Each cell In area.Cells
                If Not cell.EntireRow.Hidden And Not IsError(cell.Value) Then
                    If CStr(cell.Value) Like "*[A-Za-z]*/#*" Or area.Columns.Count = 1 Then
                        AddBill bills, cell.Value
                    End If
                End If
            Next cell
        End If
    Next area

    If bills.Count = 0 Then
        MsgBox "No invoice numbers found in the selected rows.", vbExclamation
        Exit Sub
    End If

    If CopyText(BuildScript(bills)) Then
        MsgBox bills.Count & " bill(s) - script copied." & vbLf & vbLf & _
               Left$(Join(bills.Keys, ", "), 800), vbInformation, "Bill Script"
    Else
        MsgBox "Could not copy to the clipboard. Try again.", vbCritical
    End If
End Sub

' MRC-438/31252 -> 31252 (first all-digit part between slashes)
Private Sub AddBill(bills As Object, ByVal v As Variant)
    Dim part As Variant, p As String
    If IsError(v) Then Exit Sub
    If VarType(v) = vbDate Then Exit Sub
    For Each part In Split(CStr(v), "/")
        p = Trim$(part)
        If Len(p) > 0 And Not p Like "*[!0-9]*" Then
            If Not bills.Exists(p) Then bills.Add p, True
            Exit Sub
        End If
    Next part
End Sub

Private Function BuildScript(bills As Object) As String
    Dim s As String
    s = "const billsToSelect = [" & vbLf
    s = s & "  """ & Join(bills.Keys, """," & vbLf & "  """) & """" & vbLf
    s = s & "];" & vbLf & vbLf
    s = s & "let matched = 0;" & vbLf & vbLf
    s = s & "document.querySelectorAll(""tr"").forEach(row => {" & vbLf
    s = s & "  const cells = row.querySelectorAll(""td"");" & vbLf
    s = s & "  cells.forEach(cell => {" & vbLf
    s = s & "    const cellText = cell.innerText.trim();" & vbLf
    s = s & "    billsToSelect.forEach(bill => {" & vbLf
    s = s & "      if (cellText === bill || cellText.startsWith(bill + ""/"")) {" & vbLf
    s = s & "        const checkbox = row.querySelector(""input[type='checkbox']"");" & vbLf
    s = s & "        if (checkbox && !checkbox.checked) {" & vbLf
    s = s & "          checkbox.click();" & vbLf
    s = s & "          matched++;" & vbLf
    s = s & "        }" & vbLf
    s = s & "      }" & vbLf
    s = s & "    });" & vbLf
    s = s & "  });" & vbLf
    s = s & "});" & vbLf & vbLf
    s = s & "console.log(""Done! Matched "" + matched + "" of "" + billsToSelect.length + "" bills."");"
    BuildScript = s
End Function

Private Function CopyText(ByVal s As String) As Boolean
    Dim hMem As LongPtr, pMem As LongPtr
    hMem = GlobalAlloc(&H42, (Len(s) + 1) * 2)
    If hMem = 0 Then Exit Function
    pMem = GlobalLock(hMem)
    CopyMemory pMem, StrPtr(s), Len(s) * 2
    GlobalUnlock hMem
    If OpenClipboard(Application.hwnd) = 0 Then Exit Function
    EmptyClipboard
    CopyText = (SetClipboardData(13, hMem) <> 0)     ' 13 = Unicode text
    CloseClipboard
End Function
