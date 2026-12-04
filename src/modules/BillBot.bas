Attribute VB_Name = "BillBot"
Option Explicit

' ============================================================================================================
' Bill bot: Excel macro buttons.
'   ProcessPurchaseDetails   fills ha-name, ha-pack and the Invoice Date of the purchase file on the active sheet (GRN Listing,
'                            the newer GRN Listing Details, or Product Wise Input Tax: it finds out which by the headings),
'                            hands the file to the bot and, if you say so, starts a REHEARSAL (nothing is saved).
'   ProcessSaleDetails       finds the sale sheet (Reliance order file, short format or your own template) and ONLY adds
'                            ha-name and ha-pack from the mapping file (as plain values, like Paste Special > Values),
'                            then hands the sheet to the bot and, if you say so, starts a rehearsal.
' The macros never save anything on the billing site and never use the panel password: they only save a file into the
' bot's data\inbox folder and write a small request file next to it (see README, "Excel macro buttons").
' Part of the Tools By Sanat add-in (copied from bill_bot\macros\BillBot.bas). The item master file and the bot's folder
' differ from PC to PC: they are asked for on the first run, kept in settings.csv, and changed with "Bill Bot Setup".
' ============================================================================================================

' ---- SETTINGS ----
Private Const KEY_BOT_FOLDER As String = "billbot_folder"             ' settings.csv: the bot's folder (the one that has the data folder)
Private Const KEY_MASTER_FILE As String = "billbot_master_file"       ' settings.csv: the item master (one sheet per mapping, headings in row 1)
Private mBotFolder As String
Private mMasterFile As String

' Purchase macro: the mapping sheet, its key heading, and the heading of the same product name in the GRN sheet.
Private Const PURCHASE_MAP_SHEET As String = "Primary"              ' sheet of the item master with Chain-Product Name, ha-name, ha-pack
Private Const PURCHASE_MAP_KEY As String = "Chain-Product Name"     ' heading of the key column in that sheet
Private Const PURCHASE_SHEET_KEY As String = "Product Name"         ' heading of the company's product name in the GRN sheet

' Sale macro: the defaults it offers (it asks you, so a different sheet or heading can be typed each time).
Private Const SALE_MAP_SHEET As String = "Reliance R>HA"            ' sheet of the item master for the sale file you are processing
Private Const SALE_MAP_KEY As String = "PRODUCT_CODE"               ' heading of the key column in that mapping sheet
Private Const SALE_SHEET_KEY As String = "PRODUCT_CODE"             ' heading of the same key column in the sale sheet
' The mapping sheets need the key heading plus ha-name (HA_name is accepted too) and ha-pack (a sheet without ha-pack only gives names).
' --------------------------------------

#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal ms As Long)
#End If

Private Const TITLE As String = "Bill bot"

' ---------------------------------------------------------------- the two locations (item master, bot folder)

Private Function FileThere(ByVal p As String) As Boolean
    If Len(p) > 0 Then FileThere = CreateObject("Scripting.FileSystemObject").FileExists(p)
End Function

Private Function IsBotFolder(ByVal p As String) As Boolean
    If Len(p) > 0 Then IsBotFolder = CreateObject("Scripting.FileSystemObject").FolderExists(p & "\data\inbox")
End Function

' Asks for the item master and remembers it. False = cancelled.
Private Function ChooseMasterFile() As Boolean
    Dim f As Variant
    f = Application.GetOpenFilename("Excel files (*.xlsx;*.xlsm;*.xlsb;*.xls),*.xlsx;*.xlsm;*.xlsb;*.xls", , "Select the item master workbook")
    If VarType(f) = vbBoolean Then Exit Function
    mMasterFile = CStr(f)
    SetSettingValue KEY_MASTER_FILE, mMasterFile
    ChooseMasterFile = True
End Function

' Asks for the bot's folder and remembers it. False = cancelled, or not the bot's folder.
Private Function ChooseBotFolder() As Boolean
    Dim p As String
    With Application.FileDialog(4)                ' 4 = folder picker
        .Title = "Select the bill_bot folder (the one that has the data folder)"
        If .Show <> -1 Then Exit Function
        p = .SelectedItems(1)
    End With
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    If Not IsBotFolder(p) Then
        MsgBox "That folder has no data\inbox folder inside it:" & vbCrLf & p & vbCrLf & vbCrLf & _
               "Start the panel once (it makes the folder), then choose the bill_bot folder.", vbExclamation, TITLE
        Exit Function
    End If
    mBotFolder = p
    SetSettingValue KEY_BOT_FOLDER, mBotFolder
    ChooseBotFolder = True
End Function

' Makes sure both locations are known and still there; asks on the first run (or when one has moved). False = stop.
Private Function EnsureLocations() As Boolean
    Dim usual As String

    mMasterFile = SavedSetting(KEY_MASTER_FILE)
    If Not FileThere(mMasterFile) Then
        If Len(mMasterFile) = 0 Then
            MsgBox "First run: choose your item master workbook (for example Primary Item Master.xlsx)." & vbCrLf & _
                   "It is remembered on this PC.", vbInformation, TITLE
        Else
            MsgBox "The item master is no longer here:" & vbCrLf & mMasterFile & vbCrLf & vbCrLf & "Choose it again.", vbExclamation, TITLE
        End If
        If Not ChooseMasterFile() Then
            MsgBox "No item master was chosen, so nothing was done.", vbInformation, TITLE
            Exit Function
        End If
    End If

    mBotFolder = SavedSetting(KEY_BOT_FOLDER)
    If Not IsBotFolder(mBotFolder) Then
        usual = Environ("USERPROFILE") & "\Downloads\bill_bot"
        If IsBotFolder(usual) Then
            mBotFolder = usual
            SetSettingValue KEY_BOT_FOLDER, mBotFolder
        ElseIf Not ChooseBotFolder() Then
            MsgBox "The bot's folder is not set, so nothing was done.", vbInformation, TITLE
            Exit Function
        End If
    End If
    EnsureLocations = True
End Function

' Ribbon button "Bill Bot Setup": shows the saved locations and lets you change them.
Public Sub SetupBillBot()
    Dim m As String, f As String
    m = SavedSetting(KEY_MASTER_FILE): f = SavedSetting(KEY_BOT_FOLDER)
    If MsgBox("Item master:" & vbCrLf & "  " & IIf(Len(m) = 0, "(not set)", m) & vbCrLf & vbCrLf & _
              "Bot folder:" & vbCrLf & "  " & IIf(Len(f) = 0, "(not set)", f) & vbCrLf & vbCrLf & _
              "Choose a different item master file?", vbYesNo + vbQuestion + vbDefaultButton2, TITLE) = vbYes Then
        ChooseMasterFile
    End If
    If MsgBox("Choose a different bot folder?", vbYesNo + vbQuestion + vbDefaultButton2, TITLE) = vbYes Then ChooseBotFolder
End Sub

' ---------------------------------------------------------------- helpers

' A file just downloaded opens in Protected View (yellow bar, "Enable Editing"): a macro cannot work on it until editing is enabled.
Private Function InProtectedView() As Boolean
    Dim w As ProtectedViewWindow
    On Error Resume Next
    Set w = Application.ActiveProtectedViewWindow
    On Error GoTo 0
    InProtectedView = Not (w Is Nothing)
End Function

Private Function InboxFolder() As String
    Dim p As String
    p = mBotFolder & "\data\inbox"
    If Dir(p, vbDirectory) = "" Then
        MsgBox "The bot's inbox folder was not found:" & vbCrLf & p & vbCrLf & vbCrLf & _
               "Start the panel once (it makes the folder), or choose the right folder with Bill Bot Setup.", vbExclamation, TITLE
        InboxFolder = ""
    Else
        InboxFolder = p
    End If
End Function

Private Function ColOf(ws As Worksheet, ByVal hdrRow As Long, ByVal heading As String) As Long
    Dim c As Long, lastCol As Long
    lastCol = ws.Cells(hdrRow, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If StrComp(Trim(CStr(ws.Cells(hdrRow, c).Value)), heading, vbTextCompare) = 0 Then
            ColOf = c
            Exit Function
        End If
    Next c
    ColOf = 0
End Function

' A product name with every kind of white space read as ONE space, so a double or non-breaking space does not hide a match.
Private Function Norm(ByVal s As String) As String
    s = Replace(s, Chr(160), " ")
    s = Replace(s, vbTab, " ")
    s = Trim(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Norm = s
End Function

' The first of several possible headings that the row has.
Private Function ColOfAny(ws As Worksheet, ByVal hdrRow As Long, headings As Variant) As Long
    Dim i As Long, c As Long
    For i = LBound(headings) To UBound(headings)
        c = ColOf(ws, hdrRow, CStr(headings(i)))
        If c > 0 Then
            ColOfAny = c
            Exit Function
        End If
    Next i
    ColOfAny = 0
End Function

Private Function NextFreeCol(ws As Worksheet, ByVal hdrRow As Long) As Long
    NextFreeCol = ws.Cells(hdrRow, ws.Columns.Count).End(xlToLeft).Column + 1
End Function

' The heading row of a GRN listing: the first row (of the first 25) that has NetAmount and Tax Amount.
Private Function FindHeaderRow(ws As Worksheet) As Long
    Dim r As Long
    For r = 1 To 25
        If ColOf(ws, r, "NetAmount") > 0 And ColOf(ws, r, "Tax Amount") > 0 Then
            FindHeaderRow = r
            Exit Function
        End If
    Next r
    FindHeaderRow = 0
End Function

' The heading row of a "Product Wise Input Tax" report: the first row (of the first 25) that has Product Level NetAmount, Taxable Amount and Comp InvoiceNo/ ReturnRefNo.
Private Function FindInputTaxHeaderRow(ws As Worksheet) As Long
    Dim r As Long
    For r = 1 To 25
        If ColOf(ws, r, "Product Level NetAmount") > 0 And ColOf(ws, r, "Taxable Amount") > 0 And ColOf(ws, r, "Comp InvoiceNo/ ReturnRefNo") > 0 Then
            FindInputTaxHeaderRow = r
            Exit Function
        End If
    Next r
    FindInputTaxHeaderRow = 0
End Function

' The label row above the headings says which box of the purchase page a column feeds. A label already there is kept.
Private Sub SetLabel(ws As Worksheet, ByVal labelRow As Long, ByVal col As Long, ByVal text As String)
    If col > 0 Then
        If Trim(CStr(ws.Cells(labelRow, col).Value)) = "" Then ws.Cells(labelRow, col).Value = text
    End If
End Sub

Private Function ValidDate(ByVal d As String) As Boolean
    Dim dd As Long, mm As Long, yy As Long, x As Date
    ValidDate = False
    If Len(d) <> 10 Then Exit Function
    If Mid(d, 3, 1) <> "/" Or Mid(d, 6, 1) <> "/" Then Exit Function
    On Error GoTo bad
    dd = CLng(Left(d, 2)): mm = CLng(Mid(d, 4, 2)): yy = CLng(Right(d, 4))
    x = DateSerial(yy, mm, dd)
    ValidDate = (Day(x) = dd And Month(x) = mm And Year(x) = yy)
    Exit Function
bad:
    ValidDate = False
End Function

Private Function ReadText(ByVal path As String) As String
    Dim f As Integer
    f = FreeFile
    Open path For Input As #f
    ReadText = Input$(LOF(f), #f)
    Close #f
End Function

' The text of "name": "..." in the bot's small result file (only simple strings are needed).
Private Function JsonText(ByVal json As String, ByVal fieldName As String) As String
    Dim p As Long, i As Long, ch As String, out As String
    p = InStr(json, """" & fieldName & """: """)
    If p = 0 Then Exit Function
    i = p + Len(fieldName) + 5
    Do While i <= Len(json)
        ch = Mid(json, i, 1)
        If ch = "\" Then
            i = i + 1
            ch = Mid(json, i, 1)
            If ch = "n" Then ch = vbCrLf
            out = out & ch
        ElseIf ch = """" Then
            Exit Do
        Else
            out = out & ch
        End If
        i = i + 1
    Loop
    JsonText = out
End Function

' Writes the request file (LAST: it is what starts the hand-over) and waits for the panel's answer.
Private Sub HandOver(ByVal inbox As String, ByVal id As String, ByVal kind As String, ByVal action As String)
    Dim f As Integer, resPath As String, i As Long, txt As String, status As String
    f = FreeFile
    Open inbox & "\" & id & ".request.json" For Output As #f
    Print #f, "{""kind"": """ & kind & """, ""action"": """ & action & """}"
    Close #f

    resPath = inbox & "\" & id & ".result.json"
    Application.StatusBar = "Bill bot: waiting for the panel..."
    For i = 1 To 120
        If Dir(resPath) <> "" Then
            txt = ReadText(resPath)
            status = JsonText(txt, "status")
            If status <> "waiting" Then Exit For
        End If
        Sleep 1000
        DoEvents
    Next i
    Application.StatusBar = False

    If Dir(resPath) = "" Then
        MsgBox "The panel has not answered yet. Is it running (start-panel.bat)?" & vbCrLf & _
               "The file is in the inbox folder: the panel takes it as soon as it runs.", vbExclamation, TITLE
        Exit Sub
    End If
    txt = ReadText(resPath)
    status = JsonText(txt, "status")
    If status = "done" Then
        MsgBox JsonText(txt, "message"), vbInformation, TITLE
    ElseIf status = "waiting" Then
        MsgBox JsonText(txt, "message") & vbCrLf & "(The panel takes the file when the bot has stopped.)", vbExclamation, TITLE
    Else
        MsgBox "The panel did not take the file:" & vbCrLf & JsonText(txt, "message"), vbExclamation, TITLE
    End If
End Sub

Private Function AskAction() As String
    Dim a As VbMsgBoxResult
    a = MsgBox("Start the bot's REHEARSAL now?" & vbCrLf & vbCrLf & _
               "Yes - hand over the file and start the rehearsal (the bot fills the forms, nothing is saved on the site)" & vbCrLf & _
               "No - only hand over the file (you press Rehearse in the panel yourself)" & vbCrLf & _
               "Cancel - do nothing", vbYesNoCancel + vbQuestion, TITLE)
    If a = vbYes Then
        AskAction = "upload+rehearse"
    ElseIf a = vbNo Then
        AskAction = "upload"
    Else
        AskAction = ""
    End If
End Function

' Reads one sheet of the item master into a dictionary: key -> Array(ha-name, ha-pack). Nothing is changed in that file (opened read-only).
' ha-name may be headed ha-name / HA_name, ha-pack ha-pack / HA_pack; a sheet without ha-pack gives names only.
' Returns Nothing (after telling you why) when the file, the sheet or its headings are not right.
Private Function LoadMap(ByVal mapFile As String, ByVal sheetName As String, ByVal keyHeading As String) As Object
    Dim dict As Object, wbMap As Workbook, wsMap As Worksheet, back As Workbook, s As Worksheet, names As String
    Dim mk As Long, mn As Long, mp As Long, lastMap As Long, r As Long, key As String, packText As String
    Set back = ActiveWorkbook
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    On Error GoTo fail
    Set wbMap = Workbooks.Open(mapFile, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo 0
    For Each s In wbMap.Worksheets
        names = names & vbCrLf & "  " & s.Name
        If StrComp(s.Name, Trim(sheetName), vbTextCompare) = 0 Then Set wsMap = s
    Next s
    If wsMap Is Nothing Then
        wbMap.Close SaveChanges:=False
        back.Activate
        MsgBox "The item master has no sheet called """ & sheetName & """. Its sheets are:" & names, vbExclamation, TITLE
        Set LoadMap = Nothing
        Exit Function
    End If
    mk = ColOf(wsMap, 1, keyHeading)
    mn = ColOfAny(wsMap, 1, Array("ha-name", "HA_name", "ha_name"))
    mp = ColOfAny(wsMap, 1, Array("ha-pack", "HA_pack", "ha_pack"))
    If mk = 0 Or mn = 0 Then
        wbMap.Close SaveChanges:=False
        back.Activate
        MsgBox "The sheet """ & sheetName & """ needs the headings " & keyHeading & " and ha-name in row 1 (ha-pack too, if it has packings).", vbExclamation, TITLE
        Set LoadMap = Nothing
        Exit Function
    End If
    lastMap = wsMap.Cells(wsMap.Rows.Count, mk).End(xlUp).Row
    For r = 2 To lastMap
        key = Norm(CStr(wsMap.Cells(r, mk).Value))
        If key <> "" Then
            packText = ""
            If mp > 0 Then packText = Trim(CStr(wsMap.Cells(r, mp).Value))
            dict(key) = Array(Trim(CStr(wsMap.Cells(r, mn).Value)), packText)
        End If
    Next r
    wbMap.Close SaveChanges:=False
    back.Activate
    Set LoadMap = dict
    Exit Function
fail:
    MsgBox "The item master could not be opened:" & vbCrLf & mapFile & vbCrLf & Err.Description & vbCrLf & vbCrLf & "Choose the file again with Bill Bot Setup.", vbExclamation, TITLE
    Set LoadMap = Nothing
End Function

' Fills EMPTY ha-name / ha-pack cells of the rows firstRow..lastRow from the dictionary (a name you typed yourself stays).
' missing: the lines that still have no ha-name or ha-pack afterwards (first 12 listed); returns how many.
Private Function FillFromMap(ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal cKey As Long, ByVal cName As Long, ByVal cPack As Long, dict As Object, ByRef missing As String) As Long
    Dim r As Long, key As String, item As Variant, count As Long, why As String
    For r = firstRow To lastRow
        If Application.WorksheetFunction.CountA(ws.Rows(r)) > 0 Then
            If Trim(CStr(ws.Cells(r, cName).Value)) = "" Or Trim(CStr(ws.Cells(r, cPack).Value)) = "" Then
                key = Norm(CStr(ws.Cells(r, cKey).Value))
                why = ""
                If key = "" Then
                    why = "(no " & ws.Cells(firstRow - 1, cKey).Value & " in the row)"
                ElseIf Not dict.Exists(key) Then
                    why = key & "  - not in the mapping"
                Else
                    item = dict(key)
                    If Trim(CStr(ws.Cells(r, cName).Value)) = "" And item(0) <> "" Then ws.Cells(r, cName).Value = item(0)
                    If Trim(CStr(ws.Cells(r, cPack).Value)) = "" And item(1) <> "" Then ws.Cells(r, cPack).Value = item(1)
                    If Trim(CStr(ws.Cells(r, cName).Value)) = "" Then why = key & "  - the mapping has no ha-name"
                    If why = "" And Trim(CStr(ws.Cells(r, cPack).Value)) = "" Then why = key & "  - the mapping has no ha-pack"
                End If
                If why <> "" Then
                    count = count + 1
                    If count <= 12 Then missing = missing & vbCrLf & "  row " & r & ": " & why
                End If
            End If
        End If
    Next r
    FillFromMap = count
End Function

' Turns the cells of one column into plain values (the same as Paste Special > Values over themselves), so a formula you put there
' (a VLOOKUP, for example) is sent to the bot as its result and not as a formula.
Private Sub FreezeValues(ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal col As Long)
    Dim rng As Range
    If lastRow < firstRow Then Exit Sub
    Set rng = ws.Range(ws.Cells(firstRow, col), ws.Cells(lastRow, col))
    rng.Value = rng.Value
End Sub

' Saves a copy of ONE sheet as a plain .xlsx into the inbox (a new workbook; the sheet keeps its name). Works for .xlsm and .xls sources too.
Private Sub SaveSheetCopy(ws As Worksheet, ByVal path As String)
    Application.DisplayAlerts = False
    ws.Copy
    ActiveWorkbook.SaveAs Filename:=path, FileFormat:=51
    ActiveWorkbook.Close SaveChanges:=False
    Application.DisplayAlerts = True
End Sub

' ---------------------------------------------------------------- the purchase button

Public Sub ProcessPurchaseDetails()
    Dim ws As Worksheet, hr As Long, lastRow As Long, r As Long
    Dim cInv As Long, cGrn As Long, cKey As Long, cName As Long, cPack As Long, cMrp As Long, cQty As Long, cInvDate As Long
    Dim inbox As String, d As String, action As String, stepName As String, isInputTax As Boolean, layoutName As String

    On Error GoTo oops
    stepName = "starting"
    If InProtectedView() Then
        MsgBox "This file is open in Protected View. Click ""Enable Editing"" (yellow bar at the top) and run the macro again.", vbExclamation, TITLE
        Exit Sub
    End If
    Application.StatusBar = "Bill bot: reading the sheet..."
    Set ws = ActiveSheet
    hr = FindHeaderRow(ws)
    If hr = 0 Then
        hr = FindInputTaxHeaderRow(ws)
        isInputTax = (hr > 0)
    End If
    If hr = 0 Then
        MsgBox "This sheet is not a purchase file. The macro knows three layouts:" & vbCrLf & _
               "  - the GRN Listing (headings NetAmount, Tax Amount, Company Inv No, GRN Date)" & vbCrLf & _
               "  - the newer GRN Listing Details (headings NetAmount, Tax Amount, InvoiceNumber, Accepted Date)" & vbCrLf & _
               "  - the Product Wise Input Tax report (headings Product Level NetAmount, Taxable Amount, Comp InvoiceNo/ ReturnRefNo)." & vbCrLf & _
               "Open the exported sheet and run the macro on it.", vbExclamation, TITLE
        Exit Sub
    End If
    If hr < 2 And Not isInputTax Then
        MsgBox "There must be a row above the headings (the label row). Insert one and run the macro again.", vbExclamation, TITLE
        Exit Sub
    End If
    If Not EnsureLocations() Then Exit Sub
    inbox = InboxFolder()
    If inbox = "" Then Exit Sub

    If isInputTax Then
        layoutName = "Product Wise Input Tax"
        ' Product Wise Input Tax: the headings are in the file's own words, it has its own Invoice Date, and no label row is needed.
        cInv = ColOf(ws, hr, "Comp InvoiceNo/ ReturnRefNo"): cGrn = ColOf(ws, hr, "GRN. Date"): cKey = ColOf(ws, hr, PURCHASE_SHEET_KEY)
        cName = ColOf(ws, hr, "ha-name"): cPack = ColOf(ws, hr, "ha-pack"): cMrp = ColOf(ws, hr, "MRP"): cQty = ColOf(ws, hr, "Total Quantity")
        cInvDate = ColOf(ws, hr, "Invoice Date")
        If cInv = 0 Or cGrn = 0 Or cKey = 0 Or cMrp = 0 Or cQty = 0 Or cInvDate = 0 Then
            MsgBox "This is a " & layoutName & " file, but a heading is missing in row " & hr & ". The macro needs: Comp InvoiceNo/ ReturnRefNo, GRN. Date, Invoice Date, " & PURCHASE_SHEET_KEY & ", MRP, Total Quantity.", vbExclamation, TITLE
            Exit Sub
        End If
    Else
        ' GRN Listing: Company Inv No / GRN Date.  GRN Listing Details (newer, Wipro): InvoiceNumber / Accepted Date (the date the GRN was accepted).
        ' The newer file has more columns (PARTY NAME = the depot, Invoice Received Date ...): they are left alone, the bot reads them itself.
        If ColOf(ws, hr, "InvoiceNumber") > 0 And ColOf(ws, hr, "Accepted Date") > 0 Then
            layoutName = "GRN Listing Details"
        Else
            layoutName = "GRN Listing"
        End If
        cInv = ColOfAny(ws, hr, Array("Company Inv No", "InvoiceNumber")): cGrn = ColOfAny(ws, hr, Array("GRN Date", "Accepted Date")): cKey = ColOf(ws, hr, PURCHASE_SHEET_KEY)
        cName = ColOf(ws, hr, "ha-name"): cPack = ColOf(ws, hr, "ha-pack"): cMrp = ColOf(ws, hr, "MRP"): cQty = ColOf(ws, hr, "Received Good Quantity")
        If cInv = 0 Or cGrn = 0 Or cKey = 0 Or cMrp = 0 Or cQty = 0 Then
            MsgBox "This is a " & layoutName & " file, but a heading is missing in row " & hr & ". The macro needs: Company Inv No (or InvoiceNumber), GRN Date (or Accepted Date), " & PURCHASE_SHEET_KEY & ", MRP, Received Good Quantity.", vbExclamation, TITLE
            Exit Sub
        End If
    End If
    stepName = "adding the missing columns"
    ' A fresh export has no ha-name / ha-pack columns: they are added at the end (the bot finds columns by their headings).
    If cName = 0 Then
        cName = NextFreeCol(ws, hr)
        ws.Cells(hr, cName).Value = "ha-name"
    End If
    If cPack = 0 Then
        cPack = NextFreeCol(ws, hr)
        ws.Cells(hr, cPack).Value = "ha-pack"
    End If
    lastRow = ws.Cells(ws.Rows.Count, cInv).End(xlUp).Row
    If lastRow <= hr Then
        MsgBox "There are no lines under the headings.", vbExclamation, TITLE
        Exit Sub
    End If

    If Not isInputTax Then
        ' The Invoice Date column (added at the end when it is not there yet) and the label row above the headings.
        cInvDate = ColOf(ws, hr, "Invoice Date")
        If cInvDate = 0 Then
            cInvDate = NextFreeCol(ws, hr)
            ws.Cells(hr, cInvDate).Value = "Invoice Date"
        End If
        SetLabel ws, hr - 1, cInv, "Invoice No."
        SetLabel ws, hr - 1, cGrn, "Receipt Date"
        SetLabel ws, hr - 1, cName, "Product Name"
        SetLabel ws, hr - 1, cPack, "Packing Details"
        SetLabel ws, hr - 1, cMrp, "M.R.P."
        SetLabel ws, hr - 1, cQty, "Nos."
        SetLabel ws, hr - 1, cInvDate, "Invoice Date"

        stepName = "asking the Invoice Date"
        Application.StatusBar = False
        ' The Invoice Date: asked for here, written into the EMPTY cells only (a date you typed yourself stays).
        d = InputBox(layoutName & " file. Invoice Date for the invoices in this file (day/month/year, for example 24/10/2026)." & vbCrLf & _
                     "Only empty Invoice Date cells are filled.", TITLE & " - Invoice Date", Format(Date, "dd\/mm\/yyyy"))
        If Trim(d) = "" Then
            MsgBox "No date was entered, so nothing was handed over.", vbInformation, TITLE
            Exit Sub
        End If
        d = Trim(d)
        If Not ValidDate(d) Then
            MsgBox "That is not a date (day/month/year, for example 24/10/2026).", vbExclamation, TITLE
            Exit Sub
        End If
        stepName = "writing the Invoice Date"
        For r = hr + 1 To lastRow
            If Trim(CStr(ws.Cells(r, cInv).Value)) <> "" And Trim(CStr(ws.Cells(r, cInvDate).Value)) = "" Then
                ws.Cells(r, cInvDate).NumberFormat = "@"
                ws.Cells(r, cInvDate).Value = d
            End If
        Next r
    End If

    ' ha-name and ha-pack from the mapping file (empty cells only).
    Dim dict As Object, missing As String, missingCount As Long
    stepName = "reading the item master"
    Application.StatusBar = "Bill bot: reading the item master..."
    Set dict = LoadMap(mMasterFile, PURCHASE_MAP_SHEET, PURCHASE_MAP_KEY)
    Application.StatusBar = False
    If dict Is Nothing Then Exit Sub
    ws.Activate
    stepName = "filling ha-name and ha-pack"
    missingCount = FillFromMap(ws, hr + 1, lastRow, cKey, cName, cPack, dict, missing)
    If missingCount > 0 Then
        If MsgBox(missingCount & " line(s) still have no ha-name / ha-pack (" & PURCHASE_SHEET_KEY & " against the sheet """ & PURCHASE_MAP_SHEET & """ of the item master):" & missing & _
                  IIf(missingCount > 12, vbCrLf & "  ...", "") & vbCrLf & vbCrLf & _
                  "The panel will list them as problems and will not rehearse until they are filled." & vbCrLf & "Hand the file over anyway?", _
                  vbYesNo + vbExclamation, TITLE) <> vbYes Then Exit Sub
    End If

    stepName = "turning the two columns into values"
    FreezeValues ws, hr + 1, lastRow, cName
    FreezeValues ws, hr + 1, lastRow, cPack

    stepName = "asking what to do"
    action = AskAction()
    If action = "" Then
        MsgBox "Cancelled: nothing was handed over to the bot (the sheet keeps the columns and values the macro added).", vbInformation, TITLE
        Exit Sub
    End If
    Dim id As String
    id = "purchase-" & Format(Now, "yyyymmdd-hhnnss")
    stepName = "saving the copy into the bot's inbox folder"
    SaveSheetCopy ws, inbox & "\" & id & ".xlsx"
    stepName = "handing over to the panel"
    HandOver inbox, id, "purchase", action
    Exit Sub

oops:
    Application.DisplayAlerts = True
    Application.StatusBar = False
    MsgBox "The macro stopped because of an error." & vbCrLf & "Step: " & stepName & vbCrLf & "Error " & Err.Number & ": " & Err.Description, vbCritical, TITLE
End Sub

' ---------------------------------------------------------------- the sale button

' Which of the three sale formats a sheet is, from its first row (the bot reads the headings of row 1):
'   "reliance"  DC_CODE, PURCH_ORDER_NUMBER, MRP_PER_UNIT, TOTAL_QUANTITY ...      "own" / "short"  Party and Nos (own has Company and Van too)
Private Function SaleFormat(ws As Worksheet) As String
    If ColOf(ws, 1, "DC_CODE") > 0 And ColOf(ws, 1, "PURCH_ORDER_NUMBER") > 0 And ColOf(ws, 1, "MRP_PER_UNIT") > 0 And ColOf(ws, 1, "TOTAL_QUANTITY") > 0 Then
        SaleFormat = "Reliance order file"
    ElseIf ColOf(ws, 1, "Party") > 0 And ColOf(ws, 1, "Nos") > 0 Then
        If ColOf(ws, 1, "Company") > 0 And ColOf(ws, 1, "Van") > 0 Then
            SaleFormat = "own template"
        Else
            SaleFormat = "short format"
        End If
    Else
        SaleFormat = ""
    End If
End Function

' The sale sheet of a workbook: the active sheet when it is one, else a sheet called Invoices, else the first sheet that is one.
Private Function FindSaleSheet(wb As Workbook) As Worksheet
    Dim s As Worksheet
    If TypeName(ActiveSheet) = "Worksheet" Then
        Set s = ActiveSheet
        If SaleFormat(s) <> "" Then Set FindSaleSheet = s: Exit Function
    End If
    For Each s In wb.Worksheets
        If StrComp(s.Name, "Invoices", vbTextCompare) = 0 And SaleFormat(s) <> "" Then Set FindSaleSheet = s: Exit Function
    Next s
    For Each s In wb.Worksheets
        If SaleFormat(s) <> "" Then Set FindSaleSheet = s: Exit Function
    Next s
    Set FindSaleSheet = Nothing
End Function

Public Sub ProcessSaleDetails()
    Dim wb As Workbook, ws As Worksheet, inbox As String, action As String, id As String, fmt As String
    Dim cName As Long, cPack As Long, cKey As Long, lastRow As Long, r As Long, need As Long, stepName As String

    On Error GoTo oops
    stepName = "starting"
    If InProtectedView() Then
        MsgBox "This file is open in Protected View. Click ""Enable Editing"" (yellow bar at the top) and run the macro again.", vbExclamation, TITLE
        Exit Sub
    End If
    Set wb = ActiveWorkbook
    Set ws = FindSaleSheet(wb)
    If ws Is Nothing Then
        MsgBox "No sheet of this workbook looks like a sale file (the Reliance order file, the short format or your own template). " & _
               "The headings must be in row 1.", vbExclamation, TITLE
        Exit Sub
    End If
    fmt = SaleFormat(ws)
    If Not EnsureLocations() Then Exit Sub
    inbox = InboxFolder()
    If inbox = "" Then Exit Sub

    ' ha-name / ha-pack: the columns the bot reads (a Reliance file does not have them yet: they are added at the end).
    cName = ColOfAny(ws, 1, Array("ha-name", "ha-item", "Product"))
    cPack = ColOfAny(ws, 1, Array("ha-pack", "Packing"))
    If cName = 0 Then cName = NextFreeCol(ws, 1): ws.Cells(1, cName).Value = "ha-name"
    If cPack = 0 Then cPack = NextFreeCol(ws, 1): ws.Cells(1, cPack).Value = "ha-pack"

    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    For r = 2 To lastRow
        If Application.WorksheetFunction.CountA(ws.Rows(r)) > 0 Then
            If Trim(CStr(ws.Cells(r, cName).Value)) = "" Or Trim(CStr(ws.Cells(r, cPack).Value)) = "" Then need = need + 1
        End If
    Next r

    stepName = "filling ha-name and ha-pack"
    If need > 0 Then
        Dim keyHeading As String, mapSheet As String, mapKey As String, dict As Object, missing As String, missingCount As Long
        keyHeading = InputBox(need & " line(s) of the sheet """ & ws.Name & """ (" & fmt & ") have no ha-name / ha-pack." & vbCrLf & vbCrLf & _
                              "1 of 3: which column of THIS sheet tells the product? Type its heading, exactly as in row 1:", TITLE & " - product column", SALE_SHEET_KEY)
        If Trim(keyHeading) = "" Then
            MsgBox "Cancelled: nothing was handed over.", vbInformation, TITLE
            Exit Sub
        End If
        cKey = ColOf(ws, 1, Trim(keyHeading))
        If cKey = 0 Then
            MsgBox "There is no column headed """ & Trim(keyHeading) & """ in row 1 of the sheet """ & ws.Name & """.", vbExclamation, TITLE
            Exit Sub
        End If
        mapSheet = InputBox("2 of 3: which sheet of the item master (" & mMasterFile & ") gives ha-name / ha-pack for this file?", TITLE & " - mapping sheet", SALE_MAP_SHEET)
        If Trim(mapSheet) = "" Then
            MsgBox "Cancelled: nothing was handed over.", vbInformation, TITLE
            Exit Sub
        End If
        mapKey = InputBox("3 of 3: which heading of the sheet """ & Trim(mapSheet) & """ matches the column """ & Trim(keyHeading) & """?", TITLE & " - mapping key", SALE_MAP_KEY)
        If Trim(mapKey) = "" Then
            MsgBox "Cancelled: nothing was handed over.", vbInformation, TITLE
            Exit Sub
        End If
        Set dict = LoadMap(mMasterFile, Trim(mapSheet), Trim(mapKey))
        If dict Is Nothing Then Exit Sub
        ws.Activate
        missingCount = FillFromMap(ws, 2, lastRow, cKey, cName, cPack, dict, missing)
        If missingCount > 0 Then
            If MsgBox(missingCount & " line(s) still have no ha-name / ha-pack:" & missing & _
                      IIf(missingCount > 12, vbCrLf & "  ...", "") & vbCrLf & vbCrLf & _
                      "The panel will list them as problems. Hand the file over anyway?", vbYesNo + vbExclamation, TITLE) <> vbYes Then Exit Sub
        End If
    End If

    ' Values only: a VLOOKUP you put into these two columns yourself is turned into its result too.
    FreezeValues ws, 2, lastRow, cName
    FreezeValues ws, 2, lastRow, cPack

    stepName = "asking what to do"
    action = AskAction()
    If action = "" Then
        MsgBox "Cancelled: nothing was handed over to the bot.", vbInformation, TITLE
        Exit Sub
    End If
    id = "sale-" & Format(Now, "yyyymmdd-hhnnss")
    stepName = "saving the copy into the bot's inbox folder"
    SaveSheetCopy ws, inbox & "\" & id & ".xlsx"
    stepName = "handing over to the panel"
    HandOver inbox, id, "sale", action
    Exit Sub

oops:
    Application.DisplayAlerts = True
    Application.StatusBar = False
    MsgBox "The macro stopped because of an error." & vbCrLf & "Step: " & stepName & vbCrLf & "Error " & Err.Number & ": " & Err.Description, vbCritical, TITLE
End Sub
