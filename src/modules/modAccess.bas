Attribute VB_Name = "modAccess"
Option Explicit
Option Compare Text

' Decides which ribbon tools THIS PC may see and run. It is a convenience filter, not security:
' the code is public and anyone can edit their own settings.csv.
'
' Two optional keys in settings.csv (ToolsBySanat_data folder); with neither key every tool is available:
'   tools_profile   name of a profile defined in LoadProfiles below, e.g. accounts
'   tools_allow     your own list of group ids and/or button ids, separated by ; (or ,), e.g.
'                   grpHaReports;btnFillDownBlanks;btnKeepOnlyHighlighted
'                   A group id allows every tool in that group. "all" allows everything.
' If both are given the PC gets the union of the two. The About group (Settings, Check for updates) is always shown.
' The ribbon reads this once when Excel starts, so a change needs an Excel restart.
'
' A tool that is not on the ribbon (hidden in ribbon-layout.xlsx) has no line here.
' Add a new tool = add a Reg line in LoadTools (group id, button id, tag). check-access.ps1 compares this table with the ribbon XML.

Private Const KEY_PROFILE As String = "tools_profile"
Private Const KEY_ALLOW As String = "tools_allow"

Private mReady As Boolean
Private mToolCount As Long
Private mGroup() As String
Private mButton() As String
Private mTag() As String
Private mAllowed As Object        ' button id -> True
Private mAllowAll As Boolean
Private mWarning As String
Private mProfiles As Object       ' profile name -> list of ids

' ---------------------------------------------------------------- used by the ribbon

' Ribbon getVisible for a tool button or a tool group (the About group does not use it).
Public Function IsVisible(ByVal controlId As String) As Boolean
    Dim i As Long, known As Boolean
    ReadAccess
    If mAllowAll Then IsVisible = True: Exit Function
    For i = 1 To mToolCount
        If StrComp(mButton(i), controlId, vbTextCompare) = 0 Then IsVisible = mAllowed.Exists(mButton(i)): Exit Function
    Next i
    For i = 1 To mToolCount          ' not a button: a group is visible when any of its tools is
        If StrComp(mGroup(i), controlId, vbTextCompare) = 0 Then
            If mAllowed.Exists(mButton(i)) Then IsVisible = True: Exit Function
            known = True
        End If
    Next i
    If Not known Then IsVisible = True  ' unknown id: never hide something this table does not know
End Function

' False when this PC may not use the tool behind this tag (also used for the keyboard shortcut).
Public Function CanUseTag(ByVal tag As String) As Boolean
    Dim i As Long
    ReadAccess
    If mAllowAll Then CanUseTag = True: Exit Function
    For i = 1 To mToolCount
        If StrComp(mTag(i), tag, vbTextCompare) = 0 Then CanUseTag = mAllowed.Exists(mButton(i)): Exit Function
    Next i
    CanUseTag = True                  ' a tag that is not a listed tool is not restricted
End Function

' The problem found while reading the settings (unknown profile or id), "" if none.
Public Function Warning() As String
    ReadAccess
    Warning = mWarning
End Function

' Shown once, a moment after the ribbon has loaded (a MsgBox inside a ribbon callback is avoided).
Public Sub ShowPendingWarning()
    If Len(mWarning) > 0 Then MsgBox mWarning, vbExclamation, "Tools By Sanat"
End Sub

' For tests and tools: forget what was read so the next call reads settings.csv again.
Public Sub ResetCache()
    mReady = False
End Sub

' Ids of the tools allowed on this PC (tests).
Public Function AllowedList() As String
    Dim i As Long
    ReadAccess
    For i = 1 To mToolCount
        If mAllowAll Or mAllowed.Exists(mButton(i)) Then AllowedList = AllowedList & mButton(i) & ";"
    Next i
End Function

' ---------------------------------------------------------------- reading the settings

Private Sub ReadAccess()
    Dim prof As String, own As String, ids As String, parts() As String, i As Long, id As String

    If mReady Then Exit Sub
    mReady = True
    LoadTools
    LoadProfiles
    mWarning = "": mAllowAll = True       ' stays True if settings.csv cannot be read: a problem must never hide tools
    Set mAllowed = CreateObject("Scripting.Dictionary")
    mAllowed.CompareMode = 1

    On Error GoTo CannotRead
    prof = Trim$(modSettings.SavedSetting(KEY_PROFILE))
    own = Trim$(modSettings.SavedSetting(KEY_ALLOW))
    On Error GoTo 0
    If Len(prof) = 0 And Len(own) = 0 Then Exit Sub
    mAllowAll = False

    If Len(prof) > 0 Then
        If mProfiles.Exists(prof) Then
            ids = mProfiles(prof)
        Else
            mWarning = "The tools profile """ & prof & """ (setting " & KEY_PROFILE & ") does not exist." & vbLf & _
                       "Known profiles: " & ProfileNames() & vbLf & vbLf & "Until it is fixed, " & _
                       IIf(Len(own) > 0, "only the tools in " & KEY_ALLOW & " are shown.", "all tools are shown.")
            If Len(own) = 0 Then mAllowAll = True: Exit Sub
        End If
    End If
    If Len(own) > 0 Then ids = ids & ";" & own

    parts = Split(Replace(Replace(ids, ",", ";"), " ", ""), ";")
    For i = LBound(parts) To UBound(parts)
        id = parts(i)
        If Len(id) = 0 Then
            ' empty piece
        ElseIf StrComp(id, "all", vbTextCompare) = 0 Then
            mAllowAll = True
        ElseIf Not AddId(id) Then
            mWarning = mWarning & IIf(Len(mWarning) > 0, vbLf, "") & "Unknown tool or group id in the tools settings: " & id
        End If
    Next i
    Exit Sub

CannotRead:
    mWarning = "settings.csv could not be read (it may be open in another program), so all tools are shown." & vbLf & _
               "Close it and restart Excel."
End Sub

' Allows a group (all its tools) or one button. False when the id is not in the table.
Private Function AddId(ByVal id As String) As Boolean
    Dim i As Long
    For i = 1 To mToolCount
        If StrComp(mGroup(i), id, vbTextCompare) = 0 Or StrComp(mButton(i), id, vbTextCompare) = 0 Then
            mAllowed(mButton(i)) = True: AddId = True
        End If
    Next i
End Function

Private Function ProfileNames() As String
    Dim k As Variant
    For Each k In mProfiles.Keys
        ProfileNames = ProfileNames & IIf(Len(ProfileNames) > 0, ", ", "") & k
    Next k
    If Len(ProfileNames) = 0 Then ProfileNames = "(none defined yet; use tools_allow)"
End Function

' ---------------------------------------------------------------- the tables

Private Sub Reg(ByVal grp As String, ByVal btn As String, ByVal tag As String)
    mToolCount = mToolCount + 1
    ReDim Preserve mGroup(1 To mToolCount): ReDim Preserve mButton(1 To mToolCount): ReDim Preserve mTag(1 To mToolCount)
    mGroup(mToolCount) = grp: mButton(mToolCount) = btn: mTag(mToolCount) = tag
End Sub

' Profiles: name -> group ids and/or button ids, separated by ; ("all" = every tool).
' A PC picks one with   tools_profile=admin   in settings.csv. Two levels for now:
'   admin  every tool
'   staff  everything except Bill Bot, Buyer Tools, Reliance and Mavic Report (leaves HA Reports and Utilities)
' (the keyboard shortcut Ctrl+Shift+E follows the Bill Script button, which is in Utilities.)
Private Sub LoadProfiles()
    Set mProfiles = CreateObject("Scripting.Dictionary")
    mProfiles.CompareMode = 1
    mProfiles("admin") = "all"
    mProfiles("staff") = "grpHaReports;grpUtilities"
End Sub

' Group id, button id, tag: the same ids and tags as src\ribbon\customUI14.xml.
Private Sub LoadTools()
    If mToolCount > 0 Then Exit Sub
    Reg "grpHaReports", "btnCompWiseSaleRegister", "COMP_W_REG_D.COMP_W_REG_D"
    Reg "grpHaReports", "btnPartyReceivingSummary", "Sale_Receiving_Summary.Receiving_Summary"
    Reg "grpHaReports", "btnCollectionOutstanding", "Collection_Outstanding_Report1.Collection_Outstanding_Report"
    Reg "grpHaReports", "btnVanWiseOutstanding", "Van_Wise_Outstanding_Report.Van_Wise_Outstanding_Report"
    Reg "grpHaReports", "btnIrnUpload", "IRN_UPLOAD.IRN_UPLOAD"
    Reg "grpHaReports", "btnEInvoiceValidation", "E_Invoice_Validation.E_Invoice_Validation"
    Reg "grpHaReports", "btnMaricoHideColumns", "Marico_HideUnwantedColumns.Marico_HideUnwantedColumns"
    Reg "grpRetail", "btnFlipkartPO", "Flipkart_PO_formatter.Flipkart_PO_formatter"
    Reg "grpRetail", "btnBlinkitPO", "BlinkitPOFormatter.FormatBlinkitPO"
    Reg "grpUtilities", "btnKeepOnlyHighlighted", "Keep_Only_Selected.Keep_Only_Selected"
    Reg "grpUtilities", "btnFillDownBlanks", "Fill_Down.FillDownBlanks"
    Reg "grpUtilities", "btnConvertSelectedCells", "ConvertDatesAndNumbers.ConvertSelectedCells"
    Reg "grpUtilities", "btnCombineHeaderClean", "CombineHeaderAndClean.CombineHeaderAndClean"
    Reg "grpUtilities", "btnPasswordBreaker", "Break_Password.PasswordBreaker"
    Reg "grpUtilities", "btnBillScript", "BillScript.GenerateBillScript"
    Reg "grpDms", "btnDmsCustomerSale", "DMS_REP.DMS_REP"
    Reg "grpDms", "btnDmsHsnSummary", "DMS_HSN_SUMMARY.DMS_HSN_SUMMARY"
    Reg "grpDms", "btnDmsStock", "DMS_STK.DMS_STK"
    Reg "grpDms", "btnEInvoiceDmsMax", "E_invoice_Format_DMS_MAX.E_invoice_Format_DMS_MAX"
    Reg "grpReliance", "btnSrmPoExcel", "RIL_SRM_Excel_Filter_Data.RIL_SRM_Excel_Filter_Data"
    Reg "grpReliance", "btnPrintSetup", "Print_Setup_RIL.Print_Setup"
    Reg "grpReliance", "btnRilPoToExcel", "RIL_PO_TO_EXCEL.RIL_PO_TO_EXCEL"
    Reg "grpReliance", "btnProcessAmendment", "RIL_Process_For_Amendment.RIL_Process_For_Amendment"
    Reg "grpReliance", "btnInsertBrandAsn", "RIL_Insert_Brand_Name_ASN.RIL_Insert_Brand_Name_ASN"
    Reg "grpReliance", "btnRilAppointment", "RIL_Appointment_Auto.RIL_Appointment"
    Reg "grpBillBot", "btnBillPurchase", "BillBot.ProcessPurchaseDetails"
    Reg "grpBillBot", "btnBillSale", "BillBot.ProcessSaleDetails"
    Reg "grpBillBot", "btnBillSetup", "BillBot.SetupBillBot"
End Sub
