Attribute VB_Name = "modSUPP_AXExport"
Option Compare Database
Option Explicit

' Creates one AX supplier workbook with five worksheets.
' Data source: SUPP_tblSupplierAXPrepared
' Supplier code source of truth: SUPP_tblSupplierArchive

Private Const PREP_TABLE As String = "SUPP_tblSupplierAXPrepared"
Private Const ARCHIVE_TABLE As String = "SUPP_tblSupplierArchive"

Public Sub SUPP_ExportLatestImportedSupplier()
    On Error GoTo EH

    Dim db As Object
    Dim rs As Object
    Dim archiveID As Long
    Dim sql As String

    Set db = CurrentDb

    sql = "SELECT TOP 1 [ID] FROM [" & ARCHIVE_TABLE & "] " & _
          "ORDER BY [SUPP_ImportedDate] DESC, [ID] DESC;"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    If rs.EOF Then
        MsgBox "There are no supplier requests in the archive to export." & _
               vbCrLf & "Import a supplier request first.", _
               vbExclamation, "Supplier Export"
        GoTo CleanUp
    End If

    archiveID = CLng(rs.fields("ID").value)
    rs.Close
    Set rs = Nothing

    If archiveID <= 0 Then
        MsgBox "The latest imported supplier request has an invalid archive ID.", _
               vbExclamation, "Supplier Export"
        GoTo CleanUp
    End If

    SUPP_ExportPreparedSupplier archiveID

CleanUp:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Sub

EH:
    MsgBox "Could not identify the latest imported supplier request." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Supplier Export"
    Resume CleanUp
End Sub


Public Sub SUPP_ExportPreparedSupplier(ByVal archiveID As Long)
    On Error GoTo EH

    Dim db As Object
    Dim rs As Object
    Dim rsA As Object
    Dim sql As String
    Dim requestRef As String
    Dim SupplierCode As String
    Dim outputFolder As String
    Dim filePaths As Variant
    Dim existingFiles As String
    Dim filePath As String
    Dim warningText As String
    Dim answer As VbMsgBoxResult
    Dim xl As Object
    Dim wb As Object
    Dim ws As Object
    Dim sheetNames As Variant
    Dim headers As Variant
    Dim i As Long

    Set db = CurrentDb

    'Read the archived supplier first. This is the source of truth
    'for the AX supplier code, even if no prepared row exists yet.
    sql = "SELECT * FROM [" & ARCHIVE_TABLE & "] WHERE [ID]=" & CLng(archiveID)
    Set rsA = db.OpenRecordset(sql, dbOpenSnapshot)

    If rsA.EOF Then
        Err.Raise vbObjectError + 7101, "SUPP_ExportPreparedSupplier", _
                  "The archived supplier request could not be found. Archive ID: " & archiveID
    End If

    requestRef = Nz(rsA.fields("Title").value, vbNullString)
    SupplierCode = Trim$(Nz(rsA.fields("AXSupplierCode").value, vbNullString))

    'If no AX code is assigned, ask whether the user wants to continue.
    If Len(SupplierCode) = 0 Then
        answer = MsgBox( _
            "No AX Supplier Code has been assigned to this supplier." & _
            vbCrLf & vbCrLf & _
            "Do you want to export anyway?", _
            vbQuestion + vbYesNo + vbDefaultButton2, _
            "Missing AX Supplier Code")

        If answer <> vbYes Then GoTo CleanUp
    End If

    'Get the prepared row. If it does not exist, prepare this same
    'archive record, then retrieve the row created by preparation.
    sql = "SELECT * FROM [" & PREP_TABLE & "] WHERE [SUPP_ArchiveID]=" & CLng(archiveID)
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    If rs.EOF Then
        rs.Close
        Set rs = Nothing

        SUPP_PrepareSupplierForAX archiveID

        Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

        If rs.EOF Then
            Err.Raise vbObjectError + 7103, "SUPP_ExportPreparedSupplier", _
                      "The supplier preparation routine did not create a prepared record." & _
                      vbCrLf & "Archive ID: " & archiveID & _
                      vbCrLf & "Request: " & requestRef & _
                      vbCrLf & "Check the preparation message for its reason."
        End If
    End If

    'Synchronise the archived AX code into the prepared record.
    If Len(SupplierCode) > 0 Then
        If Trim$(Nz(rs.fields("SUPP_AXSupplierCode").value, vbNullString)) <> SupplierCode Then
            rs.Close
            Set rs = Nothing

            SUPP_SyncPreparedSupplierCode archiveID, SupplierCode

            Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
            If rs.EOF Then
                Err.Raise vbObjectError + 7104, "SUPP_ExportPreparedSupplier", _
                          "The prepared supplier record could not be retrieved after AX code synchronisation."
            End If
        End If
    End If


    '--------------------------------------------------------
    'CHECK VERIFICATION CENTRE AUDIT FLAGS
    '--------------------------------------------------------

    warningText = vbNullString

    If Not SUPP_AX_CheckWasRun(rsA, "SUPP_CHCheckRun") Then
        warningText = warningText & vbCrLf & _
                      "- Companies House check has not been completed."
    End If

    If Not SUPP_AX_CheckWasRun(rsA, "SUPP_VATCheckRun") Then
        warningText = warningText & vbCrLf & _
                      "- VAT check has not been completed."
    End If

    If Not SUPP_AX_CheckWasRun(rsA, "SUPP_BankCheckRun") Then
        warningText = warningText & vbCrLf & _
                      "- Bank Details check has not been completed."
    End If

    If Len(Trim$(Nz(rsA.fields("CompanyRegistrationNo").value, vbNullString))) = 0 Then
        warningText = warningText & vbCrLf & _
                      "- Company Registration Number is missing."
    End If


    If Len(warningText) > 0 Then
        answer = MsgBox( _
            "This supplier has outstanding requirements:" & _
            vbCrLf & warningText & vbCrLf & vbCrLf & _
            "Do you want to export anyway?", _
            vbExclamation + vbYesNo + vbDefaultButton2, _
            "Supplier Export Warning")

        If answer <> vbYes Then GoTo CleanUp
    End If

    'Choose one destination folder for all five separate workbooks.
    outputFolder = SUPP_AX_SelectFolder()
    If Len(outputFolder) = 0 Then GoTo CleanUp

    If Right$(outputFolder, 1) <> Application.PathSeparator Then
        outputFolder = outputFolder & Application.PathSeparator
    End If

    sheetNames = Array( _
        "VendorMain", _
        "VendorAddress", _
        "VendorContacts", _
        "VendorBankAccounts", _
        "PurchJournal")

    'These headers are taken from the supplied AX example workbooks.
    headers = Array( _
        Array("A_AccountNum", "B_NameAlias", "A_VendGroup", "B_LanguageId", _
              "A_PaymTermId", "A_PaymMode", "B_Name", "B_FirstName", "B_Surname", _
              "E_CountryRegionID", "A_Currency", "A_BankAccount", "A_TaxGroup", _
              "A_VATNum", "B_KnownAs", "RecordType", "InvoiceType", "A_OrganizationNumber"), _
        Array("A_AccountNum", "E_LocationName", "E_IsLocationOwner", "E_CountryRegionID", _
              "E_County", "E_ZipCode", "Street1", "Street2", "Street3", "street4", _
              "E_Street", "E_City", "E_State", "E_IsPrimary", "E_Purpose", _
              "E_CountyDesc", "E_Location", "", "Comments"), _
        Array("A_AccountNum", "F_LocationName", "F_Type", "F_Locator", _
              "F_LocatorExtension", "F_IsPrimary", "F_Purpose"), _
        Array("A_AccountNum", "O_Name", "O_AccountID", "O_RegistrationNum", _
              "O_AccountNum", "O_BankCodeType", "O_SWIFTNo", "VendS21"), _
        Array("A_AccountNum", "A_DocumentStatus", "AutoSummary", "Exclude") _
    )

    'Build all five output paths before exporting. If any already exist,
    'ask once before allowing Excel to replace them.
    filePaths = Array( _
        outputFolder & SUPP_AX_SafeFileName(requestRef) & "_VendorMain.xlsx", _
        outputFolder & SUPP_AX_SafeFileName(requestRef) & "_VendorAddress.xlsx", _
        outputFolder & SUPP_AX_SafeFileName(requestRef) & "_VendorContacts.xlsx", _
        outputFolder & SUPP_AX_SafeFileName(requestRef) & "_VendorBankAccounts.xlsx", _
        outputFolder & SUPP_AX_SafeFileName(requestRef) & "_PurchJournal.xlsx")

    existingFiles = vbNullString
    For i = LBound(filePaths) To UBound(filePaths)
        If Len(Dir$(CStr(filePaths(i)))) > 0 Then
            existingFiles = existingFiles & vbCrLf & _
                            " - " & CStr(filePaths(i))
        End If
    Next i

    If Len(existingFiles) > 0 Then
        answer = MsgBox( _
            "One or more export files already exist:" & vbCrLf & _
            existingFiles & vbCrLf & vbCrLf & _
            "Do you want to replace the existing files?", _
            vbQuestion + vbYesNo + vbDefaultButton2, _
            "Confirm AX Export Overwrite")

        If answer <> vbYes Then GoTo CleanUp
    End If

    'Create each AX worksheet as its own Excel workbook.
    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False

    For i = 0 To 4

        Set wb = xl.Workbooks.Add(-4167) 'xlWBATWorksheet
        Set ws = wb.Worksheets(1)
        ws.Name = CStr(sheetNames(i))

        SUPP_AX_WriteHeaders ws, headers(i)

        'Reuse the existing field mappings for each output.
        Select Case CStr(sheetNames(i))
            Case "VendorMain"
                SUPP_AX_WriteMain ws, rs
            Case "VendorAddress"
                SUPP_AX_WriteAddress ws, rs
            Case "VendorContacts"
                SUPP_AX_WriteContacts ws, rs
            Case "VendorBankAccounts"
                SUPP_AX_WriteBank ws, rs
            Case "PurchJournal"
                SUPP_AX_WritePurchJ ws, rs
        End Select

        filePath = CStr(filePaths(i))
        wb.SaveAs filePath, 51 'xlOpenXMLWorkbook
        wb.Close False

        Set ws = Nothing
        Set wb = Nothing
    Next i

    xl.Quit
    Set xl = Nothing

    MsgBox "Supplier AX export created successfully." & vbCrLf & vbCrLf & _
           "Request: " & requestRef & vbCrLf & _
           "AX Supplier Code: " & IIf(Len(SupplierCode) = 0, "(not assigned)", SupplierCode) & _
           vbCrLf & "Files created: 5" & vbCrLf & _
           "Destination folder: " & outputFolder & vbCrLf & vbCrLf & _
           " - " & CStr(filePaths(0)) & vbCrLf & _
           " - " & CStr(filePaths(1)) & vbCrLf & _
           " - " & CStr(filePaths(2)) & vbCrLf & _
           " - " & CStr(filePaths(3)) & vbCrLf & _
           " - " & CStr(filePaths(4)), _
           vbInformation, "Supplier Export"

CleanUp:
    On Error Resume Next
    If Not rsA Is Nothing Then rsA.Close
    If Not rs Is Nothing Then rs.Close
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit

    Set rsA = Nothing
    Set rs = Nothing
    Set db = Nothing
    Set ws = Nothing
    Set wb = Nothing
    Set xl = Nothing
    Exit Sub

EH:
    MsgBox "Supplier export failed." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Supplier Export"
    Resume CleanUp
End Sub


Private Sub SUPP_AX_WriteHeaders(ByVal ws As Object, ByVal headerNames As Variant)
    Dim i As Long

    For i = LBound(headerNames) To UBound(headerNames)
        ws.Cells(1, i + 1).value = headerNames(i)
    Next i
End Sub


Private Function SUPP_AX_FieldHasValue(ByVal rs As Object, ByVal fieldName As String) As Boolean
    On Error GoTo FieldError

    Dim v As Variant
    v = rs.fields(fieldName).value

    If IsNull(v) Or IsEmpty(v) Then
        SUPP_AX_FieldHasValue = False
    ElseIf VarType(v) = vbString Then
        SUPP_AX_FieldHasValue = (Len(Trim$(CStr(v))) > 0)
    Else
        SUPP_AX_FieldHasValue = True
    End If
    Exit Function

FieldError:
    SUPP_AX_FieldHasValue = False
End Function


Private Function SUPP_AX_SelectFolder() As String
    On Error GoTo FolderPickerError

    Const msoFileDialogFolderPicker As Long = 4

    Dim fd As Object

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)

    With fd
        .Title = "Select Folder for AX Supplier Export"
        .AllowMultiSelect = False

        If .Show = -1 Then
            SUPP_AX_SelectFolder = .SelectedItems(1)
        End If
    End With

FolderPickerExit:
    On Error Resume Next
    Set fd = Nothing
    Exit Function

FolderPickerError:
    MsgBox "Could not select the export folder." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Supplier Export"
    SUPP_AX_SelectFolder = vbNullString
    Resume FolderPickerExit
End Function


Private Function SUPP_AX_SafeFileName(ByVal value As String) As String
    Dim badChars As Variant
    Dim i As Long

    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    For i = LBound(badChars) To UBound(badChars)
        value = Replace(value, CStr(badChars(i)), "_")
    Next i

    SUPP_AX_SafeFileName = Trim$(value)
End Function


Private Sub SUPP_AX_WriteMain(ByVal ws As Object, ByVal rs As Object)
    Dim fields As Variant

    fields = Array( _
        "VM_A_AccountNum", "VM_B_NameAlias", "VM_A_VendGroup", "VM_B_LanguageId", _
        "VM_A_PaymTermId", "VM_A_PaymMode", "VM_B_Name", "VM_B_FirstName", _
        "VM_B_Surname", "VM_E_CountryRegionID", "VM_A_Currency", _
        "VM_A_BankAccount", "VM_A_TaxGroup", "VM_A_VATNum", "VM_B_KnownAs", _
        "VM_RecordType", "VM_InvoiceType", "VM_A_OrganizationNumber")

    SUPP_AX_WriteFields ws, rs, fields, 2
End Sub


Private Sub SUPP_AX_WriteAddress(ByVal ws As Object, ByVal rs As Object)
    Dim fields As Variant

    fields = Array( _
        "VA_A_AccountNum", "VA_E_LocationName", "VA_E_IsLocationOwner", _
        "VA_E_CountryRegionID", "VA_E_County", "VA_E_ZipCode", "VA_Street1", _
        "VA_Street2", "VA_Street3", "VA_street4", "VA_E_Street", "VA_E_City", _
        "VA_E_State", "VA_E_IsPrimary", "VA_E_Purpose", "VA_E_CountyDesc", _
        "VA_E_Location", "VA_Column18", "VA_Comments")

    SUPP_AX_WriteFields ws, rs, fields, 2
End Sub


Private Sub SUPP_AX_WriteContacts(ByVal ws As Object, ByVal rs As Object)
    Dim r As Long
    Dim account As String
    Dim phone As String
    Dim poEmail As String
    Dim remEmail As String

    account = Nz(rs.fields("VC_A_AccountNum").value, vbNullString)
    phone = SUPP_AX_CleanPhoneNumber(Nz(rs.fields("VC_Phone").value, vbNullString))
    poEmail = Nz(rs.fields("VC_PurchaseOrderEmail").value, vbNullString)
    remEmail = Nz(rs.fields("VC_RemittanceEmail").value, vbNullString)

    r = 2

    If Len(Trim$(phone)) > 0 Then
        ws.Cells(r, 1).value = account
        ws.Cells(r, 2).value = "Office"
        ws.Cells(r, 3).value = "Phone"
        ws.Cells(r, 4).value = phone
        ws.Cells(r, 6).value = "Yes"
        ws.Cells(r, 7).value = "Business"
        r = r + 1
    End If

    If Len(Trim$(poEmail)) > 0 Then
        ws.Cells(r, 1).value = account
        ws.Cells(r, 2).value = "Purchase Order"
        ws.Cells(r, 3).value = "email"
        ws.Cells(r, 4).value = poEmail
        ws.Cells(r, 6).value = "Yes"
        ws.Cells(r, 7).value = "Business"
        r = r + 1
    End If

    If Len(Trim$(remEmail)) > 0 Then
        ws.Cells(r, 1).value = account
        ws.Cells(r, 2).value = "Remittance"
        ws.Cells(r, 3).value = "email"
        ws.Cells(r, 4).value = remEmail
        ws.Cells(r, 6).value = "Yes"
        ws.Cells(r, 7).value = "Business"
    End If
End Sub


Private Sub SUPP_AX_WriteBank(ByVal ws As Object, ByVal rs As Object)
    Dim fields As Variant

    fields = Array( _
        "VB_A_AccountNum", "VB_O_Name", "VB_O_AccountID", _
        "VB_O_RegistrationNum", "VB_O_AccountNum", "VB_O_BankCodeType", _
        "VB_O_SWIFTNo", "VB_VendS21")

    SUPP_AX_WriteFields ws, rs, fields, 2
End Sub


Private Sub SUPP_AX_WritePurchJ(ByVal ws As Object, ByVal rs As Object)
    ws.Cells(2, 1).value = Nz(rs.fields("PJ_A_AccountNum").value, vbNullString)
    ws.Cells(2, 2).value = Nz(rs.fields("PJ_A_DocumentStatus_Invoice").value, "Invoice")
    ws.Cells(2, 3).value = Nz(rs.fields("PJ_AutoSummary").value, "Yes")
    ws.Cells(2, 4).value = Nz(rs.fields("PJ_Exclude").value, vbNullString)

    ws.Cells(3, 1).value = Nz(rs.fields("PJ_A_AccountNum").value, vbNullString)
    ws.Cells(3, 2).value = Nz(rs.fields("PJ_A_DocumentStatus_PurchaseOrder").value, "PurchaseOrder")
    ws.Cells(3, 3).value = Nz(rs.fields("PJ_AutoSummary").value, "Yes")
    ws.Cells(3, 4).value = Nz(rs.fields("PJ_Exclude").value, vbNullString)
End Sub


Private Sub SUPP_AX_WriteFields(ByVal ws As Object, ByVal rs As Object, ByVal fields As Variant, ByVal outputRow As Long)

    Dim i As Long
    Dim v As Variant

    For i = LBound(fields) To UBound(fields)

        v = rs.fields(CStr(fields(i))).value

        If Not IsNull(v) And Not IsEmpty(v) Then
            ws.Cells(outputRow, i + 1).value = v
        End If

    Next i

End Sub


Private Function SUPP_AX_CleanPhoneNumber(ByVal phone As String) As String

    Dim i As Long
    Dim character As String
    Dim cleaned As String
    Dim keepPlus As Boolean

    phone = Trim$(phone)

    'Preserve an international + prefix.
    keepPlus = (Left$(phone, 1) = "+")

    'Keep digits only.
    For i = 1 To Len(phone)

        character = Mid$(phone, i, 1)

        If character >= "0" And character <= "9" Then
            cleaned = cleaned & character
        End If

    Next i

    If keepPlus And Len(cleaned) > 0 Then
        cleaned = "+" & cleaned
    End If

    SUPP_AX_CleanPhoneNumber = cleaned

End Function


Private Function SUPP_AX_CheckWasRun( _
    ByVal rs As Object, _
    ByVal fieldName As String) As Boolean

    On Error GoTo FieldError

    Dim v As Variant

    v = rs.fields(fieldName).value

    If IsNull(v) Or IsEmpty(v) Then
        SUPP_AX_CheckWasRun = False
    Else
        SUPP_AX_CheckWasRun = CBool(v)
    End If

    Exit Function

FieldError:
    SUPP_AX_CheckWasRun = False

End Function



