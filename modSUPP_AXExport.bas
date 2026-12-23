Attribute VB_Name = "modSUPP_AXExport"
Option Compare Database
Option Explicit

' Creates one AX supplier workbook with five worksheets.
' Data source: SUPP_tblSupplierAXPrepared
' Supplier code source of truth: SUPP_tblSupplierArchive

Private Const PREP_TABLE As String = "SUPP_tblSupplierAXPrepared"
Private Const ARCHIVE_TABLE As String = "SUPP_tblSupplierArchive"
Private Const AX_EXPORT_FOLDER As String = "\\sbseaxlfs01\MasterData\AXDataImportApp\Working"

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
    Dim vendorExtractPath As String
    Dim dmBisPath As String
    Dim existingFiles As String
    Dim warningText As String
    Dim answer As VbMsgBoxResult
    Dim xl As Object
    Dim wb As Object
    Dim ws As Object
    Dim sheetNames As Variant
    Dim headers As Variant
    Dim currencyCode As String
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

    'Always save both AX import workbooks to the shared AX import folder.
    outputFolder = AX_EXPORT_FOLDER

    If Len(Dir$(outputFolder, vbDirectory)) = 0 Then
        MsgBox "The AX export folder could not be found or accessed:" & _
               vbCrLf & outputFolder & vbCrLf & vbCrLf & _
               "Check your network connection and folder permissions.", _
               vbExclamation, "Supplier Export"
        GoTo CleanUp
    End If

    vendorExtractPath = outputFolder & "\VendorExtracts.xlsx"
    dmBisPath = outputFolder & "\DM_BIS_VendorExport_DM.xlsx"

    'Ask once before replacing either existing export file.
    If Len(Dir$(vendorExtractPath)) > 0 Then
        existingFiles = existingFiles & vbCrLf & "- VendorExtracts.xlsx"
    End If

    If Len(Dir$(dmBisPath)) > 0 Then
        existingFiles = existingFiles & vbCrLf & "- DM_BIS_VendorExport_DM.xlsx"
    End If

    If Len(existingFiles) > 0 Then
        answer = MsgBox( _
            "The following export file(s) already exist:" & vbCrLf & _
            existingFiles & vbCrLf & vbCrLf & _
            "Do you want to overwrite them?", _
            vbQuestion + vbYesNo + vbDefaultButton2, _
            "Overwrite Supplier Exports")

        If answer <> vbYes Then GoTo CleanUp
    End If

    'Resolve currency before Excel creates or replaces either export file.
    'Only the exported value is changed. The archive and prepared data remain untouched.
    currencyCode = SUPP_AX_ResolveCurrency(Nz(rs.fields("VM_A_Currency").value, vbNullString))
    If Len(currencyCode) = 0 Then GoTo CleanUp

    'These headers are taken from the supplied AX example workbooks.
    headers = Array( _
        Array("A_AccountNum", "B_NameAlias", "A_VendGroup", "B_LanguageId", _
              "A_PaymTermId", "A_PaymMode", "B_Name", "B_FirstName", "B_Surname", _
              "E_CountryRegionID", "A_Currency", "A_BankAccount", "A_TaxGroup", _
              "A_VATNum", "B_KnownAs", "RecordType", "InvoiceType", "A_OrganizationNumber"), _
        Array("A_AccountNum", "E_LocationName", "E_IsLocationOwner", "E_CountryRegionID", _
              "E_County", "E_ZipCode", "Street1", "Street2", "Street3", "street4", _
              "E_Street", "E_City", "E_State", "E_IsPrimary", "E_IsPrimaryForCountry", "E_Purpose", _
              "E_CountyDesc", "E_Location", "", "Comments"), _
        Array("A_AccountNum", "F_LocationName", "F_Type", "F_Locator", _
              "F_LocatorExtension", "F_IsPrimary", "F_Purpose"), _
        Array("A_AccountNum", "O_Name", "O_AccountID", "O_RegistrationNum", _
              "O_AccountNum", "O_BankCodeType", "O_SWIFTNo", "O_IBAN"), _
        Array("A_AccountNum", "A_DocumentStatus", "AutoSummary", "Exclude") _
    )

    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False

    'WORKBOOK 1: VendorExtracts.xlsx, Vendor - MainNew only.
    Set wb = xl.Workbooks.Add(-4167) 'xlWBATWorksheet
    Set ws = wb.Worksheets(1)
    ws.name = "Vendor - MainNew"

    'AX import fields are identifiers and text values. Format as Text before
    'writing anything so Excel does not strip leading zeroes.
    ws.Cells.NumberFormat = "@"

    SUPP_AX_WriteHeaders ws, headers(0)
    SUPP_AX_WriteMain ws, rs, currencyCode

    'AX requires the ISO country/region code, not the country name.
    ws.Cells(2, 10).value = "GBR"

    wb.SaveAs vendorExtractPath, 51 'xlOpenXMLWorkbook
    wb.Close False
    Set wb = Nothing
    Set ws = Nothing

    'WORKBOOK 2: DM_BIS_VendorExport_DM.xlsx, four worksheets.
    Set wb = xl.Workbooks.Add(-4167) 'xlWBATWorksheet

    For i = 1 To 3
        wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.count)
    Next i

    sheetNames = Array( _
        "VendorAddress", _
        "VendorContacts", _
        "VendorBankAccounts", _
        "PurchJournal")

    For i = 0 To 3
        wb.Worksheets(i + 1).name = CStr(sheetNames(i))
        Set ws = wb.Worksheets(CStr(sheetNames(i)))

        'Set the entire export sheet to Text before values are assigned.
        'This preserves leading zeroes in supplier codes, bank details,
        'telephone numbers, postcodes and other identifier fields.
        ws.Cells.NumberFormat = "@"

        SUPP_AX_WriteHeaders ws, headers(i + 1)
    Next i

    'Populate each worksheet using the prepared record's existing mappings.
    SUPP_AX_WriteAddress wb.Worksheets("VendorAddress"), rs

    'AX requires GBR in the address Country/region field.
    wb.Worksheets("VendorAddress").Cells(2, 4).Value = "GBR"
    SUPP_AX_WriteContacts wb.Worksheets("VendorContacts"), rs
    SUPP_AX_WriteBank wb.Worksheets("VendorBankAccounts"), rs
    SUPP_AX_WritePurchJ wb.Worksheets("PurchJournal"), rs

    wb.SaveAs dmBisPath, 51 'xlOpenXMLWorkbook
    wb.Close False
    Set wb = Nothing

    xl.Quit
    Set xl = Nothing

    MsgBox "Supplier AX exports created successfully." & vbCrLf & vbCrLf & _
           "Request: " & requestRef & vbCrLf & _
           "AX Supplier Code: " & IIf(Len(SupplierCode) = 0, "(not assigned)", SupplierCode) & _
           vbCrLf & vbCrLf & _
           "Vendor main: " & vendorExtractPath & vbCrLf & _
           "Other supplier data: " & dmBisPath, _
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


Private Function SUPP_AX_SafeFileName(ByVal value As String) As String
    Dim badChars As Variant
    Dim i As Long

    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    For i = LBound(badChars) To UBound(badChars)
        value = Replace(value, CStr(badChars(i)), "_")
    Next i

    SUPP_AX_SafeFileName = Trim$(value)
End Function


Private Sub SUPP_AX_WriteMain(ByVal ws As Object, ByVal rs As Object, ByVal currencyCode As String)
    Dim fields As Variant

    fields = Array( _
        "VM_A_AccountNum", "VM_B_NameAlias", "VM_A_VendGroup", "VM_B_LanguageId", _
        "VM_A_PaymTermId", "VM_A_PaymMode", "VM_B_Name", "VM_B_FirstName", _
        "VM_B_Surname", "VM_E_CountryRegionID", "VM_A_Currency", _
        "VM_A_BankAccount", "VM_A_TaxGroup", "VM_A_VATNum", "VM_B_KnownAs", _
        "VM_RecordType", "VM_InvoiceType", "VM_A_OrganizationNumber")

    SUPP_AX_WriteFields ws, rs, fields, 2

    'A_Currency is column 11. Always write a three-letter currency code.
    ws.Cells(2, 11).value = currencyCode
End Sub


Private Function SUPP_AX_ResolveCurrency(ByVal rawCurrency As Variant) As String
    Dim rawText As String
    Dim token As String
    Dim mappedCode As String
    Dim userCode As String

    If IsNull(rawCurrency) Or IsEmpty(rawCurrency) Then
        rawText = vbNullString
    Else
        rawText = Trim$(Replace(CStr(rawCurrency), ChrW(160), " "))
    End If

    token = UCase$(rawText)
    token = Replace(token, vbTab, " ")
    Do While InStr(1, token, "  ", vbBinaryCompare) > 0
        token = Replace(token, "  ", " ")
    Loop

    mappedCode = SUPP_AX_CurrencyAlias(token)

    If Len(mappedCode) > 0 Then
        SUPP_AX_ResolveCurrency = mappedCode
        Exit Function
    End If

    'An existing three-letter value is already in AX currency-code format.
    If SUPP_AX_IsThreeLetterCurrencyCode(token) Then
        SUPP_AX_ResolveCurrency = token
        Exit Function
    End If

    'Unknown names and ambiguous symbols must be confirmed by the user.
    Do
        userCode = Trim$(InputBox( _
            "The supplier currency could not be recognised automatically:" & _
            vbCrLf & vbCrLf & _
            """" & IIf(Len(rawText) = 0, "(blank)", rawText) & """" & _
            vbCrLf & vbCrLf & _
            "Enter the correct three-letter ISO 4217 currency code." & _
            vbCrLf & "Examples: GBP, USD, EUR." & _
            vbCrLf & vbCrLf & _
            "This changes the export value only. The saved supplier data will not be changed.", _
            "Confirm Supplier Currency"))

        userCode = UCase$(userCode)

        If Len(userCode) = 0 Then
            MsgBox "No currency code was entered. The supplier export has been cancelled.", _
                   vbExclamation, "Currency Not Confirmed"
            Exit Function
        End If

        If SUPP_AX_IsThreeLetterCurrencyCode(userCode) Then
            SUPP_AX_ResolveCurrency = userCode
            Exit Function
        End If

        MsgBox "Please enter exactly three letters, such as GBP, USD or EUR." & _
               vbCrLf & "The export cannot continue until the currency is confirmed.", _
               vbExclamation, "Invalid Currency Code"
    Loop
End Function


Private Function SUPP_AX_CurrencyAlias(ByVal token As String) As String
    'Match both short values and descriptive text, e.g. "Pound Sterling (£)".
    'A bare $ defaults to USD. Use C$, A$, NZ$, HK$ or S$ for those currencies.

    If token = "£" Or token = "GBP" Or InStr(1, token, "STERLING", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "GBP"

    ElseIf token = "C$" Or token = "CA$" Or token = "CAD$" Or _
           token = "CAD" Or InStr(1, token, "CANADIAN DOLLAR", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "CAD"

    ElseIf token = "A$" Or token = "AU$" Or token = "AUD$" Or _
           token = "AUD" Or InStr(1, token, "AUSTRALIAN DOLLAR", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "AUD"

    ElseIf token = "NZ$" Or token = "NZD$" Or token = "NZD" Or _
           InStr(1, token, "NEW ZEALAND DOLLAR", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "NZD"

    ElseIf token = "HK$" Or token = "HKD$" Or token = "HKD" Or _
           InStr(1, token, "HONG KONG DOLLAR", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "HKD"

    ElseIf token = "S$" Or token = "SGD$" Or token = "SGD" Or _
           InStr(1, token, "SINGAPORE DOLLAR", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "SGD"

    ElseIf token = "R$" Or token = "BRL" Or _
           InStr(1, token, "BRAZILIAN REAL", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "BRL"

    ElseIf token = "$" Or token = "US$" Or token = "USD" Or _
           InStr(1, token, "US DOLLAR", vbTextCompare) > 0 Or _
           InStr(1, token, "UNITED STATES DOLLAR", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "USD"

    ElseIf token = "€" Or token = "EUR" Or _
           InStr(1, token, "EURO", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "EUR"

    ElseIf token = "₹" Or token = "INR" Or _
           InStr(1, token, "INDIAN RUPEE", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "INR"

    ElseIf token = "₩" Or token = "KRW" Or _
           InStr(1, token, "KOREAN WON", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "KRW"

    ElseIf token = "₽" Or token = "RUB" Or _
           InStr(1, token, "RUSSIAN RUBLE", vbTextCompare) > 0 Or _
           InStr(1, token, "RUSSIAN ROUBLE", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "RUB"

    ElseIf token = "₺" Or token = "TRY" Or _
           InStr(1, token, "TURKISH LIRA", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "TRY"

    ElseIf token = "₫" Or token = "VND" Or _
           InStr(1, token, "VIETNAMESE DONG", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "VND"

    ElseIf token = "₦" Or token = "NGN" Or _
           InStr(1, token, "NIGERIAN NAIRA", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "NGN"

    ElseIf token = "₱" Or token = "PHP" Or _
           InStr(1, token, "PHILIPPINE PESO", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "PHP"

    ElseIf token = "ZŁ" Or token = "PLN" Or _
           InStr(1, token, "POLISH ZLOTY", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "PLN"

    ElseIf token = "RM" Or token = "MYR" Or _
           InStr(1, token, "MALAYSIAN RINGGIT", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "MYR"

    ElseIf token = "CHF" Or InStr(1, token, "SWISS FRANC", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "CHF"

    ElseIf token = "JPY" Or InStr(1, token, "JAPANESE YEN", vbTextCompare) > 0 Then
        SUPP_AX_CurrencyAlias = "JPY"

    ElseIf token = "CNY" Or InStr(1, token, "CHINESE YUAN", vbTextCompare) > 0 Or _
           token = "RENMINBI" Then
        SUPP_AX_CurrencyAlias = "CNY"

    Else
        'Do not guess for ambiguous symbols such as ¥, kr, or the word "dollar".
        SUPP_AX_CurrencyAlias = vbNullString
    End If
End Function


Private Function SUPP_AX_IsThreeLetterCurrencyCode(ByVal value As String) As Boolean
    Dim i As Long
    Dim character As String

    value = UCase$(Trim$(value))
    If Len(value) <> 3 Then Exit Function

    For i = 1 To 3
        character = Mid$(value, i, 1)
        If character < "A" Or character > "Z" Then Exit Function
    Next i

    SUPP_AX_IsThreeLetterCurrencyCode = True
End Function


Private Sub SUPP_AX_WriteAddress(ByVal ws As Object, ByVal rs As Object)
    Dim fields As Variant

    fields = Array( _
        "VA_A_AccountNum", "VA_E_LocationName", "VA_E_IsLocationOwner", _
        "VA_E_CountryRegionID", "VA_E_County", "VA_E_ZipCode", "VA_Street1", _
        "VA_Street2", "VA_Street3", "VA_street4", "VA_E_Street", "VA_E_City", _
        "VA_E_State", "VA_E_IsPrimary", "VA_E_IsPrimaryForCountry", "VA_E_Purpose", "VA_E_CountyDesc", _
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
        ws.Cells(r, 7).value = "PO emails"
        r = r + 1
    End If

    If Len(Trim$(remEmail)) > 0 Then
        ws.Cells(r, 1).value = account
        ws.Cells(r, 2).value = "Remittance"
        ws.Cells(r, 3).value = "email"
        ws.Cells(r, 4).value = remEmail
        ws.Cells(r, 6).value = "No"
        ws.Cells(r, 7).value = "Remit-to"
    End If
End Sub


Private Sub SUPP_AX_WriteBank(ByVal ws As Object, ByVal rs As Object)
    Dim fields As Variant

    fields = Array( _
        "VB_A_AccountNum", "VB_O_Name", "VB_O_AccountID", _
        "VB_O_RegistrationNum", "VB_O_AccountNum", "VB_O_BankCodeType", _
        "VB_O_SWIFTNo", "VB_O_BankIBAN")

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

