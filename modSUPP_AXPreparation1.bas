Attribute VB_Name = "modSUPP_AXPreparation1"
Option Compare Database
Option Explicit

' =====================================================================
' SUPPLIER MASTER DATA - AX PREPARATION MODULE
'
' This module:
'   1. Reads a New Supplier request from SUPP_tblSupplierArchive.
'   2. Creates or updates one prepared-data row per archived request.
'   3. Uses New values first, falling back to Current only when New is blank.
'   4. Uses the actual archive field names confirmed from the table.
'   5. Stores optional blank text values as NULL, not zero-length strings.
'   6. Keeps the supplier's original archived request unchanged.
'   7. Matches the historical AX address structure: full address in E_Street,
'      using double spaces between address components and blank Street1-4 fields.
'   8. Requires CompanyRegistrationNo for a clean preparation status.
'   9. Synchronises a newly assigned AX code to every prepared AX key field,
'      including VendorBankAccounts.O_AccountID.
'
' This is the preparation stage only. Companies House, HMRC VAT checks,
' dbo_VENDTABLE duplicate checks and Excel export are not performed here.
' =====================================================================

Private Const SUPP_ARCHIVE_TABLE As String = "SUPP_tblSupplierArchive"
Private Const SUPP_PREPARED_TABLE As String = "SUPP_tblSupplierAXPrepared"

' ---------------------------------------------------------------------
' PUBLIC: Create or upgrade the prepared-data table.
' Safe to run when the table already exists. Existing rows are retained.
' ---------------------------------------------------------------------
Public Sub SUPP_CreateAXPreparedTable()
    On Error GoTo ErrorHandler

    SUPP_EnsurePreparedTable

    MsgBox SUPP_PREPARED_TABLE & " is ready." & vbCrLf & _
           "Existing prepared records have been retained.", _
           vbInformation, "AX Prepared Table"
    Exit Sub

ErrorHandler:
    MsgBox "Could not create or upgrade the AX prepared table." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "AX Prepared Table"
End Sub

' ---------------------------------------------------------------------
' PUBLIC: Ask for a SUPM reference and prepare the archived request.
' Example: SUPM-NEW-01549
' ---------------------------------------------------------------------
Public Sub SUPP_PrepareSupplierByReference()
    On Error GoTo ErrorHandler

    Dim requestRef As String
    Dim archiveID As Variant
    Dim criteria As String

    requestRef = Trim$(InputBox("Enter the Supplier Request Reference:", _
                                "Prepare Supplier for AX"))
    If Len(requestRef) = 0 Then Exit Sub

    criteria = "[Title] = '" & Replace(requestRef, "'", "''") & "'"
    archiveID = DLookup("[ID]", SUPP_ARCHIVE_TABLE, criteria)

    If IsNull(archiveID) Then
        MsgBox "The request was not found in " & SUPP_ARCHIVE_TABLE & "." & _
               vbCrLf & requestRef, vbExclamation, "Supplier Not Found"
        Exit Sub
    End If

    SUPP_PrepareSupplierForAX CLng(archiveID)
    Exit Sub

ErrorHandler:
    MsgBox "Supplier preparation could not be started." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Supplier Preparation"
End Sub

' ---------------------------------------------------------------------
' PUBLIC: Prepare one archived supplier by its local archive ID.
' ---------------------------------------------------------------------
Public Sub SUPP_PrepareSupplierForAX(ByVal archiveID As Long)
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rsSource As DAO.Recordset
    Dim rsTarget As DAO.Recordset
    Dim requestRef As String
    Dim SupplierCode As String
    Dim supplierName As String
    Dim supplierAlias As String
    Dim supplierType As String
    Dim countrySource As String
    Dim countryCode As String
    Dim stateValue As String
    Dim sortCode As String
    Dim StreetValue As String
    Dim paymentTerm As String
    Dim taxGroup As String
    Dim paymentMode As String
    Dim invoiceType As String
    Dim organisationNo As String
    Dim notes As String
    Dim prepStatus As String
    Dim sqlText As String
    Dim stage As String

    stage = "Preparing the prepared-data table"
    SUPP_EnsurePreparedTable

    Set db = CurrentDb

    stage = "Opening archived supplier request"
    sqlText = "SELECT * FROM [" & SUPP_ARCHIVE_TABLE & "] WHERE [ID] = " & archiveID
    Set rsSource = db.OpenRecordset(sqlText, dbOpenSnapshot)

    If rsSource.EOF Then
        MsgBox "No archived supplier was found for archive ID " & archiveID & ".", _
               vbExclamation, "Supplier Not Found"
        GoTo ExitHandler
    End If

    requestRef = SUPP_ReadText(rsSource, "Title")
    If UCase$(Left$(requestRef, 9)) <> "SUPM-NEW-" Then
        MsgBox "This preparation routine is restricted to New Supplier requests." & _
               vbCrLf & "Request: " & requestRef, _
               vbExclamation, "Wrong Request Type"
        GoTo ExitHandler
    End If

    stage = "Reading supplier identity and AX code"
    SupplierCode = SUPP_ReadText(rsSource, "AXSupplierCode")

    ' CompanyName is the supplier's registered/business name in App Main.
    ' Company is the internal Samworth company/site and must NOT be used here.
    supplierName = SUPP_ReadText(rsSource, "CompanyName")
    If Len(supplierName) = 0 Then
        supplierName = SUPP_GetPreferredText(rsSource, _
                                             "NewAXSupplierName", "AXSupplierName")
    End If

    supplierAlias = SUPP_GetPreferredText(rsSource, _
                                          "NewAXSupplierName", "AXSupplierName")
    If Len(supplierAlias) = 0 Then supplierAlias = supplierName

    stage = "Reading address and classification"
    supplierType = SUPP_CodeBeforeDescription( _
        SUPP_GetPreferredText(rsSource, "NewSupplierType", "SupplierType"))

    stateValue = SUPP_GetPreferredText(rsSource, _
                                       "NewAddress-State", "CurrentAddress-State")
    countrySource = SUPP_GetPreferredText(rsSource, _
                                          "NewAddress-Country", "CurrentAddress-Country")
    ' SharePoint sometimes supplies 0 as the country lookup's empty value.
    ' Treat that as blank, then infer GBR only when the state is GB.
    If countrySource = "0" Then countrySource = ""
    If Len(countrySource) = 0 And UCase$(Trim$(stateValue)) = "GB" Then
        countrySource = "GB"
    End If
    countryCode = SUPP_ToAXCountryCode(countrySource)

    sortCode = SUPP_KeepDigits(SUPP_GetPreferredText(rsSource, _
                                                     "NewSortCode", "CurrentSortCode"))
    StreetValue = SUPP_NormaliseStreetLines(SUPP_GetPreferredText(rsSource, _
                                                                  "NewAddress", "CurrentAddress"))

    stage = "Reading payment and tax settings"
    ' AXPaymentTT is the actual AX payment-term field in the archive.
    paymentTerm = SUPP_ReadText(rsSource, "AXPaymentTT")
    If Len(paymentTerm) = 0 Then
        paymentTerm = SUPP_GetPreferredText(rsSource, _
                                            "NewPaymentTerms", "CurrentPaymentTerms")
    End If

    taxGroup = SUPP_CodeBeforeDescription( _
        SUPP_GetPreferredText(rsSource, "NewSupplierVATGroup", "SupplierVATGroup"))
    paymentMode = SUPP_CodeBeforeDescription( _
        SUPP_GetPreferredText(rsSource, "NewPaymentMethod", "PaymentMethod"))
    invoiceType = SUPP_CodeBeforeDescription( _
        SUPP_GetPreferredText(rsSource, "NewInvoiceType", "InvoiceType"))
    organisationNo = SUPP_ReadText(rsSource, "CompanyRegistrationNo")

    stage = "Opening or creating prepared-data record"
    sqlText = "SELECT * FROM [" & SUPP_PREPARED_TABLE & _
              "] WHERE [SUPP_ArchiveID] = " & archiveID
    Set rsTarget = db.OpenRecordset(sqlText, dbOpenDynaset)

    If rsTarget.EOF Then
        rsTarget.AddNew
    Else
        rsTarget.Edit
    End If

    ' ========================= Record identity ========================
    stage = "Writing record identity"
    SUPP_SetValue rsTarget, "SUPP_ArchiveID", archiveID
    SUPP_SetValue rsTarget, "SUPP_RequestReference", requestRef
    SUPP_SetValue rsTarget, "SUPP_AXSupplierCode", SupplierCode

    ' ========================= VendorMain =============================
    stage = "Writing VendorMain values"
    SUPP_SetValue rsTarget, "VM_A_AccountNum", SupplierCode
    SUPP_SetValue rsTarget, "VM_B_NameAlias", supplierAlias
    SUPP_SetValue rsTarget, "VM_A_VendGroup", supplierType
    SUPP_SetValue rsTarget, "VM_SourceSupplierType", _
                  SUPP_GetPreferredText(rsSource, "NewSupplierType", "SupplierType")
    SUPP_SetValue rsTarget, "VM_B_LanguageId", "en-gb"
    SUPP_SetValue rsTarget, "VM_A_PaymTermId", paymentTerm
    SUPP_SetValue rsTarget, "VM_A_PaymMode", paymentMode
    SUPP_SetValue rsTarget, "VM_B_Name", supplierName
    ' Organisation suppliers do not have personal first/last names.
    ' These values are deliberately NULL, not empty strings.
    SUPP_SetValue rsTarget, "VM_B_FirstName", Null
    SUPP_SetValue rsTarget, "VM_B_Surname", Null
    SUPP_SetValue rsTarget, "VM_E_CountryRegionID", countryCode
    SUPP_SetValue rsTarget, "VM_A_Currency", _
                  SUPP_GetPreferredText(rsSource, "NewCurrency", "CurrentCurrency")
    ' A_BankAccount used a legacy combined bank-detail format in 2021.
    ' Do not put the supplier AX code here. The bank account is mapped in
    ' VendorBankAccounts, and this field remains blank pending confirmation
    ' of the current import rule.
    SUPP_SetValue rsTarget, "VM_A_BankAccount", Null
    SUPP_SetValue rsTarget, "VM_A_TaxGroup", taxGroup
    SUPP_SetValue rsTarget, "VM_A_VATNum", _
                  SUPP_FormatVATNumber( _
                      SUPP_GetPreferredText(rsSource, "NewVATNo", "CurrentVATNo"), _
                      countryCode)
    SUPP_SetValue rsTarget, "VM_B_KnownAs", _
                  SUPP_GetPreferredText(rsSource, _
                                        "NewSupplierKnownAsName", "SupplierKnownAsName")
    SUPP_SetValue rsTarget, "VM_RecordType", "Organisation"
    SUPP_SetValue rsTarget, "VM_InvoiceType", invoiceType
    SUPP_SetValue rsTarget, "VM_A_OrganizationNumber", organisationNo

    ' ========================= VendorAddress ==========================
    stage = "Writing VendorAddress values"
    SUPP_SetValue rsTarget, "VA_A_AccountNum", SupplierCode
    SUPP_SetValue rsTarget, "VA_E_LocationName", supplierName
    SUPP_SetValue rsTarget, "VA_E_IsLocationOwner", Null
    SUPP_SetValue rsTarget, "VA_E_CountryRegionID", countryCode
    SUPP_SetValue rsTarget, "VA_E_County", _
                  SUPP_GetPreferredText(rsSource, _
                                        "NewAddress-County", "CurrentAddress-County")
    SUPP_SetValue rsTarget, "VA_E_ZipCode", _
                  SUPP_GetPreferredText(rsSource, "NewPostCode", "CurrentPostCode")
    SUPP_SetValue rsTarget, "VA_Street1", Null
    SUPP_SetValue rsTarget, "VA_Street2", Null
    SUPP_SetValue rsTarget, "VA_Street3", Null
    SUPP_SetValue rsTarget, "VA_street4", Null
    SUPP_SetValue rsTarget, "VA_E_Street", StreetValue
    SUPP_SetValue rsTarget, "VA_E_City", _
                  SUPP_GetPreferredText(rsSource, "NewAddress-City", "CurrentAddress-City")
    SUPP_SetValue rsTarget, "VA_E_State", stateValue
    SUPP_SetValue rsTarget, "VA_E_IsPrimary", "YES"
    SUPP_SetValue rsTarget, "VA_E_Purpose", "Business"
    SUPP_SetValue rsTarget, "VA_E_CountyDesc", Null
    SUPP_SetValue rsTarget, "VA_E_Location", SupplierCode
    SUPP_SetValue rsTarget, "VA_Column18", Null
    SUPP_SetValue rsTarget, "VA_Comments", SUPP_ReadText(rsSource, "Comments")

    ' ========================= VendorContacts =========================
    stage = "Writing VendorContacts values"
    SUPP_SetValue rsTarget, "VC_A_AccountNum", SupplierCode
    SUPP_SetValue rsTarget, "VC_Phone", SUPP_ReadText(rsSource, "TelephoneNumber")
    SUPP_SetValue rsTarget, "VC_PurchaseOrderEmail", _
                  SUPP_ReadText(rsSource, "PrimaryPOEmailAddress")
    SUPP_SetValue rsTarget, "VC_RemittanceEmail", _
                  SUPP_ReadText(rsSource, "RemittanceEmailAddress")

    ' ========================= VendorBankAccounts =====================
    stage = "Writing VendorBankAccounts values"
    SUPP_SetValue rsTarget, "VB_A_AccountNum", SupplierCode
    SUPP_SetValue rsTarget, "VB_O_Name", _
                  SUPP_GetPreferredText(rsSource, _
                                        "NewBankAccountName", "CurrentBankAccountName")
    SUPP_SetValue rsTarget, "VB_O_AccountID", SupplierCode
    SUPP_SetValue rsTarget, "VB_O_RegistrationNum", sortCode
    SUPP_SetValue rsTarget, "VB_O_AccountNum", _
                  SUPP_CompactBankAccount( _
                      SUPP_GetPreferredText(rsSource, "NewAccountNo", "CurrentAccountNo"))
    SUPP_SetValue rsTarget, "VB_O_BankIBAN", _
                  SUPP_CompactIBAN( _
                      SUPP_GetPreferredText(rsSource, "NewIBAN", "CurrentIBAN"))
    If Len(sortCode) > 0 Then
        SUPP_SetValue rsTarget, "VB_O_BankCodeType", "Code_SC"
    Else
        SUPP_SetValue rsTarget, "VB_O_BankCodeType", Null
    End If
    SUPP_SetValue rsTarget, "VB_O_SWIFTNo", UCase$( _
                  SUPP_GetPreferredText(rsSource, "NewSwiftCode", "CurrentSwiftCode"))
    SUPP_SetValue rsTarget, "VB_VendS21", SUPP_ReadText(rsSource, "S21PaymentGroup")

    ' ========================= VendorPurchJ ===========================
    stage = "Writing VendorPurchJ values"
    SUPP_SetValue rsTarget, "PJ_A_AccountNum", SupplierCode
    SUPP_SetValue rsTarget, "PJ_A_DocumentStatus_Invoice", "Invoice"
    SUPP_SetValue rsTarget, "PJ_A_DocumentStatus_PurchaseOrder", "PurchaseOrder"
    SUPP_SetValue rsTarget, "PJ_AutoSummary", "Yes"
    SUPP_SetValue rsTarget, "PJ_Exclude", Null

    ' ========================= Preparation tracking ===================
    stage = "Writing preparation status"
    notes = ""
    If Len(organisationNo) = 0 Then
        SUPP_AppendNote notes, _
            "Company Registration Number is mandatory and is missing."
    End If

    If Len(SupplierCode) = 0 Then
        SUPP_AppendNote notes, _
            "AX supplier code has not yet been assigned. This is expected at this stage."
    End If

    If Len(paymentTerm) = 0 Then
        SUPP_AppendNote notes, "AX payment terms are missing."
    End If

    If Len(supplierType) = 0 Then
        SUPP_AppendNote notes, "Supplier type / AX vendor group is missing."
    End If

    If Len(organisationNo) = 0 Then
        prepStatus = "Review required - missing organisation number"
    ElseIf Len(SupplierCode) = 0 Then
        prepStatus = "Prepared - awaiting AX supplier code"
    Else
        prepStatus = "Prepared - awaiting validation"
    End If
    SUPP_SetValue rsTarget, "PREP_Status", prepStatus
    SUPP_SetValue rsTarget, "PREP_Notes", notes
    SUPP_SetValue rsTarget, "PREP_PreparedAt", Now()
    SUPP_SetValue rsTarget, "PREP_PreparedBy", Environ$("Username")

    stage = "Saving prepared record"
    rsTarget.Update

    MsgBox "AX preparation record created/updated." & vbCrLf & _
           "Request: " & requestRef & vbCrLf & _
           "Supplier: " & supplierName & vbCrLf & _
           "AX supplier code: " & IIf(Len(SupplierCode) = 0, "Not assigned yet", SupplierCode) & _
           vbCrLf & "Status: " & prepStatus, _
           vbInformation, "Supplier Preparation"

ExitHandler:
    On Error Resume Next
    If Not rsTarget Is Nothing Then rsTarget.Close
    If Not rsSource Is Nothing Then rsSource.Close
    Set rsTarget = Nothing
    Set rsSource = Nothing
    Set db = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "Supplier preparation failed." & vbCrLf & _
           "Stage: " & stage & vbCrLf & _
           "Archive ID: " & archiveID & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Supplier Preparation"
    Resume ExitHandler
End Sub

' ---------------------------------------------------------------------
' PUBLIC: Synchronise a newly assigned AX supplier code to an existing
' prepared row. Call this immediately after updating AXSupplierCode in
' SUPP_tblSupplierArchive. If the request has not been prepared yet, this
' routine safely does nothing; the next preparation run will use the code.
' ---------------------------------------------------------------------
Public Sub SUPP_SyncPreparedSupplierCode(ByVal archiveID As Long, _
                                         ByVal SupplierCode As String)
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sqlText As String
    Dim notes As String
    Dim organisationNo As String
    Dim oldCodeNote As String
    Dim savedNumber As Long
    Dim savedDescription As String

    SupplierCode = Trim$(SupplierCode)
    If Len(SupplierCode) = 0 Then Exit Sub
    If Not SUPP_TableExists(SUPP_PREPARED_TABLE) Then Exit Sub

    Set db = CurrentDb
    sqlText = "SELECT * FROM [" & SUPP_PREPARED_TABLE & _
              "] WHERE [SUPP_ArchiveID] = " & archiveID
    Set rs = db.OpenRecordset(sqlText, dbOpenDynaset)

    ' A supplier may receive its AX code before the preparation step.
    If rs.EOF Then GoTo ExitHandler

    rs.Edit
    SUPP_SetValue rs, "SUPP_AXSupplierCode", SupplierCode
    SUPP_SetValue rs, "VM_A_AccountNum", SupplierCode
    SUPP_SetValue rs, "VA_A_AccountNum", SupplierCode
    SUPP_SetValue rs, "VA_E_Location", SupplierCode
    SUPP_SetValue rs, "VC_A_AccountNum", SupplierCode
    SUPP_SetValue rs, "VB_A_AccountNum", SupplierCode
    SUPP_SetValue rs, "VB_O_AccountID", SupplierCode
    SUPP_SetValue rs, "PJ_A_AccountNum", SupplierCode

    ' Remove the now-obsolete note saying the code is still unassigned.
    notes = SUPP_CleanText(rs.fields("PREP_Notes").value)
    oldCodeNote = "AX supplier code has not yet been assigned. This is expected at this stage."
    notes = Replace(notes, oldCodeNote, "", 1, -1, vbTextCompare)
    notes = Trim$(notes)
    Do While InStr(notes, "  ") > 0
        notes = Replace(notes, "  ", " ")
    Loop
    SUPP_SetValue rs, "PREP_Notes", notes

    organisationNo = SUPP_CleanText(rs.fields("VM_A_OrganizationNumber").value)
    If Len(organisationNo) = 0 Then
        SUPP_SetValue rs, "PREP_Status", _
                      "Review required - missing organisation number"
        If InStr(1, notes, "Company Registration Number is mandatory and is missing.", _
                 vbTextCompare) = 0 Then
            SUPP_AppendNote notes, _
                "Company Registration Number is mandatory and is missing."
            SUPP_SetValue rs, "PREP_Notes", notes
        End If
    Else
        SUPP_SetValue rs, "PREP_Status", "Prepared - awaiting validation"
    End If

    rs.Update

ExitHandler:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Sub

ErrorHandler:
    savedNumber = Err.Number
    savedDescription = Err.description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Err.Raise savedNumber, "SUPP_SyncPreparedSupplierCode", savedDescription
End Sub

Private Sub SUPP_AppendNote(ByRef existingNotes As String, _
                            ByVal noteToAdd As String)
    If Len(Trim$(noteToAdd)) = 0 Then Exit Sub
    If Len(Trim$(existingNotes)) > 0 Then
        existingNotes = Trim$(existingNotes) & " " & Trim$(noteToAdd)
    Else
        existingNotes = Trim$(noteToAdd)
    End If
End Sub

' =====================================================================
' SOURCE VALUE HELPERS
' =====================================================================

' New value wins. Current is used only when New is Null, empty or spaces.
Public Function SUPP_GetPreferredValue(ByVal newValue As Variant, _
                                       ByVal CurrentValue As Variant) As Variant
    Dim testValue As String

    If IsNull(newValue) Or IsEmpty(newValue) Then
        SUPP_GetPreferredValue = CurrentValue
        Exit Function
    End If

    If VarType(newValue) = vbString Then
        testValue = Replace(CStr(newValue), ChrW(160), " ")
        If Len(Trim$(testValue)) = 0 Then
            SUPP_GetPreferredValue = CurrentValue
        Else
            SUPP_GetPreferredValue = newValue
        End If
    Else
        SUPP_GetPreferredValue = newValue
    End If
End Function

Private Function SUPP_ReadRaw(ByVal rs As DAO.Recordset, _
                              ByVal fieldName As String) As Variant
    If Not SUPP_RecordsetFieldExists(rs, fieldName) Then
        Err.Raise vbObjectError + 2101, "SUPP_ReadRaw", _
                  "The source field '" & fieldName & "' does not exist in " & _
                  SUPP_ARCHIVE_TABLE & ". Check the archive table schema."
    End If
    SUPP_ReadRaw = rs.fields(fieldName).value
End Function

Private Function SUPP_ReadText(ByVal rs As DAO.Recordset, _
                               ByVal fieldName As String) As String
    SUPP_ReadText = SUPP_CleanText(SUPP_ReadRaw(rs, fieldName))
End Function

Private Function SUPP_GetPreferredText(ByVal rs As DAO.Recordset, _
                                       ByVal newField As String, _
                                       ByVal currentField As String) As String
    SUPP_GetPreferredText = SUPP_CleanText( _
        SUPP_GetPreferredValue(SUPP_ReadRaw(rs, newField), _
                               SUPP_ReadRaw(rs, currentField)))
End Function

Private Function SUPP_CleanText(ByVal inputValue As Variant) As String
    If IsNull(inputValue) Or IsEmpty(inputValue) Then Exit Function
    SUPP_CleanText = Trim$(Replace(CStr(inputValue), ChrW(160), " "))
End Function

' Central assignment routine. Blank strings are stored as NULL so optional
' AX columns do not fail when AllowZeroLength is No.
Private Sub SUPP_SetValue(ByVal rs As DAO.Recordset, _
                          ByVal fieldName As String, _
                          ByVal inputValue As Variant)
    Dim textValue As String

    If IsNull(inputValue) Or IsEmpty(inputValue) Then
        rs.fields(fieldName).value = Null
        Exit Sub
    End If

    If VarType(inputValue) = vbString Then
        textValue = Replace(CStr(inputValue), ChrW(160), " ")
        If Len(Trim$(textValue)) = 0 Then
            rs.fields(fieldName).value = Null
        Else
            rs.fields(fieldName).value = CStr(inputValue)
        End If
    Else
        rs.fields(fieldName).value = inputValue
    End If
End Sub

' =====================================================================
' FORMATTING HELPERS
' =====================================================================

' Converts address parts separated by commas and/or existing line breaks
' into one E_Street value, separated by the double spaces seen in the
' historical AX export. Street1-4 remain blank.
Public Function SUPP_NormaliseStreetLines(ByVal StreetValue As Variant) As String
    Dim sourceText As String
    Dim lines As Variant
    Dim oneLine As Variant
    Dim result As String
    Dim cleanedLine As String

    If IsNull(StreetValue) Or IsEmpty(StreetValue) Then Exit Function

    sourceText = CStr(StreetValue)
    sourceText = Replace(sourceText, ChrW(160), " ")
    sourceText = Replace(sourceText, vbCrLf, vbLf)
    sourceText = Replace(sourceText, vbCr, vbLf)
    sourceText = Replace(sourceText, ",", vbLf)
    lines = Split(sourceText, vbLf)

    For Each oneLine In lines
        cleanedLine = Trim$(CStr(oneLine))
        If Len(cleanedLine) > 0 Then
            If Len(result) > 0 Then result = result & "  "
            result = result & cleanedLine
        End If
    Next oneLine

    SUPP_NormaliseStreetLines = result
End Function

' Example: GB100200060 becomes GB 100 2000 60.
' Non-GB and non-nine-digit formats are passed through unchanged.
Public Function SUPP_FormatVATNumber(ByVal VATValue As Variant, _
                                     ByVal AXCountryCode As String) As String
    Dim rawValue As String
    Dim compactValue As String
    Dim digits As String

    rawValue = UCase$(SUPP_CleanText(VATValue))
    If Len(rawValue) = 0 Then Exit Function

    compactValue = Replace(rawValue, " ", "")
    compactValue = Replace(compactValue, "-", "")
    If Left$(compactValue, 2) = "GB" Then
        digits = Mid$(compactValue, 3)
    ElseIf UCase$(AXCountryCode) = "GBR" Then
        digits = compactValue
    Else
        SUPP_FormatVATNumber = rawValue
        Exit Function
    End If

    If Len(digits) = 9 And SUPP_IsDigits(digits) Then
        SUPP_FormatVATNumber = "GB " & Left$(digits, 3) & " " & _
                               Mid$(digits, 4, 4) & " " & Right$(digits, 2)
    Else
        SUPP_FormatVATNumber = rawValue
    End If
End Function

' Keep the code portion before a descriptive suffix such as:
' "DOM - Domestic Customers & Suppliers" -> "DOM"
Public Function SUPP_CodeBeforeDescription(ByVal inputText As String) As String
    Dim separatorPosition As Long

    inputText = Trim$(inputText)
    separatorPosition = InStr(1, inputText, " - ", vbTextCompare)
    If separatorPosition > 0 Then
        SUPP_CodeBeforeDescription = Trim$(Left$(inputText, separatorPosition - 1))
    Else
        SUPP_CodeBeforeDescription = inputText
    End If
End Function

Public Function SUPP_ToAXCountryCode(ByVal CountryValue As Variant) As String
    Dim countryText As String

    countryText = UCase$(SUPP_CleanText(CountryValue))
    Select Case countryText
        Case "GB", "UK", "GBR", "UNITED KINGDOM", "GREAT BRITAIN"
            SUPP_ToAXCountryCode = "GBR"
        Case Else
            SUPP_ToAXCountryCode = countryText
    End Select
End Function

Private Function SUPP_KeepDigits(ByVal inputText As String) As String
    Dim i As Long
    Dim character As String
    Dim result As String

    For i = 1 To Len(inputText)
        character = Mid$(inputText, i, 1)
        If character >= "0" And character <= "9" Then result = result & character
    Next i
    SUPP_KeepDigits = result
End Function

Private Function SUPP_IsDigits(ByVal inputText As String) As Boolean
    If Len(inputText) = 0 Then Exit Function
    SUPP_IsDigits = (SUPP_KeepDigits(inputText) = inputText)
End Function

Private Function SUPP_CompactBankAccount(ByVal accountValue As String) As String
    accountValue = Trim$(accountValue)
    accountValue = Replace(accountValue, " ", "")
    accountValue = Replace(accountValue, "-", "")
    SUPP_CompactBankAccount = accountValue
End Function

Private Function SUPP_CompactIBAN(ByVal ibanValue As String) As String
    ibanValue = UCase$(Trim$(ibanValue))
    ibanValue = Replace(ibanValue, " ", "")
    ibanValue = Replace(ibanValue, vbTab, "")
    ibanValue = Replace(ibanValue, vbCr, "")
    ibanValue = Replace(ibanValue, vbLf, "")
    SUPP_CompactIBAN = ibanValue
End Function

' =====================================================================
' PREPARED TABLE CREATION / UPGRADE HELPERS
' =====================================================================

Private Sub SUPP_EnsurePreparedTable()
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim tableIsNew As Boolean
    Dim idx As DAO.Index
    Dim indexFound As Boolean

    Set db = CurrentDb
    tableIsNew = Not SUPP_TableExists(SUPP_PREPARED_TABLE)

    If tableIsNew Then
        Set tdf = db.CreateTableDef(SUPP_PREPARED_TABLE)
    Else
        Set tdf = db.TableDefs(SUPP_PREPARED_TABLE)
    End If

    ' Record identity and preparation tracking.
    SUPP_EnsureLongield tdf, "SUPP_ArchiveID"
    SUPP_EnsureTextField tdf, "SUPP_RequestReference", 50
    SUPP_EnsureTextField tdf, "SUPP_AXSupplierCode", 50

    ' VendorMain.
    SUPP_EnsureTextField tdf, "VM_A_AccountNum", 50
    SUPP_EnsureTextField tdf, "VM_B_NameAlias", 255
    SUPP_EnsureTextField tdf, "VM_A_VendGroup", 50
    SUPP_EnsureTextField tdf, "VM_SourceSupplierType", 100
    SUPP_EnsureTextField tdf, "VM_B_LanguageId", 20
    SUPP_EnsureTextField tdf, "VM_A_PaymTermId", 50
    SUPP_EnsureTextField tdf, "VM_A_PaymMode", 50
    SUPP_EnsureTextField tdf, "VM_B_Name", 255
    SUPP_EnsureTextField tdf, "VM_B_FirstName", 100
    SUPP_EnsureTextField tdf, "VM_B_Surname", 100
    SUPP_EnsureTextField tdf, "VM_E_CountryRegionID", 10
    SUPP_EnsureTextField tdf, "VM_A_Currency", 10
    SUPP_EnsureTextField tdf, "VM_A_BankAccount", 50
    SUPP_EnsureTextField tdf, "VM_A_TaxGroup", 50
    SUPP_EnsureTextField tdf, "VM_A_VATNum", 50
    SUPP_EnsureTextField tdf, "VM_B_KnownAs", 255
    SUPP_EnsureTextField tdf, "VM_RecordType", 50
    SUPP_EnsureTextField tdf, "VM_InvoiceType", 50
    SUPP_EnsureTextField tdf, "VM_A_OrganizationNumber", 50

    ' VendorAddress.
    SUPP_EnsureTextField tdf, "VA_A_AccountNum", 50
    SUPP_EnsureTextField tdf, "VA_E_LocationName", 255
    SUPP_EnsureTextField tdf, "VA_E_IsLocationOwner", 10
    SUPP_EnsureTextField tdf, "VA_E_CountryRegionID", 10
    SUPP_EnsureTextField tdf, "VA_E_County", 100
    SUPP_EnsureTextField tdf, "VA_E_ZipCode", 30
    SUPP_EnsureTextField tdf, "VA_Street1", 255
    SUPP_EnsureTextField tdf, "VA_Street2", 255
    SUPP_EnsureTextField tdf, "VA_Street3", 255
    SUPP_EnsureTextField tdf, "VA_street4", 255
    SUPP_EnsureMemoField tdf, "VA_E_Street"
    SUPP_EnsureTextField tdf, "VA_E_City", 100
    SUPP_EnsureTextField tdf, "VA_E_State", 100
    SUPP_EnsureTextField tdf, "VA_E_IsPrimary", 10
    SUPP_EnsureTextField tdf, "VA_E_Purpose", 50
    SUPP_EnsureTextField tdf, "VA_E_CountyDesc", 100
    SUPP_EnsureTextField tdf, "VA_E_Location", 50
    SUPP_EnsureTextField tdf, "VA_Column18", 50
    SUPP_EnsureMemoField tdf, "VA_Comments"

    ' VendorContacts source values. Export will create up to three rows.
    SUPP_EnsureTextField tdf, "VC_A_AccountNum", 50
    SUPP_EnsureTextField tdf, "VC_Phone", 100
    SUPP_EnsureMemoField tdf, "VC_PurchaseOrderEmail"
    SUPP_EnsureMemoField tdf, "VC_RemittanceEmail"

    ' VendorBankAccounts, including the agreed optional O_BankIBAN.
    SUPP_EnsureTextField tdf, "VB_A_AccountNum", 50
    SUPP_EnsureTextField tdf, "VB_O_Name", 255
    SUPP_EnsureTextField tdf, "VB_O_AccountID", 50
    SUPP_EnsureTextField tdf, "VB_O_RegistrationNum", 30
    SUPP_EnsureTextField tdf, "VB_O_AccountNum", 30
    SUPP_EnsureTextField tdf, "VB_O_BankIBAN", 50
    SUPP_EnsureTextField tdf, "VB_O_BankCodeType", 30
    SUPP_EnsureTextField tdf, "VB_O_SWIFTNo", 30
    SUPP_EnsureTextField tdf, "VB_VendS21", 50

    ' VendorPurchJ. One prepared supplier produces Invoice and PurchaseOrder rows.
    SUPP_EnsureTextField tdf, "PJ_A_AccountNum", 50
    SUPP_EnsureTextField tdf, "PJ_A_DocumentStatus_Invoice", 30
    SUPP_EnsureTextField tdf, "PJ_A_DocumentStatus_PurchaseOrder", 30
    SUPP_EnsureTextField tdf, "PJ_AutoSummary", 10
    SUPP_EnsureTextField tdf, "PJ_Exclude", 10

    ' Preparation tracking.
    SUPP_EnsureTextField tdf, "PREP_Status", 50
    SUPP_EnsureMemoField tdf, "PREP_Notes"
    SUPP_EnsureDateField tdf, "PREP_PreparedAt"
    SUPP_EnsureTextField tdf, "PREP_PreparedBy", 100

    If tableIsNew Then
        db.TableDefs.Append tdf
        db.TableDefs.Refresh
        Set tdf = db.TableDefs(SUPP_PREPARED_TABLE)
    Else
        db.TableDefs.Refresh
        Set tdf = db.TableDefs(SUPP_PREPARED_TABLE)
    End If

    ' This is a staging table, so optional text columns must allow Null.
    ' The assignment routine writes Null for empty strings.
    indexFound = False
    For Each idx In tdf.Indexes
        If StrComp(idx.name, "UX_SUPP_ArchiveID", vbTextCompare) = 0 Then
            indexFound = True
            Exit For
        End If
    Next idx

    If Not indexFound Then
        Set idx = tdf.CreateIndex("UX_SUPP_ArchiveID")
        idx.Unique = True
        idx.fields.Append idx.CreateField("SUPP_ArchiveID")
        tdf.Indexes.Append idx
    End If

    Set idx = Nothing
    Set tdf = Nothing
    Set db = Nothing
End Sub

Private Sub SUPP_EnsureLongield(ByVal tdf As DAO.TableDef, _
                                 ByVal fieldName As String)
    Dim fld As DAO.Field
    If Not SUPP_TableFieldExists(tdf, fieldName) Then
        Set fld = tdf.CreateField(fieldName, dbLong)
        fld.Required = False
        tdf.fields.Append fld
    End If
    Set fld = Nothing
End Sub

Private Sub SUPP_EnsureTextField(ByVal tdf As DAO.TableDef, _
                                 ByVal fieldName As String, _
                                 ByVal fieldSize As Integer)
    Dim fld As DAO.Field
    If Not SUPP_TableFieldExists(tdf, fieldName) Then
        Set fld = tdf.CreateField(fieldName, dbText, fieldSize)
        fld.Required = False
        fld.AllowZeroLength = True
        tdf.fields.Append fld
    Else
        Set fld = tdf.fields(fieldName)
        fld.Required = False
        fld.AllowZeroLength = True
    End If
    Set fld = Nothing
End Sub

Private Sub SUPP_EnsureMemoField(ByVal tdf As DAO.TableDef, _
                                 ByVal fieldName As String)
    Dim fld As DAO.Field
    If Not SUPP_TableFieldExists(tdf, fieldName) Then
        Set fld = tdf.CreateField(fieldName, dbMemo)
        fld.Required = False
        fld.AllowZeroLength = True
        tdf.fields.Append fld
    Else
        Set fld = tdf.fields(fieldName)
        fld.Required = False
        fld.AllowZeroLength = True
    End If
    Set fld = Nothing
End Sub

Private Sub SUPP_EnsureDateField(ByVal tdf As DAO.TableDef, _
                                 ByVal fieldName As String)
    Dim fld As DAO.Field
    If Not SUPP_TableFieldExists(tdf, fieldName) Then
        Set fld = tdf.CreateField(fieldName, dbDate)
        fld.Required = False
        tdf.fields.Append fld
    End If
    Set fld = Nothing
End Sub

Private Function SUPP_TableExists(ByVal tableName As String) As Boolean
    Dim tdf As DAO.TableDef
    On Error GoTo NotFound
    Set tdf = CurrentDb.TableDefs(tableName)
    SUPP_TableExists = True
    Set tdf = Nothing
    Exit Function
NotFound:
    Err.Clear
    SUPP_TableExists = False
    Set tdf = Nothing
End Function

Private Function SUPP_TableFieldExists(ByVal tdf As DAO.TableDef, _
                                       ByVal fieldName As String) As Boolean
    Dim fld As DAO.Field
    For Each fld In tdf.fields
        If StrComp(fld.name, fieldName, vbTextCompare) = 0 Then
            SUPP_TableFieldExists = True
            Exit Function
        End If
    Next fld
End Function

Private Function SUPP_RecordsetFieldExists(ByVal rs As DAO.Recordset, _
                                           ByVal fieldName As String) As Boolean
    Dim fld As DAO.Field
    For Each fld In rs.fields
        If StrComp(fld.name, fieldName, vbTextCompare) = 0 Then
            SUPP_RecordsetFieldExists = True
            Exit Function
        End If
    Next fld
End Function


