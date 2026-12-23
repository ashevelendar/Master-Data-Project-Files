Attribute VB_Name = "modSUPP_BankIntegration"
Option Compare Database
Option Explicit

'============================================================
' LIVE SUPPLIER BANK VERIFICATION WORKFLOW
'
' Uses:
'   App Main linked SharePoint list
'   RequestFolders linked SharePoint library
'   SUPP_tblSupplierArchive
'   modSUPP_BankSharePoint extraction functions
'   modSUPP_BankComparison comparison functions
'   modSUPP_BankVerificationForm display form
'
' Run:
'   SUPP_RunBankVerification "SUPM-NEW-01497"
'
' If no request reference is supplied, the latest archived
' supplier request is used.
'============================================================


Public Sub SUPP_RunBankVerification( _
    Optional ByVal requestRef As String = vbNullString)

    On Error GoTo ErrorHandler

    Dim supplierName As String
    Dim bankArchiveID As Long

    Dim appSortCode As String
    Dim appAccountNumber As String

    Dim externalSortCode As String
    Dim externalAccountNumber As String
    Dim excelURL As String
    Dim excelName As String
    Dim excelDetails As String
    Dim excelOK As Boolean

    Dim pdfSortCode As String
    Dim pdfAccountNumber As String
    Dim pdfURL As String
    Dim requestFolderURL As String
    Dim pdfName As String
    Dim pdfDetails As String
    Dim pdfOK As Boolean
    Dim pdfValuesFromArchive As Boolean

    Dim appOK As Boolean

    'Resolve the request and supplier name from the local archive.
    If Not SUPP_BI_GetArchiveContext( _
        requestRef, supplierName, bankArchiveID) Then

        MsgBox "The supplier request could not be found in " & _
               "SUPP_tblSupplierArchive." & vbCrLf & vbCrLf & _
               "Import the request first, or check the request reference.", _
               vbExclamation, "Bank Verification"
        Exit Sub
    End If

    'Record that the bank verification has started.
    'This is independent of whether the comparison passes or fails.
    SUPP_VC_MarkCheckRun bankArchiveID, "SUPP_BankCheckRun"

    Debug.Print String(75, "=")
    Debug.Print "LIVE SUPPLIER BANK VERIFICATION"
    Debug.Print "Request: " & requestRef
    Debug.Print "Supplier: " & supplierName
    Debug.Print "Archive ID: " & bankArchiveID
    Debug.Print String(75, "=")

    '1. AppMain values.
    appOK = SUPP_GetAppMainBankDetails( _
        requestRef, appSortCode, appAccountNumber)

    If Not appOK Then
        Debug.Print "APP MAIN: " & _
                    "Could not retrieve bank details. Values left blank."
        appSortCode = vbNullString
        appAccountNumber = vbNullString
    Else
        Debug.Print "APP MAIN sort code: " & appSortCode
        Debug.Print "APP MAIN account: " & appAccountNumber
    End If

    '2. External Supplier Form values.
    excelOK = SUPP_ExtractExcelBankDetails( _
        requestRef, externalSortCode, externalAccountNumber, _
        excelURL, excelName, excelDetails)

    Debug.Print "EXTERNAL FORM: " & excelDetails
    Debug.Print "EXTERNAL sort code: " & externalSortCode
    Debug.Print "EXTERNAL account: " & externalAccountNumber

    If Not excelOK Then
        externalSortCode = vbNullString
        externalAccountNumber = vbNullString
    End If

    '3. Bank Details PDF values.
    'The PDF scan stays restricted to recognisable bank-document names.
    'Manual entry is available in the verification form for invoice PDFs.
    pdfOK = SUPP_ExtractPDFBankDetails( _
        requestRef, pdfSortCode, pdfAccountNumber, _
        pdfURL, pdfName, pdfDetails)

    Debug.Print "BANK PDF: " & pdfDetails
    Debug.Print "PDF sort code: " & pdfSortCode
    Debug.Print "PDF account: " & pdfAccountNumber
    Debug.Print "PDF URL: " & pdfURL

    'The verification form links to the request folder so the reviewer
    'can open any supporting document, including invoices with bank details.
    requestFolderURL = SUPP_GetRequestFolderURL(requestRef)
    Debug.Print "REQUEST FOLDER URL: " & requestFolderURL

    If Not pdfOK Then
        'Keep any valid value extracted during this run, then restore any
        'previously saved value for a field the current PDF scan could not read.
        If Len(pdfSortCode) <> 6 Then pdfSortCode = vbNullString
        If Len(pdfAccountNumber) <> 8 Then pdfAccountNumber = vbNullString

        pdfValuesFromArchive = SUPP_BI_LoadSavedPDFValues( _
            bankArchiveID, pdfSortCode, pdfAccountNumber)
    End If

    '4. Save the extracted supporting-document values to this archive record.
    SUPP_BI_SaveExtractedBankValues _
        bankArchiveID, _
        externalSortCode, externalAccountNumber, _
        pdfSortCode, pdfAccountNumber

    '5. Display the three sources and comparison.
    SUPP_ShowBankVerificationForm _
        requestRef, _
        appSortCode, externalSortCode, pdfSortCode, _
        appAccountNumber, externalAccountNumber, pdfAccountNumber, _
        requestFolderURL, supplierName, bankArchiveID, pdfValuesFromArchive

    Debug.Print String(75, "=")
    Debug.Print "BANK VERIFICATION DISPLAYED"
    Debug.Print String(75, "=")

    Exit Sub

ErrorHandler:
    MsgBox "The live bank verification could not be completed." & _
           vbCrLf & vbCrLf & _
           "Request: " & requestRef & _
           vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Bank Verification"

End Sub




Private Function SUPP_BI_GetArchiveContext( _
    ByRef requestRef As String, _
    ByRef supplierName As String, _
    ByRef archiveID As Long) As Boolean

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sql As String

    supplierName = vbNullString
    archiveID = 0

    Set db = CurrentDb

    If Len(Trim$(requestRef)) = 0 Then

        'Use the latest imported supplier if no reference was supplied.
        sql = "SELECT TOP 1 * " & _
              "FROM [SUPP_tblSupplierArchive] " & _
              "ORDER BY [SUPP_ImportedDate] DESC, [ID] DESC;"

    Else

        'Find the exact supplier request.
        sql = "SELECT TOP 1 * " & _
              "FROM [SUPP_tblSupplierArchive] " & _
              "WHERE [Title] = '" & _
              Replace(requestRef, "'", "''") & "' " & _
              "ORDER BY [SUPP_ImportedDate] DESC, [ID] DESC;"

    End If

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    If rs.EOF Then GoTo CleanExit

    'Get the archive record ID.
    archiveID = CLng(rs.fields("ID").value)

    'Populate the request reference when using the latest supplier.
    requestRef = Nz(rs.fields("Title").value, vbNullString)

    'Resolve supplier name using the existing field priority.
    supplierName = SUPP_BI_ReadField(rs, "SupplierKnownAsName")

    If Len(Trim$(supplierName)) = 0 Then
        supplierName = SUPP_BI_ReadField(rs, "AXSupplierName")
    End If

    If Len(Trim$(supplierName)) = 0 Then
        supplierName = SUPP_BI_ReadField(rs, "CompanyName")
    End If

    SUPP_BI_GetArchiveContext = _
        (archiveID > 0 And Len(Trim$(requestRef)) > 0)

CleanExit:
    On Error Resume Next

    If Not rs Is Nothing Then rs.Close

    Set rs = Nothing
    Set db = Nothing

    Exit Function

ErrorHandler:
    Debug.Print "Archive context error " & Err.Number & _
                ": " & Err.description

    SUPP_BI_GetArchiveContext = False
    Resume CleanExit

End Function


Private Function SUPP_BI_ReadField( _
    ByVal rs As DAO.Recordset, _
    ByVal fieldName As String) As String

    On Error GoTo SafeExit

    SUPP_BI_ReadField = Trim$( _
        CStr(Nz(rs.fields(fieldName).value, vbNullString)))

SafeExit:

End Function



'Private Function SUPP_BI_ReadField( _
 '   ByVal rs As DAO.Recordset, _
  '  ByVal fieldName As String) As String

   ' On Error GoTo SafeExit

    'SUPP_BI_ReadField = Trim$(CStr(Nz(rs.fields(fieldName).value, vbNullString)))

'SafeExit:
'End Function




Public Sub SUPP_DiagnoseBankSources(Optional ByVal requestRef As String = "")

    Dim appSort As String
    Dim appAccount As String

    Dim excelSort As String
    Dim excelAccount As String
    Dim excelURL As String
    Dim excelName As String
    Dim excelDetails As String

    Dim pdfSort As String
    Dim pdfAccount As String
    Dim pdfURL As String
    Dim pdfName As String
    Dim pdfDetails As String

    Dim result As Boolean

    'Ask for a request reference if one wasn't supplied.
    If Len(Trim$(requestRef)) = 0 Then

        requestRef = InputBox( _
            "Enter the supplier request reference:", _
            "Bank Source Diagnostics")

        If Len(Trim$(requestRef)) = 0 Then Exit Sub

    End If

    requestRef = Trim$(requestRef)

    Debug.Print String(75, "=")
    Debug.Print "BANK SOURCE DIAGNOSTICS"
    Debug.Print "REQUEST: " & requestRef
    Debug.Print String(75, "=")

    'APP MAIN
    Debug.Print ""
    Debug.Print "1. APP MAIN"

    result = SUPP_GetAppMainBankDetails( _
        requestRef, appSort, appAccount)

    Debug.Print "Success: " & result
    Debug.Print "Sort Code: [" & appSort & "]"
    Debug.Print "Account: [" & appAccount & "]"

    'EXTERNAL SUPPLIER FORM
    Debug.Print ""
    Debug.Print "2. EXTERNAL SUPPLIER FORM"

    result = SUPP_ExtractExcelBankDetails( _
        requestRef, excelSort, excelAccount, _
        excelURL, excelName, excelDetails)

    Debug.Print "Success: " & result
    Debug.Print "Details: " & excelDetails
    Debug.Print "Filename: " & excelName
    Debug.Print "URL: " & excelURL
    Debug.Print "Sort Code: [" & excelSort & "]"
    Debug.Print "Account: [" & excelAccount & "]"

    'BANK PDF
    Debug.Print ""
    Debug.Print "3. BANK PDF"

    result = SUPP_ExtractPDFBankDetails( _
        requestRef, pdfSort, pdfAccount, _
        pdfURL, pdfName, pdfDetails)

    Debug.Print "Success: " & result
    Debug.Print "Details: " & pdfDetails
    Debug.Print "Filename: " & pdfName
    Debug.Print "URL: " & pdfURL
    Debug.Print "Sort Code: [" & pdfSort & "]"
    Debug.Print "Account: [" & pdfAccount & "]"

    Debug.Print ""
    Debug.Print String(75, "=")
    Debug.Print "END OF DIAGNOSTICS"
    Debug.Print String(75, "=")

    MsgBox "Diagnostics completed for " & requestRef & "." & vbCrLf & _
           "Please check the Immediate Window (Ctrl+G).", _
           vbInformation, "Bank Diagnostics"

End Sub





'Load previously saved PDF values when the current document scan cannot
'read them. Existing valid values from the current scan take priority.
Private Function SUPP_BI_LoadSavedPDFValues( _
    ByVal archiveID As Long, _
    ByRef pdfSortCode As String, _
    ByRef pdfAccountNumber As String) As Boolean

    On Error GoTo LoadError

    Dim rs As DAO.Recordset
    Dim savedSortCode As String
    Dim savedAccountNumber As String

    Set rs = CurrentDb.OpenRecordset( _
        "SELECT [SUPP_PDF_SortCode], [SUPP_PDF_AccountNo] " & _
        "FROM [SUPP_tblSupplierArchive] " & _
        "WHERE [ID]=" & archiveID & ";", _
        dbOpenSnapshot)

    If rs.EOF Then GoTo CleanExit

    savedSortCode = SUPP_NormaliseBankValue( _
        Nz(rs.Fields("SUPP_PDF_SortCode").Value, vbNullString))
    savedAccountNumber = SUPP_NormaliseBankValue( _
        Nz(rs.Fields("SUPP_PDF_AccountNo").Value, vbNullString))

    If Len(pdfSortCode) <> 6 And Len(savedSortCode) = 6 Then
        pdfSortCode = savedSortCode
        SUPP_BI_LoadSavedPDFValues = True
    End If

    If Len(pdfAccountNumber) <> 8 And Len(savedAccountNumber) = 8 Then
        pdfAccountNumber = savedAccountNumber
        SUPP_BI_LoadSavedPDFValues = True
    End If

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Exit Function

LoadError:
    Debug.Print "Could not reload saved PDF bank values. Error " & _
                Err.Number & ": " & Err.Description
    SUPP_BI_LoadSavedPDFValues = False
    Resume CleanExit

End Function


'============================================================
' SAVE EXTRACTED SUPPORTING-DOCUMENT BANK VALUES TO THE ARCHIVE
'============================================================
Public Sub SUPP_BI_SaveExtractedBankValues( _
    ByVal archiveID As Long, _
    ByVal externalSortCode As String, _
    ByVal externalAccountNumber As String, _
    ByVal pdfSortCode As String, _
    ByVal pdfAccountNumber As String)

    On Error GoTo SaveError

    Dim rs As DAO.Recordset

    If archiveID <= 0 Then
        Err.Raise vbObjectError + 7700, _
                  "SUPP_BI_SaveExtractedBankValues", _
                  "Invalid supplier archive ID."
    End If

    SUPP_VC_EnsureAuditFields

    Set rs = CurrentDb.OpenRecordset( _
        "SELECT * FROM [SUPP_tblSupplierArchive] " & _
        "WHERE [ID]=" & archiveID & ";", _
        dbOpenDynaset)

    If rs.EOF Then
        Err.Raise vbObjectError + 7701, _
                  "SUPP_BI_SaveExtractedBankValues", _
                  "Supplier archive record " & archiveID & " was not found."
    End If

    rs.Edit
    rs.fields("SUPP_External_SortCode").value = SUPP_BI_NullIfBlank(externalSortCode)
    rs.fields("SUPP_External_AccountNo").value = SUPP_BI_NullIfBlank(externalAccountNumber)
    rs.fields("SUPP_PDF_SortCode").value = SUPP_BI_NullIfBlank(pdfSortCode)
    rs.fields("SUPP_PDF_AccountNo").value = SUPP_BI_NullIfBlank(pdfAccountNumber)
    rs.Update

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Exit Sub

SaveError:
    Dim errorNumber As Long
    Dim errorDescription As String

    errorNumber = Err.Number
    errorDescription = Err.description

    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing

    MsgBox "The extracted bank details could not be saved to the supplier archive." & _
           vbCrLf & vbCrLf & _
           "Error " & errorNumber & ": " & errorDescription, _
           vbExclamation, "Bank Verification"
End Sub

Private Function SUPP_BI_NullIfBlank(ByVal value As String) As Variant
    If Len(Trim$(value)) = 0 Then
        SUPP_BI_NullIfBlank = Null
    Else
        SUPP_BI_NullIfBlank = value
    End If
End Function

