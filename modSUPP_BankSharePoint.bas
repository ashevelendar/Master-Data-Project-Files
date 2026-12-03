Attribute VB_Name = "modSUPP_BankSharePoint"

Public Sub SUPP_TestExtractBankDetails()

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim xl As Object
    Dim wb As Object
    Dim ws As Object
    Dim foundCell As Object

    Dim fileURL As String
    Dim sortCode As String
    Dim accountNumber As String

    Set db = CurrentDb

    'Find the supplier form in the SharePoint library.
    Set rs = db.OpenRecordset( _
        "SELECT TOP 1 [Encoded Absolute URL] " & _
        "FROM [RequestFolders] " & _
        "WHERE [Path] LIKE '*SUPM-AMD-01551*' " & _
        "AND [File Type] = 'xlsx' " & _
        "AND [Name] LIKE '*External Supplier Form*'", _
        dbOpenSnapshot)

    If rs.EOF Then
        MsgBox "Supplier Excel form not found.", vbExclamation
        GoTo CleanExit
    End If

    fileURL = rs.fields("Encoded Absolute URL").value

    rs.Close
    Set rs = Nothing

    Debug.Print String(70, "-")
    Debug.Print "SUPPLIER BANK DETAILS EXTRACTION"
    Debug.Print "Request: " & requestRef; ""
    Debug.Print String(70, "-")

    'Open Excel invisibly.
    Set xl = CreateObject("Excel.Application")

    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False

    Set wb = xl.Workbooks.Open( _
        Filename:=fileURL, _
        UpdateLinks:=0, _
        ReadOnly:=True, _
        AddToMru:=False)

    Debug.Print "Workbook: " & wb.name

    'Search each worksheet.
    For Each ws In wb.Worksheets

        Debug.Print "Checking worksheet: " & ws.name

        'Find Sort Code.
        Set foundCell = ws.UsedRange.Find( _
            What:="Sort Code", _
            LookIn:=-4163, _
            LookAt:=2, _
            SearchOrder:=1, _
            SearchDirection:=1, _
            MatchCase:=False)

        If Not foundCell Is Nothing Then

sortCode = Replace(Trim$(CStr(foundCell.Offset(0, 1).value)), "-", "")

            Debug.Print "Sort Code label: " & _
                        foundCell.Address

            Debug.Print "Sort Code value: " & sortCode

        End If

        'Find Account Number.
        Set foundCell = ws.UsedRange.Find( _
            What:="Account Number", _
            LookIn:=-4163, _
            LookAt:=2, _
            SearchOrder:=1, _
            SearchDirection:=1, _
            MatchCase:=False)

        If Not foundCell Is Nothing Then

            accountNumber = Trim$(CStr( _
                foundCell.Offset(0, 1).value))

            Debug.Print "Account Number label: " & _
                        foundCell.Address

            Debug.Print "Account Number value: " & _
                        accountNumber

        End If

    Next ws

    Debug.Print String(70, "-")
    Debug.Print "EXTRACTION RESULTS"
    Debug.Print "Sort Code: " & sortCode
    Debug.Print "Account Number: " & accountNumber
    Debug.Print String(70, "-")

    If Len(sortCode) = 0 Or Len(accountNumber) = 0 Then

        MsgBox "The workbook opened, but one or more bank " & _
               "details could not be extracted." & _
               vbCrLf & vbCrLf & _
               "Check the Immediate Window.", _
               vbExclamation, "Extraction Incomplete"

    Else

        MsgBox "Bank details extracted successfully!" & _
               vbCrLf & vbCrLf & _
               "Sort Code: " & sortCode & _
               vbCrLf & _
               "Account Number: " & accountNumber, _
               vbInformation, "Extraction Successful"

    End If

CleanExit:

    On Error Resume Next

    If Not wb Is Nothing Then wb.Close False

    If Not xl Is Nothing Then xl.Quit

    If Not rs Is Nothing Then rs.Close

    Set foundCell = Nothing
    Set ws = Nothing
    Set wb = Nothing
    Set xl = Nothing
    Set rs = Nothing
    Set db = Nothing

    Exit Sub

ErrorHandler:

    Debug.Print "ERROR " & Err.Number & _
                ": " & Err.description

    MsgBox "Bank details extraction failed." & _
           vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & _
           Err.description, _
           vbCritical, "Extraction Error"

    Resume CleanExit

End Sub


Public Function SUPP_NormaliseSortCode(ByVal sortCode As String) As String

    sortCode = Trim$(sortCode)

    sortCode = Replace(sortCode, "-", "")
    sortCode = Replace(sortCode, " ", "")
    sortCode = Replace(sortCode, vbTab, "")

    SUPP_NormaliseSortCode = sortCode

End Function



Public Sub SUPP_TestExtractBankDetailsPDF()

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset

    Dim wdApp As Object
    Dim wdDoc As Object

    Dim requestRef As String
    Dim fileURL As String
    Dim Filename As String
    Dim pdfText As String
    Dim stage As String

    Dim sortCode As String
    Dim accountNumber As String

    Dim errorNumber As Long
    Dim errorDescription As String

    requestRef = "SUPM-AMD-01551"

    Debug.Print String(70, "-")
    Debug.Print "SUPPLIER BANK PDF EXTRACTION"
    Debug.Print "Request: " & requestRef
    Debug.Print String(70, "-")

    '--------------------------------------------------
    '1. Find the Bank Details PDF in SharePoint
    '--------------------------------------------------

    stage = "Finding Bank Details PDF"

    Set db = CurrentDb

Set rs = db.OpenRecordset( _
    "SELECT [Name], [Encoded Absolute URL] " & _
    "FROM [RequestFolders] " & _
    "WHERE [Path] LIKE '*" & _
    Replace(requestRef, "'", "''") & "*' " & _
    "AND [File Type] = 'pdf' " & _
    "AND (" & _
    "[Name] LIKE '*Bank Details*' " & _
    "OR [Name] LIKE '*Change of Bank*'" & _
    ")", _
    dbOpenSnapshot)

    If rs.EOF Then

        MsgBox "No Bank Details PDF was found for " & _
               requestRef, _
               vbExclamation, "Bank PDF"

        GoTo CleanExit

    End If

    Filename = Nz(rs.fields("Name").value, "")
    fileURL = Nz(rs.fields("Encoded Absolute URL").value, "")

    rs.MoveNext

    If Not rs.EOF Then

        MsgBox "More than one Bank Details PDF was found." & _
               vbCrLf & vbCrLf & _
               "Manual intervention needed. " & _
               "The system will not choose a document automatically.", _
               vbExclamation, "Multiple Bank PDFs"

        GoTo CleanExit

    End If

    rs.Close
    Set rs = Nothing

    If Len(fileURL) = 0 Then
        Err.Raise vbObjectError + 1001, , _
                  "The PDF URL was empty."
    End If

    Debug.Print "PDF: " & Filename
    Debug.Print "URL: " & fileURL

    '--------------------------------------------------
    '2. Open PDF through Microsoft Word
    '--------------------------------------------------

    stage = "Opening PDF through Microsoft Word"

    Set wdApp = CreateObject("Word.Application")


wdApp.Visible = False
wdApp.DisplayAlerts = 0
wdApp.Options.ConfirmConversions = False
wdApp.Options.SaveNormalPrompt = False
wdApp.Options.SavePropertiesPrompt = False

    'Word opens and converts the PDF into a document.
    'The original PDF is not modified.

stage = "Opening PDF through Microsoft Word"

Debug.Print "Starting Word PDF conversion..."
Debug.Print "Opening: " & fileURL

Set wdDoc = wdApp.Documents.Open( _
    fileURL, _
    False, _
    True, _
    False)

Debug.Print "PDF opened successfully in Word."

    '--------------------------------------------------
    '3. Extract available text
    '--------------------------------------------------

    stage = "Extracting PDF text"

    pdfText = wdDoc.Content.Text

    Debug.Print "Extracted text length: " & Len(pdfText)

    '--------------------------------------------------
    '4. Extract Sort Code and Account Number
    '--------------------------------------------------

    stage = "Finding bank details in extracted text"

    sortCode = SUPP_PDF_FindBankValue( _
        pdfText, "SORT", 6)

    accountNumber = SUPP_PDF_FindBankValue( _
        pdfText, "ACCOUNT", 8)

    'Format sort code for AX.
    If Len(sortCode) = 6 Then
        sortCode = SUPP_NormaliseSortCode(sortCode)
    End If

    Debug.Print String(70, "-")
    Debug.Print "EXTRACTION RESULTS"
    Debug.Print "Sort Code: " & _
                IIf(Len(sortCode) = 0, _
                    "MANUAL INTERVENTION NEEDED", sortCode)

    Debug.Print "Account Number: " & _
                IIf(Len(accountNumber) = 0, _
                    "MANUAL INTERVENTION NEEDED", accountNumber)

    '--------------------------------------------------
    '5. Determine extraction status
    '--------------------------------------------------

    If Len(sortCode) = 6 And _
       Len(accountNumber) = 8 Then

        Debug.Print "STATUS: AUTOMATIC EXTRACTION SUCCESSFUL"

        MsgBox "Bank details extracted successfully!" & _
               vbCrLf & vbCrLf & _
               "PDF: " & Filename & _
               vbCrLf & vbCrLf & _
               "Sort Code: " & sortCode & _
               vbCrLf & _
               "Account Number: " & accountNumber, _
               vbInformation, "PDF Extraction"

    Else

        Debug.Print "STATUS: MANUAL INTERVENTION NEEDED"

        MsgBox "The PDF was opened, but the bank details " & _
               "could not both be extracted reliably." & _
               vbCrLf & vbCrLf & _
               "Sort Code: " & _
               IIf(Len(sortCode) = 0, _
                   "Manual intervention needed", sortCode) & _
               vbCrLf & _
               "Account Number: " & _
               IIf(Len(accountNumber) = 0, _
                   "Manual intervention needed", accountNumber), _
               vbExclamation, "PDF Manual Verification"

    End If

    Debug.Print String(70, "-")

CleanExit:

    On Error Resume Next

    If Not wdDoc Is Nothing Then
        wdDoc.Close 0
    End If

    If Not wdApp Is Nothing Then
        wdApp.Quit 0
    End If

    If Not rs Is Nothing Then
        rs.Close
    End If

    Set wdDoc = Nothing
    Set wdApp = Nothing
    Set rs = Nothing
    Set db = Nothing

    Exit Sub

ErrorHandler:

    errorNumber = Err.Number
    errorDescription = Err.description

    Debug.Print "ERROR DURING: " & stage
    Debug.Print "ERROR " & errorNumber & _
                ": " & errorDescription

    MsgBox "PDF extraction encountered an error." & _
           vbCrLf & vbCrLf & _
           "Stage: " & stage & _
           vbCrLf & _
           "Error: " & errorNumber & _
           vbCrLf & _
           errorDescription & _
           vbCrLf & vbCrLf & _
           "Manual intervention may be required.", _
           vbExclamation, "PDF Extraction"

    Resume CleanExit

End Sub


Private Function SUPP_PDF_FindBankValue( _
    ByVal pdfText As String, _
    ByVal fieldType As String, _
    ByVal expectedDigits As Long) As String

    Dim lines() As String
    Dim lineText As String
    Dim upperLine As String
    Dim candidate As String
    Dim digits As String
    Dim labelPosition As Long
    Dim labelLength As Long
    Dim i As Long
    Dim label As Variant

    SUPP_PDF_FindBankValue = vbNullString

    'Convert Word paragraph and table breaks into searchable lines.
    pdfText = Replace(pdfText, Chr$(13), vbLf)
    pdfText = Replace(pdfText, Chr$(11), vbLf)
    pdfText = Replace(pdfText, Chr$(12), vbLf)
    pdfText = Replace(pdfText, Chr$(7), vbLf)
    pdfText = Replace(pdfText, ChrW(160), " ")

    lines = Split(pdfText, vbLf)

    For i = LBound(lines) To UBound(lines)

        lineText = Trim$(lines(i))
        upperLine = UCase$(lineText)
        upperLine = Replace(upperLine, "-", " ")

        labelPosition = 0
        labelLength = 0

        If UCase$(fieldType) = "SORT" Then

            For Each label In Array("SORT CODE", "SORTCODE", "SORTING CODE")
                labelPosition = InStr(1, upperLine, CStr(label), vbTextCompare)
                If labelPosition > 0 Then
                    labelLength = Len(CStr(label))
                    Exit For
                End If
            Next label

        ElseIf UCase$(fieldType) = "ACCOUNT" Then

            For Each label In Array( _
                "ACCOUNT NUMBER", "ACCOUNT NO", "ACCOUNT NR", _
                "ACCOUNT #", "A/C NUMBER", "A/C NO", "A/C NR")

                labelPosition = InStr(1, upperLine, CStr(label), vbTextCompare)
                If labelPosition > 0 Then
                    labelLength = Len(CStr(label))
                    Exit For
                End If
            Next label

        End If

        If labelPosition > 0 Then

            candidate = Mid$(lineText, labelPosition + labelLength)
            digits = SUPP_PDF_DigitsOnly(candidate)

            If Len(digits) = expectedDigits Then
                SUPP_PDF_FindBankValue = digits
                Exit Function
            End If

            If Len(digits) = 0 And i < UBound(lines) Then
                candidate = Trim$(lines(i + 1))
                digits = SUPP_PDF_DigitsOnly(candidate)

                If Len(digits) = expectedDigits Then
                    SUPP_PDF_FindBankValue = digits
                    Exit Function
                End If
            End If

        End If

    Next i

End Function


Private Function SUPP_PDF_DigitsOnly( _
    ByVal value As String) As String

    Dim i As Long
    Dim character As String
    Dim result As String

    result = vbNullString

    For i = 1 To Len(value)

        character = Mid$(value, i, 1)

        If character >= "0" And character <= "9" Then
            result = result & character
        End If

    Next i

    SUPP_PDF_DigitsOnly = result

End Function




'============================================================
' PRODUCTION FUNCTION: EXTRACT BANK DETAILS FROM SUPPLIER XLSX
'============================================================
Public Function SUPP_ExtractExcelBankDetails( _
    ByVal requestRef As String, _
    ByRef sortCode As String, _
    ByRef accountNumber As String, _
    ByRef workbookURL As String, _
    ByRef workbookName As String, _
    ByRef resultDetails As String) As Boolean

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim xl As Object
    Dim wb As Object
    Dim ws As Object
    Dim foundCell As Object

    Dim sql As String
    Dim candidateCount As Long
    Dim candidateName As String
    Dim candidateURL As String
    Dim rawValue As String
    Dim fallbackUsed As Boolean

    sortCode = vbNullString
    accountNumber = vbNullString
    workbookURL = vbNullString
    workbookName = vbNullString
    resultDetails = vbNullString
    SUPP_ExtractExcelBankDetails = False

    Set db = CurrentDb

    '--------------------------------------------------------
    '1. Find the External Supplier Form using existing logic.
    '--------------------------------------------------------

    sql = "SELECT [Name], [Encoded Absolute URL] " & _
          "FROM [RequestFolders] " & _
          "WHERE [Path] LIKE '*" & _
          Replace(requestRef, "'", "''") & "*'"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    candidateCount = 0

    Do While Not rs.EOF

        candidateName = CStr(Nz(rs.fields("Name").value, vbNullString))

        If InStr(candidateName, "#") > 0 Then
            candidateName = Left$(candidateName, InStr(candidateName, "#") - 1)
        End If

        candidateName = Trim$(candidateName)

        candidateURL = Trim$(CStr(Nz( _
            rs.fields("Encoded Absolute URL").value, vbNullString)))

        If LCase$(Right$(candidateName, 5)) = ".xlsx" And _
           InStr(1, candidateName, "External Supplier Form", vbTextCompare) > 0 Then

            candidateCount = candidateCount + 1
            workbookName = candidateName
            workbookURL = candidateURL

        End If

        rs.MoveNext

    Loop

    '--------------------------------------------------------
    '2. Handle the normal filename-based search.
    '--------------------------------------------------------

    If candidateCount > 1 Then

        resultDetails = _
            "More than one External Supplier Form was found. " & _
            "No workbook was selected."

        workbookURL = vbNullString
        workbookName = vbNullString

        GoTo CleanExit

    ElseIf candidateCount = 0 Then

        'No correctly named form was found.
        'Activate the template-position fallback.

        fallbackUsed = True

        workbookName = vbNullString
        workbookURL = vbNullString

    End If

    rs.Close
    Set rs = Nothing

    '--------------------------------------------------------
    '3. Start Excel.
    '--------------------------------------------------------

    Set xl = CreateObject("Excel.Application")

    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False

    '--------------------------------------------------------
    '4. Normal filename-based extraction.
    '--------------------------------------------------------

    If Not fallbackUsed Then

        If Len(workbookURL) = 0 Then
            resultDetails = "The External Supplier Form URL is blank."
            GoTo CleanExit
        End If

        Set wb = xl.Workbooks.Open(workbookURL, 0, True, , , , True)

        For Each ws In wb.Worksheets

            Set foundCell = Nothing

            Set foundCell = ws.UsedRange.Find( _
                What:="Sort Code", LookIn:=-4163, LookAt:=2, _
                SearchOrder:=1, SearchDirection:=1, MatchCase:=False)

            If Not foundCell Is Nothing Then

                rawValue = CStr(foundCell.Offset(0, 1).Text)

                If Len(SUPP_NormaliseBankValue(rawValue)) = 6 Then
                    sortCode = SUPP_NormaliseBankValue(rawValue)
                Else
                    sortCode = SUPP_NormaliseBankValue( _
                        foundCell.Offset(0, 1).Value2)
                End If

            End If

            Set foundCell = Nothing

            Set foundCell = ws.UsedRange.Find( _
                What:="Account Number", LookIn:=-4163, LookAt:=2, _
                SearchOrder:=1, SearchDirection:=1, MatchCase:=False)

            If Not foundCell Is Nothing Then

                rawValue = CStr(foundCell.Offset(0, 1).Text)

                If Len(SUPP_NormaliseBankValue(rawValue)) = 8 Then
                    accountNumber = SUPP_NormaliseBankValue(rawValue)
                Else
                    accountNumber = SUPP_NormaliseBankValue( _
                        foundCell.Offset(0, 1).Value2)
                End If

            End If

            If Len(sortCode) = 6 And Len(accountNumber) = 8 Then
                Exit For
            End If

        Next ws

        wb.Close False
        Set wb = Nothing

        If Len(sortCode) = 6 And Len(accountNumber) = 8 Then

            resultDetails = _
                "Both bank details were extracted from the External Supplier Form."

            SUPP_ExtractExcelBankDetails = True

        Else

            resultDetails = _
                "The External Supplier Form opened, but one or both bank details could not be extracted."

        End If

        GoTo CleanExit

    End If

    '--------------------------------------------------------
    '5. FALLBACK: Search every XLSX in the request folder.
    '--------------------------------------------------------

    Debug.Print "External Supplier Form not found by filename."
    Debug.Print "Starting fallback Excel workbook search."

    sql = "SELECT [Name], [Encoded Absolute URL] " & _
          "FROM [RequestFolders] " & _
          "WHERE [Path] LIKE '*" & _
          Replace(requestRef, "'", "''") & "*'"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    Do While Not rs.EOF

        candidateName = CStr(Nz(rs.fields("Name").value, vbNullString))

        If InStr(candidateName, "#") > 0 Then
            candidateName = Left$(candidateName, InStr(candidateName, "#") - 1)
        End If

        candidateName = Trim$(candidateName)

        candidateURL = Trim$(CStr(Nz( _
            rs.fields("Encoded Absolute URL").value, vbNullString)))

        If LCase$(Right$(candidateName, 5)) = ".xlsx" And _
           Len(candidateURL) > 0 Then

            Debug.Print "Fallback candidate: " & candidateName

            Set wb = Nothing

            On Error Resume Next
            Set wb = xl.Workbooks.Open( _
                candidateURL, 0, True, , , , True)
            On Error GoTo ErrorHandler

            If Not wb Is Nothing Then

                For Each ws In wb.Worksheets

                    Debug.Print "Checking template: " & _
                                candidateName & " / " & ws.name

                    'B27 must contain the Sort Code template label.
                    'C27 contains the actual sort code.
                    'B28 must contain the Account Number template label.
                    'C28 contains the actual account number.

                    If InStr(1, CStr(Nz(ws.Range("B27").value, "")), _
                             "Sort Code", vbTextCompare) > 0 And _
                       InStr(1, CStr(Nz(ws.Range("B28").value, "")), _
                             "Account Number", vbTextCompare) > 0 Then

                        sortCode = SUPP_NormaliseBankValue( _
                            CStr(ws.Range("C27").Text))

                        accountNumber = SUPP_NormaliseBankValue( _
                            CStr(ws.Range("C28").Text))

                        If Len(sortCode) = 6 And _
                           Len(accountNumber) = 8 Then

                            workbookName = candidateName
                            workbookURL = candidateURL

                            resultDetails = _
                                "Both bank details were extracted using the " & _
                                "fixed-position template fallback." & _
                                vbCrLf & _
                                "Workbook: " & candidateName & _
                                vbCrLf & _
                                "Worksheet: " & ws.name

                            SUPP_ExtractExcelBankDetails = True

                            Exit For

                        Else

                            Debug.Print _
                                "Template labels matched, but bank values were invalid."

                        End If

                    End If

                Next ws

                wb.Close False
                Set wb = Nothing

                If SUPP_ExtractExcelBankDetails Then Exit Do

            End If

        End If

        rs.MoveNext

    Loop

    If Not SUPP_ExtractExcelBankDetails Then

        resultDetails = _
            "No External Supplier Form was found by filename, and no " & _
            "Excel workbook contained the expected bank details template " & _
            "in cells B27, C27, B28 and C28."

    End If

CleanExit:

    On Error Resume Next

    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
    If Not rs Is Nothing Then rs.Close

    Set foundCell = Nothing
    Set ws = Nothing
    Set wb = Nothing
    Set xl = Nothing
    Set rs = Nothing
    Set db = Nothing

    Exit Function

ErrorHandler:

    resultDetails = _
        "Excel extraction error " & Err.Number & ": " & Err.description

    SUPP_ExtractExcelBankDetails = False

    Resume CleanExit

End Function

'============================================================
' PRODUCTION FUNCTION: EXTRACT BANK DETAILS FROM BANK PDF
'============================================================

Public Function SUPP_ExtractPDFBankDetails( _
    ByVal requestRef As String, _
    ByRef sortCode As String, _
    ByRef accountNumber As String, _
    ByRef pdfURL As String, _
    ByRef pdfName As String, _
    ByRef resultDetails As String) As Boolean

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim wdApp As Object
    Dim wdDoc As Object
    Dim sql As String'============================================================
' PRODUCTION FUNCTION: EXTRACT BANK DETAILS FROM BANK PDF
'============================================================

Public Function SUPP_ExtractPDFBankDetails( _
    ByVal requestRef As String, _
    ByRef sortCode As String, _
    ByRef accountNumber As String, _
    ByRef pdfURL As String, _
    ByRef pdfName As String, _
    ByRef resultDetails As String) As Boolean

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim wdApp As Object
    Dim wdDoc As Object

    Dim sql As String
    Dim pdfText As String
    Dim stage As String
    Dim namedFileCount As Long
    Dim fallbackMatchCount As Long
    Dim candidateName As String
    Dim candidateURL As String
    Dim candidateSortCode As String
    Dim candidateAccountNumber As String
    Dim matchingFiles As String
    Dim skippedFiles As String
    Dim openError As String

    sortCode = vbNullString
    accountNumber = vbNullString
    pdfURL = vbNullString
    pdfName = vbNullString
    resultDetails = vbNullString
    SUPP_ExtractPDFBankDetails = False

    Set db = CurrentDb

    '--------------------------------------------------------
    '1. FIRST PASS: Use the existing filename-based rules.
    '--------------------------------------------------------

    stage = "Finding PDFs using the existing bank filename rules"

    sql = "SELECT [Name], [Encoded Absolute URL] " & _
          "FROM [RequestFolders] " & _
          "WHERE [Path] LIKE '*" & _
          Replace(requestRef, "'", "''") & "*' " & _
          "AND LCase([File Type]) = 'pdf' " & _
          "AND (" & _
          "LCase([Name]) LIKE '*bank details*' " & _
          "OR LCase([Name]) LIKE '*bank letterhead*' " & _
          "OR LCase([Name]) LIKE '*bank*' " & _
          "OR LCase([Name]) LIKE '*change of bank*'" & _
          ")"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    Do While Not rs.EOF
        namedFileCount = namedFileCount + 1
        rs.MoveNext
    Loop

    If namedFileCount > 1 Then

        rs.MoveFirst

        Do While Not rs.EOF
            matchingFiles = matchingFiles & _
                CStr(Nz(rs.Fields("Name").Value, "")) & vbCrLf
            rs.MoveNext
        Loop

        resultDetails = _
            "Multiple PDFs matched the existing bank filename rules." & _
            vbCrLf & vbCrLf & _
            "Manual selection is required. The broader search was not started." & _
            vbCrLf & vbCrLf & matchingFiles

        GoTo CleanExit

    ElseIf namedFileCount = 1 Then

        'Exactly one PDF matched the existing naming rules.
        'Use it as before. Do not run the fallback if extraction fails.
        rs.MoveFirst

        candidateName = CStr(Nz(rs.Fields("Name").Value, ""))
        candidateURL = CStr(Nz(rs.Fields("Encoded Absolute URL").Value, ""))

        rs.Close
        Set rs = Nothing

        If Len(candidateURL) = 0 Then
            resultDetails = "The named bank PDF was found, but its URL is blank."
            GoTo CleanExit
        End If

        stage = "Starting Microsoft Word for the named PDF"
        Set wdApp = CreateObject("Word.Application")

        wdApp.Visible = False
        wdApp.DisplayAlerts = 0
        wdApp.Options.ConfirmConversions = False
        wdApp.Options.SaveNormalPrompt = False
        wdApp.Options.SavePropertiesPrompt = False

        stage = "Opening the named bank PDF"
        Set wdDoc = wdApp.Documents.Open(candidateURL, False, True, False)

        stage = "Reading the named bank PDF"
        pdfText = wdDoc.Content.Text

        stage = "Extracting bank details from the named PDF"
        sortCode = SUPP_PDF_FindBankValue(pdfText, "SORT", 6)
        accountNumber = SUPP_PDF_FindBankValue(pdfText, "ACCOUNT", 8)

        sortCode = SUPP_NormaliseBankValue(sortCode)
        accountNumber = SUPP_NormaliseBankValue(accountNumber)

        pdfName = candidateName
        pdfURL = candidateURL

        If Len(sortCode) = 6 And Len(accountNumber) = 8 Then
            resultDetails = _
                "Both bank details were extracted from the PDF matching the existing filename rules."
            SUPP_ExtractPDFBankDetails = True
        Else
            resultDetails = _
                "A PDF matched the existing filename rules and was opened, " & _
                "but one or both bank details could not be extracted. " & _
                "The broader search was not started because a named PDF was found."
        End If

        GoTo CleanExit

    End If

    '--------------------------------------------------------
    '2. FALLBACK: No filename matches, so inspect every PDF.
    '--------------------------------------------------------

    rs.Close
    Set rs = Nothing

    stage = "Finding all PDFs for the fallback content search"

    sql = "SELECT [Name], [Encoded Absolute URL] " & _
          "FROM [RequestFolders] " & _
          "WHERE [Path] LIKE '*" & _
          Replace(requestRef, "'", "''") & "*' " & _
          "AND LCase([File Type]) = 'pdf'"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    If rs.EOF Then
        resultDetails = _
            "No PDFs were found in the supplier request folder. " & _
            "The existing filename search and broader PDF search both returned no documents."
        GoTo CleanExit
    End If

    stage = "Starting Microsoft Word for the fallback PDF search"
    Set wdApp = CreateObject("Word.Application")

    wdApp.Visible = False
    wdApp.DisplayAlerts = 0
    wdApp.Options.ConfirmConversions = False
    wdApp.Options.SaveNormalPrompt = False
    wdApp.Options.SavePropertiesPrompt = False

    Do While Not rs.EOF

        candidateName = CStr(Nz(rs.Fields("Name").Value, ""))
        candidateURL = CStr(Nz(rs.Fields("Encoded Absolute URL").Value, ""))

        If Len(candidateURL) > 0 Then

            Set wdDoc = Nothing
            pdfText = vbNullString
            openError = vbNullString

            'A single unreadable or protected PDF must not stop the
            'remaining documents from being checked.
            Err.Clear
            On Error Resume Next
            Set wdDoc = wdApp.Documents.Open(candidateURL, False, True, False)

            If Err.Number <> 0 Then
                openError = "Could not open: " & Err.Description
                Err.Clear
            End If
            On Error GoTo ErrorHandler

            If Not wdDoc Is Nothing Then

                Err.Clear
                On Error Resume Next
                pdfText = wdDoc.Content.Text

                If Err.Number <> 0 Then
                    openError = "Could not read text: " & Err.Description
                    Err.Clear
                End If

                wdDoc.Close 0
                Set wdDoc = Nothing
                On Error GoTo ErrorHandler

                If Len(pdfText) > 0 Then

                    candidateSortCode = _
                        SUPP_PDF_FindBankValue(pdfText, "SORT", 6)

                    candidateAccountNumber = _
                        SUPP_PDF_FindBankValue(pdfText, "ACCOUNT", 8)

                    candidateSortCode = _
                        SUPP_NormaliseBankValue(candidateSortCode)

                    candidateAccountNumber = _
                        SUPP_NormaliseBankValue(candidateAccountNumber)

                    'A document is a match only when BOTH values
                    'are present and have the expected digit lengths.
                    If Len(candidateSortCode) = 6 And _
                       Len(candidateAccountNumber) = 8 Then

                        fallbackMatchCount = fallbackMatchCount + 1

                        matchingFiles = matchingFiles & _
                            candidateName & vbCrLf

                        If fallbackMatchCount = 1 Then
                            sortCode = candidateSortCode
                            accountNumber = candidateAccountNumber
                            pdfName = candidateName
                            pdfURL = candidateURL
                        End If

                    Else
                        skippedFiles = skippedFiles & _
                            candidateName & " (no complete valid pair of bank details)" & _
                            vbCrLf
                    End If

                Else
                    skippedFiles = skippedFiles & _
                        candidateName & " (" & _
                        IIf(Len(openError) > 0, openError, "no readable text") & _
                        ")" & vbCrLf
                End If

            Else
                skippedFiles = skippedFiles & _
                    candidateName & " (" & _
                    IIf(Len(openError) > 0, openError, "could not be opened") & _
                    ")" & vbCrLf
            End If

        Else
            skippedFiles = skippedFiles & _
                candidateName & " (blank file URL)" & vbCrLf
        End If

        rs.MoveNext

    Loop

    '--------------------------------------------------------
    '3. Decide based on the number of content matches.
    '--------------------------------------------------------

    If fallbackMatchCount = 1 Then

        resultDetails = _
            "No PDFs matched the existing filename rules." & vbCrLf & _
            "The broader search found exactly one PDF containing both a valid " & _
            "sort code and account number." & vbCrLf & _
            "Selected PDF: " & pdfName

        SUPP_ExtractPDFBankDetails = True

    ElseIf fallbackMatchCount > 1 Then

        sortCode = vbNullString
        accountNumber = vbNullString
        pdfURL = vbNullString
        pdfName = vbNullString

        resultDetails = _
            "No PDFs matched the existing filename rules." & vbCrLf & _
            "The broader search found multiple PDFs containing both a valid " & _
            "sort code and account number." & vbCrLf & _
            "Manual selection is required. No document was selected." & _
            vbCrLf & vbCrLf & matchingFiles

    Else

        resultDetails = _
            "No PDFs matched the existing filename rules, and the broader " & _
            "search did not find a PDF containing both a valid sort code " & _
            "and account number."

        If Len(skippedFiles) > 0 Then
            resultDetails = resultDetails & _
                vbCrLf & vbCrLf & "Documents checked:" & vbCrLf & skippedFiles
        End If

    End If

CleanExit:

    On Error Resume Next

    If Not wdDoc Is Nothing Then wdDoc.Close 0
    If Not wdApp Is Nothing Then wdApp.Quit 0
    If Not rs Is Nothing Then rs.Close

    Set wdDoc = Nothing
    Set wdApp = Nothing
    Set rs = Nothing
    Set db = Nothing

    Exit Function

ErrorHandler:

    resultDetails = _
        "PDF extraction failed while " & stage & _
        ". Error " & Err.Number & ": " & Err.Description

    SUPP_ExtractPDFBankDetails = False

    Resume CleanExit

End Function
