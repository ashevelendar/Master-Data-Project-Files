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
        "AND [URL Path] LIKE '*External Supplier Form*'", _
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
    "SELECT [URL Path], [Encoded Absolute URL] " & _
    "FROM [RequestFolders] " & _
    "WHERE [Path] LIKE '*" & _
    Replace(requestRef, "'", "''") & "*' " & _
    "AND [File Type] = 'pdf' " & _
    "AND (" & _
    "[URL Path] LIKE '*Bank Details*' " & _
    "OR [URL Path] LIKE '*Change of Bank*'" & _
    ")", _
    dbOpenSnapshot)

    If rs.EOF Then

        MsgBox "No Bank Details PDF was found for " & _
               requestRef, _
               vbExclamation, "Bank PDF"

        GoTo CleanExit

    End If

    Filename = SUPP_FileNameFromURLPath(Nz(rs.Fields("URL Path").Value, ""))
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

    SUPP_PDF_FindBankValue = vbNullString

    'Convert Word paragraph breaks into line breaks.
    pdfText = Replace(pdfText, Chr$(13), vbLf)
    pdfText = Replace(pdfText, Chr$(11), vbLf)
    pdfText = Replace(pdfText, Chr$(12), vbLf)
    pdfText = Replace(pdfText, Chr$(7), " ")

    pdfText = Replace(pdfText, ChrW(160), " ")

    lines = Split(pdfText, vbLf)

    For i = LBound(lines) To UBound(lines)

        lineText = Trim$(lines(i))
        upperLine = UCase$(lineText)

        labelPosition = 0
        labelLength = 0

        '----------------------------------------------
        'Find the appropriate label.
        '----------------------------------------------

        If UCase$(fieldType) = "SORT" Then

            labelPosition = InStr(1, upperLine, _
                                  "SORT CODE", vbTextCompare)

            If labelPosition > 0 Then
                labelLength = Len("SORT CODE")
            Else

                labelPosition = InStr(1, upperLine, _
                                      "SORTCODE", vbTextCompare)

                If labelPosition > 0 Then
                    labelLength = Len("SORTCODE")
                End If

            End If

        ElseIf UCase$(fieldType) = "ACCOUNT" Then

            labelPosition = InStr(1, upperLine, _
                                  "ACCOUNT NUMBER", vbTextCompare)

            If labelPosition > 0 Then

                labelLength = Len("ACCOUNT NUMBER")

            Else

                labelPosition = InStr(1, upperLine, _
                                      "ACCOUNT NO", vbTextCompare)

                If labelPosition > 0 Then
                    labelLength = Len("ACCOUNT NO")
                End If

            End If

        End If

        If labelPosition > 0 Then

            'Get the text after the label.
            candidate = Mid$(lineText, _
                             labelPosition + labelLength)

            digits = SUPP_PDF_DigitsOnly(candidate)

            If Len(digits) = expectedDigits Then

                SUPP_PDF_FindBankValue = digits
                Exit Function

            End If

            'Some PDFs place the value on the next line.
            If Len(digits) = 0 And _
               i < UBound(lines) Then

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




'Return the filename portion of the SharePoint URL Path.
'The linked SharePoint table's [Name] field is blank, but [URL Path]
'contains the full library-relative path including the filename.
Private Function SUPP_FileNameFromURLPath(ByVal urlPath As String) As String

    Dim separatorPosition As Long

    urlPath = Trim$(urlPath)
    separatorPosition = InStrRev(urlPath, "/")

    If separatorPosition > 0 Then
        SUPP_FileNameFromURLPath = Mid$(urlPath, separatorPosition + 1)
    Else
        SUPP_FileNameFromURLPath = urlPath
    End If

End Function


'============================================================
' DIAGNOSTIC: LIST SHAREPOINT FILES FOR ONE REQUEST
'
' Run SUPP_DiagnoseExternalSupplierForm and enter the request
' reference. Results are written to the Immediate Window.
' This routine does not open or modify any SharePoint files.
'============================================================
Public Sub SUPP_DiagnoseExternalSupplierForm()

    On Error GoTo ErrorHandler

    Dim requestRef As String
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sql As String
    Dim rowCount As Long

    requestRef = Trim$(InputBox( _
        "Enter the supplier request reference:", _
        "External Supplier Form Diagnostics", _
        "SUPM-NEW-01690"))

    If Len(requestRef) = 0 Then Exit Sub

    sql = "SELECT [ID], [Name], [Title], [Description], " & _
          "[Content Type], [File Size], [File Type], " & _
          "[URL Path], [Path], [Item Type], [Encoded Absolute URL] " & _
          "FROM [RequestFolders] " & _
          "WHERE [Path] LIKE '*" & _
          Replace(requestRef, "'", "''") & "*'"

    Debug.Print String(90, "=")
    Debug.Print "EXTERNAL SUPPLIER FORM SHAREPOINT DIAGNOSTICS"
    Debug.Print "Request reference: [" & requestRef & "]"
    Debug.Print "SQL: " & sql
    Debug.Print String(90, "=")

    Set db = CurrentDb
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    Do While Not rs.EOF

        rowCount = rowCount + 1

        Debug.Print "ROW " & rowCount
        Debug.Print "  ID: [" & Nz(rs.Fields("ID").Value, "") & "]"
        Debug.Print "  Name: [" & Nz(rs.Fields("Name").Value, "") & "]"
        Debug.Print "  Title: [" & Nz(rs.Fields("Title").Value, "") & "]"
        Debug.Print "  Description: [" & Nz(rs.Fields("Description").Value, "") & "]"
        Debug.Print "  Content Type: [" & Nz(rs.Fields("Content Type").Value, "") & "]"
        Debug.Print "  File Size: [" & Nz(rs.Fields("File Size").Value, "") & "]"
        Debug.Print "  File Type: [" & Nz(rs.Fields("File Type").Value, "") & "]"
        Debug.Print "  URL Path: [" & Nz(rs.Fields("URL Path").Value, "") & "]"
        Debug.Print "  Path: [" & Nz(rs.Fields("Path").Value, "") & "]"
        Debug.Print "  Item Type: [" & Nz(rs.Fields("Item Type").Value, "") & "]"
        Debug.Print "  Encoded Absolute URL: [" & Nz(rs.Fields("Encoded Absolute URL").Value, "") & "]"
        Debug.Print String(90, "-")

        rs.MoveNext
    Loop

    Debug.Print "TOTAL ROWS MATCHING REQUEST PATH: " & rowCount

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Sub

ErrorHandler:
    Debug.Print "DIAGNOSTIC ERROR " & Err.Number & ": " & Err.Description
    MsgBox "The SharePoint diagnostic could not complete." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "Check the Immediate Window (Ctrl+G).", _
           vbExclamation, "External Supplier Form Diagnostics"
    Resume CleanExit

End Sub


'Return the SharePoint folder URL for a supplier request.
'The RequestFolders linked table exposes the file URL, so the final
'filename segment is removed to obtain the parent request folder.
Public Function SUPP_GetRequestFolderURL(ByVal requestRef As String) As String

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sql As String
    Dim fileURL As String
    Dim folderURL As String
    Dim lastSlash As Long
    Dim queryPosition As Long

    requestRef = Trim$(requestRef)
    If Len(requestRef) = 0 Then Exit Function

    Set db = CurrentDb

    sql = "SELECT TOP 1 [Encoded Absolute URL] " & _
          "FROM [RequestFolders] " & _
          "WHERE [Path] LIKE '*" & _
          Replace(requestRef, "'", "''") & "*' " & _
          "AND [Encoded Absolute URL] IS NOT NULL " & _
          "AND [Encoded Absolute URL] <> ''"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    If rs.EOF Then GoTo CleanExit

    fileURL = Trim$(CStr(Nz(rs.Fields("Encoded Absolute URL").Value, vbNullString)))

    queryPosition = InStr(1, fileURL, "?", vbBinaryCompare)
    If queryPosition > 0 Then
        fileURL = Left$(fileURL, queryPosition - 1)
    End If

    lastSlash = InStrRev(fileURL, "/")

    If lastSlash > 0 Then
        folderURL = Left$(fileURL, lastSlash - 1)
    End If

    SUPP_GetRequestFolderURL = folderURL

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function

ErrorHandler:
    Debug.Print "Request folder URL lookup error " & Err.Number & _
                ": " & Err.Description
    SUPP_GetRequestFolderURL = vbNullString
    Resume CleanExit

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

    sql = "SELECT [URL Path], [Encoded Absolute URL] " & _
          "FROM [RequestFolders] " & _
          "WHERE [Path] LIKE '*" & _
          Replace(requestRef, "'", "''") & "*'"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    candidateCount = 0

    Do While Not rs.EOF

        candidateName = SUPP_FileNameFromURLPath(Nz(rs.Fields("URL Path").Value, vbNullString))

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

    sql = "SELECT [URL Path], [Encoded Absolute URL] " & _
          "FROM [RequestFolders] " & _
          "WHERE [Path] LIKE '*" & _
          Replace(requestRef, "'", "''") & "*'"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    Do While Not rs.EOF

        candidateName = SUPP_FileNameFromURLPath(Nz(rs.Fields("URL Path").Value, vbNullString))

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
    Dim sql As String
    Dim pdfText As String
    Dim stage As String
    Dim fileCount As Long
    Dim matchedFiles As String

    sortCode = vbNullString
    accountNumber = vbNullString
    pdfURL = vbNullString
    pdfName = vbNullString
    resultDetails = vbNullString
    SUPP_ExtractPDFBankDetails = False

    stage = "Finding bank PDFs"
    Set db = CurrentDb

    sql = "SELECT [URL Path], [Encoded Absolute URL] " & _
          "FROM [RequestFolders] " & _
          "WHERE [Path] LIKE '*" & _
          Replace(requestRef, "'", "''") & "*' " & _
          "AND LCase([File Type]) = 'pdf' " & _
          "AND (" & _
          "[URL Path] LIKE '*bank details*' " & _
          "OR [URL Path] LIKE '*bank letterhead*' " & _
          "OR [URL Path] LIKE '*bank*' " & _
          "OR [URL Path] LIKE '*change of bank*'" & _
          ")"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    If rs.EOF Then
        resultDetails = "No matching bank PDF was found in the request folder."
        GoTo CleanExit
    End If

    'Count all matching documents.
    Do While Not rs.EOF
        fileCount = fileCount + 1

        matchedFiles = matchedFiles & _
                       SUPP_FileNameFromURLPath(Nz(rs.Fields("URL Path").Value, "")) & _
                       vbCrLf

        rs.MoveNext
    Loop

    If fileCount > 1 Then
        resultDetails = _
            "Multiple possible bank PDFs were found." & _
            vbCrLf & vbCrLf & _
            "Manual selection is required." & _
            vbCrLf & vbCrLf & _
            matchedFiles

        GoTo CleanExit
    End If

    'Only one matching PDF exists.
    rs.MoveFirst

    pdfName = SUPP_FileNameFromURLPath(Nz(rs.Fields("URL Path").Value, ""))
    pdfURL = CStr(Nz(rs.fields("Encoded Absolute URL").value, ""))

    rs.Close
    Set rs = Nothing

    If Len(pdfURL) = 0 Then
        resultDetails = "The bank PDF URL is blank."
        GoTo CleanExit
    End If

    stage = "Starting Microsoft Word"

    Set wdApp = CreateObject("Word.Application")

    wdApp.Visible = False
    wdApp.DisplayAlerts = 0
    wdApp.Options.ConfirmConversions = False
    wdApp.Options.SaveNormalPrompt = False
    wdApp.Options.SavePropertiesPrompt = False

    stage = "Opening and converting the PDF"

    Set wdDoc = wdApp.Documents.Open(pdfURL, False, True, False)

    stage = "Reading converted PDF text"

    pdfText = wdDoc.Content.Text

    stage = "Extracting sort code and account number"

    sortCode = SUPP_PDF_FindBankValue(pdfText, "SORT", 6)
    accountNumber = SUPP_PDF_FindBankValue(pdfText, "ACCOUNT", 8)

    sortCode = SUPP_NormaliseBankValue(sortCode)
    accountNumber = SUPP_NormaliseBankValue(accountNumber)

    If Len(sortCode) = 6 And Len(accountNumber) = 8 Then

        resultDetails = _
            "Both bank details were extracted from the PDF."

        SUPP_ExtractPDFBankDetails = True

    Else

        resultDetails = _
            "PDF opened, but one or both bank details could not be extracted. " & _
            "Manual intervention is needed."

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

    resultDetails = "PDF extraction failed while " & stage & _
                    ". Error " & Err.Number & ": " & Err.description

    SUPP_ExtractPDFBankDetails = False

    Resume CleanExit

End Function




