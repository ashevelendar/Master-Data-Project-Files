Attribute VB_Name = "modSUPP_BankComparison"
Option Compare Database
Option Explicit

'=========================================================
' SUPPLIER BANK COMPARISON ENGINE
'=========================================================

Public Function SUPP_NormaliseBankValue( _
    ByVal rawValue As Variant) As String

    Dim sourceText As String
    Dim result As String
    Dim i As Long
    Dim character As String

    If IsNull(rawValue) Then Exit Function

    sourceText = Trim$(CStr(rawValue))

    For i = 1 To Len(sourceText)

        character = Mid$(sourceText, i, 1)

        If character >= "0" And character <= "9" Then
            result = result & character
        End If

    Next i

    SUPP_NormaliseBankValue = result

End Function


Public Function SUPP_CompareBankValue( _
    ByVal appMainValue As Variant, _
    ByVal externalValue As Variant, _
    ByVal pdfValue As Variant, _
    ByVal expectedDigits As Long) As String

    Dim vApp As String
    Dim vExternal As String
    Dim vPDF As String

    vApp = SUPP_NormaliseBankValue(appMainValue)
    vExternal = SUPP_NormaliseBankValue(externalValue)
    vPDF = SUPP_NormaliseBankValue(pdfValue)

    'Missing or incorrectly formatted values cannot pass.
    If Len(vApp) <> expectedDigits _
        Or Len(vExternal) <> expectedDigits _
        Or Len(vPDF) <> expectedDigits Then

        SUPP_CompareBankValue = _
            "MANUAL INTERVENTION NEEDED"

        Exit Function

    End If

    'All three sources agree.
    If vApp = vExternal And vExternal = vPDF Then

        SUPP_CompareBankValue = "MATCH"

        Exit Function

    End If

    'Two sources agree, one differs.
    If vApp = vExternal _
        Or vApp = vPDF _
        Or vExternal = vPDF Then

        SUPP_CompareBankValue = "REVIEW REQUIRED"

        Exit Function

    End If

    'All three values are different.
    SUPP_CompareBankValue = "MISMATCH"

End Function


Public Function SUPP_GetBankOverallResult( _
    ByVal sortCodeResult As String, _
    ByVal accountResult As String) As String

    'A confirmed discrepancy takes priority.
    If sortCodeResult = "MISMATCH" _
        Or accountResult = "MISMATCH" Then

        SUPP_GetBankOverallResult = "FAIL"
        Exit Function

    End If

    'Missing or unreadable information.
    If sortCodeResult = "MANUAL INTERVENTION NEEDED" _
        Or accountResult = "MANUAL INTERVENTION NEEDED" Then

        SUPP_GetBankOverallResult = _
            "MANUAL INTERVENTION NEEDED"

        Exit Function

    End If

    'Two sources agree, but one differs.
    If sortCodeResult = "REVIEW REQUIRED" _
        Or accountResult = "REVIEW REQUIRED" Then

        SUPP_GetBankOverallResult = "REVIEW REQUIRED"
        Exit Function

    End If

    SUPP_GetBankOverallResult = "PASS"

End Function


'=========================================================
' RETRIEVE APPMAIN BANK DETAILS
'=========================================================


Public Function SUPP_GetAppMainBankDetails( _
    ByVal requestRef As String, _
    ByRef sortCode As String, _
    ByRef accountNumber As String) As Boolean

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sql As String

    sortCode = vbNullString
    accountNumber = vbNullString

    Set db = CurrentDb

    sql = "SELECT [NewSortCode], [CurrentSortCode], " & _
          "[NewAccountNo], [CurrentAccountNo] " & _
          "FROM [App Main] " & _
          "WHERE [Title] = '" & _
          Replace(requestRef, "'", "''") & "'"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    If rs.EOF Then

        Err.Raise vbObjectError + 1101, _
                  "SUPP_GetAppMainBankDetails", _
                  "No App Main record found for " & requestRef

    End If

    'Prefer NewSortCode, otherwise use CurrentSortCode.
    sortCode = SUPP_NormaliseBankValue( _
        rs.fields("NewSortCode").value)

    If Len(sortCode) = 0 Then
        sortCode = SUPP_NormaliseBankValue( _
            rs.fields("CurrentSortCode").value)
    End If

    'Prefer NewAccountNo, otherwise use CurrentAccountNo.
    accountNumber = SUPP_NormaliseBankValue( _
        rs.fields("NewAccountNo").value)

    If Len(accountNumber) = 0 Then
        accountNumber = SUPP_NormaliseBankValue( _
            rs.fields("CurrentAccountNo").value)
    End If

    rs.MoveNext

    If Not rs.EOF Then

        Err.Raise vbObjectError + 1102, _
                  "SUPP_GetAppMainBankDetails", _
                  "Multiple App Main records found for " & requestRef

    End If

    SUPP_GetAppMainBankDetails = True

CleanExit:

    On Error Resume Next

    If Not rs Is Nothing Then rs.Close

    Set rs = Nothing
    Set db = Nothing

    Exit Function

ErrorHandler:

    Debug.Print "AppMain retrieval error: " & _
                Err.Number & " - " & Err.description

    SUPP_GetAppMainBankDetails = False

    Resume CleanExit

End Function



'=========================================================
' TEST APPMAIN RETRIEVAL AND COMPARISON ENGINE
'=========================================================

Public Sub SUPP_TestBankComparisonEngine()

    On Error GoTo ErrorHandler

    Dim requestRef As String

    Dim appSortCode As String
    Dim appAccount As String

    Dim testExternalSort As String
    Dim testPDFSort As String

    Dim testExternalAccount As String
    Dim testPDFAccount As String

    Dim sortResult As String
    Dim accountResult As String
    Dim overallResult As String

    requestRef = "SUPM-AMD-01551"

    Debug.Print String(65, "-")
    Debug.Print "SUPPLIER BANK COMPARISON ENGINE"
    Debug.Print "Request: " & requestRef
    Debug.Print String(65, "-")

    'Retrieve the actual AppMain values.
    If Not SUPP_GetAppMainBankDetails( _
        requestRef, appSortCode, appAccount) Then

        MsgBox "Could not retrieve AppMain bank details." & _
               vbCrLf & "Check the Immediate Window.", _
               vbExclamation

        Exit Sub

    End If

    Debug.Print "APP MAIN"
    Debug.Print "Sort Code: " & appSortCode
    Debug.Print "Account: " & appAccount

    'Temporary comparison values for testing only.
    'Replace these with the extracted Excel and PDF
    'values when we integrate the complete workflow.

    testExternalSort = appSortCode
    testPDFSort = appSortCode

    testExternalAccount = appAccount
    testPDFAccount = appAccount

    'Compare sort code.
    sortResult = SUPP_CompareBankValue( _
        appSortCode, _
        testExternalSort, _
        testPDFSort, _
        6)

    'Compare account number.
    accountResult = SUPP_CompareBankValue( _
        appAccount, _
        testExternalAccount, _
        testPDFAccount, _
        8)

    'Calculate overall result.
    overallResult = SUPP_GetBankOverallResult( _
        sortResult, accountResult)

    Debug.Print String(65, "-")
    Debug.Print "COMPARISON RESULTS"
    Debug.Print "Sort Code: " & sortResult
    Debug.Print "Account Number: " & accountResult
    Debug.Print "OVERALL: " & overallResult
    Debug.Print String(65, "-")

    MsgBox "Bank comparison test completed." & _
           vbCrLf & vbCrLf & _
           "Sort Code: " & sortResult & _
           vbCrLf & _
           "Account Number: " & accountResult & _
           vbCrLf & vbCrLf & _
           "Overall: " & overallResult, _
           vbInformation, "Bank Comparison"

    Exit Sub

ErrorHandler:

    MsgBox "Comparison test failed." & _
           vbCrLf & Err.Number & ": " & Err.description, _
           vbCritical, "Bank Comparison"

End Sub




