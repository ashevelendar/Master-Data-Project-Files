Attribute VB_Name = "SUPP_SetCompaniesHouseAPIKey"

Option Compare Database
Option Explicit
Private Const SUPP_AXD_FORM As String = "frmSUPP_AXDuplicateResults"

'============================================================
' SUPPLIER MASTER DATA - COMPANIES HOUSE INTEGRATION
'
' Uses the official Companies House Public Data API:
' GET https://api.company-information.service.gov.uk/company/{companyNumber}
'
' API key storage:
'   SUPP_tblSettings, SettingName = CompaniesHouseAPIKey
'
' Run SUPP_SetCompaniesHouseAPIKey once to configure the key.
' Do not hard-code the key into VBA or send it to anyone.
'============================================================

Private Const SUPP_SETTINGS_TABLE As String = "SUPP_tblSettings"
Private Const SUPP_API_KEY_SETTING As String = "CompaniesHouseAPIKey"
Private Const SUPP_APP_SETTING As String = "CompaniesHouseApplication"
Private Const SUPP_APP_NAME As String = "Supplier Checking Tool"
Private Const SUPP_COMPANY_API_ROOT As String = "https://api.company-information.service.gov.uk/company/"

'------------------------------------------------------------
' Run once from the VBA editor (F5) to store the API key.
' Application registered with Companies House: Supplier Checking Tool.
'------------------------------------------------------------
Public Sub SUPP_SetCompaniesHouseAPIKey()

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim apiKey As String

    apiKey = Trim$(InputBox( _
        "Paste your Companies House API key below." & vbCrLf & vbCrLf & _
        "The key will be stored in this Access database's local settings table.", _
        "Configure Companies House API Key"))

    If Len(apiKey) = 0 Then
        MsgBox "No API key entered. Nothing has been changed.", _
               vbInformation, "Companies House Setup"
        Exit Sub
    End If

    Set db = CurrentDb
    SUPP_EnsureSettingsTable db

    Set rs = db.OpenRecordset( _
        "SELECT * FROM [" & SUPP_SETTINGS_TABLE & "] " & _
        "WHERE [SettingName] = '" & SUPP_API_KEY_SETTING & "';", _
        dbOpenDynaset)

    If rs.EOF Then
        rs.AddNew
        rs.fields("SettingName").value = SUPP_API_KEY_SETTING
    Else
        rs.Edit
    End If

    rs.fields("SettingValue").value = apiKey
    rs.Update
    rs.Close
    Set rs = Nothing

    'Also record the application name used for this integration.
    Set rs = db.OpenRecordset( _
        "SELECT * FROM [" & SUPP_SETTINGS_TABLE & "] " & _
        "WHERE [SettingName] = '" & SUPP_APP_SETTING & "';", _
        dbOpenDynaset)

    If rs.EOF Then
        rs.AddNew
        rs.fields("SettingName").value = SUPP_APP_SETTING
    Else
        rs.Edit
    End If

    rs.fields("SettingValue").value = SUPP_APP_NAME
    rs.Update

    MsgBox "Companies House API key saved successfully." & vbCrLf & _
           "Application: " & SUPP_APP_NAME, _
           vbInformation, "Companies House Setup"

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "Could not save the Companies House API key." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Companies House Setup"
    Resume CleanExit

End Sub

'------------------------------------------------------------
' Retrieve the configured API key.
'------------------------------------------------------------
Public Function SUPP_GetCompaniesHouseAPIKey() As String

    On Error GoTo ErrorHandler

    Dim db As DAO.Database

    Set db = CurrentDb
    SUPP_EnsureSettingsTable db

    SUPP_GetCompaniesHouseAPIKey = Nz( _
        DLookup("SettingValue", SUPP_SETTINGS_TABLE, _
                "SettingName = '" & SUPP_API_KEY_SETTING & "'"), _
        vbNullString)

CleanExit:
    Set db = Nothing
    Exit Function

ErrorHandler:
    SUPP_GetCompaniesHouseAPIKey = vbNullString
    Resume CleanExit

End Function

Private Sub SUPP_EnsureSettingsTable(ByVal db As DAO.Database)

    Dim tdf As DAO.TableDef
    Dim tableFound As Boolean

    tableFound = False

    For Each tdf In db.TableDefs
        If StrComp(tdf.name, SUPP_SETTINGS_TABLE, vbTextCompare) = 0 Then
            tableFound = True
            Exit For
        End If
    Next tdf

    If Not tableFound Then
        Set tdf = db.CreateTableDef(SUPP_SETTINGS_TABLE)
        tdf.fields.Append tdf.CreateField("SettingName", dbText, 100)
        tdf.fields.Append tdf.CreateField("SettingValue", dbMemo)
        db.TableDefs.Append tdf
        db.TableDefs.Refresh
    End If

    Set tdf = Nothing

End Sub

'------------------------------------------------------------
' Ensure the archive has fields for the Companies House audit.
' Existing supplier archive fields are not overwritten.
'------------------------------------------------------------
Public Sub SUPP_EnsureCompaniesHouseArchiveFields()

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim tdf As DAO.TableDef

    Set db = CurrentDb
    Set tdf = db.TableDefs("SUPP_tblSupplierArchive")

    SUPP_AddArchiveField tdf, "SUPP_CHCompanyName", dbText, 255
    SUPP_AddArchiveField tdf, "SUPP_CHCompanyNumber", dbText, 30
    SUPP_AddArchiveField tdf, "SUPP_CHCompanyStatus", dbText, 60
    SUPP_AddArchiveField tdf, "SUPP_CHCompanyType", dbText, 100
    SUPP_AddArchiveField tdf, "SUPP_CHRegisteredAddress", dbMemo
    SUPP_AddArchiveField tdf, "SUPP_CHNumberMatch", dbText, 30
    SUPP_AddArchiveField tdf, "SUPP_CHNameMatch", dbText, 30
    SUPP_AddArchiveField tdf, "SUPP_CHValidationResult", dbText, 50
    SUPP_AddArchiveField tdf, "SUPP_CHAPIStatus", dbText, 100
    SUPP_AddArchiveField tdf, "SUPP_CHCheckedDate", dbDate
    SUPP_AddArchiveField tdf, "SUPP_CHReviewedBy", dbText, 100
    SUPP_AddArchiveField tdf, "SUPP_CHReviewedDate", dbDate
    SUPP_AddArchiveField tdf, "SUPP_AXDuplicateResult", dbText, 40
    SUPP_AddArchiveField tdf, "SUPP_AXDuplicateDetails", dbMemo
    SUPP_AddArchiveField tdf, "SUPP_AXDuplicateCheckedDate", dbDate

CleanExit:
    Set tdf = Nothing
    Set db = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "Could not prepare the Companies House archive fields." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Companies House Setup"
    Resume CleanExit

End Sub

Private Sub SUPP_AddArchiveField( _
    ByVal tdf As DAO.TableDef, _
    ByVal fieldName As String, _
    ByVal fieldType As DAO.DataTypeEnum, _
    Optional ByVal fieldSize As Long = 0)

    Dim fld As DAO.Field
    Dim fieldFound As Boolean

    fieldFound = False

    For Each fld In tdf.fields
        If StrComp(fld.name, fieldName, vbTextCompare) = 0 Then
            fieldFound = True
            Exit For
        End If
    Next fld

    If Not fieldFound Then
        If fieldSize > 0 Then
            tdf.fields.Append tdf.CreateField(fieldName, fieldType, fieldSize)
        Else
            tdf.fields.Append tdf.CreateField(fieldName, fieldType)
        End If
    End If

End Sub

'------------------------------------------------------------
' Call the Companies House profile endpoint.
' Returns True only for HTTP 200.
'------------------------------------------------------------
Public Function SUPP_GetCompaniesHouseProfile( _
    ByVal companyNumber As String, _
    ByRef responseJson As String, _
    ByRef httpStatus As Long, _
    ByRef statusMessage As String) As Boolean

    On Error GoTo ErrorHandler

    Dim apiKey As String
    Dim cleanNumber As String
    Dim requestUrl As String
    Dim http As Object
    Dim authHeader As String
    Dim requestStage As String

    responseJson = vbNullString
    httpStatus = 0
    statusMessage = vbNullString
    SUPP_GetCompaniesHouseProfile = False
    requestStage = "validating company number"

    cleanNumber = SUPP_NormaliseCompanyNumber(companyNumber)
    If Len(cleanNumber) = 0 Then
        statusMessage = "Company Registration Number is blank."
        Exit Function
    End If

    requestStage = "reading the configured API key"
    apiKey = SUPP_GetCompaniesHouseAPIKey()
    If Len(apiKey) = 0 Then
        statusMessage = "Companies House API key is not configured. Run SUPP_SetCompaniesHouseAPIKey."
        Exit Function
    End If

    requestUrl = SUPP_COMPANY_API_ROOT & cleanNumber

    requestStage = "encoding the API key for Basic Authentication"
    authHeader = "Basic " & SUPP_Base64Encode(apiKey & ":")

    requestStage = "creating the WinHTTP request"
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    requestStage = "setting request timeouts"
    http.SetTimeouts 5000, 5000, 15000, 15000

    requestStage = "opening " & requestUrl
    http.Open "GET", requestUrl, False

    requestStage = "setting Accept header"
    http.SetRequestHeader "Accept", "application/json"

    requestStage = "setting Authorization header"
    http.SetRequestHeader "Authorization", authHeader

    requestStage = "sending request"
    http.Send

    requestStage = "reading HTTP status"
    httpStatus = CLng(http.Status)

    requestStage = "reading response body"
    responseJson = CStr(http.responseText)

    Select Case httpStatus
        Case 200
            statusMessage = "Companies House returned a company profile."
            SUPP_GetCompaniesHouseProfile = True
        Case 401
            statusMessage = "Companies House rejected the API key (HTTP 401). Check the key stored in Access."
        Case 404
            statusMessage = "Companies House could not find this company number (HTTP 404)."
        Case 429
            statusMessage = "Companies House rate limit reached (HTTP 429). Try again later."
        Case Else
            statusMessage = "Companies House returned HTTP " & CStr(httpStatus) & "."
    End Select

CleanExit:
    On Error Resume Next
    Set http = Nothing
    Exit Function

ErrorHandler:
    statusMessage = "Companies House request failed while " & requestStage & _
                    ". Error " & Err.Number & ": " & Err.description
    SUPP_GetCompaniesHouseProfile = False
    Resume CleanExit

End Function

'------------------------------------------------------------
' Companies House company numbers are treated as text.
' Numeric values shorter than eight digits are zero-padded.
' Non-numeric prefixes are retained as entered.
'------------------------------------------------------------
Public Function SUPP_NormaliseCompanyNumber(ByVal companyNumber As String) As String

    Dim result As String

    result = UCase$(Trim$(companyNumber))
    result = Replace(result, " ", vbNullString)
    result = Replace(result, "-", vbNullString)
    result = Replace(result, "/", vbNullString)
    result = Replace(result, ".", vbNullString)

    If Len(result) > 0 And Len(result) <= 8 Then
        If result Like String$(Len(result), "#") Then
            result = String$(8 - Len(result), "0") & result
        End If
    End If

    SUPP_NormaliseCompanyNumber = result

End Function

Public Function SUPP_NormaliseCompanyName(ByVal companyName As String) As String

    Dim result As String

    result = UCase$(Trim$(companyName))

    Do While InStr(result, "  ") > 0
        result = Replace(result, "  ", " ")
    Loop

    SUPP_NormaliseCompanyName = result

End Function

'------------------------------------------------------------
' Extract a simple JSON string property by property name.
' Uses late-bound VBScript.RegExp, so no reference is required.
'------------------------------------------------------------
Public Function SUPP_JsonStringValue( _
    ByVal jsonText As String, _
    ByVal propertyName As String) As String

    On Error GoTo SafeExit

    Dim re As Object
    Dim matches As Object
    Dim pattern As String

    Set re = CreateObject("VBScript.RegExp")

    'VBScript.RegExp supports ordinary capturing groups, not the newer
    'non-capturing (?:...) syntax. The outer group captures the whole value.
    pattern = Chr$(34) & propertyName & Chr$(34) & _
              "\s*:\s*" & Chr$(34) & _
              "((\\.|[^" & Chr$(34) & "\\])*)" & Chr$(34)

    re.Global = False
    re.IgnoreCase = True
    re.multiLine = True
    re.pattern = pattern

    If re.Test(jsonText) Then
        Set matches = re.Execute(jsonText)
        SUPP_JsonStringValue = SUPP_JsonUnescape(CStr(matches(0).SubMatches(0)))
    End If

SafeExit:
    Set matches = Nothing
    Set re = Nothing

End Function

Private Function SUPP_JsonUnescape(ByVal value As String) As String

    On Error GoTo SafeExit

    Dim re As Object
    Dim matches As Object
    Dim m As Object
    Dim codePoint As Long

    'Decode Unicode escape sequences such as \u00E9.
    Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.IgnoreCase = True
    re.pattern = "\\u([0-9A-Fa-f]{4})"

    Do While re.Test(value)
        Set matches = re.Execute(value)
        Set m = matches(0)
        codePoint = CLng("&H" & m.SubMatches(0))
        If codePoint > 32767 Then codePoint = codePoint - 65536
        value = Left$(value, m.FirstIndex) & ChrW$(codePoint) & _
                Mid$(value, m.FirstIndex + m.Length + 1)
    Loop

    value = Replace(value, Chr$(92) & Chr$(34), Chr$(34))
    value = Replace(value, Chr$(92) & "/", "/")
    value = Replace(value, Chr$(92) & "n", vbCrLf)
    value = Replace(value, Chr$(92) & "r", vbCr)
    value = Replace(value, Chr$(92) & "t", vbTab)
    value = Replace(value, Chr$(92) & Chr$(92), Chr$(92))

    SUPP_JsonUnescape = value

SafeExit:
    Set m = Nothing
    Set matches = Nothing
    Set re = Nothing

End Function

'------------------------------------------------------------
' Build a readable registered-office address from the profile JSON.
'------------------------------------------------------------
Public Function SUPP_JsonCompanyAddress(ByVal jsonText As String) As String

    Dim result As String

    SUPP_AppendAddressPart result, SUPP_JsonStringValue(jsonText, "premises")
    SUPP_AppendAddressPart result, SUPP_JsonStringValue(jsonText, "address_line_1")
    SUPP_AppendAddressPart result, SUPP_JsonStringValue(jsonText, "address_line_2")
    SUPP_AppendAddressPart result, SUPP_JsonStringValue(jsonText, "locality")
    SUPP_AppendAddressPart result, SUPP_JsonStringValue(jsonText, "region")
    SUPP_AppendAddressPart result, SUPP_JsonStringValue(jsonText, "postal_code")
    SUPP_AppendAddressPart result, SUPP_JsonStringValue(jsonText, "country")

    SUPP_JsonCompanyAddress = result

End Function

Private Sub SUPP_AppendAddressPart(ByRef result As String, ByVal part As String)

    part = Trim$(part)

    If Len(part) = 0 Then Exit Sub

    If Len(result) > 0 Then result = result & vbCrLf
    result = result & part

End Sub

'------------------------------------------------------------
' Base64 encoder for the HTTP Basic Authentication header.
'------------------------------------------------------------
Private Function SUPP_Base64Encode(ByVal plainText As String) As String

    'Pure VBA Base64 encoder. Avoids MSXML byte-array conversion,
    'which can raise error -2147024809 in some Access environments.
    'Companies House API keys are ASCII characters.

    Const BASE64_CHARS As String = _
        "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

    Dim result As String
    Dim i As Long
    Dim b1 As Long
    Dim b2 As Long
    Dim b3 As Long
    Dim idx1 As Long
    Dim idx2 As Long
    Dim idx3 As Long
    Dim idx4 As Long
    Dim charCode As Long

    result = vbNullString
    i = 1

    Do While i <= Len(plainText)

        charCode = AscW(Mid$(plainText, i, 1))
        If charCode < 0 Or charCode > 127 Then
            Err.Raise vbObjectError + 1001, "SUPP_Base64Encode", _
                      "API key contains a non-ASCII character."
        End If
        b1 = charCode

        b2 = 0
        b3 = 0

        If i + 1 <= Len(plainText) Then
            charCode = AscW(Mid$(plainText, i + 1, 1))
            If charCode < 0 Or charCode > 127 Then
                Err.Raise vbObjectError + 1002, "SUPP_Base64Encode", _
                          "API key contains a non-ASCII character."
            End If
            b2 = charCode
        End If

        If i + 2 <= Len(plainText) Then
            charCode = AscW(Mid$(plainText, i + 2, 1))
            If charCode < 0 Or charCode > 127 Then
                Err.Raise vbObjectError + 1003, "SUPP_Base64Encode", _
                          "API key contains a non-ASCII character."
            End If
            b3 = charCode
        End If

        idx1 = (b1 \ 4) + 1
        idx2 = (((b1 And 3) * 16) + (b2 \ 16)) + 1
        idx3 = (((b2 And 15) * 4) + (b3 \ 64)) + 1
        idx4 = (b3 And 63) + 1

        result = result & Mid$(BASE64_CHARS, idx1, 1)
        result = result & Mid$(BASE64_CHARS, idx2, 1)

        If i + 1 <= Len(plainText) Then
            result = result & Mid$(BASE64_CHARS, idx3, 1)
        Else
            result = result & "="
        End If

        If i + 2 <= Len(plainText) Then
            result = result & Mid$(BASE64_CHARS, idx4, 1)
        Else
            result = result & "="
        End If

        i = i + 3
    Loop

    SUPP_Base64Encode = result

End Function

'------------------------------------------------------------
' Helper: create a multiline submitted address from archive fields.
'------------------------------------------------------------
Public Function SUPP_GetSubmittedAddress(ByVal archiveID As Long) As String

    On Error GoTo SafeExit

    Dim rs As DAO.Recordset
    Dim sql As String
    Dim result As String

    sql = "SELECT [NewAddress], [NewAddress-City], [NewAddress-County], " & _
          "[NewAddress-State], [NewAddress-Country], [NewPostCode], " & _
          "[CurrentAddress], [CurrentAddress-City], [CurrentAddress-County], " & _
          "[CurrentAddress-State], [CurrentAddress-Country], [CurrentPostCode] " & _
          "FROM [SUPP_tblSupplierArchive] WHERE [ID] = " & CStr(archiveID) & ";"

    Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)

    If Not rs.EOF Then
        SUPP_AppendAddressPart result, SUPP_NewOrCurrent(rs, "NewAddress", "CurrentAddress")
        SUPP_AppendAddressPart result, SUPP_NewOrCurrent(rs, "NewAddress-City", "CurrentAddress-City")
        SUPP_AppendAddressPart result, SUPP_NewOrCurrent(rs, "NewAddress-County", "CurrentAddress-County")
        SUPP_AppendAddressPart result, SUPP_NewOrCurrent(rs, "NewAddress-State", "CurrentAddress-State")
        SUPP_AppendAddressPart result, SUPP_NewOrCurrent(rs, "NewPostCode", "CurrentPostCode")
        SUPP_AppendAddressPart result, SUPP_NewOrCurrent(rs, "NewAddress-Country", "CurrentAddress-Country")
    End If

    SUPP_GetSubmittedAddress = result

SafeExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing

End Function

Private Function SUPP_NewOrCurrent( _
    ByVal rs As DAO.Recordset, _
    ByVal newField As String, _
    ByVal currentField As String) As String

    Dim newValue As String

    newValue = Trim$(Nz(rs.fields(newField).value, vbNullString))

    If Len(newValue) > 0 Then
        SUPP_NewOrCurrent = newValue
    Else
        SUPP_NewOrCurrent = Trim$(Nz(rs.fields(currentField).value, vbNullString))
    End If

End Function


'============================================================
' AX DUPLICATE RESULTS FORM
' Shows matched AX records with a copy button for each account code.
' Supplier heading is taken from the current supplier request.
'============================================================


Public Function SUPP_AXD_ShowDuplicateResults(ByVal archiveID As Long) As Boolean

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rsArchive As DAO.Recordset
    Dim rsAX As DAO.Recordset
    Dim supplierName As String
    Dim proposedAXCode As String
    Dim proposedOrgNumber As String
    Dim proposedVAT As String
    Dim existingAXCode As String
    Dim existingOrgNumber As String
    Dim existingVAT As String
    Dim legalEntity As String
    Dim matchReasons As String
    Dim hasNon99Match As Boolean
    Dim resultText As String
    Dim rowNo As Long
    Dim frm As Access.Form

    Set db = CurrentDb

    'Always use the genuine request in the linked SharePoint list.
    Set rsArchive = db.OpenRecordset( _
        "SELECT [ID], [Title], [SupplierKnownAsName], [AXSupplierName], [CompanyName], " & _
        "[AXSupplierCode], [CompanyRegistrationNo], [NewVATNo], [CurrentVATNo] " & _
        "FROM [App Main] WHERE [ID]=" & archiveID & ";", dbOpenSnapshot)

    If rsArchive.EOF Then
        Err.Raise vbObjectError + 2120, "SUPP_AXD_ShowDuplicateResults", _
                  "The original SharePoint supplier request (ID " & archiveID & ") could not be found."
    End If

    supplierName = SUPP_AXD_FirstValue(rsArchive, _
        Array("SupplierKnownAsName", "AXSupplierName", "CompanyName", "Title"))
    proposedAXCode = Trim$(Nz(rsArchive.Fields("AXSupplierCode").Value, vbNullString))
    proposedOrgNumber = SUPP_NormaliseCompanyNumber( _
        Nz(rsArchive.Fields("CompanyRegistrationNo").Value, vbNullString))
    proposedVAT = SUPP_NormaliseVATForDuplicate( _
        SUPP_NewOrCurrent(rsArchive, "NewVATNo", "CurrentVATNo"))

    rsArchive.Close
    Set rsArchive = Nothing

    'The results form is a persistent user-designed template.
    'Never delete, rebuild, or alter its design here.
    If Not SUPP_AXD_FormExists(SUPP_AXD_FORM) Then
        Err.Raise vbObjectError + 2121, "SUPP_AXD_ShowDuplicateResults", _
                  "The form '" & SUPP_AXD_FORM & "' does not exist. " & _
                  "Run the one-time AX results form builder to create it."
    End If

    Set rsAX = db.OpenRecordset( _
        "SELECT [ACCOUNTNUM], [ORGANIZATIONNUMBER], [VATNUM], [DATAAREAID] " & _
        "FROM [dbo_VENDTABLE];", dbOpenSnapshot)

    'Suppress entity 99 only where the same identity match exists elsewhere.
    Do While Not rsAX.EOF
        existingAXCode = Trim$(Nz(rsAX.Fields("ACCOUNTNUM").Value, vbNullString))
        existingOrgNumber = SUPP_NormaliseCompanyNumber(Nz(rsAX.Fields("ORGANIZATIONNUMBER").Value, vbNullString))
        existingVAT = SUPP_NormaliseVATForDuplicate(Nz(rsAX.Fields("VATNUM").Value, vbNullString))
        legalEntity = Trim$(Nz(rsAX.Fields("DATAAREAID").Value, vbNullString))
        matchReasons = SUPP_AXD_GetMatchReasons(proposedAXCode, proposedOrgNumber, proposedVAT, existingAXCode, existingOrgNumber, existingVAT)
        If Len(matchReasons) > 0 And StrComp(legalEntity, "99", vbTextCompare) <> 0 Then hasNon99Match = True
        rsAX.MoveNext
    Loop
    rsAX.MoveFirst

    Do While Not rsAX.EOF
        existingAXCode = Trim$(Nz(rsAX.Fields("ACCOUNTNUM").Value, vbNullString))
        existingOrgNumber = SUPP_NormaliseCompanyNumber(Nz(rsAX.Fields("ORGANIZATIONNUMBER").Value, vbNullString))
        existingVAT = SUPP_NormaliseVATForDuplicate(Nz(rsAX.Fields("VATNUM").Value, vbNullString))
        legalEntity = Trim$(Nz(rsAX.Fields("DATAAREAID").Value, vbNullString))
        matchReasons = SUPP_AXD_GetMatchReasons(proposedAXCode, proposedOrgNumber, proposedVAT, existingAXCode, existingOrgNumber, existingVAT)

        If Len(matchReasons) > 0 And _
           Not (hasNon99Match And StrComp(legalEntity, "99", vbTextCompare) = 0) Then
            rowNo = rowNo + 1
            resultText = resultText & _
                "AX CODE: " & existingAXCode & vbCrLf & _
                "LEGAL ENTITY: " & legalEntity & vbCrLf & _
                "MATCHED ON: " & matchReasons & vbCrLf
            If Len(existingOrgNumber) > 0 Then
                resultText = resultText & "COMPANY REGISTRATION: " & _
                    Nz(rsAX.Fields("ORGANIZATIONNUMBER").Value, vbNullString) & vbCrLf
            End If
            If Len(existingVAT) > 0 Then
                resultText = resultText & "VAT: " & _
                    Nz(rsAX.Fields("VATNUM").Value, vbNullString) & vbCrLf
            End If
            resultText = resultText & String$(42, "-") & vbCrLf
        End If
        rsAX.MoveNext
    Loop

    rsAX.Close
    Set rsAX = Nothing

    If rowNo = 0 Then
        resultText = "No matching AX rows were returned. Please rerun the duplicate check."
    End If

    'Add the archive-delete button once, without rebuilding the user's form.
    'The helper leaves all existing controls and formatting untouched.
    SUPP_AXD_EnsureDeleteButton

    'Update only data controls that already exist on the user's form.
    If CurrentProject.AllForms(SUPP_AXD_FORM).IsLoaded Then
        DoCmd.Close acForm, SUPP_AXD_FORM, acSaveNo
    End If

    'Pass the exact archive ID to the persistent form for its delete action.
    DoCmd.OpenForm SUPP_AXD_FORM, acNormal, , , , acWindowNormal, CStr(archiveID)
    Set frm = Forms(SUPP_AXD_FORM)

    SUPP_AXD_SetControlIfPresent frm, "txtRequestName", supplierName
    SUPP_AXD_SetControlIfPresent frm, "txtSupplierName", supplierName
    SUPP_AXD_SetControlIfPresent frm, "txtAXResults", resultText
    SUPP_AXD_SetControlIfPresent frm, "txtResults", resultText
    SUPP_AXD_SetControlIfPresent frm, "txtDuplicateDetails", resultText
    SUPP_AXD_SetControlIfPresent frm, "txtAXClipboard", vbNullString

    SUPP_AXD_ShowDuplicateResults = (rowNo > 0)

CleanExit:
    On Error Resume Next
    If Not rsArchive Is Nothing Then rsArchive.Close
    If Not rsAX Is Nothing Then rsAX.Close
    Set rsArchive = Nothing
    Set rsAX = Nothing
    Set db = Nothing
    Set frm = Nothing
    Exit Function

ErrorHandler:
    MsgBox "Could not open the AX duplicate results window." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "AX Duplicate Results"
    Resume CleanExit

End Function


Private Sub SUPP_AXD_SetControlIfPresent( _
    ByVal frm As Access.Form, _
    ByVal controlName As String, _
    ByVal controlValue As Variant)

    On Error Resume Next
    frm.Controls(controlName).Value = controlValue
    Err.Clear

End Sub


Private Function SUPP_AXD_FirstValue( _
    ByVal rs As DAO.Recordset, _
    ByVal fieldNames As Variant) As String

    Dim i As Long
    Dim value As String

    For i = LBound(fieldNames) To UBound(fieldNames)
        value = Trim$(Nz(rs.Fields(CStr(fieldNames(i))).Value, vbNullString))
        If Len(value) > 0 Then
            SUPP_AXD_FirstValue = value
            Exit Function
        End If
    Next i

End Function


Private Function SUPP_AXD_FormExists(ByVal formName As String) As Boolean

    On Error Resume Next
    SUPP_AXD_FormExists = (Len(CurrentProject.AllForms(formName).Name) > 0)

End Function



Private Function SUPP_AXD_GetMatchReasons( _
    ByVal proposedAXCode As String, _
    ByVal proposedOrgNumber As String, _
    ByVal proposedVAT As String, _
    ByVal existingAXCode As String, _
    ByVal existingOrgNumber As String, _
    ByVal existingVAT As String) As String

    Dim reasons As String

    If Len(proposedAXCode) > 0 And StrComp(existingAXCode, proposedAXCode, vbTextCompare) = 0 Then
        reasons = reasons & "AX supplier code, "
    End If
    If Len(proposedOrgNumber) > 0 And Len(existingOrgNumber) > 0 And _
       StrComp(existingOrgNumber, proposedOrgNumber, vbTextCompare) = 0 Then
        reasons = reasons & "company registration number, "
    End If
    If Len(proposedVAT) > 0 And Len(existingVAT) > 0 And _
       StrComp(existingVAT, proposedVAT, vbTextCompare) = 0 Then
        reasons = reasons & "VAT number, "
    End If

    If Len(reasons) >= 2 Then reasons = Left$(reasons, Len(reasons) - 2)
    SUPP_AXD_GetMatchReasons = reasons

End Function

Public Function SUPP_AXD_CopyCode(ByVal axCode As String) As Boolean

    On Error GoTo CopyError

    Dim frm As Access.Form
    Dim ctl As Access.Control

    Set frm = Screen.ActiveForm
    Set ctl = frm.Controls("txtAXClipboard")

    ctl.Value = axCode
    ctl.SetFocus
    ctl.SelStart = 0
    ctl.SelLength = Len(axCode)
    DoCmd.RunCommand acCmdCopy

    SUPP_AXD_CopyCode = True
    MsgBox "AX supplier code copied: " & axCode, _
           vbInformation, "Copied"

CleanExit:
    Set ctl = Nothing
    Set frm = Nothing
    Exit Function

CopyError:
    MsgBox "Could not copy the AX supplier code." & vbCrLf & _
           Err.Number & ": " & Err.Description, _
           vbExclamation, "Copy AX Code"
    Resume CleanExit

End Function


Public Function SUPP_AXD_CloseResults() As Boolean

    On Error Resume Next
    DoCmd.Close acForm, SUPP_AXD_FORM, acSaveNo
    SUPP_AXD_CloseResults = True

End Function


'============================================================
' PERMANENT ARCHIVE REMOVAL FROM THE AX DUPLICATE RESULTS FORM
' Adds the button to the existing form once, preserving its layout.
' Deletes only the selected row from SUPP_tblSupplierArchive.
' The SharePoint [App Main] request and AX supplier are untouched.
'============================================================
Private Sub SUPP_AXD_EnsureDeleteButton()

    On Error GoTo ButtonError

    Dim frm As Access.Form
    Dim ctl As Access.Control
    Dim buttonTop As Long
    Dim detailHeight As Long

    'Close a previous results window before switching the same form to Design View.
    'This does not save or alter its runtime data.
    If CurrentProject.AllForms(SUPP_AXD_FORM).IsLoaded Then
        DoCmd.Close acForm, SUPP_AXD_FORM, acSaveNo
    End If

    'Open the existing form in Design View only to add the missing button.
    'No existing controls are deleted or recreated.
    DoCmd.OpenForm SUPP_AXD_FORM, acDesign
    Set frm = Forms(SUPP_AXD_FORM)

    Set ctl = Nothing
    On Error Resume Next
    Set ctl = frm.Controls("cmdDeleteArchiveRequest")
    On Error GoTo ButtonError

    If ctl Is Nothing Then
        detailHeight = frm.Section(acDetail).Height
        buttonTop = detailHeight - 600
        If buttonTop < 300 Then buttonTop = 300

        Set ctl = Application.CreateControl( _
            SUPP_AXD_FORM, acCommandButton, acDetail, , , _
            300, buttonTop, 3000, 420)

        ctl.Name = "cmdDeleteArchiveRequest"
        ctl.Caption = "DELETE REQUEST FROM ARCHIVE"
        ctl.OnClick = "=SUPP_AXD_DeleteArchiveRequest()"
        ctl.ControlTipText = "Permanently deletes this request from the local supplier archive. The SharePoint request is not deleted."
        ctl.FontName = "Calibri"
        ctl.FontSize = 9
        ctl.FontBold = True
    Else
        'Keep the user's existing button position and formatting.
        ctl.OnClick = "=SUPP_AXD_DeleteArchiveRequest()"
    End If

    DoCmd.Save acForm, SUPP_AXD_FORM
    DoCmd.Close acForm, SUPP_AXD_FORM, acSaveYes

CleanExit:
    Set ctl = Nothing
    Set frm = Nothing
    Exit Sub

ButtonError:
    Dim errNumber As Long
    Dim errDescription As String
    errNumber = Err.Number
    errDescription = Err.Description
    On Error Resume Next
    If CurrentProject.AllForms(SUPP_AXD_FORM).IsLoaded Then
        DoCmd.Close acForm, SUPP_AXD_FORM, acSaveNo
    End If
    Set ctl = Nothing
    Set frm = Nothing
    Err.Raise errNumber, "SUPP_AXD_EnsureDeleteButton", errDescription

End Sub


Public Function SUPP_AXD_DeleteArchiveRequest() As Boolean

    On Error GoTo DeleteError

    Dim archiveID As Long
    Dim supplierName As String
    Dim requestTitle As String
    Dim answer As VbMsgBoxResult
    Dim db As DAO.Database
    Dim sql As String

    If Not CurrentProject.AllForms(SUPP_AXD_FORM).IsLoaded Then
        Err.Raise vbObjectError + 2130, "SUPP_AXD_DeleteArchiveRequest", _
                  "The AX duplicate results form is not open."
    End If

    If Not IsNumeric(Nz(Forms(SUPP_AXD_FORM).OpenArgs, vbNullString)) Then
        Err.Raise vbObjectError + 2131, "SUPP_AXD_DeleteArchiveRequest", _
                  "The archive ID is missing. The request has not been deleted."
    End If

    archiveID = CLng(Forms(SUPP_AXD_FORM).OpenArgs)
    If archiveID <= 0 Then
        Err.Raise vbObjectError + 2132, "SUPP_AXD_DeleteArchiveRequest", _
                  "The archive ID is invalid. The request has not been deleted."
    End If

    supplierName = Nz(DLookup("[SupplierKnownAsName]", _
        "SUPP_tblSupplierArchive", "[ID]=" & archiveID), vbNullString)
    If Len(Trim$(supplierName)) = 0 Then
        supplierName = Nz(DLookup("[CompanyName]", _
            "SUPP_tblSupplierArchive", "[ID]=" & archiveID), vbNullString)
    End If
    requestTitle = Nz(DLookup("[Title]", _
        "SUPP_tblSupplierArchive", "[ID]=" & archiveID), vbNullString)

    If DCount("*", "SUPP_tblSupplierArchive", "[ID]=" & archiveID) = 0 Then
        Err.Raise vbObjectError + 2133, "SUPP_AXD_DeleteArchiveRequest", _
                  "Archive record " & archiveID & " no longer exists."
    End If

    answer = MsgBox( _
        "PERMANENTLY DELETE THIS REQUEST FROM THE LOCAL ARCHIVE?" & vbCrLf & vbCrLf & _
        "Supplier: " & supplierName & vbCrLf & _
        "Request: " & requestTitle & vbCrLf & _
        "Archive ID: " & archiveID & vbCrLf & vbCrLf & _
        "This cannot be undone." & vbCrLf & _
        "The original SharePoint request and AX supplier record will NOT be deleted.", _
        vbYesNo + vbCritical + vbDefaultButton2, _
        "Confirm Permanent Archive Deletion")

    If answer <> vbYes Then Exit Function

    Set db = CurrentDb
    sql = "DELETE FROM [SUPP_tblSupplierArchive] WHERE [ID]=" & CStr(archiveID) & ";"
    db.Execute sql, dbFailOnError

    If db.RecordsAffected <> 1 Then
        Err.Raise vbObjectError + 2134, "SUPP_AXD_DeleteArchiveRequest", _
                  "Expected to delete one archive row, but deleted " & db.RecordsAffected & "."
    End If

    DoCmd.Close acForm, SUPP_AXD_FORM, acSaveNo

    MsgBox "The request has been permanently removed from SUPP_tblSupplierArchive." & _
           vbCrLf & vbCrLf & _
           "The SharePoint request and AX supplier record were left untouched.", _
           vbInformation, "Archive Request Deleted"

    SUPP_AXD_DeleteArchiveRequest = True

CleanExit:
    Set db = Nothing
    Exit Function

DeleteError:
    MsgBox "The archive request could not be deleted." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "Archive Deletion"
    Resume CleanExit

End Function


'============================================================
' AX DUPLICATE CHECK
'
' Searches dbo_VENDTABLE across ALL legal entities.
' Checks AX supplier code, company registration number and VAT number.
' Any match blocks the Verification Centre launch.
'============================================================
Public Function SUPP_CheckAXSupplierDuplicates(ByVal archiveID As Long) As String
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rsArchive As DAO.Recordset
    Dim rsAX As DAO.Recordset
    Dim sql As String
    Dim proposedAXCode As String
    Dim proposedOrgNumber As String
    Dim proposedVAT As String
    Dim existingAXCode As String
    Dim existingOrgNumber As String
    Dim existingVAT As String
    Dim existingName As String
    Dim legalEntity As String
    Dim details As String
    Dim matchReasons As String
    Dim accountMatch As Boolean
    Dim orgMatch As Boolean
    Dim vatMatch As Boolean
    Dim foundDuplicate As Boolean
    Dim matchCount As Long
    Dim hasNon99Match As Boolean
    Dim resultText As String

    Set db = CurrentDb
    SUPP_EnsureCompaniesHouseArchiveFields

    'Use the live SharePoint request values, not a potentially stale archive copy.
    'archiveID is the SharePoint item ID retained by the import process.
    sql = "SELECT [ID], [Title], [AXSupplierCode], [CompanyRegistrationNo], " & _
          "[NewVATNo], [CurrentVATNo] FROM [App Main] " & _
          "WHERE [ID] = " & CStr(archiveID) & ";"
    Set rsArchive = db.OpenRecordset(sql, dbOpenSnapshot)

    If rsArchive.EOF Then
        Err.Raise vbObjectError + 2100, "SUPP_CheckAXSupplierDuplicates", _
                  "The original SharePoint supplier request (ID " & archiveID & ") could not be found. " & _
                  "The AX duplicate check has been stopped."
    End If

    proposedAXCode = Trim$(Nz(rsArchive.fields("AXSupplierCode").value, vbNullString))
    proposedOrgNumber = SUPP_NormaliseCompanyNumber( _
        Nz(rsArchive.fields("CompanyRegistrationNo").value, vbNullString))
    proposedVAT = SUPP_NormaliseVATForDuplicate( _
        SUPP_NewOrCurrent(rsArchive, "NewVATNo", "CurrentVATNo"))

    rsArchive.Close
    Set rsArchive = Nothing

    If Len(proposedAXCode) = 0 And Len(proposedOrgNumber) = 0 And Len(proposedVAT) = 0 Then
        resultText = "NOT CHECKED"
        details = "No AX supplier code, company registration number or VAT number was available."
        GoTo SaveResult
    End If

    'No DATAAREAID filter: check every legal entity.
    'NAME is not a physical field in the linked dbo_VENDTABLE table.
    'Use the AX account number as the supplier identifier in duplicate details.
    sql = "SELECT [ACCOUNTNUM], [ORGANIZATIONNUMBER], [VATNUM], [DATAAREAID] " & _
          "FROM [dbo_VENDTABLE];"
    Set rsAX = db.OpenRecordset(sql, dbOpenSnapshot)

    'First identify whether any matching record exists outside default entity 99.
    Do While Not rsAX.EOF
        existingAXCode = Trim$(Nz(rsAX.fields("ACCOUNTNUM").value, vbNullString))
        existingOrgNumber = SUPP_NormaliseCompanyNumber(Nz(rsAX.fields("ORGANIZATIONNUMBER").value, vbNullString))
        existingVAT = SUPP_NormaliseVATForDuplicate(Nz(rsAX.fields("VATNUM").value, vbNullString))
        legalEntity = Trim$(Nz(rsAX.fields("DATAAREAID").value, vbNullString))
        accountMatch = (Len(proposedAXCode) > 0 And StrComp(existingAXCode, proposedAXCode, vbTextCompare) = 0)
        orgMatch = (Len(proposedOrgNumber) > 0 And Len(existingOrgNumber) > 0 And StrComp(existingOrgNumber, proposedOrgNumber, vbTextCompare) = 0)
        vatMatch = (Len(proposedVAT) > 0 And Len(existingVAT) > 0 And StrComp(existingVAT, proposedVAT, vbTextCompare) = 0)
        If (accountMatch Or orgMatch Or vatMatch) And StrComp(legalEntity, "99", vbTextCompare) <> 0 Then hasNon99Match = True
        rsAX.MoveNext
    Loop
    rsAX.MoveFirst

    Do While Not rsAX.EOF
        existingAXCode = Trim$(Nz(rsAX.fields("ACCOUNTNUM").value, vbNullString))
        existingOrgNumber = SUPP_NormaliseCompanyNumber( _
            Nz(rsAX.fields("ORGANIZATIONNUMBER").value, vbNullString))
        existingVAT = SUPP_NormaliseVATForDuplicate( _
            Nz(rsAX.fields("VATNUM").value, vbNullString))
        existingName = existingAXCode
        legalEntity = Trim$(Nz(rsAX.fields("DATAAREAID").value, vbNullString))

        accountMatch = (Len(proposedAXCode) > 0 And _
                        StrComp(existingAXCode, proposedAXCode, vbTextCompare) = 0)
        orgMatch = (Len(proposedOrgNumber) > 0 And Len(existingOrgNumber) > 0 And _
                    StrComp(existingOrgNumber, proposedOrgNumber, vbTextCompare) = 0)
        vatMatch = (Len(proposedVAT) > 0 And Len(existingVAT) > 0 And _
                    StrComp(existingVAT, proposedVAT, vbTextCompare) = 0)

        If (accountMatch Or orgMatch Or vatMatch) And _
           Not (hasNon99Match And StrComp(legalEntity, "99", vbTextCompare) = 0) Then
            foundDuplicate = True
            matchCount = matchCount + 1
            matchReasons = vbNullString
            If accountMatch Then matchReasons = matchReasons & "AX supplier code; "
            If orgMatch Then matchReasons = matchReasons & "company registration number; "
            If vatMatch Then matchReasons = matchReasons & "VAT number; "
            If Len(matchReasons) >= 2 Then matchReasons = Left$(matchReasons, Len(matchReasons) - 2)

            If Len(details) > 0 Then details = details & vbCrLf
            details = details & "Supplier: " & existingName & _
                      " | AX code: " & existingAXCode & _
                      " | DATAAREAID: " & legalEntity & _
                      " | Matched on: " & matchReasons
            If orgMatch Then details = details & " | CRN: " & Nz(rsAX.fields("ORGANIZATIONNUMBER").value, vbNullString)
            If vatMatch Then details = details & " | VAT: " & Nz(rsAX.fields("VATNUM").value, vbNullString)
        End If

        rsAX.MoveNext
    Loop

    If foundDuplicate Then
        resultText = "DUPLICATE FOUND"
        details = CStr(matchCount) & " matching AX record(s) found across all legal entities." & vbCrLf & details
    Else
        resultText = "PASS"
        details = "No matching ACCOUNTNUM, ORGANIZATIONNUMBER or VATNUM found in dbo_VENDTABLE across any legal entity."
    End If

SaveResult:
    If Not rsAX Is Nothing Then
        rsAX.Close
        Set rsAX = Nothing
    End If

    Set rsArchive = db.OpenRecordset( _
        "SELECT * FROM [SUPP_tblSupplierArchive] WHERE [ID] = " & CStr(archiveID) & ";", dbOpenDynaset)
    If Not rsArchive.EOF Then
        rsArchive.Edit
        rsArchive.fields("SUPP_AXDuplicateResult").value = resultText
        rsArchive.fields("SUPP_AXDuplicateDetails").value = details
        rsArchive.fields("SUPP_AXDuplicateCheckedDate").value = Now()
        rsArchive.Update
    End If

    SUPP_CheckAXSupplierDuplicates = resultText

CleanExit:
    On Error Resume Next
    If Not rsArchive Is Nothing Then rsArchive.Close
    If Not rsAX Is Nothing Then rsAX.Close
    Set rsArchive = Nothing
    Set rsAX = Nothing
    Set db = Nothing
    Exit Function

ErrorHandler:
    resultText = "CHECK FAILED"
    details = "AX duplicate check failed. Error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If db Is Nothing Then Set db = CurrentDb
    Set rsArchive = db.OpenRecordset( _
        "SELECT * FROM [SUPP_tblSupplierArchive] WHERE [ID] = " & CStr(archiveID) & ";", dbOpenDynaset)
    If Not rsArchive.EOF Then
        rsArchive.Edit
        rsArchive.fields("SUPP_AXDuplicateResult").value = resultText
        rsArchive.fields("SUPP_AXDuplicateDetails").value = details
        rsArchive.fields("SUPP_AXDuplicateCheckedDate").value = Now()
        rsArchive.Update
    End If
    SUPP_CheckAXSupplierDuplicates = resultText
    Resume CleanExit
End Function

Private Function SUPP_NormaliseVATForDuplicate(ByVal value As String) As String
    value = UCase$(Trim$(value))
    value = Replace(value, "GB", vbNullString)
    value = Replace(value, " ", vbNullString)
    value = Replace(value, vbTab, vbNullString)
    value = Replace(value, vbCr, vbNullString)
    value = Replace(value, vbLf, vbNullString)
    value = Replace(value, "-", vbNullString)
    value = Replace(value, Chr$(160), vbNullString)
    SUPP_NormaliseVATForDuplicate = value
End Function



