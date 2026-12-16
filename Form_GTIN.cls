VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_GTIN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'============================================================
' CODE BEHIND THE REPURPOSED GTIN FORM
' Form name: GTIN
' Subform control: SUPP_subCompanyComparison
' Subform object: ExistingItemGTIN
'
' Paste this into the GTIN form's code module after running
' SUPP_BuildCompaniesHouseInterface.
'============================================================

Private mArchiveID As Long
Private mCompanyNumber As String
Private mHttpStatus As Long
Private mStatusMessage As String
Private mResponseJson As String
Private mCompanyName As String
Private mReturnedCompanyNumber As String
Private mCompanyStatus As String
Private mCompanyType As String
Private mRegisteredAddress As String
Private mNumberMatch As String
Private mNameMatch As String
Private mStatusCheck As String
Private mAddressMatch As String
Private mOverallResult As String

Private Sub Form_Load()

    On Error GoTo FormError

    If Len(Nz(Me.OpenArgs, vbNullString)) = 0 Or Not IsNumeric(Me.OpenArgs) Then
        MsgBox "The supplier archive record could not be identified.", _
               vbExclamation, "Companies House Verification"
        DoCmd.Close acForm, Me.name
        Exit Sub
    End If

    mArchiveID = CLng(Me.OpenArgs)

    SUPP_EnsureCompaniesHouseArchiveFields
    SUPP_EnsureUnifiedValidationFields
    LoadSubmittedSupplierDetails
    RunCompaniesHouseLookup

    Exit Sub

FormError:
    MsgBox "Companies House form could not be loaded." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Companies House Verification"

End Sub

Private Sub LoadSubmittedSupplierDetails()

    On Error GoTo LoadError

    Dim rs As DAO.Recordset
    Dim sql As String
    Dim submittedName As String
    Dim companyNumberValue As String

    sql = "SELECT * FROM [SUPP_tblSupplierArchive] WHERE [ID] = " & _
          CStr(mArchiveID) & ";"

    Set rs = CurrentDb.OpenRecordset(sql, dbOpenSnapshot)

    If rs.EOF Then
        MsgBox "The supplier could not be found in the archive.", _
               vbExclamation, "Companies House Verification"
        DoCmd.Close acForm, Me.name
        GoTo CleanExit
    End If

    Me.txtRequestRef.value = Nz(rs.fields("Title").value, vbNullString)

    submittedName = SUPP_RecordsetText(rs, "SupplierKnownAsName")
    If Len(Trim$(submittedName)) = 0 Then submittedName = SUPP_RecordsetText(rs, "AXSupplierName")
    If Len(Trim$(submittedName)) = 0 Then submittedName = SUPP_RecordsetText(rs, "CompanyName")

    companyNumberValue = SUPP_RecordsetText(rs, "CompanyRegistrationNo")
    mCompanyNumber = SUPP_NormaliseCompanyNumber(companyNumberValue)

    With Me.SUPP_subCompanyComparison.Form
        .Controls("txtSupplierName").value = submittedName
        .Controls("txtCompanyRegistrationNumber").value = mCompanyNumber
        .Controls("txtRegisteredName").value = Null
        .Controls("txtCompanyStatus").value = Null
    End With

    Me.txtSubmittedAddress.value = SUPP_GetSubmittedAddress(mArchiveID)
    Me.txtRegisteredAddress.value = Null

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Exit Sub

LoadError:
    MsgBox "Could not load the submitted supplier information." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Companies House Verification"
    Resume CleanExit

End Sub

Private Function SUPP_RecordsetText(ByVal rs As DAO.Recordset, _
                                    ByVal fieldName As String) As String
    On Error GoTo SafeExit
    SUPP_RecordsetText = Nz(rs.fields(fieldName).value, vbNullString)
SafeExit:
End Function

Private Sub RunCompaniesHouseLookup()

    On Error GoTo LookupError

    Dim apiCallSucceeded As Boolean
    Dim submittedName As String

    mHttpStatus = 0
    mResponseJson = vbNullString
    mStatusMessage = vbNullString
    mCompanyName = vbNullString
    mReturnedCompanyNumber = vbNullString
    mCompanyStatus = vbNullString
    mCompanyType = vbNullString
    mRegisteredAddress = vbNullString
    mNumberMatch = "NOT CHECKED"
    mNameMatch = "NOT CHECKED"
    mStatusCheck = "NOT CHECKED"
    mOverallResult = "CHECK IN PROGRESS"

    'Record that the Companies House check has been attempted.
    SUPP_VC_MarkCheckRun mArchiveID, "SUPP_CHCheckRun"

    Me.txtCHLookupStatus.value = "Contacting Companies House..."
    Me.txtRegisteredAddress.value = Null
    Me.txtCHNumberResult.value = "NOT CHECKED"
    Me.txtCHNameResult.value = "NOT CHECKED"
    Me.txtCHStatusResult.value = "NOT CHECKED"
    Me.txtCHOverallResult.value = mOverallResult
    mAddressMatch = "NOT CHECKED"

    SUPP_SetValidationColour Me.txtCHNumberResult, "NOT CHECKED"
    SUPP_SetValidationColour Me.txtCHNameResult, "NOT CHECKED"
    SUPP_SetValidationColour Me.txtCHStatusResult, "NOT CHECKED"
    SUPP_SetValidationColour Me.txtCHOverallResult, "NOT CHECKED"
    SUPP_SetValidationColour Me.txtSubmittedAddress, "NOT CHECKED"
    SUPP_SetValidationColour Me.txtRegisteredAddress, "NOT CHECKED"
    SUPP_SetValidationColour Me.SUPP_subCompanyComparison.Form.Controls("txtSupplierName"), "NOT CHECKED"
    SUPP_SetValidationColour Me.SUPP_subCompanyComparison.Form.Controls("txtCompanyRegistrationNumber"), "NOT CHECKED"
    SUPP_SetValidationColour Me.SUPP_subCompanyComparison.Form.Controls("txtRegisteredName"), "NOT CHECKED"
    SUPP_SetValidationColour Me.SUPP_subCompanyComparison.Form.Controls("txtCompanyStatus"), "NOT CHECKED"

    If Len(Trim$(mCompanyNumber)) = 0 Then
        mStatusMessage = "Company Registration Number is mandatory."
        mOverallResult = "VALIDATION STOPPED"
        Me.txtCHLookupStatus.value = mStatusMessage
        Me.txtCHOverallResult.value = mOverallResult
        SaveCompaniesHouseAudit
        Exit Sub
    End If

    apiCallSucceeded = SUPP_GetCompaniesHouseProfile( _
        mCompanyNumber, mResponseJson, mHttpStatus, mStatusMessage)

    If Not apiCallSucceeded Then
        mOverallResult = "LOOKUP FAILED"
        Me.txtCHLookupStatus.value = mStatusMessage
        Me.txtCHOverallResult.value = mOverallResult
        SaveCompaniesHouseAudit
        Exit Sub
    End If

    mCompanyName = SUPP_JsonStringValue(mResponseJson, "company_name")
    mReturnedCompanyNumber = SUPP_JsonStringValue(mResponseJson, "company_number")
    mCompanyStatus = SUPP_JsonStringValue(mResponseJson, "company_status")
    mCompanyType = SUPP_JsonStringValue(mResponseJson, "type")
    mRegisteredAddress = SUPP_JsonCompanyAddress(mResponseJson)

    With Me.SUPP_subCompanyComparison.Form
        .Controls("txtRegisteredName").value = mCompanyName
        .Controls("txtCompanyStatus").value = mCompanyStatus
    End With

    Me.txtRegisteredAddress.value = mRegisteredAddress

    submittedName = Nz(Me.SUPP_subCompanyComparison.Form.Controls("txtSupplierName").value, vbNullString)

    If SUPP_NormaliseCompanyNumber(mCompanyNumber) = _
       SUPP_NormaliseCompanyNumber(mReturnedCompanyNumber) Then
        mNumberMatch = "MATCH"
    Else
        mNumberMatch = "MISMATCH"
    End If

    If SUPP_NormaliseCompanyNameForMatch(submittedName) = _
       SUPP_NormaliseCompanyNameForMatch(mCompanyName) And Len(mCompanyName) > 0 Then
        mNameMatch = "MATCH"
    Else
        mNameMatch = "REVIEW REQUIRED"
    End If

    If LCase$(Trim$(mCompanyStatus)) = "active" Then
        mStatusCheck = "ACTIVE"
    ElseIf LCase$(Trim$(mCompanyStatus)) = "dissolved" Then
        mStatusCheck = "DISSOLVED"
    Else
        mStatusCheck = "REVIEW REQUIRED"
    End If

    mAddressMatch = SUPP_CompareAddressValues( _
        Nz(Me.txtSubmittedAddress.value, vbNullString), mRegisteredAddress)

    If mNumberMatch = "MISMATCH" Or mStatusCheck = "DISSOLVED" Then
        mOverallResult = "FAIL"
    ElseIf mNumberMatch = "MATCH" And _
           mNameMatch = "MATCH" And _
           mStatusCheck = "ACTIVE" And _
           mAddressMatch = "MATCH" Then
        mOverallResult = "PASS"
    Else
        mOverallResult = "REVIEW REQUIRED"
    End If

    Me.txtCHNumberResult.value = mNumberMatch
    Me.txtCHNameResult.value = mNameMatch
    Me.txtCHStatusResult.value = mStatusCheck
    Me.txtCHOverallResult.value = mOverallResult
    Me.txtCHLookupStatus.value = mStatusMessage

    SUPP_SetValidationColour Me.txtCHNumberResult, mNumberMatch
    SUPP_SetValidationColour Me.txtCHNameResult, mNameMatch
    SUPP_SetValidationColour Me.txtCHStatusResult, mStatusCheck
    SUPP_SetValidationColour Me.txtCHOverallResult, mOverallResult
    SUPP_SetValidationColour Me.txtSubmittedAddress, mAddressMatch
    SUPP_SetValidationColour Me.txtRegisteredAddress, mAddressMatch

    With Me.SUPP_subCompanyComparison.Form
        SUPP_SetValidationColour .Controls("txtCompanyRegistrationNumber"), mNumberMatch
        SUPP_SetValidationColour .Controls("txtSupplierName"), mNameMatch
        SUPP_SetValidationColour .Controls("txtRegisteredName"), mNameMatch
        SUPP_SetValidationColour .Controls("txtCompanyStatus"), mStatusCheck
    End With

    SaveCompaniesHouseAudit
    Exit Sub

LookupError:
    mStatusMessage = "The Companies House lookup could not be completed. Error " & _
                     Err.Number & ": " & Err.description
    mOverallResult = "LOOKUP FAILED"

    On Error Resume Next
    Me.txtCHLookupStatus.value = mStatusMessage
    Me.txtCHOverallResult.value = mOverallResult
    SaveCompaniesHouseAudit

End Sub

Private Sub SaveCompaniesHouseAudit()

    On Error GoTo SaveError

    Dim rs As DAO.Recordset

    Set rs = CurrentDb.OpenRecordset( _
        "SELECT * FROM [SUPP_tblSupplierArchive] WHERE [ID] = " & _
        CStr(mArchiveID) & ";", dbOpenDynaset)

    If rs.EOF Then GoTo CleanExit

    rs.Edit
    rs.fields("SUPP_CHCompanyName").value = SUPP_NullIfBlank(mCompanyName)
    rs.fields("SUPP_CHCompanyNumber").value = SUPP_NullIfBlank(mReturnedCompanyNumber)
    rs.fields("SUPP_CHCompanyStatus").value = SUPP_NullIfBlank(mCompanyStatus)
    rs.fields("SUPP_CHCompanyType").value = SUPP_NullIfBlank(mCompanyType)
    rs.fields("SUPP_CHRegisteredAddress").value = SUPP_NullIfBlank(mRegisteredAddress)
    rs.fields("SUPP_CHNumberMatch").value = mNumberMatch
    rs.fields("SUPP_CHNameMatch").value = mNameMatch
    rs.fields("SUPP_CHAddressMatch").value = mAddressMatch
    rs.fields("SUPP_CHValidationResult").value = mOverallResult
    rs.fields("SUPP_ValidationOverall").value = mOverallResult
    rs.fields("SUPP_CHAPIStatus").value = _
        IIf(mHttpStatus > 0, CStr(mHttpStatus) & " - ", vbNullString) & mStatusMessage
    rs.fields("SUPP_CHCheckedDate").value = Now()
    rs.Update

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Exit Sub

SaveError:
    MsgBox "The Companies House result was retrieved but could not be saved." & _
           vbCrLf & "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Companies House Audit"
    Resume CleanExit

End Sub

Private Function SUPP_NullIfBlank(ByVal value As String) As Variant
    If Len(Trim$(value)) = 0 Then
        SUPP_NullIfBlank = Null
    Else
        SUPP_NullIfBlank = value
    End If
End Function

Private Sub cmdRetryLookup_Click()
    RunCompaniesHouseLookup
End Sub

Private Sub cmdOpenCompaniesHouse_Click()

    If Len(mCompanyNumber) = 0 Then Exit Sub

    Application.FollowHyperlink _
        "https://find-and-update.company-information.service.gov.uk/company/" & _
        SUPP_NormaliseCompanyNumber(mCompanyNumber)

End Sub

Private Sub cmdClose_Click()
    DoCmd.Close acForm, Me.name
End Sub

'Normalise names for Companies House comparison only.
'Retains the existing normalisation rules, then applies consistent casing
'and legal-suffix/bracket handling to both names.
Private Function SUPP_NormaliseCompanyNameForMatch(ByVal value As String) As String

    Dim re As Object

    value = SUPP_NormaliseCompanyName(value)

    'Remove bracket characters while preserving word separation.
    value = Replace(value, "(", " ")
    value = Replace(value, ")", " ")
    value = Replace(value, "[", " ")
    value = Replace(value, "]", " ")

    'Convert to Title Case, then standardise the legal suffix.
    value = StrConv(Trim$(value), vbProperCase)

    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.IgnoreCase = True
    re.pattern = "\bLimited\b"
    value = re.Replace(value, "Ltd")

    'Collapse spaces introduced by removing brackets.
    Do While InStr(value, "  ") > 0
        value = Replace(value, "  ", " ")
    Loop

    SUPP_NormaliseCompanyNameForMatch = Trim$(value)

End Function








