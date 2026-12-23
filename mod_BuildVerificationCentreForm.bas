Attribute VB_Name = "mod_BuildVerificationCentreForm"
'============================================================
' SUPPLIER VERIFICATION CENTRE
'
' Creates SUPP_frmVerificationCentre and adds one button to Main.
' The existing individual check forms are retained.
'
' Persistent audit fields added to SUPP_tblSupplierArchive:
'   SUPP_CHCheckRun
'   SUPP_VATCheckRun
'   SUPP_BankCheckRun
'
' Existing checked-date fields are also populated at the moment
' each check is actually started:
'   SUPP_CHCheckedDate
'   SUPP_VATCheckedDate
'   SUPP_BankCheckedDate
'
' Run SUPP_BuildVerificationCentreForm once.
'============================================================
Option Compare Database
Option Explicit

Private Const SUPP_VC_FORM As String = "SUPP_frmVerificationCentre"
Private Const SUPP_VC_MAIN_FORM As String = "Main"
Private Const SUPP_VC_ARCHIVE_TABLE As String = "SUPP_tblSupplierArchive"
Private Const SUPP_VC_BUTTON_HEIGHT As Long = 480
Private Const SUPP_VC_MARGIN As Long = 450
Private Const SUPP_VC_GAP As Long = 240

'============================================================
' ONE-TIME FORM BUILDER
'============================================================
Public Sub SUPP_BuildVerificationCentreForm()
    On Error GoTo BuildError

    Dim frm As Access.Form
    Dim oldFormName As String
    Dim mainWasOpen As Boolean
    Dim stage As String

    stage = "Checking the supplier archive table"
    If Not SUPP_VC_TableExists(SUPP_VC_ARCHIVE_TABLE) Then
        Err.Raise vbObjectError + 7600, , _
            "The table " & SUPP_VC_ARCHIVE_TABLE & " was not found."
    End If

    stage = "Creating the persistent audit fields"
    SUPP_VC_EnsureAuditFields

    stage = "Building the supplier Address Check-up form"
    SUPP_AC_BuildAddressCheckupForm

    stage = "Closing an existing Verification Centre form"
    If SUPP_VC_IsFormLoaded(SUPP_VC_FORM) Then
        DoCmd.Close acForm, SUPP_VC_FORM, acSaveNo
    End If
    


    stage = "Creating the Verification Centre form"
    Set frm = CreateForm
    oldFormName = frm.name
    SUPP_VC_ConfigureCentreForm frm

    stage = "Saving the Verification Centre form"
    DoCmd.Save acForm, oldFormName
    DoCmd.Close acForm, oldFormName, acSaveYes

    If StrComp(oldFormName, SUPP_VC_FORM, vbTextCompare) <> 0 Then
        If SUPP_VC_FormExists(SUPP_VC_FORM) Then
            DoCmd.DeleteObject acForm, SUPP_VC_FORM
        End If
        DoCmd.Rename SUPP_VC_FORM, acForm, oldFormName
    End If

    stage = "Backing up and updating the Main form"
    mainWasOpen = SUPP_VC_IsFormLoaded(SUPP_VC_MAIN_FORM)
    If mainWasOpen Then DoCmd.Close acForm, SUPP_VC_MAIN_FORM, acSaveYes

    SUPP_VC_BackupForm SUPP_VC_MAIN_FORM
    DoCmd.OpenForm SUPP_VC_MAIN_FORM, acDesign, , , , acHidden
    SUPP_VC_AddMainButton Forms(SUPP_VC_MAIN_FORM)
    DoCmd.Close acForm, SUPP_VC_MAIN_FORM, acSaveYes

    If mainWasOpen Then DoCmd.OpenForm SUPP_VC_MAIN_FORM, acNormal

    MsgBox "Verification Centre created successfully." & vbCrLf & vbCrLf & _
           "Form: " & SUPP_VC_FORM & vbCrLf & _
           "Main form: one new Verification Centre button" & vbCrLf & _
           "Previous individual buttons: hidden, not deleted" & vbCrLf & vbCrLf & _
           "The three audit fields are stored against each supplier archive record.", _
           vbInformation, "Supplier Verification Centre"

    Set frm = Nothing
    Exit Sub

BuildError:
    Dim errNo As Long
    Dim errText As String
    errNo = Err.Number
    errText = Err.description

    On Error Resume Next
    If Not frm Is Nothing Then
        If Len(oldFormName) > 0 Then
            If SUPP_VC_IsFormLoaded(oldFormName) Then _
                DoCmd.Close acForm, oldFormName, acSaveNo
        End If
    End If
    If SUPP_VC_IsFormLoaded(SUPP_VC_MAIN_FORM) Then _
        DoCmd.Close acForm, SUPP_VC_MAIN_FORM, acSaveNo
    If mainWasOpen Then DoCmd.OpenForm SUPP_VC_MAIN_FORM, acNormal

    MsgBox "The Verification Centre builder stopped." & vbCrLf & vbCrLf & _
           "Stage: " & stage & vbCrLf & _
           "Error " & errNo & ": " & errText, _
           vbCritical, "Supplier Verification Centre"
End Sub

Private Sub SUPP_VC_ConfigureCentreForm(ByVal frm As Access.Form)
    Dim y As Long
    Dim formWidth As Long
    Dim fullWidth As Long
    Dim buttonWidth As Long
    Dim labelWidth As Long
    Dim ctl As Object

    formWidth = 10500
    fullWidth = formWidth - (SUPP_VC_MARGIN * 2)
    buttonWidth = 3000
    labelWidth = 2350

    frm.Caption = "Supplier Verification Centre"
    frm.RecordSource = vbNullString
    frm.DefaultView = acDefViewSingle
    frm.Width = formWidth
    frm.PopUp = True
    frm.Modal = False
    frm.AutoCenter = True
    frm.AutoResize = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.DividingLines = False
    frm.ScrollBars = 0
    frm.OnLoad = "=SUPP_VC_FormLoad()"

    y = 420
    SUPP_VC_AddLabel frm, "SUPP_VC_lblTitle", _
        "SUPPLIER VERIFICATION CENTRE", SUPP_VC_MARGIN, y, fullWidth, 480, True
    y = y + 720

    SUPP_VC_AddLabel frm, "SUPP_VC_lblRequest", _
        "SUPPLIER REQUEST", SUPP_VC_MARGIN, y, labelWidth, 270, False
    Set ctl = SUPP_VC_AddTextBox(frm, "SUPP_VC_txtRequest", _
        SUPP_VC_MARGIN + labelWidth + 150, y - 60, _
        fullWidth - labelWidth - 150, 390)
    SUPP_VC_StyleReadOnly ctl
    y = y + 570

    SUPP_VC_AddLabel frm, "SUPP_VC_lblSupplier", _
        "SUPPLIER NAME", SUPP_VC_MARGIN, y, labelWidth, 270, False
    Set ctl = SUPP_VC_AddTextBox(frm, "SUPP_VC_txtSupplier", _
        SUPP_VC_MARGIN + labelWidth + 150, y - 60, _
        fullWidth - labelWidth - 150, 390)
    SUPP_VC_StyleReadOnly ctl
    y = y + 570

    SUPP_VC_AddLabel frm, "SUPP_VC_lblArchiveID", _
        "ARCHIVE RECORD ID", SUPP_VC_MARGIN, y, labelWidth, 270, False
    Set ctl = SUPP_VC_AddTextBox(frm, "SUPP_VC_txtArchiveID", _
        SUPP_VC_MARGIN + labelWidth + 150, y - 60, _
        fullWidth - labelWidth - 150, 390)
    SUPP_VC_StyleReadOnly ctl
    y = y + 840

    SUPP_VC_AddLabel frm, "SUPP_VC_lblCH", _
        "COMPANIES HOUSE", SUPP_VC_MARGIN, y, buttonWidth, 270, True
    SUPP_VC_AddLabel frm, "SUPP_VC_lblVAT", _
        "VAT VERIFICATION", SUPP_VC_MARGIN + buttonWidth + SUPP_VC_GAP, y, buttonWidth, 270, True
    SUPP_VC_AddLabel frm, "SUPP_VC_lblBank", _
        "BANK DETAILS", SUPP_VC_MARGIN + (buttonWidth + SUPP_VC_GAP) * 2, y, buttonWidth, 270, True
    y = y + 390

    Call SUPP_VC_AddButton(frm, "SUPP_VC_cmdCH", "OPEN COMPANIES HOUSE", _
        SUPP_VC_MARGIN, y, buttonWidth, "=SUPP_VC_RunCompaniesHouse()")
    Call SUPP_VC_AddButton(frm, "SUPP_VC_cmdVAT", "OPEN VAT CHECK", _
        SUPP_VC_MARGIN + buttonWidth + SUPP_VC_GAP, y, buttonWidth, "=SUPP_VC_RunVAT()")
    Call SUPP_VC_AddButton(frm, "SUPP_VC_cmdBank", "OPEN BANK CHECK", _
        SUPP_VC_MARGIN + (buttonWidth + SUPP_VC_GAP) * 2, y, buttonWidth, "=SUPP_VC_RunBank()")
    y = y + 660

    SUPP_VC_AddLabel frm, "SUPP_VC_lblCHStatus", _
        "COMPANIES HOUSE STATUS", SUPP_VC_MARGIN, y, buttonWidth, 270, False
    SUPP_VC_AddLabel frm, "SUPP_VC_lblVATStatus", _
        "VAT STATUS", SUPP_VC_MARGIN + buttonWidth + SUPP_VC_GAP, y, buttonWidth, 270, False
    SUPP_VC_AddLabel frm, "SUPP_VC_lblBankStatus", _
        "BANK STATUS", SUPP_VC_MARGIN + (buttonWidth + SUPP_VC_GAP) * 2, y, buttonWidth, 270, False
    y = y + 330

    Set ctl = SUPP_VC_AddTextBox(frm, "SUPP_VC_txtCHStatus", _
        SUPP_VC_MARGIN, y, buttonWidth, 450)
    SUPP_VC_StyleReadOnly ctl
    Set ctl = SUPP_VC_AddTextBox(frm, "SUPP_VC_txtVATStatus", _
        SUPP_VC_MARGIN + buttonWidth + SUPP_VC_GAP, y, buttonWidth, 450)
    SUPP_VC_StyleReadOnly ctl
    Set ctl = SUPP_VC_AddTextBox(frm, "SUPP_VC_txtBankStatus", _
        SUPP_VC_MARGIN + (buttonWidth + SUPP_VC_GAP) * 2, y, buttonWidth, 450)
    SUPP_VC_StyleReadOnly ctl
    y = y + 900

    SUPP_VC_AddButton frm, "SUPP_VC_cmdRefresh", "REFRESH STATUS", _
        SUPP_VC_MARGIN, y, 2400, "=SUPP_VC_RefreshCentre()"
    SUPP_VC_AddButton frm, "SUPP_VC_cmdClose", "CLOSE CENTRE", _
        SUPP_VC_MARGIN + 2700, y, 2400, "=SUPP_VC_CloseCentre()"
    SUPP_VC_AddButton frm, "SUPP_VC_cmdAddressCheckup", "ADDRESS CHECK-UP", _
        SUPP_VC_MARGIN + 5400, y, 3000, "=SUPP_AC_OpenAddressCheckup()"

    frm.Section(acDetail).Height = y + SUPP_VC_BUTTON_HEIGHT + 420
End Sub

Private Sub SUPP_VC_AddMainButton(ByVal frm As Access.Form)
    Dim ctl As Object
    Dim referenceButton As Object
    Dim buttonLeft As Long
    Dim buttonTop As Long
    Dim buttonWidth As Long

    'Hide the old individual launch buttons. They are retained in the form
    'so their existing event code is not destroyed.
    SUPP_VC_SetControlVisible frm, "ButtonVal", False
    SUPP_VC_SetControlVisible frm, "Command139", False
    SUPP_VC_SetControlVisible frm, "ButtonBankDetails", False
    SUPP_VC_SetControlVisible frm, "SUPP_cmdOpenVATCheck", False

    Set ctl = SUPP_VC_GetControl(frm, "SUPP_cmdOpenVerificationCentre")
    If ctl Is Nothing Then
        Set referenceButton = SUPP_VC_GetControl(frm, "ButtonVal")
        If referenceButton Is Nothing Then
            buttonLeft = SUPP_VC_MARGIN
            buttonTop = 360
        Else
            buttonLeft = referenceButton.Left
            buttonTop = referenceButton.Top
        End If

        buttonWidth = 3600
        Set ctl = Application.CreateControl(frm.name, acCommandButton, _
            acDetail, , "SUPP_cmdOpenVerificationCentre", _
            buttonLeft, buttonTop, buttonWidth, SUPP_VC_BUTTON_HEIGHT)
    End If

    ctl.name = "SUPP_cmdOpenVerificationCentre"
    ctl.Caption = "SUPPLIER VERIFICATION CENTRE"
    ctl.OnClick = "=SUPP_OpenVerificationCentre()"
    ctl.Visible = True
    ctl.FontName = "Calibri"
    ctl.fontSize = 9
    ctl.FontBold = True
End Sub

'============================================================
' ARCHIVE AUDIT FIELDS
'============================================================
Public Sub SUPP_VC_EnsureAuditFields()
    Dim db As DAO.Database
    Set db = CurrentDb
    db.TableDefs.Refresh

    SUPP_VC_EnsureField db, SUPP_VC_ARCHIVE_TABLE, "SUPP_CHCheckRun", dbBoolean
    SUPP_VC_EnsureField db, SUPP_VC_ARCHIVE_TABLE, "SUPP_VATCheckRun", dbBoolean
    SUPP_VC_EnsureField db, SUPP_VC_ARCHIVE_TABLE, "SUPP_BankCheckRun", dbBoolean

    'These date fields are already referenced by the existing export code.
    'Ensuring them here also makes the audit timestamp write safe.
    SUPP_VC_EnsureField db, SUPP_VC_ARCHIVE_TABLE, "SUPP_CHCheckedDate", dbDate
    SUPP_VC_EnsureField db, SUPP_VC_ARCHIVE_TABLE, "SUPP_VATCheckedDate", dbDate
    SUPP_VC_EnsureField db, SUPP_VC_ARCHIVE_TABLE, "SUPP_BankCheckedDate", dbDate

    db.TableDefs.Refresh
    Set db = Nothing
End Sub

Private Sub SUPP_VC_EnsureField(ByVal db As DAO.Database, _
                                ByVal tableName As String, _
                                ByVal fieldName As String, _
                                ByVal fieldType As DAO.DataTypeEnum)
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field

    Set tdf = db.TableDefs(tableName)
    Set fld = Nothing

    On Error Resume Next
    Set fld = tdf.fields(fieldName)
    On Error GoTo 0

    If fld Is Nothing Then
        Set fld = tdf.CreateField(fieldName, fieldType)
        If fieldType = dbBoolean Then fld.DefaultValue = "False"
        tdf.fields.Append fld
        tdf.fields.Refresh
    End If

    Set fld = Nothing
    Set tdf = Nothing
End Sub

'Call this at the point the actual check starts, not when its window opens.
'The corresponding checked-date field is stamped at the same time.
Public Sub SUPP_VC_MarkCheckRun(ByVal archiveID As Long, ByVal auditField As String)
    On Error GoTo MarkError

    Dim dateField As String
    Dim rs As DAO.Recordset

    If archiveID <= 0 Then Err.Raise vbObjectError + 7610, , "Invalid supplier archive ID."

    Select Case UCase$(Trim$(auditField))
        Case "SUPP_CHCHECKRUN"
            auditField = "SUPP_CHCheckRun"
            dateField = "SUPP_CHCheckedDate"
        Case "SUPP_VATCHECKRUN"
            auditField = "SUPP_VATCheckRun"
            dateField = "SUPP_VATCheckedDate"
        Case "SUPP_BANKCHECKRUN"
            auditField = "SUPP_BankCheckRun"
            dateField = "SUPP_BankCheckedDate"
        Case Else
            Err.Raise vbObjectError + 7611, , "Unknown verification audit field: " & auditField
    End Select

    SUPP_VC_EnsureAuditFields

    Set rs = CurrentDb.OpenRecordset( _
        "SELECT * FROM [" & SUPP_VC_ARCHIVE_TABLE & "] WHERE [ID]=" & archiveID & ";", _
        dbOpenDynaset)

    If rs.EOF Then Err.Raise vbObjectError + 7612, , _
        "Supplier archive record " & archiveID & " was not found."

    rs.Edit
    rs.fields(auditField).value = True
    rs.fields(dateField).value = Now()
    rs.Update

    rs.Close
    Set rs = Nothing
    SUPP_VC_RefreshCentre
    Exit Sub

MarkError:
    Dim errNo As Long
    Dim errText As String
    errNo = Err.Number
    errText = Err.description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Err.Raise errNo, "SUPP_VC_MarkCheckRun", errText
End Sub

'============================================================
' MAIN FORM ENTRY POINT AND CENTRE FORM ACTIONS
'============================================================
Public Function SUPP_OpenVerificationCentre() As Boolean
    On Error GoTo openError

    Dim rs As DAO.Recordset
    Dim archiveID As Long
    Dim duplicateResult As String
    Dim duplicateDetails As String

    SUPP_VC_EnsureAuditFields

    'Discard any old results window so it cannot continue showing a request
    'that has since been removed from the local archive.
    If SUPP_VC_IsFormLoaded("frmSUPP_AXDuplicateResults") Then
        DoCmd.Close acForm, "frmSUPP_AXDuplicateResults", acSaveNo
    End If

    'Select the latest remaining archived request that still exists in SharePoint.
    'If the most recent archive row was deleted, the next remaining request wins.
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT TOP 1 A.[ID] " & _
        "FROM [" & SUPP_VC_ARCHIVE_TABLE & "] AS A " & _
        "INNER JOIN [App Main] AS S ON A.[ID] = S.[ID] " & _
        "WHERE Nz(S.[Title], '') Not Like '*DEVELOPER TEST*' " & _
        "AND Nz(S.[Title], '') Not Like '*PLS IGNORE*' " & _
        "ORDER BY A.[SUPP_ImportedDate] DESC, A.[ID] DESC;", dbOpenSnapshot)

    If rs.EOF Then
        If SUPP_VC_IsFormLoaded(SUPP_VC_FORM) Then
            DoCmd.Close acForm, SUPP_VC_FORM, acSaveNo
        End If
        MsgBox "No request loaded." & vbCrLf & vbCrLf & _
               "There are no remaining genuine supplier requests in the local archive to verify.", _
               vbInformation, "Supplier Verification Centre"
        GoTo CleanExit
    End If

    archiveID = CLng(rs.fields("ID").value)
    rs.Close
    Set rs = Nothing

    'Close any previously displayed centre before running the gate check.
    If SUPP_VC_IsFormLoaded(SUPP_VC_FORM) Then
        DoCmd.Close acForm, SUPP_VC_FORM, acSaveNo
    End If

    'Run the AX duplicate check before the Verification Centre is displayed.
    'Only PASS is allowed through. Duplicates and check failures block entry.
    duplicateResult = SUPP_CheckAXSupplierDuplicates(archiveID)

    If StrComp(duplicateResult, "PASS", vbTextCompare) <> 0 Then
        duplicateDetails = Nz(DLookup( _
            "[SUPP_AXDuplicateDetails]", SUPP_VC_ARCHIVE_TABLE, _
            "[ID]=" & archiveID), vbNullString)

        If StrComp(duplicateResult, "DUPLICATE FOUND", vbTextCompare) = 0 Then
            'Open a dedicated results window with copyable AX supplier codes.
            'The request's supplier name is used as the heading, not an AX name lookup.
            If Not SUPP_AXD_ShowDuplicateResults(archiveID) Then
                MsgBox "DUPLICATE SUPPLIER FOUND" & vbCrLf & vbCrLf & _
                       "This supplier already appears to exist in AX." & vbCrLf & _
                       "The Supplier Verification Centre has not been opened." & _
                       vbCrLf & vbCrLf & duplicateDetails, _
                       vbCritical, "Duplicate Supplier"
            End If
        Else
            MsgBox "The AX duplicate check could not be completed." & vbCrLf & _
                   "The Supplier Verification Centre has not been opened." & _
                   vbCrLf & vbCrLf & duplicateDetails, _
                   vbCritical, "Supplier Duplicate Check"
        End If
        GoTo CleanExit
    End If

    DoCmd.OpenForm SUPP_VC_FORM, acNormal, , , acFormEdit, _
                   acWindowNormal, CStr(archiveID)
    SUPP_OpenVerificationCentre = True

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Exit Function

openError:
    MsgBox "Could not open the Supplier Verification Centre." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "Supplier Verification Centre"
    Resume CleanExit
End Function

Public Function SUPP_VC_FormLoad() As Boolean
    On Error GoTo LoadError

    Dim archiveID As Long
    Dim rs As DAO.Recordset

    SUPP_VC_EnsureAuditFields
    If Not IsNumeric(Nz(Forms(SUPP_VC_FORM).OpenArgs, vbNullString)) Then
        Err.Raise vbObjectError + 7620, , "Supplier archive ID was not supplied."
    End If

    archiveID = CLng(Forms(SUPP_VC_FORM).OpenArgs)
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT * FROM [" & SUPP_VC_ARCHIVE_TABLE & "] WHERE [ID]=" & archiveID & ";", _
        dbOpenSnapshot)

    If rs.EOF Then Err.Raise vbObjectError + 7621, , _
        "Supplier archive record " & archiveID & " was not found."

    Forms(SUPP_VC_FORM).Controls("SUPP_VC_txtRequest").value = Nz(rs.fields("Title").value, vbNullString)
    Forms(SUPP_VC_FORM).Controls("SUPP_VC_txtSupplier").value = _
        SUPP_VC_ReadFirstField(rs, Array("SupplierKnownAsName", "AXSupplierName", "CompanyName"))
    Forms(SUPP_VC_FORM).Controls("SUPP_VC_txtArchiveID").value = archiveID

    rs.Close
    Set rs = Nothing
    SUPP_VC_RefreshCentre
    SUPP_VC_FormLoad = True
    Exit Function

LoadError:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    MsgBox "Could not load the supplier details in the Verification Centre." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Supplier Verification Centre"
End Function

Public Function SUPP_VC_RefreshCentre() As Boolean
    On Error GoTo RefreshError

    Dim archiveID As Long
    If Not SUPP_VC_IsFormLoaded(SUPP_VC_FORM) Then Exit Function
    If Not IsNumeric(Nz(Forms(SUPP_VC_FORM).OpenArgs, vbNullString)) Then Exit Function

    archiveID = CLng(Forms(SUPP_VC_FORM).OpenArgs)
    Forms(SUPP_VC_FORM).Controls("SUPP_VC_txtCHStatus").value = _
        IIf(SUPP_VC_IsCheckRun(archiveID, "SUPP_CHCheckRun"), "COMPLETED", "NOT RUN")
    Forms(SUPP_VC_FORM).Controls("SUPP_VC_txtVATStatus").value = _
        IIf(SUPP_VC_IsCheckRun(archiveID, "SUPP_VATCheckRun"), "COMPLETED", "NOT RUN")
    Forms(SUPP_VC_FORM).Controls("SUPP_VC_txtBankStatus").value = _
        IIf(SUPP_VC_IsCheckRun(archiveID, "SUPP_BankCheckRun"), "COMPLETED", "NOT RUN")

    SUPP_VC_RefreshCentre = True
    Exit Function

RefreshError:
    Debug.Print "SUPP_VC_RefreshCentre: " & Err.Number & " - " & Err.description
End Function

Private Function SUPP_VC_IsCheckRun(ByVal archiveID As Long, ByVal fieldName As String) As Boolean
    SUPP_VC_IsCheckRun = CBool(Nz(DLookup("[" & fieldName & "]", _
        SUPP_VC_ARCHIVE_TABLE, "[ID]=" & archiveID), False))
End Function

Public Function SUPP_VC_RunCompaniesHouse() As Boolean
    On Error GoTo CheckError

    Dim archiveID As Long
    Dim rs As DAO.Recordset
    Dim companyNumber As String

    archiveID = SUPP_VC_GetCurrentArchiveID()
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT [CompanyRegistrationNo] FROM [" & SUPP_VC_ARCHIVE_TABLE & "] " & _
        "WHERE [ID]=" & archiveID & ";", dbOpenSnapshot)

    If rs.EOF Then Err.Raise vbObjectError + 7630, , "Supplier archive record was not found."
    companyNumber = Trim$(Nz(rs.fields("CompanyRegistrationNo").value, vbNullString))
    rs.Close
    Set rs = Nothing

    If Len(companyNumber) = 0 Then
        MsgBox "A Companies House check cannot be opened because the Company Registration Number is missing.", _
               vbExclamation, "Companies House Verification"
        Exit Function
    End If

    SUPP_VC_SetTempVar "SUPP_CompaniesHouseArchiveID", archiveID
    SUPP_VC_SetTempVar "SUPP_CurrentArchiveID", archiveID

    If SUPP_VC_IsFormLoaded("GTIN") Then
        If Nz(Forms("GTIN").OpenArgs, vbNullString) = CStr(archiveID) Then
            DoCmd.SelectObject acForm, "GTIN"
            SUPP_VC_RunCompaniesHouse = True
            Exit Function
        Else
            DoCmd.Close acForm, "GTIN", acSaveNo
        End If
    End If

    DoCmd.OpenForm "GTIN", acNormal, , , acFormEdit, acWindowNormal, CStr(archiveID)
    SUPP_VC_RunCompaniesHouse = True
    Exit Function

CheckError:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    MsgBox "Could not open the Companies House verification form." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Companies House Verification"
End Function

Public Function SUPP_VC_RunVAT() As Boolean
    On Error GoTo CheckError

    Dim archiveID As Long
    archiveID = SUPP_VC_GetCurrentArchiveID()

    'Existing VAT opener accepts the exact archive record ID.
    SUPP_VC_RunVAT = SUPP_OpenVATCheckForID(archiveID)
    Exit Function

CheckError:
    MsgBox "Could not open the VAT verification form." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "VAT Verification"
End Function

Public Function SUPP_VC_RunBank() As Boolean
    On Error GoTo CheckError

    Dim archiveID As Long
    Dim requestRef As String

    archiveID = SUPP_VC_GetCurrentArchiveID()

    'Resolve the request reference from the exact archive record currently
    'displayed in the Verification Centre. Do not let the bank routine fall
    'back to whichever supplier happened to be imported most recently.
    requestRef = Trim$(Nz(DLookup( _
        "[Title]", SUPP_VC_ARCHIVE_TABLE, "[ID]=" & archiveID), vbNullString))

    If Len(requestRef) = 0 Then
        Err.Raise vbObjectError + 7650, "SUPP_VC_RunBank", _
                  "The request reference could not be read from archive record " & archiveID & "."
    End If

    SUPP_VC_SetTempVar "SUPP_CurrentArchiveID", archiveID
    SUPP_VC_SetTempVar "SUPP_BankVerificationArchiveID", archiveID

    'Pass the exact request reference through to the bank verification.
    SUPP_RunBankVerification requestRef

    SUPP_VC_RunBank = True
    Exit Function

CheckError:
    MsgBox "Could not open the bank verification form." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Bank Details Verification"
End Function

Public Function SUPP_VC_CloseCentre() As Boolean
    On Error Resume Next
    DoCmd.Close acForm, SUPP_VC_FORM, acSaveNo
    SUPP_VC_CloseCentre = True
End Function

Private Function SUPP_VC_GetCurrentArchiveID() As Long
    If Not SUPP_VC_IsFormLoaded(SUPP_VC_FORM) Then
        Err.Raise vbObjectError + 7640, , "The Verification Centre is not open."
    End If
    If Not IsNumeric(Nz(Forms(SUPP_VC_FORM).OpenArgs, vbNullString)) Then
        Err.Raise vbObjectError + 7641, , "The supplier archive ID is unavailable."
    End If
    SUPP_VC_GetCurrentArchiveID = CLng(Forms(SUPP_VC_FORM).OpenArgs)
End Function

Private Sub SUPP_VC_SetTempVar(ByVal varName As String, ByVal varValue As Variant)
    On Error Resume Next
    TempVars.Remove varName
    Err.Clear
    TempVars.Add varName, varValue
    On Error GoTo 0
End Sub

'============================================================
' CONTROL / FORM HELPERS
'============================================================
Private Function SUPP_VC_AddTextBox(ByVal frm As Access.Form, _
                                    ByVal controlName As String, _
                                    ByVal leftPos As Long, _
                                    ByVal topPos As Long, _
                                    ByVal controlWidth As Long, _
                                    ByVal controlHeight As Long) As Object
    Dim ctl As Object
    Set ctl = Application.CreateControl(frm.name, acTextBox, acDetail, , _
        controlName, leftPos, topPos, controlWidth, controlHeight)
    ctl.name = controlName
    ctl.ControlSource = vbNullString
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = controlHeight
    ctl.TabStop = False
    Set SUPP_VC_AddTextBox = ctl
End Function

Private Sub SUPP_VC_AddLabel(ByVal frm As Access.Form, _
                             ByVal controlName As String, _
                             ByVal captionText As String, _
                             ByVal leftPos As Long, _
                             ByVal topPos As Long, _
                             ByVal controlWidth As Long, _
                             ByVal controlHeight As Long, _
                             ByVal heading As Boolean)
    Dim ctl As Object
    Set ctl = Application.CreateControl(frm.name, acLabel, acDetail, , _
        controlName, leftPos, topPos, controlWidth, controlHeight)
    ctl.name = controlName
    ctl.Caption = captionText
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = controlHeight
    ctl.FontName = "Calibri"
    ctl.fontSize = IIf(heading, 11, 9)
    ctl.FontBold = heading
    ctl.ForeColor = RGB(55, 70, 85)
    ctl.BackStyle = 0
End Sub

Private Sub SUPP_VC_AddButton(ByVal frm As Access.Form, _
                              ByVal controlName As String, _
                              ByVal captionText As String, _
                              ByVal leftPos As Long, _
                              ByVal topPos As Long, _
                              ByVal controlWidth As Long, _
                              ByVal onClickExpression As String)
    Dim ctl As Object
    Set ctl = Application.CreateControl(frm.name, acCommandButton, acDetail, , _
        controlName, leftPos, topPos, controlWidth, SUPP_VC_BUTTON_HEIGHT)
    ctl.name = controlName
    ctl.Caption = captionText
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = SUPP_VC_BUTTON_HEIGHT
    ctl.OnClick = onClickExpression
    ctl.FontName = "Calibri"
    ctl.fontSize = 9
    ctl.FontBold = True
End Sub

Private Sub SUPP_VC_StyleReadOnly(ByVal ctl As Object)
    ctl.FontName = "Calibri"
    ctl.fontSize = 10
    ctl.BackColor = RGB(248, 250, 252)
    ctl.ForeColor = RGB(35, 48, 62)
    ctl.BorderStyle = 1
    ctl.SpecialEffect = 0
    ctl.locked = True
    ctl.Enabled = True
    ctl.TabStop = False
End Sub

Private Function SUPP_VC_GetControl(ByVal frm As Access.Form, _
                                    ByVal controlName As String) As Object
    On Error Resume Next
    Set SUPP_VC_GetControl = frm.Controls(controlName)
    On Error GoTo 0
End Function

Private Sub SUPP_VC_SetControlVisible(ByVal frm As Access.Form, _
                                       ByVal controlName As String, _
                                       ByVal makeVisible As Boolean)
    Dim ctl As Object
    Set ctl = SUPP_VC_GetControl(frm, controlName)
    If Not ctl Is Nothing Then ctl.Visible = makeVisible
    Set ctl = Nothing
End Sub

Private Function SUPP_VC_IsFormLoaded(ByVal formName As String) As Boolean
    Dim obj As AccessObject
    For Each obj In CurrentProject.AllForms
        If StrComp(obj.name, formName, vbTextCompare) = 0 Then
            SUPP_VC_IsFormLoaded = obj.IsLoaded
            Exit Function
        End If
    Next obj
End Function

Private Function SUPP_VC_FormExists(ByVal formName As String) As Boolean
    Dim obj As AccessObject
    For Each obj In CurrentProject.AllForms
        If StrComp(obj.name, formName, vbTextCompare) = 0 Then
            SUPP_VC_FormExists = True
            Exit Function
        End If
    Next obj
End Function

Private Function SUPP_VC_TableExists(ByVal tableName As String) As Boolean
    Dim tdf As DAO.TableDef
    On Error Resume Next
    Set tdf = CurrentDb.TableDefs(tableName)
    SUPP_VC_TableExists = (Err.Number = 0 And Not tdf Is Nothing)
    Err.Clear
    Set tdf = Nothing
    On Error GoTo 0
End Function

Private Function SUPP_VC_ReadFirstField(ByVal rs As DAO.Recordset, _
                                        ByVal fieldNames As Variant) As String
    Dim i As Long
    For i = LBound(fieldNames) To UBound(fieldNames)
        On Error Resume Next
        SUPP_VC_ReadFirstField = Nz(rs.fields(CStr(fieldNames(i))).value, vbNullString)
        If Err.Number = 0 And Len(Trim$(SUPP_VC_ReadFirstField)) > 0 Then
            On Error GoTo 0
            Exit Function
        End If
        Err.Clear
        On Error GoTo 0
    Next i
End Function

Private Sub SUPP_VC_BackupForm(ByVal formName As String)
    Dim backupFolder As String
    Dim backupPath As String

    backupFolder = CurrentProject.path & "\SUPP_FormBackup"
    If Dir$(backupFolder, vbDirectory) = vbNullString Then MkDir backupFolder

    backupPath = backupFolder & "\" & formName & "_" & _
                 Format$(Now(), "yyyymmdd_hhnnss") & ".txt"
    Application.SaveAsText acForm, formName, backupPath
End Sub
