Attribute VB_Name = "SUPP_BuildVATCheckForm_mod"
Option Compare Database
Option Explicit

'============================================================
' SUPPLIER CHECKING TOOL - HMRC VAT FORM BUILDER
'
' Creates:
'   Form: SUPP_frmVATCheck
'   Main form button: SUPP_cmdOpenVATCheck
'
' Uses the existing CheckHMRCVAT function in Module9.
' Uses archive fields NewVATNo / CurrentVATNo.
' Does not alter the existing Companies House button or form.
'
' Run once:
'   SUPP_BuildVATCheckForm
'============================================================

Private Const SUPP_VAT_FORM As String = "SUPP_frmVATCheck"
Private Const SUPP_MAIN_FORM As String = "Main"
Private Const SUPP_ARCHIVE_TABLE As String = "SUPP_tblSupplierArchive"

Private Const SUPP_MARGIN As Long = 360
Private Const SUPP_GAP As Long = 180
Private Const SUPP_LABEL_H As Long = 240
Private Const SUPP_TEXT_H As Long = 390
Private Const SUPP_BUTTON_H As Long = 480

Public Sub SUPP_BuildVATCheckForm()

    On Error GoTo BuildError

    Dim frm As Access.Form
    Dim oldFormName As String
    Dim mainWasOpen As Boolean
    Dim stage As String

    stage = "Checking archive table"
    If Not SUPP_VAT_TableExists(SUPP_ARCHIVE_TABLE) Then
        Err.Raise vbObjectError + 7100, , _
            "The table " & SUPP_ARCHIVE_TABLE & " was not found."
    End If

    stage = "Ensuring VAT audit fields"
    SUPP_EnsureUnifiedValidationFields

    stage = "Closing any existing VAT form"
    If SUPP_VAT_IsFormLoaded(SUPP_VAT_FORM) Then
        DoCmd.Close acForm, SUPP_VAT_FORM, acSaveYes
    End If

    stage = "Backing up the Main form"
    mainWasOpen = SUPP_VAT_IsFormLoaded(SUPP_MAIN_FORM)
    If mainWasOpen Then DoCmd.Close acForm, SUPP_MAIN_FORM, acSaveYes
    SUPP_VAT_BackupForm SUPP_MAIN_FORM

    stage = "Creating the VAT form"
    Set frm = CreateForm
    oldFormName = frm.name

    SUPP_VAT_ConfigureForm frm

    stage = "Saving and naming the VAT form"
    DoCmd.Save acForm, oldFormName
    DoCmd.Close acForm, oldFormName, acSaveYes

    If StrComp(oldFormName, SUPP_VAT_FORM, vbTextCompare) <> 0 Then
        If SUPP_VAT_FormExists(SUPP_VAT_FORM) Then
            DoCmd.DeleteObject acForm, SUPP_VAT_FORM
        End If
        DoCmd.Rename SUPP_VAT_FORM, acForm, oldFormName
    End If

    stage = "Adding the VAT button to Main"
    DoCmd.OpenForm SUPP_MAIN_FORM, acDesign, , , , acHidden
    SUPP_VAT_AddMainButton Forms(SUPP_MAIN_FORM)
    DoCmd.Close acForm, SUPP_MAIN_FORM, acSaveYes

    MsgBox "HMRC VAT form created successfully." & vbCrLf & vbCrLf & _
           "Form: " & SUPP_VAT_FORM & vbCrLf & _
           "Button added to: " & SUPP_MAIN_FORM & vbCrLf & vbCrLf & _
           "The existing Companies House validation button has not been changed.", _
           vbInformation, "Supplier VAT Form Builder"

    Exit Sub

BuildError:
    Dim errNo As Long
    Dim errText As String
    errNo = Err.Number
    errText = Err.description

    On Error Resume Next
    If Not frm Is Nothing Then
        If SUPP_VAT_IsFormLoaded(oldFormName) Then _
            DoCmd.Close acForm, oldFormName, acSaveNo
    End If
    If SUPP_VAT_IsFormLoaded(SUPP_MAIN_FORM) Then _
        DoCmd.Close acForm, SUPP_MAIN_FORM, acSaveNo

    MsgBox "The VAT form builder stopped." & vbCrLf & vbCrLf & _
           "Stage: " & stage & vbCrLf & _
           "Error " & errNo & ": " & errText, _
           vbCritical, "Supplier VAT Form Builder"
End Sub

Private Sub SUPP_VAT_ConfigureForm(ByVal frm As Access.Form)

    Dim y As Long
    Dim formWidth As Long
    Dim fullWidth As Long
    Dim halfWidth As Long
    Dim rightX As Long
    Dim ctl As Object

    formWidth = 15000
    fullWidth = formWidth - (SUPP_MARGIN * 2)
    halfWidth = (fullWidth - SUPP_GAP) \ 2
    rightX = SUPP_MARGIN + halfWidth + SUPP_GAP

    frm.Caption = "Supplier VAT Verification"
    frm.RecordSource = vbNullString
    frm.DefaultView = acDefViewSingle
    frm.Width = formWidth
    frm.PopUp = True
    frm.Modal = True
    frm.AutoCenter = True
    frm.AutoResize = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.DividingLines = False
    frm.ScrollBars = 2
    frm.OnLoad = "=SUPP_VATFormLoad()"

    y = 360
    SUPP_VAT_AddLabel frm, "SUPP_lblTitle", _
        "HMRC VAT VERIFICATION", SUPP_MARGIN, y, fullWidth, 420, True
    y = y + 600

    SUPP_VAT_AddLabel frm, "SUPP_lblRequestRef", _
        "SUPPLIER REQUEST", SUPP_MARGIN, y, 2100, SUPP_LABEL_H, False
    Set ctl = SUPP_VAT_AddTextBox(frm, "SUPP_txtRequestRef", _
        SUPP_MARGIN + 2250, y - 45, fullWidth - 2250, SUPP_TEXT_H, False)
    SUPP_VAT_StyleTextBox ctl, True
    y = y + 600

    SUPP_VAT_AddLabel frm, "SUPP_lblSupplierName", _
        "SUPPLIER NAME", SUPP_MARGIN, y, halfWidth, SUPP_LABEL_H, False
    SUPP_VAT_AddLabel frm, "SUPP_lblVATNumber", _
        "VAT NUMBER", rightX, y, halfWidth, SUPP_LABEL_H, False
    y = y + 270

    Set ctl = SUPP_VAT_AddTextBox(frm, "SUPP_txtSupplierName", _
        SUPP_MARGIN, y, halfWidth, SUPP_TEXT_H, False)
    SUPP_VAT_StyleTextBox ctl, True
    Set ctl = SUPP_VAT_AddTextBox(frm, "SUPP_txtVATNumber", _
        rightX, y, halfWidth, SUPP_TEXT_H, False)
    SUPP_VAT_StyleTextBox ctl, False
    y = y + 650

    SUPP_VAT_AddLabel frm, "SUPP_lblSupplierAddress", _
        "ADDRESS SUBMITTED BY SUPPLIER", SUPP_MARGIN, y, halfWidth, SUPP_LABEL_H, False
    SUPP_VAT_AddLabel frm, "SUPP_lblRegisteredAddress", _
        "HMRC REGISTERED ADDRESS", rightX, y, halfWidth, SUPP_LABEL_H, False
    y = y + 270

    Set ctl = SUPP_VAT_AddTextBox(frm, "SUPP_txtSupplierAddress", _
        SUPP_MARGIN, y, halfWidth, 1050, True)
    SUPP_VAT_StyleTextBox ctl, True
    Set ctl = SUPP_VAT_AddTextBox(frm, "SUPP_txtRegisteredAddress", _
        rightX, y, halfWidth, 1050, True)
    SUPP_VAT_StyleTextBox ctl, True
    y = y + 1350

    SUPP_VAT_AddLabel frm, "SUPP_lblHMRCName", _
        "REGISTERED BUSINESS NAME", SUPP_MARGIN, y, fullWidth, SUPP_LABEL_H, False
    y = y + 270
    Set ctl = SUPP_VAT_AddTextBox(frm, "SUPP_txtRegisteredName", _
        SUPP_MARGIN, y, fullWidth, SUPP_TEXT_H, False)
    SUPP_VAT_StyleTextBox ctl, True
    y = y + 650

    SUPP_VAT_AddLabel frm, "SUPP_lblNameMatch", _
        "NAME COMPARISON", SUPP_MARGIN, y, fullWidth, SUPP_LABEL_H, False
    y = y + 270
    Set ctl = SUPP_VAT_AddTextBox(frm, "SUPP_txtNameComparison", _
        SUPP_MARGIN, y, fullWidth, SUPP_TEXT_H, False)
    SUPP_VAT_StyleTextBox ctl, True
    y = y + 650

    SUPP_VAT_AddLabel frm, "SUPP_lblStatus", _
        "HMRC RESULT", SUPP_MARGIN, y, fullWidth, SUPP_LABEL_H, True
    y = y + 270
    Set ctl = SUPP_VAT_AddTextBox(frm, "SUPP_txtVATStatus", _
        SUPP_MARGIN, y, fullWidth, 570, False)
    SUPP_VAT_StyleTextBox ctl, True
    ctl.fontSize = 14
    ctl.FontBold = True
    y = y + 780

    SUPP_VAT_AddLabel frm, "SUPP_lblDetails", _
        "CHECK DETAILS", SUPP_MARGIN, y, fullWidth, SUPP_LABEL_H, False
    y = y + 270
    Set ctl = SUPP_VAT_AddTextBox(frm, "SUPP_txtHMRCDetails", _
        SUPP_MARGIN, y, fullWidth, 1050, True)
    SUPP_VAT_StyleTextBox ctl, True
    y = y + 1350

    SUPP_VAT_AddButton frm, "SUPP_cmdRunVATCheck", _
        "CHECK VAT WITH HMRC", SUPP_MARGIN, y, 3300, _
        "=SUPP_RunVATCheck()"
    SUPP_VAT_AddButton frm, "SUPP_cmdCloseVATForm", _
        "CLOSE", SUPP_MARGIN + 3600, y, 1800, _
        "=SUPP_CloseVATForm()"

    frm.Section(acDetail).Height = y + SUPP_BUTTON_H + 450

End Sub

Private Sub SUPP_VAT_AddMainButton(ByVal frm As Access.Form)

    Dim ctl As Object
    Dim referenceButton As Object
    Dim buttonLeft As Long
    Dim buttonTop As Long

    Set ctl = SUPP_VAT_GetControl(frm, "SUPP_cmdOpenVATCheck")

    If ctl Is Nothing Then
        Set referenceButton = SUPP_VAT_GetControl(frm, "ButtonVal")

        If Not referenceButton Is Nothing Then
            buttonLeft = referenceButton.Left + referenceButton.Width + 240
            buttonTop = referenceButton.Top
        Else
            buttonLeft = SUPP_MARGIN
            buttonTop = frm.Section(acDetail).Height + 120
            frm.Section(acDetail).Height = buttonTop + SUPP_BUTTON_H + 240
        End If

        Set ctl = Application.CreateControl(frm.name, acCommandButton, _
            acDetail, , "SUPP_cmdOpenVATCheck", buttonLeft, buttonTop, 2700, SUPP_BUTTON_H)
    End If

    ctl.Caption = "CHECK VAT"
    ctl.OnClick = "=SUPP_OpenVATCheck()"
    ctl.Visible = True
    ctl.FontName = "Calibri"
    ctl.fontSize = 9
    ctl.FontBold = True

End Sub

Private Function SUPP_VAT_AddTextBox( _
    ByVal frm As Access.Form, ByVal controlName As String, _
    ByVal leftPos As Long, ByVal topPos As Long, _
    ByVal controlWidth As Long, ByVal controlHeight As Long, _
    ByVal multiLine As Boolean) As Object

    Dim ctl As Object
    Set ctl = Application.CreateControl(frm.name, acTextBox, acDetail, , _
        controlName, leftPos, topPos, controlWidth, controlHeight)

    ctl.name = controlName
    ctl.ControlSource = vbNullString
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = controlHeight
    ctl.EnterKeyBehavior = IIf(multiLine, 1, 0)
    ctl.ScrollBars = IIf(multiLine, 2, 0)
    ctl.TabStop = False

    Set SUPP_VAT_AddTextBox = ctl
End Function

Private Sub SUPP_VAT_AddLabel( _
    ByVal frm As Access.Form, ByVal controlName As String, _
    ByVal captionText As String, ByVal leftPos As Long, _
    ByVal topPos As Long, ByVal controlWidth As Long, _
    ByVal controlHeight As Long, ByVal heading As Boolean)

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

Private Sub SUPP_VAT_AddButton( _
    ByVal frm As Access.Form, ByVal controlName As String, _
    ByVal captionText As String, ByVal leftPos As Long, _
    ByVal topPos As Long, ByVal controlWidth As Long, _
    ByVal onClickExpression As String)

    Dim ctl As Object
    Set ctl = Application.CreateControl(frm.name, acCommandButton, acDetail, , _
        controlName, leftPos, topPos, controlWidth, SUPP_BUTTON_H)

    ctl.name = controlName
    ctl.Caption = captionText
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = SUPP_BUTTON_H
    ctl.OnClick = onClickExpression
    ctl.FontName = "Calibri"
    ctl.fontSize = 9
    ctl.FontBold = True
End Sub

Private Sub SUPP_VAT_StyleTextBox(ByVal ctl As Object, ByVal locked As Boolean)
    ctl.FontName = "Calibri"
    ctl.fontSize = 10
    ctl.BackColor = RGB(248, 250, 252)
    ctl.ForeColor = RGB(35, 48, 62)
    ctl.BorderStyle = 1
    ctl.SpecialEffect = 0
    ctl.locked = locked
    ctl.Enabled = True
    ctl.TabStop = Not locked
End Sub

Private Function SUPP_VAT_GetControl(ByVal frm As Access.Form, _
                                     ByVal controlName As String) As Object
    On Error Resume Next
    Set SUPP_VAT_GetControl = frm.Controls(controlName)
    On Error GoTo 0
End Function

Private Function SUPP_VAT_FormExists(ByVal formName As String) As Boolean
    On Error Resume Next
    SUPP_VAT_FormExists = (CurrentProject.AllForms(formName).name = formName)
    On Error GoTo 0
End Function

Private Function SUPP_VAT_TableExists(ByVal tableName As String) As Boolean
    Dim tdf As DAO.TableDef
    On Error Resume Next
    Set tdf = CurrentDb.TableDefs(tableName)
    SUPP_VAT_TableExists = (Err.Number = 0 And Not tdf Is Nothing)
    Err.Clear
    Set tdf = Nothing
    On Error GoTo 0
End Function

Public Sub SUPP_EnsureUnifiedValidationFields()

    On Error GoTo AuditError

    Dim db As DAO.Database
    Set db = CurrentDb
    db.TableDefs.Refresh

    SUPP_VAT_EnsureField db, SUPP_ARCHIVE_TABLE, _
        "SUPP_VATStatus", dbText, 30
    SUPP_VAT_EnsureField db, SUPP_ARCHIVE_TABLE, _
        "SUPP_VATRegisteredName", dbText, 255
    SUPP_VAT_EnsureField db, SUPP_ARCHIVE_TABLE, _
        "SUPP_VATRegisteredAddress", dbMemo
    SUPP_VAT_EnsureField db, SUPP_ARCHIVE_TABLE, _
        "SUPP_VATCheckDetails", dbMemo
    SUPP_VAT_EnsureField db, SUPP_ARCHIVE_TABLE, _
        "SUPP_VATCheckedDate", dbDate
    SUPP_VAT_EnsureField db, SUPP_ARCHIVE_TABLE, _
        "SUPP_VATNameMatch", dbText, 30
    SUPP_VAT_EnsureField db, SUPP_ARCHIVE_TABLE, _
        "SUPP_VATAddressMatch", dbText, 30
    SUPP_VAT_EnsureField db, SUPP_ARCHIVE_TABLE, _
        "SUPP_CHAddressMatch", dbText, 30
    SUPP_VAT_EnsureField db, SUPP_ARCHIVE_TABLE, _
        "SUPP_ValidationOverall", dbText, 30

    db.TableDefs.Refresh
    Set db = Nothing
    Exit Sub

AuditError:
    Dim errNo As Long
    Dim errDescription As String
    errNo = Err.Number
    errDescription = Err.description
    Set db = Nothing
    Err.Raise errNo, "SUPP_EnsureUnifiedValidationFields", errDescription

End Sub

Private Sub SUPP_VAT_EnsureField( _
    ByVal db As DAO.Database, _
    ByVal tableName As String, _
    ByVal fieldName As String, _
    ByVal fieldType As DAO.DataTypeEnum, _
    Optional ByVal fieldSize As Long = 0)

    On Error GoTo FieldError

    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field

    Set tdf = db.TableDefs(tableName)

    On Error Resume Next
    Set fld = tdf.fields(fieldName)
    On Error GoTo FieldError

    If fld Is Nothing Then
        If fieldSize > 0 Then
            Set fld = tdf.CreateField(fieldName, fieldType, fieldSize)
        Else
            Set fld = tdf.CreateField(fieldName, fieldType)
        End If
        tdf.fields.Append fld
        tdf.fields.Refresh
    End If

    Set fld = Nothing
    Set tdf = Nothing
    Exit Sub

FieldError:
    Dim errNo As Long
    Dim errDescription As String
    errNo = Err.Number
    errDescription = Err.description
    Set fld = Nothing
    Set tdf = Nothing
    Err.Raise errNo, "SUPP_VAT_EnsureField (" & fieldName & ")", errDescription

End Sub

Private Sub SUPP_VAT_BackupForm(ByVal formName As String)

    Dim backupPath As String
    backupPath = CurrentProject.path & "\SUPP_FormBackup_" & formName & "_" & _
                 Format$(Now(), "yyyymmdd_hhnnss") & ".txt"
    Application.SaveAsText acForm, formName, backupPath
End Sub

'============================================================
' PUBLIC FORM ACTIONS
' These are expression-based event handlers. No form class
' module or Trust Center VBA-project access is required.
'============================================================

Public Function SUPP_OpenVATCheck() As Boolean
    'Standalone VAT button on Main: use the same latest-import rule as Validate Data.
    On Error GoTo OpenError

    Dim rs As DAO.Recordset
    Dim archiveID As Long

    Set rs = CurrentDb.OpenRecordset( _
        "SELECT TOP 1 [ID] FROM [" & SUPP_ARCHIVE_TABLE & "] " & _
        "ORDER BY [SUPP_ImportedDate] DESC, [ID] DESC;", dbOpenSnapshot)

    If rs.EOF Then
        MsgBox "There are no imported supplier requests to check.", _
               vbInformation, "Supplier VAT Check"
        GoTo CleanExit
    End If

    archiveID = CLng(rs.fields("ID").value)
    rs.Close
    Set rs = Nothing

    SUPP_OpenVATCheck = SUPP_OpenVATCheckForID(archiveID)

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Exit Function

OpenError:
    MsgBox "Could not open the VAT verification form." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Supplier VAT Check"
    Resume CleanExit
End Function

Public Function SUPP_OpenVATCheckForCurrent() As Boolean
    'Companies House form button: use the exact archive ID passed to GTIN.OpenArgs.
    On Error GoTo OpenError

    If Not SUPP_VAT_IsFormLoaded("GTIN") Then
        Err.Raise vbObjectError + 7120, , "The Companies House form is not open."
    End If

    If Not IsNumeric(Nz(Forms("GTIN").OpenArgs, vbNullString)) Then
        Err.Raise vbObjectError + 7121, , "The current supplier archive ID is unavailable."
    End If

    SUPP_OpenVATCheckForCurrent = _
        SUPP_OpenVATCheckForID(CLng(Forms("GTIN").OpenArgs))
    Exit Function

OpenError:
    MsgBox "Could not identify or open the VAT verification form." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Supplier VAT Check"
End Function

Public Function SUPP_OpenVATCheckForID(ByVal archiveID As Long) As Boolean
    On Error GoTo OpenError

    If archiveID <= 0 Then Err.Raise vbObjectError + 7121, , "Invalid supplier archive ID."

    If SUPP_VAT_IsFormLoaded(SUPP_VAT_FORM) Then
        DoCmd.Close acForm, SUPP_VAT_FORM, acSaveNo
    End If

    DoCmd.OpenForm SUPP_VAT_FORM, acNormal, , , acFormReadOnly, _
                   acWindowNormal, CStr(archiveID)

    SUPP_OpenVATCheckForID = True
    Exit Function

OpenError:
    MsgBox "Could not open the VAT verification form." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Supplier VAT Check"
End Function

Private Function SUPP_VAT_IsFormLoaded(ByVal formName As String) As Boolean
    Dim obj As AccessObject

    For Each obj In CurrentProject.AllForms
        If StrComp(obj.name, formName, vbTextCompare) = 0 Then
            SUPP_VAT_IsFormLoaded = obj.IsLoaded
            Exit Function
        End If
    Next obj

    SUPP_VAT_IsFormLoaded = False
End Function

Public Function SUPP_VATFormLoad() As Boolean

    On Error GoTo LoadError

    Dim frm As Access.Form
    Dim archiveID As Long
    Dim rs As DAO.Recordset
    Dim VATNumber As String
    Dim supplierName As String
    Dim supplierAddress As String

    Set frm = Forms(SUPP_VAT_FORM)
    SUPP_EnsureUnifiedValidationFields

    If Not IsNumeric(Nz(frm.OpenArgs, vbNullString)) Then
        Err.Raise vbObjectError + 7110, , "Supplier archive ID was not supplied."
    End If

    archiveID = CLng(frm.OpenArgs)

    Set rs = CurrentDb.OpenRecordset( _
        "SELECT * FROM [" & SUPP_ARCHIVE_TABLE & "] WHERE [ID]=" & archiveID & ";", _
        dbOpenSnapshot)

    If rs.EOF Then Err.Raise vbObjectError + 7111, , _
        "Supplier archive record " & archiveID & " was not found."

    frm.Controls("SUPP_txtRequestRef").value = Nz(rs.fields("Title").value, "")
    supplierName = SUPP_VAT_ReadFirstField(rs, _
        Array("SupplierKnownAsName", "AXSupplierName", "CompanyName"))
    VATNumber = SUPP_VAT_ReadFirstField(rs, Array("NewVATNo", "CurrentVATNo"))
    supplierAddress = SUPP_GetSubmittedAddress(archiveID)

    frm.Controls("SUPP_txtSupplierName").value = supplierName
    frm.Controls("SUPP_txtVATNumber").value = SUPP_FormatVATNumber(VATNumber)
    frm.Controls("SUPP_txtSupplierAddress").value = supplierAddress
    frm.Controls("SUPP_txtRegisteredName").value = Null
    frm.Controls("SUPP_txtRegisteredAddress").value = Null
    frm.Controls("SUPP_txtNameComparison").value = "NOT CHECKED"
    frm.Controls("SUPP_txtVATStatus").value = "NOT CHECKED"
    frm.Controls("SUPP_txtHMRCDetails").value = _
        "Review the supplier details, then select CHECK VAT WITH HMRC."
    SUPP_SetValidationColour frm.Controls("SUPP_txtVATStatus"), "NOT CHECKED"
    SUPP_SetValidationColour frm.Controls("SUPP_txtNameComparison"), "NOT CHECKED"
    SUPP_SetValidationColour frm.Controls("SUPP_txtVATNumber"), "NOT CHECKED"
    SUPP_SetValidationColour frm.Controls("SUPP_txtSupplierName"), "NOT CHECKED"
    SUPP_SetValidationColour frm.Controls("SUPP_txtRegisteredName"), "NOT CHECKED"
    SUPP_SetValidationColour frm.Controls("SUPP_txtSupplierAddress"), "NOT CHECKED"
    SUPP_SetValidationColour frm.Controls("SUPP_txtRegisteredAddress"), "NOT CHECKED"

    If Len(Trim$(VATNumber)) = 0 Then
        frm.Controls("SUPP_txtVATStatus").value = "VAT NUMBER MISSING"
        SUPP_SetValidationColour frm.Controls("SUPP_txtVATStatus"), "MISSING"
        SUPP_SetValidationColour frm.Controls("SUPP_txtVATNumber"), "MISSING"
        frm.Controls("SUPP_txtHMRCDetails").value = _
            "No VAT number was found in NewVATNo or CurrentVATNo."
    End If

    SUPP_VATFormLoad = True

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set frm = Nothing
    Exit Function

LoadError:
    MsgBox "Could not load supplier details for the VAT check." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Supplier VAT Check"
    Resume CleanExit
End Function

Public Function SUPP_RunVATCheck() As Boolean

    On Error GoTo CheckError

    Dim frm As Access.Form
    Dim archiveID As Long
    Dim VATNumber As String
    Dim registeredName As String
    Dim registeredAddress As String
    Dim details As String
    Dim result As String
    Dim submittedName As String
    Dim nameComparison As String
    Dim addressComparison As String
    Dim overallResult As String
    Dim submittedAddress As String
    Dim rs As DAO.Recordset

    Set frm = Forms(SUPP_VAT_FORM)
    archiveID = CLng(frm.OpenArgs)
    VATNumber = Nz(frm.Controls("SUPP_txtVATNumber").value, "")
    submittedName = Nz(frm.Controls("SUPP_txtSupplierName").value, "")
    submittedAddress = Nz(frm.Controls("SUPP_txtSupplierAddress").value, "")

    frm.Controls("SUPP_txtVATStatus").value = "CHECK IN PROGRESS"
    frm.Controls("SUPP_txtHMRCDetails").value = "Contacting HMRC..."
    frm.Repaint

SUPP_VC_MarkCheckRun archiveID, "SUPP_VATCheckRun"
    result = CheckHMRCVAT(VATNumber, registeredName, registeredAddress, details)

    If result = "VALID" Then
        If SUPP_VAT_NormaliseName(submittedName) = _
           SUPP_VAT_NormaliseName(registeredName) Then
            nameComparison = "MATCH"
        Else
            nameComparison = "REVIEW REQUIRED"
        End If
    Else
        nameComparison = "NOT CHECKED"
    End If

    If result = "VALID" Then
        addressComparison = SUPP_CompareAddressValues(submittedAddress, registeredAddress)
    Else
        addressComparison = "NOT CHECKED"
    End If

    overallResult = SUPP_CalculateOverall( _
        Nz(DLookup("SUPP_CHValidationResult", SUPP_ARCHIVE_TABLE, "ID=" & archiveID), "NOT CHECKED"), _
        result, nameComparison, addressComparison)

    frm.Controls("SUPP_txtVATStatus").value = result
    frm.Controls("SUPP_txtRegisteredName").value = registeredName
    frm.Controls("SUPP_txtRegisteredAddress").value = registeredAddress
    frm.Controls("SUPP_txtNameComparison").value = nameComparison
    frm.Controls("SUPP_txtHMRCDetails").value = details

    SUPP_SetValidationColour frm.Controls("SUPP_txtVATStatus"), result
    SUPP_SetValidationColour frm.Controls("SUPP_txtNameComparison"), nameComparison
    SUPP_SetValidationColour frm.Controls("SUPP_txtVATNumber"), result
    SUPP_SetValidationColour frm.Controls("SUPP_txtSupplierName"), nameComparison
    SUPP_SetValidationColour frm.Controls("SUPP_txtRegisteredName"), nameComparison
    SUPP_SetValidationColour frm.Controls("SUPP_txtSupplierAddress"), addressComparison
    SUPP_SetValidationColour frm.Controls("SUPP_txtRegisteredAddress"), addressComparison

    Set rs = CurrentDb.OpenRecordset( _
        "SELECT * FROM [" & SUPP_ARCHIVE_TABLE & "] WHERE [ID]=" & archiveID & ";", _
        dbOpenDynaset)

    If Not rs.EOF Then
        rs.Edit
        rs.fields("SUPP_VATStatus").value = result
        rs.fields("SUPP_VATRegisteredName").value = SUPP_VAT_NullIfBlank(registeredName)
        rs.fields("SUPP_VATRegisteredAddress").value = SUPP_VAT_NullIfBlank(registeredAddress)
        rs.fields("SUPP_VATCheckDetails").value = SUPP_VAT_NullIfBlank(details)
        rs.fields("SUPP_VATCheckedDate").value = Now()
        rs.fields("SUPP_VATNameMatch").value = nameComparison
        rs.fields("SUPP_VATAddressMatch").value = addressComparison
        rs.fields("SUPP_ValidationOverall").value = overallResult
        rs.Update
    End If

    'Update the Companies House form's overall result while it remains open.
    If SUPP_VAT_IsFormLoaded("GTIN") Then
        If IsNumeric(Nz(Forms("GTIN").OpenArgs, vbNullString)) Then
            If CLng(Forms("GTIN").OpenArgs) = archiveID Then
                Forms("GTIN").Controls("txtCHOverallResult").value = overallResult
                SUPP_SetValidationColour Forms("GTIN").Controls("txtCHOverallResult"), overallResult
            End If
        End If
    End If

    SUPP_RunVATCheck = True

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set frm = Nothing
    Exit Function

CheckError:
    On Error Resume Next
    If Not frm Is Nothing Then
        frm.Controls("SUPP_txtVATStatus").value = "UNABLE TO VERIFY"
        SUPP_SetValidationColour frm.Controls("SUPP_txtVATStatus"), "UNABLE TO VERIFY"
        frm.Controls("SUPP_txtHMRCDetails").value = _
            "VAT check could not be completed. Error " & Err.Number & ": " & Err.description
    End If
    MsgBox "The HMRC VAT check could not be completed." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Supplier VAT Check"
    Resume CleanExit
End Function

Public Function SUPP_CloseVATForm() As Boolean
    On Error Resume Next
    DoCmd.Close acForm, SUPP_VAT_FORM, acSaveNo
    SUPP_CloseVATForm = True
End Function

Public Sub SUPP_SetValidationColour(ByVal ctl As Access.Control, ByVal result As String)
    On Error GoTo ColourError

    ctl.BackStyle = 1
    Select Case UCase$(Trim$(result))
        Case "PASS", "MATCH", "VALID", "ACTIVE", "SUCCESS"
            ctl.BackColor = RGB(217, 234, 211)
            ctl.ForeColor = RGB(39, 104, 51)
        Case "REVIEW REQUIRED", "UNABLE TO VERIFY", "NOT CHECKED", _
             "PENDING", "WARNING", "ADDRESS DIFFERENT", _
             "NOT ACTIVE", "INCOMPLETE", "LOOKUP FAILED", "VALIDATION STOPPED"
            ctl.BackColor = RGB(255, 229, 160)
            ctl.ForeColor = RGB(149, 96, 0)
        Case "FAIL", "INVALID", "FAILED", "DISSOLVED", "MISSING", "ERROR", "MISMATCH"
            ctl.BackColor = RGB(244, 204, 204)
            ctl.ForeColor = RGB(166, 28, 28)
        Case Else
            ctl.BackColor = RGB(248, 250, 252)
            ctl.ForeColor = RGB(35, 48, 62)
    End Select
    Exit Sub
ColourError:
    Debug.Print "SUPP_SetValidationColour: " & Err.Number & " - " & Err.description
End Sub

Public Function SUPP_CompareAddressValues(ByVal submittedAddress As String, _
                                          ByVal registeredAddress As String) As String
    Dim a As String, b As String
    a = SUPP_VAT_NormaliseAddress(submittedAddress)
    b = SUPP_VAT_NormaliseAddress(registeredAddress)

    If Len(a) = 0 Or Len(b) = 0 Then
        SUPP_CompareAddressValues = "NOT CHECKED"
    ElseIf a = b Then
        SUPP_CompareAddressValues = "MATCH"
    Else
        SUPP_CompareAddressValues = "ADDRESS DIFFERENT"
    End If
End Function


Private Function SUPP_VAT_NormaliseAddress(ByVal value As String) As String

    On Error GoTo NormaliseError

    Dim parts() As String
    Dim tokens As Object
    Dim token As String
    Dim ch As String
    Dim cleaned As String
    Dim keys As Variant
    Dim i As Long
    Dim j As Long
    Dim temp As String
    Dim result As String

    value = UCase$(Trim$(value))

    'Standardise common separators.
    value = Replace(value, vbCr, " ")
    value = Replace(value, vbLf, " ")
    value = Replace(value, vbTab, " ")
    value = Replace(value, ",", " ")
    value = Replace(value, ".", " ")
    value = Replace(value, "-", " ")
    value = Replace(value, "/", " ")
    value = Replace(value, "'", " ")

    'Keep only letters and numbers.
    For i = 1 To Len(value)

        ch = Mid$(value, i, 1)

        If (ch >= "A" And ch <= "Z") Or _
           (ch >= "0" And ch <= "9") Or ch = " " Then

            cleaned = cleaned & ch

        Else
            cleaned = cleaned & " "
        End If

    Next i

    'Create a unique collection of address components.
    Set tokens = CreateObject("Scripting.Dictionary")
    tokens.CompareMode = vbTextCompare

    parts = Split(cleaned, " ")

    For i = LBound(parts) To UBound(parts)

        token = Trim$(parts(i))

        If Len(token) > 0 Then

            'Ignore country names and abbreviations.
            Select Case token

                Case "GB", "UK", "UNITED", "KINGDOM", _
                     "GREAT", "BRITAIN", "ENGLAND", _
                     "SCOTLAND", "WALES", "NORTHERN", _
                     "IRELAND"

                    'Country information is not used
                    'to determine whether the address matches.

                Case Else

                    If Not tokens.exists(token) Then
                        tokens.Add token, True
                    End If

            End Select

        End If

    Next i

    'Sort the components alphabetically.
    If tokens.count > 0 Then

        keys = tokens.keys

        For i = LBound(keys) To UBound(keys) - 1

            For j = i + 1 To UBound(keys)

                If StrComp(CStr(keys(i)), _
                           CStr(keys(j)), vbTextCompare) > 0 Then

                    temp = CStr(keys(i))
                    keys(i) = keys(j)
                    keys(j) = temp

                End If

            Next j

        Next i

        'Build the final normalised address.
        For i = LBound(keys) To UBound(keys)

            If Len(result) > 0 Then
                result = result & " "
            End If

            result = result & CStr(keys(i))

        Next i

    End If

    SUPP_VAT_NormaliseAddress = result

    Set tokens = Nothing
    Exit Function

NormaliseError:

    Debug.Print "SUPP_VAT_NormaliseAddress: " & _
                Err.Number & " - " & Err.description

    SUPP_VAT_NormaliseAddress = vbNullString

    Set tokens = Nothing

End Function


Public Function SUPP_CalculateOverall(ByVal chResult As String, _
                                     ByVal vatResult As String, _
                                     ByVal vatNameResult As String, _
                                     ByVal vatAddressResult As String) As String
    Dim failed As Boolean, review As Boolean
    chResult = UCase$(Trim$(chResult))
    vatResult = UCase$(Trim$(vatResult))
    vatNameResult = UCase$(Trim$(vatNameResult))
    vatAddressResult = UCase$(Trim$(vatAddressResult))

    If chResult = "FAIL" Or chResult = "INVALID" Or chResult = "DISSOLVED" Then failed = True
    If vatResult = "INVALID" Then failed = True
    If chResult <> "PASS" Then review = True
    If vatResult <> "VALID" Then review = True
    If vatNameResult <> "MATCH" Then review = True
    If vatAddressResult <> "MATCH" Then review = True

    If failed Then
        SUPP_CalculateOverall = "FAIL"
    ElseIf review Then
        SUPP_CalculateOverall = "REVIEW REQUIRED"
    Else
        SUPP_CalculateOverall = "PASS"
    End If
End Function

Private Function SUPP_VAT_ReadFirstField(ByVal rs As DAO.Recordset, _
                                         ByVal fieldNames As Variant) As String
    Dim i As Long
    For i = LBound(fieldNames) To UBound(fieldNames)
        On Error Resume Next
        SUPP_VAT_ReadFirstField = Nz(rs.fields(CStr(fieldNames(i))).value, "")
        If Err.Number = 0 And Len(Trim$(SUPP_VAT_ReadFirstField)) > 0 Then
            On Error GoTo 0
            Exit Function
        End If
        Err.Clear
        On Error GoTo 0
    Next i
End Function

Private Function SUPP_VAT_NormaliseName(ByVal value As String) As String
    value = UCase$(Trim$(value))
    value = Replace(value, "&", " AND ")
    value = Replace(value, ".", "")
    value = Replace(value, ",", "")
    value = Replace(value, "'", "")
    value = Replace(value, "-", " ")
    Do While InStr(value, "  ") > 0
        value = Replace(value, "  ", " ")
    Loop
    SUPP_VAT_NormaliseName = Trim$(value)
End Function

Private Function SUPP_VAT_NullIfBlank(ByVal value As String) As Variant
    If Len(Trim$(value)) = 0 Then
        SUPP_VAT_NullIfBlank = Null
    Else
        SUPP_VAT_NullIfBlank = value
    End If
End Function


Public Function SUPP_FormatVATNumber(ByVal VATNumber As String) As String

    Dim digits As String

    digits = UCase$(Trim$(VATNumber))
    digits = Replace(digits, "GB", "")
    digits = Replace(digits, " ", "")
    digits = Replace(digits, vbTab, "")
    digits = Replace(digits, "-", "")

    If Len(digits) = 9 And IsNumeric(digits) Then

        SUPP_FormatVATNumber = "GB " & _
            Left$(digits, 3) & " " & _
            Mid$(digits, 4, 4) & " " & _
            Right$(digits, 2)

    Else
        SUPP_FormatVATNumber = VATNumber
    End If

End Function




