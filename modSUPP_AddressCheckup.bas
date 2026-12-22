Attribute VB_Name = "modSUPP_AddressCheckup"
Option Compare Database
Option Explicit

'============================================================
' SUPPLIER ADDRESS CHECK-UP
'
' Builds an AX-style address-only editor.
' The current supplier's prepared AX address is loaded into
' unbound controls. Saving updates only the prepared record.
' The original SharePoint/archive submission is not changed.
'============================================================

Private Const SUPP_AC_FORM As String = "SUPP_frmAddressCheckup"
Private Const SUPP_AC_CENTRE_FORM As String = "SUPP_frmVerificationCentre"
Private Const SUPP_AC_PREP_TABLE As String = "SUPP_tblSupplierAXPrepared"
Private Const SUPP_AC_ARCHIVE_TABLE As String = "SUPP_tblSupplierArchive"

Private Const SUPP_AC_MARGIN As Long = 420
Private Const SUPP_AC_BUTTON_HEIGHT As Long = 420

'============================================================
' ONE-TIME FORM BUILDER
' Called automatically by SUPP_BuildVerificationCentreForm.
'============================================================
Public Sub SUPP_AC_BuildAddressCheckupForm()
    On Error GoTo BuildError

    Dim frm As Access.Form
    Dim oldFormName As String

    If SUPP_AC_IsFormLoaded(SUPP_AC_FORM) Then
        DoCmd.Close acForm, SUPP_AC_FORM, acSaveNo
    End If

    If SUPP_AC_FormExists(SUPP_AC_FORM) Then
        DoCmd.DeleteObject acForm, SUPP_AC_FORM
    End If

    Set frm = CreateForm
    oldFormName = frm.Name

    SUPP_AC_ConfigureForm frm

    DoCmd.Save acForm, oldFormName
    DoCmd.Close acForm, oldFormName, acSaveYes

    If StrComp(oldFormName, SUPP_AC_FORM, vbTextCompare) <> 0 Then
        If SUPP_AC_FormExists(SUPP_AC_FORM) Then
            DoCmd.DeleteObject acForm, SUPP_AC_FORM
        End If
        DoCmd.Rename SUPP_AC_FORM, acForm, oldFormName
    End If

    Set frm = Nothing
    Exit Sub

BuildError:
    Dim errNo As Long
    Dim errText As String

    errNo = Err.Number
    errText = Err.Description

    On Error Resume Next
    If Not frm Is Nothing Then
        If Len(oldFormName) > 0 Then
            If SUPP_AC_IsFormLoaded(oldFormName) Then
                DoCmd.Close acForm, oldFormName, acSaveNo
            End If
        End If
    End If
    Set frm = Nothing

    Err.Raise errNo, "SUPP_AC_BuildAddressCheckupForm", errText
End Sub


Private Sub SUPP_AC_ConfigureForm(ByVal frm As Access.Form)
    Dim y As Long
    Dim labelWidth As Long
    Dim inputLeft As Long
    Dim inputWidth As Long
    Dim ctl As Object
    Dim buildStep As String

    On Error GoTo ConfigureError

    buildStep = "Setting form caption"
    frm.Caption = "Edit address (1) - Supplier account"
    buildStep = "Setting RecordSource"
    frm.RecordSource = vbNullString
    buildStep = "Setting DefaultView"
    frm.DefaultView = acDefViewSingle
    buildStep = "Setting form Width"
    frm.Width = 9300
    buildStep = "Setting PopUp"
    frm.PopUp = True
    buildStep = "Setting Modal"
    frm.Modal = True
    buildStep = "Setting AutoCenter"
    frm.AutoCenter = True
    buildStep = "Setting AutoResize"
    frm.AutoResize = True
    buildStep = "Setting NavigationButtons"
    frm.NavigationButtons = False
    buildStep = "Setting RecordSelectors"
    frm.RecordSelectors = False
    buildStep = "Setting DividingLines"
    frm.DividingLines = False
    buildStep = "Setting ScrollBars"
    frm.ScrollBars = 0
    'Use Access default form border style for compatibility.
    buildStep = "Setting form OnLoad"
    frm.OnLoad = "=SUPP_AC_LoadForm()"

    labelWidth = 2300
    inputLeft = SUPP_AC_MARGIN + labelWidth + 120
    inputWidth = 5800
    y = 360

    buildStep = "Creating Location ID label"
    SUPP_AC_AddLabel frm, "SUPP_AC_lblLocationID", _
        "Location ID:", SUPP_AC_MARGIN, y + 60, labelWidth, 300, False
    buildStep = "Creating Location ID textbox"
    Set ctl = SUPP_AC_AddTextBox(frm, "SUPP_AC_txtLocationID", _
        inputLeft, y, inputWidth, 420)
    SUPP_AC_StyleControl ctl, True
    y = y + 570

    buildStep = "Creating Name or description label"
    SUPP_AC_AddLabel frm, "SUPP_AC_lblName", _
        "Name or description:", SUPP_AC_MARGIN, y + 60, labelWidth, 300, False
    buildStep = "Creating Name or description textbox"
    Set ctl = SUPP_AC_AddTextBox(frm, "SUPP_AC_txtLocationName", _
        inputLeft, y, inputWidth, 420)
    SUPP_AC_StyleControl ctl, False
    y = y + 720

    buildStep = "Creating Address heading"
    SUPP_AC_AddLabel frm, "SUPP_AC_lblAddress", _
        "Address", SUPP_AC_MARGIN, y, inputLeft + inputWidth - SUPP_AC_MARGIN, 360, True
    y = y + 480

    buildStep = "Creating Country/region label"
    SUPP_AC_AddLabel frm, "SUPP_AC_lblCountry", _
        "Country/region:", SUPP_AC_MARGIN + 180, y + 60, labelWidth - 180, 300, False
    buildStep = "Creating Country/region textbox"
    Set ctl = SUPP_AC_AddTextBox(frm, "SUPP_AC_txtCountryRegion", _
        inputLeft, y, inputWidth, 420)
    SUPP_AC_StyleControl ctl, True
    y = y + 570

    buildStep = "Creating Postcode label"
    SUPP_AC_AddLabel frm, "SUPP_AC_lblPostcode", _
        "Postcode:", SUPP_AC_MARGIN + 180, y + 60, labelWidth - 180, 300, False
    buildStep = "Creating Postcode textbox"
    Set ctl = SUPP_AC_AddTextBox(frm, "SUPP_AC_txtPostcode", _
        inputLeft, y, inputWidth, 420)
    SUPP_AC_StyleControl ctl, False
    y = y + 570

    buildStep = "Creating Street label"
    SUPP_AC_AddLabel frm, "SUPP_AC_lblStreet", _
        "Street:", SUPP_AC_MARGIN + 180, y + 60, labelWidth - 180, 300, False
    buildStep = "Creating Street textbox"
    Set ctl = SUPP_AC_AddTextBox(frm, "SUPP_AC_txtStreet", _
        inputLeft, y, inputWidth, 1420)
    SUPP_AC_StyleControl ctl, False
    buildStep = "Setting Street EnterKeyBehavior"
    ctl.EnterKeyBehavior = True
    buildStep = "Setting Street ScrollBars"
    ctl.ScrollBars = 2
    y = y + 1570

    buildStep = "Creating City label"
    SUPP_AC_AddLabel frm, "SUPP_AC_lblCity", _
        "City:", SUPP_AC_MARGIN + 180, y + 60, labelWidth - 180, 300, False
    buildStep = "Creating City textbox"
    Set ctl = SUPP_AC_AddTextBox(frm, "SUPP_AC_txtCity", _
        inputLeft, y, inputWidth, 420)
    SUPP_AC_StyleControl ctl, False
    y = y + 570

    buildStep = "Creating State label"
    SUPP_AC_AddLabel frm, "SUPP_AC_lblState", _
        "State:", SUPP_AC_MARGIN + 180, y + 60, labelWidth - 180, 300, False
    buildStep = "Creating State textbox"
    Set ctl = SUPP_AC_AddTextBox(frm, "SUPP_AC_txtState", _
        inputLeft, y, inputWidth, 420)
    SUPP_AC_StyleControl ctl, False
    y = y + 570

    buildStep = "Creating County label"
    SUPP_AC_AddLabel frm, "SUPP_AC_lblCounty", _
        "County:", SUPP_AC_MARGIN + 180, y + 60, labelWidth - 180, 300, False
    buildStep = "Creating County textbox"
    Set ctl = SUPP_AC_AddTextBox(frm, "SUPP_AC_txtCounty", _
        inputLeft, y, inputWidth, 420)
    SUPP_AC_StyleControl ctl, False
    y = y + 660

    buildStep = "Creating Primary checkbox"
    SUPP_AC_AddCheckBox frm, "SUPP_AC_chkPrimary", _
        "Primary", inputLeft, y, 1800, True
    y = y + 450

    buildStep = "Creating Primary for country checkbox"
    SUPP_AC_AddCheckBox frm, "SUPP_AC_chkPrimaryForCountry", _
        "Primary for country", inputLeft, y, 3000, True
    y = y + 780

    buildStep = "Creating OK button"
    SUPP_AC_AddButton frm, "SUPP_AC_cmdOK", "OK", _
        frm.Width - 3300, y, 1350, "=SUPP_AC_Save()"
    buildStep = "Creating Cancel button"
    SUPP_AC_AddButton frm, "SUPP_AC_cmdCancel", "Cancel", _
        frm.Width - 1770, y, 1350, "=SUPP_AC_Cancel()"

    buildStep = "Setting detail section height"
    frm.Section(acDetail).Height = y + SUPP_AC_BUTTON_HEIGHT + 420
    Exit Sub

ConfigureError:
    Err.Raise vbObjectError + 7890, "SUPP_AC_ConfigureForm", _
        "Failed while " & buildStep & ". Original error " & Err.Number & ": " & Err.Description
End Sub


'============================================================
' OPEN / LOAD / SAVE
'============================================================
Public Function SUPP_AC_OpenAddressCheckup() As Boolean
    On Error GoTo OpenError

    Dim archiveID As Long

    If Not SUPP_AC_IsFormLoaded(SUPP_AC_CENTRE_FORM) Then
        Err.Raise vbObjectError + 7810, , "The Supplier Verification Centre is not open."
    End If

    If Not IsNumeric(Nz(Forms(SUPP_AC_CENTRE_FORM).OpenArgs, vbNullString)) Then
        Err.Raise vbObjectError + 7811, , "The current supplier archive ID is unavailable."
    End If

    archiveID = CLng(Forms(SUPP_AC_CENTRE_FORM).OpenArgs)
    If archiveID <= 0 Then Err.Raise vbObjectError + 7812, , "The supplier archive ID is invalid."

    If Not SUPP_AC_FormExists(SUPP_AC_FORM) Then
        SUPP_AC_BuildAddressCheckupForm
    End If

    If SUPP_AC_IsFormLoaded(SUPP_AC_FORM) Then
        If Nz(Forms(SUPP_AC_FORM).OpenArgs, vbNullString) = CStr(archiveID) Then
            DoCmd.SelectObject acForm, SUPP_AC_FORM
            SUPP_AC_OpenAddressCheckup = True
            Exit Function
        Else
            DoCmd.Close acForm, SUPP_AC_FORM, acSaveNo
        End If
    End If

    DoCmd.OpenForm SUPP_AC_FORM, acNormal, , , acFormEdit, acWindowNormal, CStr(archiveID)
    SUPP_AC_OpenAddressCheckup = True
    Exit Function

OpenError:
    MsgBox "Could not open the Address Check-up form." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "Address Check-up"
End Function


Public Function SUPP_AC_LoadForm() As Boolean
    On Error GoTo LoadError

    Dim archiveID As Long
    Dim rs As DAO.Recordset
    Dim sqlText As String

    If Not IsNumeric(Nz(Forms(SUPP_AC_FORM).OpenArgs, vbNullString)) Then
        Err.Raise vbObjectError + 7820, , "The supplier archive ID was not supplied."
    End If

    archiveID = CLng(Forms(SUPP_AC_FORM).OpenArgs)
    If archiveID <= 0 Then Err.Raise vbObjectError + 7821, , "The supplier archive ID is invalid."

    'Ensure AX preparation exists for this exact imported supplier.
    If Not SUPP_AC_TableExists(SUPP_AC_PREP_TABLE) Then
        SUPP_PrepareSupplierForAX archiveID
    ElseIf DCount("*", SUPP_AC_PREP_TABLE, "[SUPP_ArchiveID]=" & archiveID) = 0 Then
        SUPP_PrepareSupplierForAX archiveID
    End If

    SUPP_AC_EnsurePrimaryCountryField
    CurrentDb.Execute _
        "UPDATE [" & SUPP_AC_PREP_TABLE & "] " & _
        "SET [VA_E_IsPrimaryForCountry]='YES' " & _
        "WHERE [SUPP_ArchiveID]=" & archiveID & _
        " AND ([VA_E_IsPrimaryForCountry] Is Null OR [VA_E_IsPrimaryForCountry]='');", _
        dbFailOnError

    sqlText = "SELECT * FROM [" & SUPP_AC_PREP_TABLE & "] " & _
              "WHERE [SUPP_ArchiveID]=" & archiveID & ";"
    Set rs = CurrentDb.OpenRecordset(sqlText, dbOpenSnapshot)

    If rs.EOF Then
        Err.Raise vbObjectError + 7822, , _
            "The prepared supplier address could not be found after preparation."
    End If

    With Forms(SUPP_AC_FORM)
        .Controls("SUPP_AC_txtLocationID").Value = Nz(rs.Fields("VA_E_Location").Value, vbNullString)
        .Controls("SUPP_AC_txtLocationName").Value = Nz(rs.Fields("VA_E_LocationName").Value, vbNullString)
        'AX expects the address country/region to be the ISO AX code GBR.
        .Controls("SUPP_AC_txtCountryRegion").Value = "GBR"
        .Controls("SUPP_AC_txtPostcode").Value = Nz(rs.Fields("VA_E_ZipCode").Value, vbNullString)
        .Controls("SUPP_AC_txtStreet").Value = Nz(rs.Fields("VA_E_Street").Value, vbNullString)
        .Controls("SUPP_AC_txtCity").Value = Nz(rs.Fields("VA_E_City").Value, vbNullString)
        .Controls("SUPP_AC_txtState").Value = Nz(rs.Fields("VA_E_State").Value, vbNullString)
        .Controls("SUPP_AC_txtCounty").Value = Nz(rs.Fields("VA_E_County").Value, vbNullString)
        .Controls("SUPP_AC_chkPrimary").Value = SUPP_AC_ToBoolean(rs.Fields("VA_E_IsPrimary").Value)
        .Controls("SUPP_AC_chkPrimaryForCountry").Value = _
            SUPP_AC_ToBoolean(rs.Fields("VA_E_IsPrimaryForCountry").Value)
    End With

    rs.Close
    Set rs = Nothing

    SUPP_AC_LoadForm = True
    Exit Function

LoadError:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    MsgBox "Could not load the supplier address." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "Address Check-up"
End Function


Public Function SUPP_AC_Save() As Boolean
    On Error GoTo SaveError

    Dim archiveID As Long
    Dim rs As DAO.Recordset
    Dim sqlText As String
    Dim locationName As String

    If Not IsNumeric(Nz(Forms(SUPP_AC_FORM).OpenArgs, vbNullString)) Then
        Err.Raise vbObjectError + 7830, , "The supplier archive ID is unavailable."
    End If

    archiveID = CLng(Forms(SUPP_AC_FORM).OpenArgs)
    locationName = Trim$(Nz(Forms(SUPP_AC_FORM).Controls("SUPP_AC_txtLocationName").Value, vbNullString))

    If Len(locationName) = 0 Then
        MsgBox "Name or description cannot be blank.", vbExclamation, "Address Check-up"
        Forms(SUPP_AC_FORM).Controls("SUPP_AC_txtLocationName").SetFocus
        Exit Function
    End If

    sqlText = "SELECT * FROM [" & SUPP_AC_PREP_TABLE & "] " & _
              "WHERE [SUPP_ArchiveID]=" & archiveID & ";"
    Set rs = CurrentDb.OpenRecordset(sqlText, dbOpenDynaset)

    If rs.EOF Then
        Err.Raise vbObjectError + 7831, , "The prepared supplier record could not be found."
    End If

    rs.Edit
    rs.Fields("VA_E_LocationName").Value = locationName
    'Keep the AX address country/region fixed to GBR.
    rs.Fields("VA_E_CountryRegionID").Value = "GBR"
    rs.Fields("VA_E_ZipCode").Value = SUPP_AC_NullIfBlank( _
        Forms(SUPP_AC_FORM).Controls("SUPP_AC_txtPostcode").Value)
    rs.Fields("VA_E_Street").Value = SUPP_AC_NullIfBlank( _
        Forms(SUPP_AC_FORM).Controls("SUPP_AC_txtStreet").Value)
    rs.Fields("VA_E_City").Value = SUPP_AC_NullIfBlank( _
        Forms(SUPP_AC_FORM).Controls("SUPP_AC_txtCity").Value)
    rs.Fields("VA_E_State").Value = SUPP_AC_NullIfBlank( _
        Forms(SUPP_AC_FORM).Controls("SUPP_AC_txtState").Value)
    rs.Fields("VA_E_County").Value = SUPP_AC_NullIfBlank( _
        Forms(SUPP_AC_FORM).Controls("SUPP_AC_txtCounty").Value)

    If CBool(Nz(Forms(SUPP_AC_FORM).Controls("SUPP_AC_chkPrimary").Value, False)) Then
        rs.Fields("VA_E_IsPrimary").Value = "YES"
    Else
        rs.Fields("VA_E_IsPrimary").Value = "NO"
    End If

    If CBool(Nz(Forms(SUPP_AC_FORM).Controls("SUPP_AC_chkPrimaryForCountry").Value, False)) Then
        rs.Fields("VA_E_IsPrimaryForCountry").Value = "YES"
    Else
        rs.Fields("VA_E_IsPrimaryForCountry").Value = "NO"
    End If

    rs.Update
    rs.Close
    Set rs = Nothing

    MsgBox "The supplier address has been updated in the prepared AX record." & vbCrLf & _
           "The original imported request has not been changed.", _
           vbInformation, "Address Check-up"

    DoCmd.Close acForm, SUPP_AC_FORM, acSaveNo
    SUPP_AC_Save = True
    Exit Function

SaveError:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    MsgBox "Could not save the supplier address." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbCritical, "Address Check-up"
End Function


Public Function SUPP_AC_Cancel() As Boolean
    On Error Resume Next
    DoCmd.Close acForm, SUPP_AC_FORM, acSaveNo
    SUPP_AC_Cancel = True
End Function


'============================================================
' PREPARED TABLE SUPPORT
'============================================================
Private Sub SUPP_AC_EnsurePrimaryCountryField()
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field

    Set db = CurrentDb
    Set tdf = db.TableDefs(SUPP_AC_PREP_TABLE)

    On Error Resume Next
    Set fld = tdf.Fields("VA_E_IsPrimaryForCountry")
    On Error GoTo 0

    If fld Is Nothing Then
        Set fld = tdf.CreateField("VA_E_IsPrimaryForCountry", dbText, 10)
        fld.Required = False
        fld.AllowZeroLength = True
        tdf.Fields.Append fld
        tdf.Fields.Refresh
    End If

    Set fld = Nothing
    Set tdf = Nothing
    Set db = Nothing
End Sub


Private Function SUPP_AC_ToBoolean(ByVal value As Variant) As Boolean
    Dim textValue As String

    If IsNull(value) Or IsEmpty(value) Then Exit Function

    If VarType(value) = vbBoolean Then
        SUPP_AC_ToBoolean = CBool(value)
        Exit Function
    End If

    textValue = UCase$(Trim$(CStr(value)))
    SUPP_AC_ToBoolean = (textValue = "YES" Or textValue = "TRUE" Or _
                         textValue = "1" Or textValue = "-1")
End Function


Private Function SUPP_AC_NullIfBlank(ByVal value As Variant) As Variant
    If IsNull(value) Or IsEmpty(value) Then
        SUPP_AC_NullIfBlank = Null
    ElseIf Len(Trim$(CStr(value))) = 0 Then
        SUPP_AC_NullIfBlank = Null
    Else
        SUPP_AC_NullIfBlank = CStr(value)
    End If
End Function


'============================================================
' CONTROL HELPERS
'============================================================
Private Function SUPP_AC_AddTextBox(ByVal frm As Access.Form, _
                                    ByVal controlName As String, _
                                    ByVal leftPos As Long, _
                                    ByVal topPos As Long, _
                                    ByVal controlWidth As Long, _
                                    ByVal controlHeight As Long) As Object
    Dim ctl As Object

    Set ctl = Application.CreateControl(frm.Name, acTextBox, acDetail, , _
        controlName, leftPos, topPos, controlWidth, controlHeight)
    ctl.Name = controlName
    ctl.ControlSource = vbNullString
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = controlHeight
    ctl.TabStop = True

    Set SUPP_AC_AddTextBox = ctl
End Function


Private Sub SUPP_AC_AddCheckBox(ByVal frm As Access.Form, _
                                ByVal controlName As String, _
                                ByVal captionText As String, _
                                ByVal leftPos As Long, _
                                ByVal topPos As Long, _
                                ByVal controlWidth As Long, _
                                ByVal defaultValue As Boolean)
    Dim ctl As Object
    Dim stepText As String

    On Error GoTo CheckBoxError

    stepText = "Creating checkbox control"
    'Pass the actual control name to CreateControl, not the caption.
    Set ctl = Application.CreateControl(frm.Name, acCheckBox, acDetail, , _
        controlName, leftPos, topPos, controlWidth, 360)

    stepText = "Setting checkbox caption"
    ctl.Caption = captionText

    stepText = "Setting checkbox ControlSource"
    ctl.ControlSource = vbNullString

    stepText = "Setting checkbox DefaultValue"
    ctl.DefaultValue = IIf(defaultValue, "True", "False")

    stepText = "Setting checkbox font"
    ctl.FontName = "Segoe UI"
    ctl.FontSize = 10

    stepText = "Setting checkbox TabStop"
    ctl.TabStop = True

    Exit Sub

CheckBoxError:
    Err.Raise vbObjectError + 7891, "SUPP_AC_AddCheckBox", _
        "Failed while " & stepText & ". Original error " & Err.Number & ": " & Err.Description
End Sub


Private Sub SUPP_AC_AddLabel(ByVal frm As Access.Form, _
                             ByVal controlName As String, _
                             ByVal captionText As String, _
                             ByVal leftPos As Long, _
                             ByVal topPos As Long, _
                             ByVal controlWidth As Long, _
                             ByVal controlHeight As Long, _
                             ByVal heading As Boolean)
    Dim ctl As Object

    Set ctl = Application.CreateControl(frm.Name, acLabel, acDetail, , _
        controlName, leftPos, topPos, controlWidth, controlHeight)
    ctl.Name = controlName
    ctl.Caption = captionText
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = controlHeight
    ctl.FontName = "Segoe UI"
    ctl.FontSize = IIf(heading, 11, 9)
    ctl.FontBold = heading
    ctl.ForeColor = RGB(55, 70, 85)
    ctl.BackStyle = 0
End Sub


Private Sub SUPP_AC_AddButton(ByVal frm As Access.Form, _
                              ByVal controlName As String, _
                              ByVal captionText As String, _
                              ByVal leftPos As Long, _
                              ByVal topPos As Long, _
                              ByVal controlWidth As Long, _
                              ByVal onClickExpression As String)
    Dim ctl As Object

    Set ctl = Application.CreateControl(frm.Name, acCommandButton, acDetail, , _
        controlName, leftPos, topPos, controlWidth, SUPP_AC_BUTTON_HEIGHT)
    ctl.Name = controlName
    ctl.Caption = captionText
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = SUPP_AC_BUTTON_HEIGHT
    ctl.OnClick = onClickExpression
    ctl.FontName = "Segoe UI"
    ctl.FontSize = 9
    ctl.FontBold = True
End Sub


Private Sub SUPP_AC_StyleControl(ByVal ctl As Object, ByVal readOnly As Boolean)
    ctl.FontName = "Segoe UI"
    ctl.FontSize = 10
    ctl.BackColor = RGB(255, 255, 255)
    ctl.ForeColor = RGB(35, 48, 62)
    ctl.BorderStyle = 1
    ctl.SpecialEffect = 0
    ctl.Locked = readOnly
    ctl.Enabled = True
End Sub


'============================================================
' FORM / TABLE HELPERS
'============================================================
Private Function SUPP_AC_TableExists(ByVal tableName As String) As Boolean
    Dim tdf As DAO.TableDef

    On Error Resume Next
    Set tdf = CurrentDb.TableDefs(tableName)
    SUPP_AC_TableExists = (Err.Number = 0 And Not tdf Is Nothing)
    Err.Clear
    Set tdf = Nothing
    On Error GoTo 0
End Function


Private Function SUPP_AC_IsFormLoaded(ByVal formName As String) As Boolean
    Dim obj As AccessObject

    For Each obj In CurrentProject.AllForms
        If StrComp(obj.Name, formName, vbTextCompare) = 0 Then
            SUPP_AC_IsFormLoaded = obj.IsLoaded
            Exit Function
        End If
    Next obj
End Function


Private Function SUPP_AC_FormExists(ByVal formName As String) As Boolean
    Dim obj As AccessObject

    For Each obj In CurrentProject.AllForms
        If StrComp(obj.Name, formName, vbTextCompare) = 0 Then
            SUPP_AC_FormExists = True
            Exit Function
        End If
    Next obj
End Function
