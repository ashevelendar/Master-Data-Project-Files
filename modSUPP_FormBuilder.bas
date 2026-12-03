Attribute VB_Name = "modSUPP_FormBuilder"

Option Compare Database
Option Explicit

'============================================================
' SUPPLIER MASTER DATA - COMPANIES HOUSE FORM BUILDER
'
' GTIN               -> Companies House verification window
' ExistingItemGTIN   -> Supplier / Companies House comparison
' SUPP_subCompanyComparison -> Subform control on GTIN
'
' Adds CHECK VAT button to the Companies House form.
'============================================================

Private Const SUPP_MAIN_FORM As String = "GTIN"
Private Const SUPP_COMPARE_FORM As String = "ExistingItemGTIN"
Private Const SUPP_SUBFORM_CONTROL As String = "SUPP_subCompanyComparison"

Private Const SUPP_LEFT As Long = 360
Private Const SUPP_TOP As Long = 240
Private Const SUPP_GAP As Long = 240
Private Const SUPP_LABEL_HEIGHT As Long = 240
Private Const SUPP_TEXT_HEIGHT As Long = 390
Private Const SUPP_BUTTON_HEIGHT As Long = 480

'============================================================
' MAIN BUILDER
'============================================================
Public Sub SUPP_BuildCompaniesHouseInterface()

    On Error GoTo BuildError

    Dim mainWasOpen As Boolean
    Dim compareWasOpen As Boolean
    Dim targetWidth As Long
    Dim errNumber As Long
    Dim errDescription As String
    Dim buildStage As String

    buildStage = "Checking existing forms"

    mainWasOpen = SUPP_IsFormLoaded(SUPP_MAIN_FORM)
    compareWasOpen = SUPP_IsFormLoaded(SUPP_COMPARE_FORM)

    If mainWasOpen Then DoCmd.Close acForm, SUPP_MAIN_FORM, acSaveYes
    If compareWasOpen Then DoCmd.Close acForm, SUPP_COMPARE_FORM, acSaveYes

    buildStage = "Creating timestamped form backups"

    SUPP_BackupForm SUPP_MAIN_FORM
    SUPP_BackupForm SUPP_COMPARE_FORM

    buildStage = "Reading the existing GTIN form dimensions"

    DoCmd.OpenForm SUPP_MAIN_FORM, acDesign, , , , acHidden

    targetWidth = Forms(SUPP_MAIN_FORM).Width - (SUPP_LEFT * 2)

    DoCmd.Close acForm, SUPP_MAIN_FORM, acSaveNo

    If targetWidth < 12500 Then targetWidth = 12500
    If targetWidth > 26000 Then targetWidth = 26000

    buildStage = "Configuring ExistingItemGTIN comparison form"

    DoCmd.OpenForm SUPP_COMPARE_FORM, acDesign, , , , acHidden

    SUPP_ConfigureComparisonForm Forms(SUPP_COMPARE_FORM), targetWidth

    DoCmd.Close acForm, SUPP_COMPARE_FORM, acSaveYes

    buildStage = "Configuring GTIN Companies House form"

    DoCmd.OpenForm SUPP_MAIN_FORM, acDesign, , , , acHidden

    SUPP_ConfigureMainForm Forms(SUPP_MAIN_FORM), targetWidth

    DoCmd.Close acForm, SUPP_MAIN_FORM, acSaveYes

    MsgBox "Companies House interface built successfully." & vbCrLf & vbCrLf & _
           "Updated form: " & SUPP_MAIN_FORM & vbCrLf & _
           "Updated comparison subform: " & SUPP_COMPARE_FORM & vbCrLf & vbCrLf & _
           "Backups were saved beside this Access database.", _
           vbInformation, "Supplier Form Builder"

    Exit Sub

BuildError:

    errNumber = Err.Number
    errDescription = Err.description

    On Error Resume Next

    If SUPP_IsFormLoaded(SUPP_COMPARE_FORM) Then _
        DoCmd.Close acForm, SUPP_COMPARE_FORM, acSaveYes

    If SUPP_IsFormLoaded(SUPP_MAIN_FORM) Then _
        DoCmd.Close acForm, SUPP_MAIN_FORM, acSaveYes

    MsgBox "The Companies House form builder stopped." & vbCrLf & vbCrLf & _
           "Stage: " & buildStage & vbCrLf & _
           "Error " & errNumber & ": " & errDescription, _
           vbCritical, "Supplier Form Builder"

End Sub

'============================================================
' FORM LOADED CHECK
'============================================================
Private Function SUPP_IsFormLoaded(ByVal formName As String) As Boolean

    Dim obj As AccessObject

    For Each obj In CurrentProject.AllForms
        If StrComp(obj.name, formName, vbTextCompare) = 0 Then
            SUPP_IsFormLoaded = obj.IsLoaded
            Exit Function
        End If
    Next obj

    SUPP_IsFormLoaded = False

End Function

'============================================================
' BACKUP
'============================================================
Private Sub SUPP_BackupForm(ByVal formName As String)

    Dim backupPath As String

    backupPath = CurrentProject.path & "\SUPP_FormBackup_" & formName & "_" & _
                 Format$(Now(), "yyyymmdd_hhnnss") & ".txt"

    Application.SaveAsText acForm, formName, backupPath

End Sub

'============================================================
' CONFIGURE COMPARISON FORM
'============================================================
Private Sub SUPP_ConfigureComparisonForm( _
    ByVal frm As Access.Form, _
    ByVal targetWidth As Long)

    Dim ctl As Object
    Dim usableWidth As Long
    Dim gap As Long
    Dim colWidth As Long
    Dim x As Long

    usableWidth = targetWidth - (SUPP_LEFT * 2)
    gap = 180
    colWidth = (usableWidth - (gap * 3)) \ 4
    x = SUPP_LEFT

    frm.RecordSource = vbNullString
    frm.DefaultView = acDefViewContinuous
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.AllowAdditions = False
    frm.AllowDeletions = False
    frm.AllowEdits = False
    frm.DataEntry = False
    frm.DividingLines = False

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_COMPARE_FORM, _
        "txtSupplierName", x, 420, colWidth, 390, False)
    SUPP_ConfigureDisplayTextBox ctl
    SUPP_SetAttachedLabel frm, ctl, "Supplier Name"

    x = x + colWidth + gap

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_COMPARE_FORM, _
        "txtCompanyRegistrationNumber", x, 420, colWidth, 390, False)
    SUPP_ConfigureDisplayTextBox ctl
    SUPP_SetAttachedLabel frm, ctl, "Company Number"

    x = x + colWidth + gap

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_COMPARE_FORM, _
        "txtRegisteredName", x, 420, colWidth, 390, False)
    SUPP_ConfigureDisplayTextBox ctl
    SUPP_SetAttachedLabel frm, ctl, "Registered Company Name"

    x = x + colWidth + gap

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_COMPARE_FORM, _
        "txtCompanyStatus", x, 420, colWidth, 390, False)
    SUPP_ConfigureDisplayTextBox ctl
    SUPP_SetAttachedLabel frm, ctl, "Companies House Status"

    frm.Width = targetWidth
    frm.Section(acDetail).Height = 900

End Sub

'============================================================
' CONFIGURE GTIN COMPANIES HOUSE FORM
'============================================================
Private Sub SUPP_ConfigureMainForm( _
    ByVal frm As Access.Form, _
    ByVal targetWidth As Long)

    Dim subCtl As Object
    Dim usableWidth As Long
    Dim colWidth As Long
    Dim rightColumn As Long
    Dim y As Long
    Dim resultColWidth As Long
    Dim ctl As Object

    frm.Caption = "Supplier Company Verification"
    frm.RecordSource = vbNullString
    frm.DefaultView = acDefViewSingle
    frm.PopUp = True
    frm.Modal = True
    frm.AutoCenter = True
    frm.AutoResize = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.AllowAdditions = False
    frm.AllowDeletions = False
    frm.AllowEdits = False
    frm.DataEntry = False
    frm.ScrollBars = 2

    SUPP_ReplaceLabelCaption frm, "GTIN", "COMPANIES HOUSE"

    SUPP_ReplaceLabelCaption frm, "Item Template Data Validation", _
        "Supplier Company Verification"

    Set subCtl = SUPP_GetControl(frm, SUPP_SUBFORM_CONTROL)

    If subCtl Is Nothing Then
        Err.Raise vbObjectError + 2201, "SUPP_ConfigureMainForm", _
            "The subform control '" & SUPP_SUBFORM_CONTROL & _
            "' was not found on GTIN. Do not rename it."
    End If

    subCtl.SourceObject = "Form." & SUPP_COMPARE_FORM
    subCtl.LinkMasterFields = vbNullString
    subCtl.LinkChildFields = vbNullString
    subCtl.Visible = True
    subCtl.Left = SUPP_LEFT
    subCtl.Top = 720

    usableWidth = targetWidth
    subCtl.Width = usableWidth

    y = subCtl.Top + subCtl.Height + 300
    frm.Section(acDetail).Height = y + 6000

    SUPP_EnsureLabel frm, SUPP_MAIN_FORM, "lblRequestRef", _
        "SUPPLIER REQUEST", SUPP_LEFT, 210, 1900, SUPP_LABEL_HEIGHT, True

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_MAIN_FORM, "txtRequestRef", _
        SUPP_LEFT + 1950, 180, 3900, SUPP_TEXT_HEIGHT, False)

    SUPP_ConfigureDisplayTextBox ctl

    colWidth = (usableWidth - SUPP_GAP) \ 2
    rightColumn = SUPP_LEFT + colWidth + SUPP_GAP

    SUPP_EnsureLabel frm, SUPP_MAIN_FORM, "lblSubmittedAddress", _
        "ADDRESS SUBMITTED BY SUPPLIER", SUPP_LEFT, y, colWidth, _
        SUPP_LABEL_HEIGHT, True

    SUPP_EnsureLabel frm, SUPP_MAIN_FORM, "lblRegisteredAddress", _
        "COMPANIES HOUSE REGISTERED OFFICE", rightColumn, y, colWidth, _
        SUPP_LABEL_HEIGHT, True

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_MAIN_FORM, "txtSubmittedAddress", _
        SUPP_LEFT, y + 270, colWidth, 1050, True)

    SUPP_ConfigureDisplayTextBox ctl, True

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_MAIN_FORM, "txtRegisteredAddress", _
        rightColumn, y + 270, colWidth, 1050, True)

    SUPP_ConfigureDisplayTextBox ctl, True

    y = y + 1500

    SUPP_EnsureLabel frm, SUPP_MAIN_FORM, "lblVerificationResults", _
        "VERIFICATION RESULTS", SUPP_LEFT, y, usableWidth, 300, True

    y = y + 360
    resultColWidth = (usableWidth - (SUPP_GAP * 2)) \ 3

    SUPP_EnsureLabel frm, SUPP_MAIN_FORM, "lblCHNumberResult", _
        "COMPANY NUMBER", SUPP_LEFT, y, resultColWidth, SUPP_LABEL_HEIGHT, False

    SUPP_EnsureLabel frm, SUPP_MAIN_FORM, "lblCHNameResult", _
        "COMPANY NAME", SUPP_LEFT + resultColWidth + SUPP_GAP, y, _
        resultColWidth, SUPP_LABEL_HEIGHT, False

    SUPP_EnsureLabel frm, SUPP_MAIN_FORM, "lblCHStatusResult", _
        "COMPANY STATUS", SUPP_LEFT + (resultColWidth + SUPP_GAP) * 2, y, _
        resultColWidth, SUPP_LABEL_HEIGHT, False

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_MAIN_FORM, "txtCHNumberResult", _
        SUPP_LEFT, y + 250, resultColWidth, SUPP_TEXT_HEIGHT, False)

    SUPP_ConfigureResultTextBox ctl

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_MAIN_FORM, "txtCHNameResult", _
        SUPP_LEFT + resultColWidth + SUPP_GAP, y + 250, resultColWidth, _
        SUPP_TEXT_HEIGHT, False)

    SUPP_ConfigureResultTextBox ctl

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_MAIN_FORM, "txtCHStatusResult", _
        SUPP_LEFT + (resultColWidth + SUPP_GAP) * 2, y + 250, resultColWidth, _
        SUPP_TEXT_HEIGHT, False)

    SUPP_ConfigureResultTextBox ctl

    y = y + 800

    SUPP_EnsureLabel frm, SUPP_MAIN_FORM, "lblCHOverallResult", _
        "OVERALL RESULT", SUPP_LEFT, y, 2200, SUPP_LABEL_HEIGHT, True

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_MAIN_FORM, "txtCHOverallResult", _
        SUPP_LEFT, y + 250, usableWidth, 480, False)

    SUPP_ConfigureResultTextBox ctl
    ctl.FontBold = True
    ctl.fontSize = 14

    y = y + 850

    SUPP_EnsureLabel frm, SUPP_MAIN_FORM, "lblCHLookupStatus", _
        "COMPANIES HOUSE RESPONSE", SUPP_LEFT, y, usableWidth, _
        SUPP_LABEL_HEIGHT, True

    Set ctl = SUPP_EnsureTextBox(frm, SUPP_MAIN_FORM, "txtCHLookupStatus", _
        SUPP_LEFT, y + 250, usableWidth, 650, True)

    SUPP_ConfigureDisplayTextBox ctl, True

    SUPP_HideOldCloseButton frm

    y = y + 1050

    SUPP_EnsureButton frm, SUPP_MAIN_FORM, "cmdRetryLookup", _
        "RETRY LOOKUP", SUPP_LEFT, y, 2300, SUPP_BUTTON_HEIGHT

    SUPP_EnsureButton frm, SUPP_MAIN_FORM, "cmdOpenCompaniesHouse", _
        "OPEN COMPANIES HOUSE", SUPP_LEFT + 2500, y, 3100, SUPP_BUTTON_HEIGHT

    Set ctl = SUPP_EnsureButton(frm, SUPP_MAIN_FORM, "cmdCheckVAT", _
        "CHECK VAT", SUPP_LEFT + 5900, y, 2100, SUPP_BUTTON_HEIGHT)

    ctl.OnClick = "=SUPP_OpenVATCheckForCurrent()"

    SUPP_EnsureButton frm, SUPP_MAIN_FORM, "cmdClose", _
        "CLOSE", SUPP_LEFT + 8200, y, 1800, SUPP_BUTTON_HEIGHT

    frm.Section(acDetail).Height = y + SUPP_BUTTON_HEIGHT + 420
    frm.OnLoad = "[Event Procedure]"

End Sub

'============================================================
' CREATE OR UPDATE TEXTBOX
'============================================================
Private Function SUPP_EnsureTextBox( _
    ByVal frm As Access.Form, _
    ByVal formName As String, _
    ByVal controlName As String, _
    ByVal leftPos As Long, _
    ByVal topPos As Long, _
    ByVal controlWidth As Long, _
    ByVal controlHeight As Long, _
    ByVal multiLine As Boolean) As Object

    Dim ctl As Object

    Set ctl = SUPP_GetControl(frm, controlName)

    If ctl Is Nothing Then
        Set ctl = Application.CreateControl(formName, acTextBox, acDetail, , _
            vbNullString, leftPos, topPos, controlWidth, controlHeight)

        ctl.name = controlName
    End If

    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = controlHeight
    ctl.ControlSource = vbNullString
    ctl.Visible = True

    If multiLine Then
        ctl.EnterKeyBehavior = 1
        ctl.ScrollBars = 2
    Else
        ctl.EnterKeyBehavior = 0
        ctl.ScrollBars = 0
    End If

    Set SUPP_EnsureTextBox = ctl

End Function

'============================================================
' TEXTBOX STYLING
'============================================================
Private Sub SUPP_ConfigureDisplayTextBox( _
    ByVal ctl As Object, _
    Optional ByVal multiLine As Boolean = False)

    ctl.ControlSource = vbNullString
    ctl.Enabled = True
    ctl.locked = True
    ctl.TabStop = False
    ctl.BackColor = RGB(248, 250, 252)
    ctl.ForeColor = RGB(35, 48, 62)
    ctl.BorderStyle = 1
    ctl.SpecialEffect = 0
    ctl.FontName = "Calibri"
    ctl.fontSize = 10
    ctl.TextAlign = 0

    If multiLine Then
        ctl.EnterKeyBehavior = 1
        ctl.ScrollBars = 2
    End If

End Sub

Private Sub SUPP_ConfigureResultTextBox(ByVal ctl As Object)

    SUPP_ConfigureDisplayTextBox ctl

    ctl.BackColor = RGB(242, 246, 250)
    ctl.FontBold = True
    ctl.fontSize = 10

End Sub

'============================================================
' CREATE OR UPDATE LABEL
'============================================================
Private Sub SUPP_EnsureLabel( _
    ByVal frm As Access.Form, _
    ByVal formName As String, _
    ByVal controlName As String, _
    ByVal captionText As String, _
    ByVal leftPos As Long, _
    ByVal topPos As Long, _
    ByVal controlWidth As Long, _
    ByVal controlHeight As Long, _
    ByVal heading As Boolean)

    Dim ctl As Object

    Set ctl = SUPP_GetControl(frm, controlName)

    If ctl Is Nothing Then
        Set ctl = Application.CreateControl(formName, acLabel, acDetail, , _
            vbNullString, leftPos, topPos, controlWidth, controlHeight)

        ctl.name = controlName
    End If

    ctl.Caption = captionText
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = controlHeight
    ctl.Visible = True
    ctl.FontName = "Calibri"
    ctl.fontSize = IIf(heading, 10, 9)
    ctl.FontBold = heading
    ctl.ForeColor = RGB(55, 70, 85)
    ctl.BackStyle = 0

End Sub

'============================================================
' CREATE OR UPDATE BUTTON
'============================================================
Private Function SUPP_EnsureButton( _
    ByVal frm As Access.Form, _
    ByVal formName As String, _
    ByVal controlName As String, _
    ByVal captionText As String, _
    ByVal leftPos As Long, _
    ByVal topPos As Long, _
    ByVal controlWidth As Long, _
    ByVal controlHeight As Long) As Object

    Dim ctl As Object

    Set ctl = SUPP_GetControl(frm, controlName)

    If ctl Is Nothing Then
        Set ctl = Application.CreateControl(formName, acCommandButton, _
            acDetail, , vbNullString, leftPos, topPos, _
            controlWidth, controlHeight)

        ctl.name = controlName
    End If

    ctl.Caption = captionText
    ctl.Left = leftPos
    ctl.Top = topPos
    ctl.Width = controlWidth
    ctl.Height = controlHeight
    ctl.Visible = True
    ctl.FontName = "Calibri"
    ctl.fontSize = 9
    ctl.FontBold = True
    ctl.TabStop = True

    Set SUPP_EnsureButton = ctl

End Function

'============================================================
' UPDATE OR CREATE ATTACHED LABEL
'============================================================
Private Sub SUPP_SetAttachedLabel( _
    ByVal frm As Access.Form, _
    ByVal ctl As Object, _
    ByVal captionText As String)

    Dim fallbackName As String
    Dim lbl As Object

    fallbackName = "lbl" & Replace(ctl.name, "txt", vbNullString)

    Set lbl = SUPP_GetControl(frm, fallbackName)

    If lbl Is Nothing Then
        Set lbl = Application.CreateControl(frm.name, acLabel, acDetail, , _
            vbNullString, ctl.Left, ctl.Top - 270, ctl.Width, 240)

        lbl.name = fallbackName
    End If

    lbl.Caption = captionText
    lbl.Left = ctl.Left
    lbl.Top = ctl.Top - 270
    lbl.Width = ctl.Width
    lbl.Height = 240

End Sub

'============================================================
' REPLACE EXISTING LABEL CAPTION
'============================================================
Private Sub SUPP_ReplaceLabelCaption( _
    ByVal frm As Access.Form, _
    ByVal oldCaption As String, _
    ByVal newCaption As String)

    Dim ctl As Object

    For Each ctl In frm.Controls
        If ctl.ControlType = acLabel Then
            If StrComp(Trim$(Nz(ctl.Caption, vbNullString)), _
                oldCaption, vbTextCompare) = 0 Then

                ctl.Caption = newCaption
            End If
        End If
    Next ctl

End Sub

'============================================================
' HIDE OLD CLOSE BUTTON
'============================================================
Private Sub SUPP_HideOldCloseButton(ByVal frm As Access.Form)

    Dim ctl As Object

    For Each ctl In frm.Controls
        If ctl.ControlType = acCommandButton Then
            If StrComp(Trim$(Nz(ctl.Caption, vbNullString)), _
                "Close Form", vbTextCompare) = 0 Then

                ctl.Visible = False
            End If
        End If
    Next ctl

End Sub

'============================================================
' GET CONTROL SAFELY
'============================================================
Private Function SUPP_GetControl( _
    ByVal frm As Access.Form, _
    ByVal controlName As String) As Object

    On Error Resume Next
    Set SUPP_GetControl = frm.Controls(controlName)
    On Error GoTo 0

End Function


Public Sub SUPP_RebuildComparisonSubform()

    On Error GoTo RebuildError

    Dim backupPath As String
    Dim formName As String

    formName = "ExistingItemGTIN"

    backupPath = "C:\SUPP_Backups\" & _
        "SUPP_FormBackup_ExistingItemGTIN_20261117_092553.txt"

    'Check backup exists.
    If Dir(backupPath) = vbNullString Then
        MsgBox "The original form backup could not be found:" & _
               vbCrLf & backupPath, _
               vbExclamation, "Form Restoration"
        Exit Sub
    End If

    'Close the form if currently loaded.
    If SUPP_IsFormLoaded(formName) Then
        DoCmd.Close acForm, formName, acSaveNo
    End If

    'Remove any partially created version.
    If SUPP_Restore_FormExists(formName) Then
        DoCmd.DeleteObject acForm, formName
    End If

    'Restore the original form from its backup.
    Application.LoadFromText acForm, formName, backupPath

    MsgBox "ExistingItemGTIN has been restored successfully." & _
           vbCrLf & vbCrLf & _
           "The original layout and control names have been restored.", _
           vbInformation, "Form Restoration"

    Exit Sub

RebuildError:

    MsgBox "Could not restore ExistingItemGTIN." & _
           vbCrLf & "Error " & Err.Number & ": " & _
           Err.description, _
           vbCritical, "Form Restoration"

End Sub


Public Sub SUPP_RestoreExistingItemGTIN()

    On Error GoTo RestoreError

    Dim formName As String
    Dim backupPath As String

    formName = "ExistingItemGTIN"

    backupPath = CurrentProject.path & _
        "\SUPP_FormBackup_ExistingItemGTIN_20261117_092553.txt"

    'Check that the backup exists.
    If Dir(backupPath) = vbNullString Then
        MsgBox "Cannot find the form backup:" & vbCrLf & _
               backupPath & vbCrLf & vbCrLf & _
               "Please extract the backup TXT file into the " & _
               "same folder as this Access database.", _
               vbExclamation, "Form Restoration"
        Exit Sub
    End If

    'Close the form if it already exists and is open.
    If SUPP_Restore_FormExists(formName) Then

        If (SysCmd(acSysCmdGetObjectState, _
                   acForm, formName) And acObjStateOpen) <> 0 Then

            DoCmd.Close acForm, formName, acSaveNo

        End If

        'Remove the existing form before restoring the backup.
        DoCmd.DeleteObject acForm, formName

    End If

    'Restore the original form definition.
    Application.LoadFromText acForm, formName, backupPath

    MsgBox "ExistingItemGTIN has been restored successfully." & _
           vbCrLf & vbCrLf & _
           "The original form layout and control names " & _
           "have been restored.", _
           vbInformation, "Form Restoration"

    Exit Sub

RestoreError:

    MsgBox "Could not restore ExistingItemGTIN." & _
           vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Form Restoration"

End Sub


Private Function SUPP_Restore_FormExists( _
    ByVal formName As String) As Boolean

    Dim obj As AccessObject

    SUPP_Restore_FormExists = False

    For Each obj In CurrentProject.AllForms

        If StrComp(obj.name, formName, vbTextCompare) = 0 Then
            SUPP_Restore_FormExists = True
            Exit Function
        End If

    Next obj

End Function





