Attribute VB_Name = "modSUPP_BankVerificationForm"

Option Compare Database
Option Explicit

'============================================================
' SUPPLIER BANK VERIFICATION FORM BUILDER
'
' Creates an unbound Access form entirely through VBA.
' The form displays three sources for sort code and account
' number, colours each source cell according to the comparison,
' and provides a hyperlink to the original SharePoint PDF.
'
' This module is deliberately separate from the extraction code.
'============================================================

Private Const SUPP_BVF_FORM As String = "SUPP_frmBankVerification"

Private Const SUPP_BVF_GREEN As Long = 13760465
Private Const SUPP_BVF_GREEN_TEXT As Long = 3366951
Private Const SUPP_BVF_AMBER As Long = 10079487
Private Const SUPP_BVF_AMBER_TEXT As Long = 39332
Private Const SUPP_BVF_RED As Long = 13421804
Private Const SUPP_BVF_RED_TEXT As Long = 1835786
Private Const SUPP_BVF_GREY As Long = 16382457
Private Const SUPP_BVF_GREY_TEXT As Long = 2303010
Private Const SUPP_BVF_WHITE As Long = 16777215
Private Const SUPP_BVF_BLUE As Long = 12611584

'============================================================
' PUBLIC: BUILD THE FORM
'============================================================

Public Sub SUPP_BuildBankVerificationForm()

    On Error GoTo ErrorHandler

    Dim frm As Access.Form
    Dim ctl As Access.Control
    Dim tempName As String

    'Remove only this dedicated bank-verification form.
    If SUPP_BVF_FormExists(SUPP_BVF_FORM) Then

        If CurrentProject.AllForms(SUPP_BVF_FORM).IsLoaded Then
            DoCmd.Close acForm, SUPP_BVF_FORM, acSaveNo
        End If

        DoCmd.DeleteObject acForm, SUPP_BVF_FORM

    End If

    'Create a new form in Design View.
    Set frm = CreateForm
    tempName = frm.name

    With frm
        .Caption = "Supplier Bank Verification"
        .RecordSelectors = False
        .NavigationButtons = False
        .DividingLines = False
        .ScrollBars = 0
        .AutoCenter = True
        .PopUp = True
        .Modal = False
        .Width = 10000
        .Section(acDetail).Height = 7200
        .Section(acDetail).BackColor = SUPP_BVF_WHITE
    End With

    'Main heading.
    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVTitle", "SUPPLIER BANK VERIFICATION", _
        360, 240, 9200, 480, 20, True, RGB(35, 48, 62))

    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVRequest", "REQUEST: NOT LOADED", _
        360, 790, 9200, 300, 10, True, RGB(90, 103, 116))

    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVSupplier", "SUPPLIER: NOT LOADED", _
        360, 1100, 9200, 300, 10, False, RGB(90, 103, 116))

    'Column headings.
    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVAppMain", "APP MAIN", _
        2250, 1570, 2200, 360, 10, True, RGB(35, 48, 62))
    ctl.TextAlign = 2

    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVExternal", "EXTERNAL SUPPLIER FORM", _
        4750, 1570, 2200, 360, 10, True, RGB(35, 48, 62))
    ctl.TextAlign = 2

    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVPDF", "BANK DETAILS PDF", _
        7250, 1570, 2200, 360, 10, True, RGB(35, 48, 62))
    ctl.TextAlign = 2

    'Sort code row.
    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVSortCode", "SORT CODE", _
        360, 2130, 1650, 420, 11, True, RGB(35, 48, 62))

    Call SUPP_BVF_AddValueBox(tempName, "txtBVSortAppMain", _
        2250, 2030, 2200, 620)

    Call SUPP_BVF_AddValueBox(tempName, "txtBVSortExternal", _
        4750, 2030, 2200, 620)

    Call SUPP_BVF_AddValueBox(tempName, "txtBVSortPDF", _
        7250, 2030, 2200, 620)

    'Account number row.
    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVAccount", "ACCOUNT NUMBER", _
        360, 3150, 1650, 420, 11, True, RGB(35, 48, 62))

    Call SUPP_BVF_AddValueBox(tempName, "txtBVAccountAppMain", _
        2250, 3050, 2200, 620)

    Call SUPP_BVF_AddValueBox(tempName, "txtBVAccountExternal", _
        4750, 3050, 2200, 620)

    Call SUPP_BVF_AddValueBox(tempName, "txtBVAccountPDF", _
        7250, 3050, 2200, 620)

    'PDF status and clickable source hyperlink.
    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVPDFStatus", "PDF STATUS: NOT CHECKED", _
        360, 3900, 6500, 330, 9, True, RGB(90, 103, 116))

Set ctl = SUPP_BVF_AddLabel(tempName, _
    "lblBVPDFLink", "OPEN REQUEST FOLDER", _
    7250, 3900, 2200, 420, 9, True, RGB(5, 99, 193))

ctl.TextAlign = 2
ctl.FontUnderline = True
ctl.ControlTipText = "Open this supplier request folder in SharePoint."

    'Manual bank values for invoices or other supporting PDFs.
    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVManualHeading", "MANUAL PDF ENTRY", _
        360, 4380, 9200, 330, 10, True, RGB(35, 48, 62))

    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVManualSortCode", "SORT CODE", _
        360, 4770, 1050, 420, 9, True, RGB(55, 70, 85))

    Set ctl = SUPP_BVF_AddManualInputBox(tempName, "txtBVManualPDFSort", _
        1450, 4700, 1650, 520, 10)

    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVManualAccount", "ACCOUNT NUMBER", _
        3300, 4770, 1550, 420, 9, True, RGB(55, 70, 85))

    Set ctl = SUPP_BVF_AddManualInputBox(tempName, "txtBVManualPDFAccount", _
        4900, 4700, 1850, 520, 12)

    Set ctl = SUPP_BVF_AddManualSaveButton(tempName, "cmdBVSaveManualPDF", _
        "SAVE PDF VALUES", 7100, 4700, 2150, 520)

    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVManualStatus", _
        "Enter the values shown on the supporting PDF, then press ENTER to save.", _
        360, 5300, 9200, 360, 9, False, RGB(90, 103, 116))

    'Overall result.
    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVOverallHeading", "OVERALL BANK VERIFICATION", _
        360, 5780, 9200, 330, 10, True, RGB(35, 48, 62))

    Call SUPP_BVF_AddValueBox(tempName, "txtBVOverallResult", _
        360, 6130, 9090, 500)

    'This note is hidden in normal use and only shown by demo tests.
    Set ctl = SUPP_BVF_AddLabel(tempName, _
        "lblBVDemoWarning", "DEMO DATA ONLY - NOT A REAL VALIDATION", _
        360, 6710, 9090, 300, 9, True, RGB(166, 28, 28))
    ctl.Visible = False

    'Save the temporary form, close it, and rename it.
    DoCmd.Save acForm, tempName
    DoCmd.Close acForm, tempName, acSaveYes
    DoCmd.Rename SUPP_BVF_FORM, acForm, tempName

    MsgBox "The Supplier Bank Verification form has been created." & _
           vbCrLf & vbCrLf & _
           "Form name: " & SUPP_BVF_FORM, _
           vbInformation, "Bank Verification Form Builder"

CleanExit:
    Set ctl = Nothing
    Set frm = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "Could not build the Supplier Bank Verification form." & _
           vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Bank Verification Form Builder"

    On Error Resume Next
    If Len(tempName) > 0 Then
        If SUPP_BVF_FormExists(tempName) Then
            If CurrentProject.AllForms(tempName).IsLoaded Then
                DoCmd.Close acForm, tempName, acSaveNo
            End If
            DoCmd.DeleteObject acForm, tempName
        End If
    End If
    Resume CleanExit

End Sub

Private Function SUPP_BVF_FormHasControl( _
    ByVal formName As String, _
    ByVal controlName As String) As Boolean

    On Error GoTo NoControl

    Dim frm As Access.Form
    Dim ctl As Access.Control
    Dim openedByHelper As Boolean

    If Not SUPP_BVF_FormExists(formName) Then Exit Function

    If CurrentProject.AllForms(formName).IsLoaded Then
        Set frm = Forms(formName)
    Else
        DoCmd.OpenForm formName, acDesign, , , , acHidden
        openedByHelper = True
        Set frm = Forms(formName)
    End If

    Set ctl = frm.Controls(controlName)
    SUPP_BVF_FormHasControl = True

CleanExit:
    On Error Resume Next
    Set ctl = Nothing
    Set frm = Nothing
    If openedByHelper Then
        DoCmd.Close acForm, formName, acSaveNo
    End If
    Exit Function

NoControl:
    SUPP_BVF_FormHasControl = False
    Resume CleanExit

End Function


'============================================================
' PUBLIC: OPEN AND POPULATE THE FORM
'============================================================

Public Sub SUPP_ShowBankVerificationForm( _
    ByVal requestRef As String, _
    ByVal appSortCode As Variant, _
    ByVal externalSortCode As Variant, _
    ByVal pdfSortCode As Variant, _
    ByVal appAccountNumber As Variant, _
    ByVal externalAccountNumber As Variant, _
    ByVal pdfAccountNumber As Variant, _
    Optional ByVal requestFolderURL As String = "", _
    Optional ByVal supplierName As String = "", _
    Optional ByVal archiveID As Long = 0, _
    Optional ByVal pdfValuesFromArchive As Boolean = False)

    On Error GoTo ErrorHandler

    Dim frm As Access.Form
    Dim sortResult As String
    Dim accountResult As String
    Dim pdfIsReadable As Boolean

    'Build the form automatically if it does not exist.
    If Not SUPP_BVF_FormExists(SUPP_BVF_FORM) Then
        SUPP_BuildBankVerificationForm
    ElseIf Not SUPP_BVF_FormHasControl(SUPP_BVF_FORM, "txtBVManualPDFSort") _
        Or Not SUPP_BVF_FormHasControl(SUPP_BVF_FORM, "txtBVManualPDFAccount") _
        Or Not SUPP_BVF_FormHasControl(SUPP_BVF_FORM, "cmdBVSaveManualPDF") Then

        'An older generated form exists. Rebuild it to add the manual controls.
        SUPP_BuildBankVerificationForm
    End If

    'Close an earlier instance so all values and colours reset.
    If CurrentProject.AllForms(SUPP_BVF_FORM).IsLoaded Then
        DoCmd.Close acForm, SUPP_BVF_FORM, acSaveNo
    End If

    DoCmd.OpenForm SUPP_BVF_FORM, acNormal
    Set frm = Forms(SUPP_BVF_FORM)
    frm.Tag = CStr(archiveID)

    frm.Controls("lblBVRequest").Caption = _
        "REQUEST: " & requestRef

    If Len(Trim$(supplierName)) > 0 Then
        frm.Controls("lblBVSupplier").Caption = _
            "SUPPLIER: " & supplierName
    Else
        frm.Controls("lblBVSupplier").Caption = vbNullString
    End If

    'Display values and colour each three-source comparison.
    sortResult = SUPP_BVF_ColourComparisonRow( _
        frm, _
        "txtBVSortAppMain", _
        "txtBVSortExternal", _
        "txtBVSortPDF", _
        appSortCode, externalSortCode, pdfSortCode, 6)

    accountResult = SUPP_BVF_ColourComparisonRow( _
        frm, _
        "txtBVAccountAppMain", _
        "txtBVAccountExternal", _
        "txtBVAccountPDF", _
        appAccountNumber, externalAccountNumber, pdfAccountNumber, 8)

    'Prefill the manual fields when automatic PDF extraction found values.
    frm.Controls("txtBVManualPDFSort").Value = SUPP_BVF_Digits(pdfSortCode)
    frm.Controls("txtBVManualPDFAccount").Value = SUPP_BVF_Digits(pdfAccountNumber)

    'PDF is considered readable only when both extracted values
    'are valid. A missing or invalid value triggers manual review.
    pdfIsReadable = _
        (Len(SUPP_BVF_Digits(pdfSortCode)) = 6) And _
        (Len(SUPP_BVF_Digits(pdfAccountNumber)) = 8)

    If pdfValuesFromArchive Then
        frm.Controls("lblBVPDFStatus").Caption = _
            "PDF STATUS: SAVED VALUES LOADED FROM ARCHIVE"
        frm.Controls("lblBVPDFStatus").ForeColor = _
            RGB(149, 96, 0)
        frm.Controls("lblBVManualStatus").Caption = _
            "PREVIOUSLY SAVED VALUES RESTORED. CHECK THEM AGAINST THE PDF."
        frm.Controls("lblBVManualStatus").ForeColor = RGB(149, 96, 0)
    ElseIf pdfIsReadable Then
        frm.Controls("lblBVPDFStatus").Caption = _
            "PDF STATUS: TEXT EXTRACTED"
        frm.Controls("lblBVPDFStatus").ForeColor = _
            RGB(39, 104, 51)
    Else
        frm.Controls("lblBVPDFStatus").Caption = _
            "PDF STATUS: MANUAL INTERVENTION NEEDED"
        frm.Controls("lblBVPDFStatus").ForeColor = _
            RGB(149, 96, 0)
    End If

    'Open the supplier request folder rather than one selected PDF.
    With frm.Controls("lblBVPDFLink")
        If Len(Trim$(requestFolderURL)) > 0 Then
            .Caption = "OPEN REQUEST FOLDER"
            .HyperlinkAddress = requestFolderURL
            .ForeColor = RGB(5, 99, 193)
            .FontUnderline = True
            .ControlTipText = "Open this supplier request folder in SharePoint."
        Else
            .Caption = "REQUEST FOLDER LINK UNAVAILABLE"
            .HyperlinkAddress = vbNullString
            .ForeColor = RGB(120, 120, 120)
            .FontUnderline = False
        End If
    End With

    'Calculate and display the overall outcome.
    SUPP_BVF_SetOverallDisplay frm, sortResult, accountResult

    Exit Sub

ErrorHandler:
    MsgBox "Could not display the bank verification form." & _
           vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Bank Verification"

End Sub

'============================================================
' PUBLIC: SAVE MANUALLY ENTERED PDF VALUES
' Pressing ENTER activates the form's default save button.
'============================================================

Public Function SUPP_BVF_SaveManualPDFValues() As Boolean

    On Error GoTo ErrorHandler

    Dim frm As Access.Form
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim archiveID As Long
    Dim sortCode As String
    Dim accountNumber As String
    Dim sortResult As String
    Dim accountResult As String

    Set frm = Forms(SUPP_BVF_FORM)

    If Not IsNumeric(Nz(frm.Tag, vbNullString)) Then
        MsgBox "The supplier archive record could not be identified. " & _
               "Close the bank verification window and reopen it from the Verification Centre.", _
               vbExclamation, "Manual Bank Details"
        Exit Function
    End If

    archiveID = CLng(frm.Tag)

    If archiveID <= 0 Then
        MsgBox "The supplier archive record could not be identified.", _
               vbExclamation, "Manual Bank Details"
        Exit Function
    End If

    sortCode = SUPP_BVF_Digits(frm.Controls("txtBVManualPDFSort").Value)
    accountNumber = SUPP_BVF_Digits(frm.Controls("txtBVManualPDFAccount").Value)

    If Len(sortCode) <> 6 Then
        MsgBox "Enter a valid six-digit sort code.", _
               vbExclamation, "Manual Bank Details"
        frm.Controls("txtBVManualPDFSort").SetFocus
        Exit Function
    End If

    If Len(accountNumber) <> 8 Then
        MsgBox "Enter a valid eight-digit account number.", _
               vbExclamation, "Manual Bank Details"
        frm.Controls("txtBVManualPDFAccount").SetFocus
        Exit Function
    End If

    Set db = CurrentDb
    Set rs = db.OpenRecordset( _
        "SELECT [SUPP_PDF_SortCode], [SUPP_PDF_AccountNo] " & _
        "FROM [SUPP_tblSupplierArchive] " & _
        "WHERE [ID]=" & archiveID & ";", _
        dbOpenDynaset)

    If rs.EOF Then
        Err.Raise vbObjectError + 7710, _
                  "SUPP_BVF_SaveManualPDFValues", _
                  "Supplier archive record " & archiveID & " was not found."
    End If

    rs.Edit
    rs.Fields("SUPP_PDF_SortCode").Value = sortCode
    rs.Fields("SUPP_PDF_AccountNo").Value = accountNumber
    rs.Update

    rs.Close
    Set rs = Nothing
    Set db = Nothing

    'Refresh the PDF comparison cells and all comparison colours.
    frm.Controls("txtBVManualPDFSort").Value = sortCode
    frm.Controls("txtBVManualPDFAccount").Value = accountNumber

    sortResult = SUPP_BVF_ColourComparisonRow( _
        frm, _
        "txtBVSortAppMain", _
        "txtBVSortExternal", _
        "txtBVSortPDF", _
        frm.Controls("txtBVSortAppMain").Value, _
        frm.Controls("txtBVSortExternal").Value, _
        sortCode, 6)

    accountResult = SUPP_BVF_ColourComparisonRow( _
        frm, _
        "txtBVAccountAppMain", _
        "txtBVAccountExternal", _
        "txtBVAccountPDF", _
        frm.Controls("txtBVAccountAppMain").Value, _
        frm.Controls("txtBVAccountExternal").Value, _
        accountNumber, 8)

    frm.Controls("lblBVPDFStatus").Caption = _
        "PDF STATUS: MANUALLY ENTERED AND SAVED"
    frm.Controls("lblBVPDFStatus").ForeColor = RGB(39, 104, 51)

    frm.Controls("lblBVManualStatus").Caption = _
        "PDF VALUES SAVED TO THE SUPPLIER ARCHIVE."
    frm.Controls("lblBVManualStatus").ForeColor = RGB(39, 104, 51)

    SUPP_BVF_SetOverallDisplay frm, sortResult, accountResult

    SUPP_BVF_SaveManualPDFValues = True

    MsgBox "The PDF bank details have been saved to the supplier archive." & _
           vbCrLf & vbCrLf & _
           "Sort code: " & sortCode & vbCrLf & _
           "Account number: " & accountNumber & vbCrLf & vbCrLf & _
           "The comparison has been refreshed.", _
           vbInformation, "Manual Bank Details Saved"

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Set frm = Nothing
    Exit Function

ErrorHandler:
    MsgBox "The manual PDF bank details could not be saved." & _
           vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbCritical, "Manual Bank Details"
    Resume CleanExit

End Function


Private Sub SUPP_BVF_SetOverallDisplay( _
    ByVal frm As Access.Form, _
    ByVal sortResult As String, _
    ByVal accountResult As String)

    Dim overallResult As String

    overallResult = SUPP_BVF_OverallResult(sortResult, accountResult)

    With frm.Controls("txtBVOverallResult")
        .Value = overallResult
        .TextAlign = 2
        .FontBold = True
        .FontSize = 15

        Select Case overallResult
            Case "PASS"
                .BackColor = RGB(217, 234, 211)
                .ForeColor = RGB(39, 104, 51)
            Case "FAIL"
                .BackColor = RGB(244, 204, 204)
                .ForeColor = RGB(166, 28, 28)
            Case "REVIEW REQUIRED"
                .BackColor = RGB(255, 229, 153)
                .ForeColor = RGB(149, 96, 0)
            Case Else
                .BackColor = RGB(248, 250, 252)
                .ForeColor = RGB(90, 103, 116)
        End Select
    End With

End Sub


'============================================================
' PUBLIC: DEMONSTRATION TESTS
'============================================================

Public Sub SUPP_TestBankVerificationForm()

    'Demo only:
    'Sort code: AppMain and External agree, PDF differs.
    'Account number: all three agree.
    'This should show two green sort-code cells, one amber,
    'and three green account-number cells.

    Call SUPP_ShowBankVerificationForm( _
        "DEMO-REQUEST-001", _
        "112233", "112233", "445566", _
        "12345678", "12345678", "12345678", _
        vbNullString, "DEMO SUPPLIER")

    If CurrentProject.AllForms(SUPP_BVF_FORM).IsLoaded Then
        Forms(SUPP_BVF_FORM).Controls("lblBVDemoWarning").Visible = True
    End If

End Sub

Public Sub SUPP_TestBankVerificationForm_MissingPDF()

    'Demo only:
    'The PDF values are unavailable. Both PDF cells should be grey
    'and show MANUAL INTERVENTION NEEDED.

    Call SUPP_ShowBankVerificationForm( _
        "DEMO-REQUEST-002", _
        "112233", "112233", vbNullString, _
        "12345678", "12345678", vbNullString, _
        vbNullString, "DEMO SUPPLIER")

    If CurrentProject.AllForms(SUPP_BVF_FORM).IsLoaded Then
        Forms(SUPP_BVF_FORM).Controls("lblBVDemoWarning").Visible = True
    End If

End Sub

'============================================================
' INTERNAL: CREATE FORM CONTROLS
'============================================================

Private Function SUPP_BVF_AddLabel( _
    ByVal formName As String, _
    ByVal controlName As String, _
    ByVal captionText As String, _
    ByVal leftPos As Long, _
    ByVal topPos As Long, _
    ByVal controlWidth As Long, _
    ByVal controlHeight As Long, _
    ByVal fontSize As Integer, _
    ByVal isBold As Boolean, _
    ByVal fontColour As Long) As Access.Control

    Dim ctl As Access.Control

    Set ctl = CreateControl( _
        formName, acLabel, acDetail, , captionText, _
        leftPos, topPos, controlWidth, controlHeight)

    ctl.name = controlName
    ctl.Caption = captionText
    ctl.fontSize = fontSize
    ctl.FontBold = isBold
    ctl.ForeColor = fontColour
    ctl.BackStyle = 0
    ctl.TextAlign = 1

    Set SUPP_BVF_AddLabel = ctl

End Function

Private Function SUPP_BVF_AddValueBox( _
    ByVal formName As String, _
    ByVal controlName As String, _
    ByVal leftPos As Long, _
    ByVal topPos As Long, _
    ByVal controlWidth As Long, _
    ByVal controlHeight As Long) As Access.Control

    Dim ctl As Access.Control

    Set ctl = CreateControl( _
        formName, acTextBox, acDetail, , vbNullString, _
        leftPos, topPos, controlWidth, controlHeight)

ctl.name = controlName
ctl.ControlSource = vbNullString
ctl.locked = True
    ctl.Enabled = True
    ctl.TabStop = False
    ctl.BackStyle = 1
    ctl.BackColor = RGB(248, 250, 252)
    ctl.ForeColor = RGB(35, 48, 62)
    ctl.BorderStyle = 1
    ctl.TextAlign = 2
    ctl.fontSize = 14
    ctl.FontBold = True

    Set SUPP_BVF_AddValueBox = ctl

End Function

Private Function SUPP_BVF_AddManualInputBox( _
    ByVal formName As String, _
    ByVal controlName As String, _
    ByVal leftPos As Long, _
    ByVal topPos As Long, _
    ByVal controlWidth As Long, _
    ByVal controlHeight As Long, _
    ByVal maxLength As Integer) As Access.Control

    Dim ctl As Access.Control

    Set ctl = CreateControl( _
        formName, acTextBox, acDetail, , vbNullString, _
        leftPos, topPos, controlWidth, controlHeight)

    ctl.Name = controlName
    ctl.ControlSource = vbNullString
    ctl.Locked = False
    ctl.Enabled = True
    ctl.TabStop = True
    ctl.Properties("EnterKeyBehavior").Value = False
    'Length is validated when the user saves the values.
    'Do not set MaxLength here, as Access may not expose it on a
    'dynamically created textbox until the form is saved and reopened.
    ctl.BackStyle = 1
    ctl.BackColor = RGB(255, 255, 255)
    ctl.ForeColor = RGB(35, 48, 62)
    ctl.BorderStyle = 1
    ctl.TextAlign = 2
    ctl.FontSize = 12
    ctl.FontBold = True

    Set SUPP_BVF_AddManualInputBox = ctl

End Function

Private Function SUPP_BVF_AddManualSaveButton( _
    ByVal formName As String, _
    ByVal controlName As String, _
    ByVal captionText As String, _
    ByVal leftPos As Long, _
    ByVal topPos As Long, _
    ByVal controlWidth As Long, _
    ByVal controlHeight As Long) As Access.Control

    Dim ctl As Access.Control

    Set ctl = CreateControl( _
        formName, acCommandButton, acDetail, , captionText, _
        leftPos, topPos, controlWidth, controlHeight)

    ctl.Name = controlName
    ctl.Caption = captionText
    ctl.OnClick = "=SUPP_BVF_SaveManualPDFValues()"
    ctl.Properties("Default").Value = True
    ctl.TabStop = True
    ctl.FontName = "Calibri"
    ctl.FontSize = 9
    ctl.FontBold = True

    Set SUPP_BVF_AddManualSaveButton = ctl

End Function

'============================================================
' INTERNAL: VALUE NORMALISATION AND COMPARISON COLOURS
'============================================================

Private Function SUPP_BVF_Digits(ByVal rawValue As Variant) As String

    Dim sourceText As String
    Dim result As String
    Dim i As Long
    Dim ch As String

    If IsNull(rawValue) Or IsEmpty(rawValue) Then Exit Function

    sourceText = Trim$(CStr(rawValue))

    For i = 1 To Len(sourceText)
        ch = Mid$(sourceText, i, 1)
        If ch >= "0" And ch <= "9" Then
            result = result & ch
        End If
    Next i

    SUPP_BVF_Digits = result

End Function

Private Function SUPP_BVF_ColourComparisonRow( _
    ByVal frm As Access.Form, _
    ByVal control1 As String, _
    ByVal control2 As String, _
    ByVal control3 As String, _
    ByVal raw1 As Variant, _
    ByVal raw2 As Variant, _
    ByVal raw3 As Variant, _
    ByVal expectedDigits As Long) As String

    Dim v1 As String
    Dim v2 As String
    Dim v3 As String

    v1 = SUPP_BVF_Digits(raw1)
    v2 = SUPP_BVF_Digits(raw2)
    v3 = SUPP_BVF_Digits(raw3)

    'Display actual values, or a clear message for missing/invalid data.
    SUPP_BVF_SetCellValue frm, control1, v1, expectedDigits
    SUPP_BVF_SetCellValue frm, control2, v2, expectedDigits
    SUPP_BVF_SetCellValue frm, control3, v3, expectedDigits

    'Missing/invalid values are grey. Compare any two values that
    'are available, but never claim a full three-way result.
    If Len(v1) <> expectedDigits Or _
       Len(v2) <> expectedDigits Or _
       Len(v3) <> expectedDigits Then

        SUPP_BVF_SetCellColour frm, control1, "GREY"
        SUPP_BVF_SetCellColour frm, control2, "GREY"
        SUPP_BVF_SetCellColour frm, control3, "GREY"

        'If exactly two values are available, show whether those
        'two agree. The unavailable source remains grey.
        If Len(v1) = expectedDigits And Len(v2) = expectedDigits _
           And Len(v3) <> expectedDigits Then
            If v1 = v2 Then
                SUPP_BVF_SetCellColour frm, control1, "GREEN"
                SUPP_BVF_SetCellColour frm, control2, "GREEN"
            Else
                SUPP_BVF_SetCellColour frm, control1, "AMBER"
                SUPP_BVF_SetCellColour frm, control2, "AMBER"
            End If

        ElseIf Len(v1) = expectedDigits And Len(v3) = expectedDigits _
           And Len(v2) <> expectedDigits Then
            If v1 = v3 Then
                SUPP_BVF_SetCellColour frm, control1, "GREEN"
                SUPP_BVF_SetCellColour frm, control3, "GREEN"
            Else
                SUPP_BVF_SetCellColour frm, control1, "AMBER"
                SUPP_BVF_SetCellColour frm, control3, "AMBER"
            End If

        ElseIf Len(v2) = expectedDigits And Len(v3) = expectedDigits _
           And Len(v1) <> expectedDigits Then
            If v2 = v3 Then
                SUPP_BVF_SetCellColour frm, control2, "GREEN"
                SUPP_BVF_SetCellColour frm, control3, "GREEN"
            Else
                SUPP_BVF_SetCellColour frm, control2, "AMBER"
                SUPP_BVF_SetCellColour frm, control3, "AMBER"
            End If
        End If

        SUPP_BVF_ColourComparisonRow = _
            "MANUAL INTERVENTION NEEDED"

        Exit Function

    End If

    'All three agree.
    If v1 = v2 And v2 = v3 Then

        SUPP_BVF_SetCellColour frm, control1, "GREEN"
        SUPP_BVF_SetCellColour frm, control2, "GREEN"
        SUPP_BVF_SetCellColour frm, control3, "GREEN"

        SUPP_BVF_ColourComparisonRow = "MATCH"
        Exit Function

    End If

    'Two agree, one differs. Matching pair green, outlier amber.
    If v1 = v2 Then

        SUPP_BVF_SetCellColour frm, control1, "GREEN"
        SUPP_BVF_SetCellColour frm, control2, "GREEN"
        SUPP_BVF_SetCellColour frm, control3, "AMBER"

        SUPP_BVF_ColourComparisonRow = "REVIEW REQUIRED"
        Exit Function

    ElseIf v1 = v3 Then

        SUPP_BVF_SetCellColour frm, control1, "GREEN"
        SUPP_BVF_SetCellColour frm, control2, "AMBER"
        SUPP_BVF_SetCellColour frm, control3, "GREEN"

        SUPP_BVF_ColourComparisonRow = "REVIEW REQUIRED"
        Exit Function

    ElseIf v2 = v3 Then

        SUPP_BVF_SetCellColour frm, control1, "AMBER"
        SUPP_BVF_SetCellColour frm, control2, "GREEN"
        SUPP_BVF_SetCellColour frm, control3, "GREEN"

        SUPP_BVF_ColourComparisonRow = "REVIEW REQUIRED"
        Exit Function

    End If

    'All three values are different.
    SUPP_BVF_SetCellColour frm, control1, "RED"
    SUPP_BVF_SetCellColour frm, control2, "RED"
    SUPP_BVF_SetCellColour frm, control3, "RED"

    SUPP_BVF_ColourComparisonRow = "MISMATCH"

End Function

Private Sub SUPP_BVF_SetCellValue( _
    ByVal frm As Access.Form, _
    ByVal controlName As String, _
    ByVal digits As String, _
    ByVal expectedDigits As Long)

    If Len(digits) = expectedDigits Then
        frm.Controls(controlName).value = CStr(digits)
    Else
        frm.Controls(controlName).value = _
            "MANUAL INTERVENTION NEEDED"
    End If

End Sub

Private Sub SUPP_BVF_SetCellColour( _
    ByVal frm As Access.Form, _
    ByVal controlName As String, _
    ByVal colourName As String)

    With frm.Controls(controlName)

        Select Case UCase$(colourName)

            Case "GREEN"
                .BackColor = RGB(217, 234, 211)
                .ForeColor = RGB(39, 104, 51)

            Case "AMBER"
                .BackColor = RGB(255, 229, 153)
                .ForeColor = RGB(149, 96, 0)

            Case "RED"
                .BackColor = RGB(244, 204, 204)
                .ForeColor = RGB(166, 28, 28)

            Case Else
                .BackColor = RGB(248, 250, 252)
                .ForeColor = RGB(90, 103, 116)

        End Select

    End With

End Sub

Private Function SUPP_BVF_OverallResult( _
    ByVal sortResult As String, _
    ByVal accountResult As String) As String

    If sortResult = "MISMATCH" Or accountResult = "MISMATCH" Then
        SUPP_BVF_OverallResult = "FAIL"
        Exit Function
    End If

    If sortResult = "MANUAL INTERVENTION NEEDED" Or _
       accountResult = "MANUAL INTERVENTION NEEDED" Then
        SUPP_BVF_OverallResult = "MANUAL INTERVENTION NEEDED"
        Exit Function
    End If

    If sortResult = "REVIEW REQUIRED" Or _
       accountResult = "REVIEW REQUIRED" Then
        SUPP_BVF_OverallResult = "REVIEW REQUIRED"
        Exit Function
    End If

    SUPP_BVF_OverallResult = "PASS"

End Function

'============================================================
' INTERNAL: FORM EXISTENCE CHECK
'============================================================

Private Function SUPP_BVF_FormExists( _
    ByVal formName As String) As Boolean

    Dim obj As AccessObject

    SUPP_BVF_FormExists = False

    For Each obj In CurrentProject.AllForms
        If StrComp(obj.name, formName, vbTextCompare) = 0 Then
            SUPP_BVF_FormExists = True
            Exit Function
        End If
    Next obj

End Function



