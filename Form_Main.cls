VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Main"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub ButtonBankDetails_Click()

    On Error GoTo BankDetailsError

    'Run bank verification against the latest imported supplier.
    SUPP_RunBankVerification

    Exit Sub

BankDetailsError:
    MsgBox "Bank Details verification could not be started." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Bank Details Verification"

End Sub

Private Sub ButtonSaveArchive_Click()

    On Error GoTo ArchiveExportError

    'Export, verify, review, then delete only the records included in the CSV.
    SUPP_ExportAndClearArchive

    Exit Sub

ArchiveExportError:
    MsgBox "Supplier archive export could not be started." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Supplier Archive Export"

End Sub

'============================================================
' SUPPLIER MASTER DATA - MAIN FORM
' Clean supplier-only starting point.
'
' Retained event procedures:
'   ButtonImp_Click       - imports and archives one supplier request
'   ButtonUpAxId_Click    - suggests and assigns AX supplier codes
'   ButtonVal_Click       - enforces mandatory CRN and opens Companies House form
'                         - stores the active archive ID for the HMRC VAT step
'
' Item Creation validation, item AX assignment, item export,
' item search-name update, UoM, GTIN, review-module calls and legacy
' release logic have intentionally been removed.
'============================================================

Private Sub ButtonImp_Click()

    On Error GoTo ImportError

    'The import routine prompts for the Supplier Request Reference,
    'retrieves that single SharePoint record and archives it.
    SUPP_ImportSupplierRequest

    Exit Sub

ImportError:
    MsgBox "Supplier import button failed." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbExclamation, "Supplier Import"

End Sub


Private Sub ButtonVal_Click()

    On Error GoTo ValidationError

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim archiveID As Long
    Dim requestRef As String
    Dim companyNumber As String

    Set db = CurrentDb

    Set rs = db.OpenRecordset( _
        "SELECT TOP 1 [ID], [Title], [CompanyRegistrationNo] " & _
        "FROM [SUPP_tblSupplierArchive] " & _
        "ORDER BY [SUPP_ImportedDate] DESC, [ID] DESC;", _
        dbOpenSnapshot)

    If rs.EOF Then
        MsgBox "There are no supplier requests in the archive to validate." & _
               vbCrLf & "Import a supplier request first.", _
               vbExclamation, "Supplier Validation"
        GoTo CleanValidation
    End If

    archiveID = CLng(rs.fields("ID").value)
    requestRef = Nz(rs.fields("Title").value, vbNullString)
    companyNumber = Trim$(Nz(rs.fields("CompanyRegistrationNo").value, vbNullString))

    If Len(companyNumber) = 0 Then
        MsgBox "VALIDATION STOPPED" & vbCrLf & vbCrLf & _
               "Company Registration Number is mandatory." & vbCrLf & _
               "Supplier request: " & requestRef & vbCrLf & vbCrLf & _
               "No Companies House lookup has been performed.", _
               vbCritical, "Mandatory Supplier Information Missing"
        GoTo CleanValidation
    End If

    rs.Close
    Set rs = Nothing

    'Open the existing GTIN form, repurposed for Companies House comparison.
    On Error Resume Next
TempVars.Remove "SUPP_CompaniesHouseArchiveID"
On Error GoTo ValidationError

TempVars.Add "SUPP_CompaniesHouseArchiveID", archiveID

'Keep the same archive ID available to the HMRC VAT button on GTIN.
On Error Resume Next
TempVars.Remove "SUPP_CurrentArchiveID"
On Error GoTo ValidationError
TempVars.Add "SUPP_CurrentArchiveID", archiveID

DoCmd.OpenForm "GTIN", acNormal, , , acFormEdit, acWindowNormal, CStr(archiveID)

CleanValidation:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Sub

ValidationError:
    MsgBox "Supplier validation could not be started." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Supplier Validation"
    Resume CleanValidation

End Sub


Private Sub ButtonUpAxId_Click()

    On Error GoTo AXUpdateError

    Dim db As DAO.Database
    Dim ws As DAO.Workspace
    Dim rs As DAO.Recordset
    Dim pendingCount As Long
    Dim nextCodeValue As Variant
    Dim startingCode As String
    Dim nextCode As Long
    Dim assignedCount As Long
    Dim requestRef As String
    Dim archiveID As Long
    Dim errorNumber As Long
    Dim errorDescription As String
    Dim transactionStarted As Boolean

    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)

    'Count supplier requests without an AX Supplier Code.
    pendingCount = DCount("*", "SUPP_qryNewAXSuppliers")

    If pendingCount = 0 Then
        MsgBox "There are no suppliers waiting for AX Supplier Codes.", _
               vbInformation, "AX Supplier Code"
        GoTo CleanUp
    End If

    'Get the suggested next numeric code from the live AX supplier table.
    nextCodeValue = DLookup("NextSupplierCode", "SUPP_qryNextSupplierCode")

    If IsNull(nextCodeValue) Or Not IsNumeric(nextCodeValue) Then
        MsgBox "Unable to retrieve the next available AX Supplier Code.", _
               vbExclamation, "AX Supplier Code"
        GoTo CleanUp
    End If

    nextCode = CLng(nextCodeValue)

    'Offer the suggested code in an editable prompt.
    startingCode = Trim$(InputBox( _
        "There are " & pendingCount & " supplier(s) waiting for AX Supplier Codes." & _
        vbCrLf & vbCrLf & _
        "Enter the starting AX Supplier Code. The suggested next available " & _
        "code is shown below. You can change it if required.", _
        "AX Supplier Code", CStr(nextCode)))

    If Len(startingCode) = 0 Then GoTo CleanUp

    'Validate that the entered value is a positive whole number.
    If Not IsNumeric(startingCode) Then
        MsgBox "The AX Supplier Code must be numeric.", _
               vbExclamation, "Invalid AX Supplier Code"
        GoTo CleanUp
    End If

    If CDbl(startingCode) <> Fix(CDbl(startingCode)) _
       Or CDbl(startingCode) < 1 _
       Or CDbl(startingCode) > 2147483647# Then
        MsgBox "Enter a valid positive whole-number AX Supplier Code.", _
               vbExclamation, "Invalid AX Supplier Code"
        GoTo CleanUp
    End If

    nextCode = CLng(startingCode)

    'Open the pending supplier records in a stable order.
    Set rs = db.OpenRecordset( _
        "SELECT ID, Title, AXSupplierCode " & _
        "FROM SUPP_tblSupplierArchive " & _
        "WHERE AXSupplierCode Is Null OR AXSupplierCode = '' " & _
        "ORDER BY ID;", dbOpenDynaset)

    If rs.EOF Then
        MsgBox "No pending supplier records were found.", _
               vbInformation, "AX Supplier Code"
        GoTo CleanUp
    End If

    If MsgBox("You are about to assign " & pendingCount & _
              " AX Supplier Code(s), starting at " & nextCode & "." & _
              vbCrLf & vbCrLf & "Continue?", _
              vbQuestion + vbYesNo, "Confirm AX Supplier Codes") <> vbYes Then
        GoTo CleanUp
    End If

    ws.BeginTrans
    transactionStarted = True

    Do While Not rs.EOF

        requestRef = Nz(rs.fields("Title").value, "")

        'Skip any code already present in AX or already allocated locally.
        Do While DCount("*", "dbo_VENDTABLE", _
                        "[ACCOUNTNUM] = '" & CStr(nextCode) & "'") > 0 _
              Or DCount("*", "SUPP_tblSupplierArchive", _
                        "[AXSupplierCode] = '" & CStr(nextCode) & "'") > 0

            nextCode = nextCode + 1

            If nextCode > 2147483647 Then
                Err.Raise vbObjectError + 2101, _
                          "ButtonUpAxId_Click", _
                          "No further numeric supplier code is available."
            End If

        Loop

        archiveID = CLng(rs.fields("ID").value)
        rs.Edit
        rs.fields("AXSupplierCode").value = CStr(nextCode)
        rs.Update

        ' Keep an already-prepared AX export row in sync with the new code.
        ' This also updates VendorBankAccounts.O_AccountID to the supplier code.
        SUPP_SyncPreparedSupplierCode archiveID, CStr(nextCode)

        assignedCount = assignedCount + 1
        nextCode = nextCode + 1
        rs.MoveNext

    Loop

    ws.CommitTrans
    transactionStarted = False

    Me.Refresh

    MsgBox assignedCount & " AX Supplier Code(s) assigned successfully." & _
           vbCrLf & vbCrLf & _
           "Last assigned code: " & CStr(nextCode - 1), _
           vbInformation, "AX Supplier Code Update"

CleanUp:
    On Error Resume Next

    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Set ws = Nothing

    Exit Sub

AXUpdateError:
    errorNumber = Err.Number
    errorDescription = Err.description

    On Error Resume Next

    If transactionStarted Then ws.Rollback
    If Not rs Is Nothing Then rs.Close

    Set rs = Nothing
    Set db = Nothing
    Set ws = Nothing

    MsgBox "AX Supplier Code assignment failed." & vbCrLf & vbCrLf & _
           "Error " & errorNumber & ": " & errorDescription & _
           IIf(Len(requestRef) > 0, vbCrLf & "Request: " & requestRef, ""), _
           vbCritical, "AX Supplier Code Update"

End Sub








Private Sub ButtonExp_Click()

    On Error GoTo ExportError

    'Export the same latest imported supplier used by the validation workflow.
    SUPP_ExportLatestImportedSupplier

    Exit Sub

ExportError:
    MsgBox "Supplier export could not be started." & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Supplier Export"

End Sub





