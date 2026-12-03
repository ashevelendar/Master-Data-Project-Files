Attribute VB_Name = "SUPP_ImportSupplierRequest_Mod"

Public Sub SUPP_ImportSupplierRequest()

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rsSource As DAO.Recordset
    Dim rsArchive As DAO.Recordset
    Dim requestRef As String
    Dim SourceID As Long
    Dim fld As DAO.Field
    Dim stage As String

    Set db = CurrentDb

    stage = "Request reference"

    requestRef = Trim(InputBox( _
        "Enter the Supplier Request Reference:", _
        "Import Supplier Request"))

    If requestRef = "" Then GoTo ExitHandler

    stage = "Finding SharePoint request"

    Set rsSource = db.OpenRecordset( _
        "SELECT * FROM [App Main] WHERE [Title] = '" & _
        Replace(requestRef, "'", "''") & "'", _
        dbOpenSnapshot)

    If rsSource.EOF Then
        MsgBox "Supplier request not found: " & requestRef, vbExclamation
        GoTo ExitHandler
    End If

    SourceID = CLng(rsSource.fields("ID").value)

    stage = "Checking for duplicate"

If DCount("*", "SUPP_tblSupplierArchive", _
          "[Title] = '" & Replace(requestRef, "'", "''") & "'") > 0 Then

        MsgBox "This supplier request has already been imported.", _
               vbExclamation
        GoTo ExitHandler

    End If

    stage = "Opening archive table"

    Set rsArchive = db.OpenRecordset( _
        "SUPP_tblSupplierArchive", dbOpenDynaset)

    stage = "Creating archive record"

    rsArchive.AddNew

    stage = "Copying SharePoint fields"

    For Each fld In rsSource.fields

        If fld.name <> "Attachments" Then

            rsArchive.fields(fld.name).value = _
                rsSource.fields(fld.name).value

        End If

    Next fld

    stage = "Adding import information"

    rsArchive.fields("SUPP_ImportedDate").value = Now()
    rsArchive.fields("SUPP_ImportedBy").value = Environ$("Username")

    stage = "Saving archive record"

    rsArchive.Update

    MsgBox "Supplier request successfully archived!" & _
           vbCrLf & vbCrLf & _
           "Request: " & requestRef & vbCrLf & _
           "SharePoint ID: " & SourceID, _
           vbInformation

ExitHandler:

    On Error Resume Next

    If Not rsArchive Is Nothing Then rsArchive.Close
    If Not rsSource Is Nothing Then rsSource.Close

    Set rsArchive = Nothing
    Set rsSource = Nothing
    Set db = Nothing

    Exit Sub

ErrorHandler:

    MsgBox "Supplier import failed!" & vbCrLf & vbCrLf & _
           "Stage: " & stage & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description & _
           vbCrLf & vbCrLf & _
           "Request: " & requestRef, _
           vbCritical

    Resume ExitHandler

End Sub






