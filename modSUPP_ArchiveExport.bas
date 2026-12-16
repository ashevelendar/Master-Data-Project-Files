Attribute VB_Name = "modSUPP_ArchiveExport"
Option Compare Database
Option Explicit

Private Const SUPP_AR_TABLE As String = "SUPP_tblSupplierArchive"

'============================================================
' SUPPLIER ARCHIVE EXPORT
'
' Exports every current record and field to a timestamped UTF-8
' CSV file. The CSV is read back and checked before it is opened.
'
' The user must confirm after reviewing the CSV. Only the IDs
' captured for that export are deleted, inside a transaction.
' Any export, verification, opening, or deletion failure leaves
' the archive records in place.
'============================================================

Public Sub SUPP_ExportAndClearArchive()

    On Error GoTo ExportError

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim ws As DAO.Workspace
    Dim ids As Collection
    Dim stream As Object
    Dim verifyStream As Object
    Dim fld As DAO.Field
    Dim fieldIndex As Long
    Dim outputFieldCount As Long
    Dim rowText As String
    Dim headerText As String
    Dim filePath As String
    Dim verifiedText As String
    Dim exportedCount As Long
    Dim logicalRecordCount As Long
    Dim deletedCount As Long
    Dim idValue As Variant
    Dim transactionStarted As Boolean
    Dim errorNumber As Long
    Dim errorDescription As String
    Dim currentStage As String

    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    Set ids = New Collection
    Set rs = db.OpenRecordset( _
        "SELECT * FROM [" & SUPP_AR_TABLE & "] ORDER BY [ID];", _
        dbOpenSnapshot)

    If rs.EOF Then
        MsgBox "The supplier archive is already empty. Nothing needs exporting.", _
               vbInformation, "Supplier Archive Export"
        GoTo CleanExit
    End If

    currentStage = "Opening the Save As window"
    'Let the user choose the destination and filename.
    filePath = SUPP_AR_SelectFilePath()
    If Len(filePath) = 0 Then
        MsgBox "Export cancelled. The supplier archive has not been changed.", _
               vbInformation, "Supplier Archive Export"
        GoTo CleanExit
    End If

    currentStage = "Preparing the CSV file"
    'Create a UTF-8 text file without launching Excel or another Office app.
    currentStage = "Creating the ADODB text stream"
    Set stream = CreateObject("ADODB.Stream")
    currentStage = "Setting the CSV stream type"
    stream.Type = 2                 'adTypeText
    currentStage = "Setting the CSV character encoding"
    stream.Charset = "utf-8"
    currentStage = "Opening the CSV text stream"
    stream.Open

    'Write field names as the CSV header, excluding Access Attachment fields.
    currentStage = "Building the CSV header"
    outputFieldCount = 0
    For fieldIndex = 0 To rs.fields.count - 1
        If rs.fields(fieldIndex).Type <> dbAttachment Then
            If outputFieldCount > 0 Then headerText = headerText & ","
            headerText = headerText & SUPP_AR_CSVValue(rs.fields(fieldIndex).name)
            outputFieldCount = outputFieldCount + 1
        End If
    Next fieldIndex

    currentStage = "Writing the CSV header"
    stream.WriteText headerText & vbCrLf

    'Write every record and capture its primary key for later deletion.
    Do While Not rs.EOF

        idValue = rs.fields("ID").value
        If IsNull(idValue) Or Not IsNumeric(idValue) Then
            Err.Raise vbObjectError + 7801, "SUPP_ExportAndClearArchive", _
                      "A record has a missing or invalid archive ID. No records were deleted."
        End If

        ids.Add CLng(idValue)

        rowText = vbNullString

        outputFieldCount = 0
        For fieldIndex = 0 To rs.fields.count - 1
            'Attachment fields (DAO type dbAttachment/101) are intentionally
            'excluded. Their contents are stored in RequestFolders, not here.
            If rs.fields(fieldIndex).Type <> dbAttachment Then
                currentStage = "Converting archive record ID " & CLng(idValue) & _
                               ", field " & rs.fields(fieldIndex).name & _
                               " (DAO type " & rs.fields(fieldIndex).Type & ")"
                If outputFieldCount > 0 Then rowText = rowText & ","
                rowText = rowText & SUPP_AR_CSVValue( _
                    SUPP_AR_FieldValue(rs.fields(fieldIndex)))
                outputFieldCount = outputFieldCount + 1
            End If
        Next fieldIndex

        currentStage = "Writing archive record ID " & CLng(idValue) & " to the CSV"
        stream.WriteText rowText & vbCrLf
        exportedCount = exportedCount + 1
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing

    If exportedCount = 0 Or exportedCount <> ids.count Then
        Err.Raise vbObjectError + 7802, "SUPP_ExportAndClearArchive", _
                  "The exported record count did not match the captured archive IDs."
    End If

    currentStage = "Saving the CSV to the selected location: " & filePath
    stream.SaveToFile CStr(filePath), 2  'adSaveCreateOverWrite
    stream.Close
    Set stream = Nothing

    currentStage = "Reopening the saved CSV for verification: " & filePath
    'Read the saved file back and validate its logical CSV record count.
    Set verifyStream = CreateObject("ADODB.Stream")
    verifyStream.Type = 2
    verifyStream.Charset = "utf-8"
    verifyStream.Open
    verifyStream.LoadFromFile filePath
    verifiedText = verifyStream.ReadText(-1)
    verifyStream.Close
    Set verifyStream = Nothing

    If Len(verifiedText) = 0 Then
        Err.Raise vbObjectError + 7803, "SUPP_ExportAndClearArchive", _
                  "The exported CSV is empty. The archive has not been changed."
    End If

    If InStr(1, verifiedText, headerText, vbBinaryCompare) = 0 Then
        Err.Raise vbObjectError + 7804, "SUPP_ExportAndClearArchive", _
                  "The CSV header could not be verified. The archive has not been changed."
    End If

    logicalRecordCount = SUPP_AR_CountCSVRecords(verifiedText)

    If logicalRecordCount <> exportedCount + 1 Then
        Err.Raise vbObjectError + 7805, "SUPP_ExportAndClearArchive", _
                  "CSV verification failed." & vbCrLf & _
                  "Expected records (including header): " & exportedCount + 1 & vbCrLf & _
                  "Records found: " & logicalRecordCount & vbCrLf & _
                  "Nothing has been deleted."
    End If

    currentStage = "Opening the verified CSV: " & filePath
    'Open the verified CSV using the Windows default application.
    Application.FollowHyperlink Address:=filePath, NewWindow:=True

    If MsgBox( _
        "The supplier archive has been exported and verified." & vbCrLf & vbCrLf & _
        "Records exported: " & Format$(exportedCount, "#,##0") & vbCrLf & _
        "File: " & filePath & vbCrLf & vbCrLf & _
        "Please review the CSV that has just opened." & vbCrLf & vbCrLf & _
        "Click OK to delete ONLY the records included in this export." & vbCrLf & _
        "Click Cancel to leave the archive unchanged.", _
        vbOKCancel + vbQuestion + vbDefaultButton2, _
        "Review Supplier Archive Export") <> vbOK Then

        MsgBox "Deletion cancelled. All supplier archive records have been retained." & _
               vbCrLf & vbCrLf & "The exported CSV is still available at:" & _
               vbCrLf & filePath, _
               vbInformation, "Supplier Archive Retained"
        GoTo CleanExit
    End If

    currentStage = "Deleting the exported archive records"
    'Delete only the IDs captured in this export. Newer records are untouched.
    ws.BeginTrans
    transactionStarted = True

    For Each idValue In ids
        db.Execute _
            "DELETE FROM [" & SUPP_AR_TABLE & "] WHERE [ID]=" & CLng(idValue) & ";", _
            dbFailOnError

        If db.RecordsAffected <> 1 Then
            Err.Raise vbObjectError + 7806, "SUPP_ExportAndClearArchive", _
                      "Archive record ID " & CLng(idValue) & _
                      " was not deleted exactly once. The deletion will be rolled back."
        End If

        deletedCount = deletedCount + 1
    Next idValue

    If deletedCount <> exportedCount Then
        Err.Raise vbObjectError + 7807, "SUPP_ExportAndClearArchive", _
                  "The number of deleted records did not match the export. The deletion will be rolled back."
    End If

    ws.CommitTrans
    transactionStarted = False

    MsgBox "Supplier archive export completed successfully." & vbCrLf & vbCrLf & _
           "Records exported: " & Format$(exportedCount, "#,##0") & vbCrLf & _
           "Records deleted: " & Format$(deletedCount, "#,##0") & vbCrLf & vbCrLf & _
           "The verified CSV is saved at:" & vbCrLf & filePath, _
           vbInformation, "Supplier Archive Completed"

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not stream Is Nothing Then
        If stream.State <> 0 Then stream.Close
    End If
    If Not verifyStream Is Nothing Then
        If verifyStream.State <> 0 Then verifyStream.Close
    End If

    Set rs = Nothing
    Set stream = Nothing
    Set verifyStream = Nothing
    Set ids = Nothing
    Set ws = Nothing
    Set db = Nothing
    Exit Sub

ExportError:
    errorNumber = Err.Number
    errorDescription = Err.description

    On Error Resume Next
    If transactionStarted Then ws.Rollback

    If Not rs Is Nothing Then rs.Close
    If Not stream Is Nothing Then
        If stream.State <> 0 Then stream.Close
    End If
    If Not verifyStream Is Nothing Then
        If verifyStream.State <> 0 Then verifyStream.Close
    End If

    MsgBox "The supplier archive export did not complete." & vbCrLf & vbCrLf & _
           "Stage: " & currentStage & vbCrLf & _
           "Error " & errorNumber & ": " & errorDescription & vbCrLf & vbCrLf & _
           "No archive records have been intentionally removed. " & _
           "If deletion had started, the transaction was rolled back.", _
           vbCritical, "Supplier Archive Export Failed"

    Resume CleanExit

End Sub

Private Function SUPP_AR_SelectFilePath() As String

    Const msoFileDialogSaveAs As Long = 2

    Dim picker As Object
    Dim suggestedName As String
    Dim selectedPath As String

    suggestedName = "SupplierArchive_" & Format$(Now, "yyyymmdd_hhnnss") & ".csv"

    Set picker = Application.FileDialog(msoFileDialogSaveAs)

    With picker
        .title = "Save Supplier Archive CSV"
        .InitialFileName = suggestedName

        If .Show <> -1 Then
            SUPP_AR_SelectFilePath = vbNullString
            Set picker = Nothing
            Exit Function
        End If

        selectedPath = .SelectedItems(1)
    End With

    'Ensure the selected filename has a CSV extension.
    If LCase$(Right$(selectedPath, 4)) <> ".csv" Then
        selectedPath = selectedPath & ".csv"
    End If

    'Do not silently overwrite an earlier archive export.
    If Len(Dir$(selectedPath)) > 0 Then
        If MsgBox("A file with this name already exists:" & vbCrLf & vbCrLf & _
                  selectedPath & vbCrLf & vbCrLf & _
                  "Do you want to replace it?", _
                  vbQuestion + vbYesNo + vbDefaultButton2, _
                  "Confirm CSV Overwrite") <> vbYes Then
            SUPP_AR_SelectFilePath = vbNullString
            Set picker = Nothing
            Exit Function
        End If
    End If

    SUPP_AR_SelectFilePath = selectedPath
    Set picker = Nothing

End Function

Private Function SUPP_AR_FieldValue(ByVal fld As DAO.Field) As Variant

    If IsNull(fld.value) Then
        SUPP_AR_FieldValue = vbNullString
    ElseIf fld.Type = dbDate Then
        SUPP_AR_FieldValue = Format$(fld.value, "yyyy-mm-dd hh:nn:ss")
    ElseIf fld.Type = dbBoolean Then
        SUPP_AR_FieldValue = IIf(CBool(fld.value), "TRUE", "FALSE")
    Else
        SUPP_AR_FieldValue = fld.value
    End If

End Function

Private Function SUPP_AR_CSVValue(ByVal value As Variant) As String

    Dim textValue As String

    If IsNull(value) Or IsEmpty(value) Then
        textValue = vbNullString
    Else
        textValue = CStr(value)
    End If

    'Quote every field and escape embedded quotes per CSV convention.
    SUPP_AR_CSVValue = """" & Replace(textValue, """", """""") & """"

End Function

Private Function SUPP_AR_CountCSVRecords(ByVal csvText As String) As Long

    Dim position As Long
    Dim character As String
    Dim insideQuotes As Boolean
    Dim recordCount As Long

    position = 1

    Do While position <= Len(csvText)

        character = Mid$(csvText, position, 1)

        If character = """" Then

            If insideQuotes And position < Len(csvText) And _
               Mid$(csvText, position + 1, 1) = """" Then
                position = position + 1
            Else
                insideQuotes = Not insideQuotes
            End If

        ElseIf character = vbLf And Not insideQuotes Then
            recordCount = recordCount + 1
        End If

        position = position + 1
    Loop

    If insideQuotes Then
        Err.Raise vbObjectError + 7808, "SUPP_AR_CountCSVRecords", _
                  "The CSV contains an unclosed quoted field."
    End If

    'Handle a final record without a trailing line break.
    If Len(csvText) > 0 Then
        If Right$(csvText, 1) <> vbLf Then recordCount = recordCount + 1
    End If

    SUPP_AR_CountCSVRecords = recordCount

End Function

