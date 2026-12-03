Attribute VB_Name = "SUPP_CreateSupplierArchiveTable"


Option Compare Database
Option Explicit

Public Sub SUPP_CreateSupplierArchiveTable()

    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim SourceTable As DAO.TableDef
    Dim TargetTable As DAO.TableDef
    Dim fld As DAO.Field
    Dim newField As DAO.Field
    Dim tableExists As Boolean

    Set db = CurrentDb

    'Check whether archive table already exists
    tableExists = False

    For Each tdf In db.TableDefs
        If tdf.name = "SUPP_tblSupplierArchive" Then
            tableExists = True
            Exit For
        End If
    Next tdf

    If tableExists Then
        MsgBox "SUPP_tblSupplierArchive already exists.", vbInformation
        GoTo ExitHandler
    End If

    'Get linked SharePoint table
    Set SourceTable = db.TableDefs("App Main")

    'Create local archive table
    Set TargetTable = db.CreateTableDef("SUPP_tblSupplierArchive")

    'Copy all SharePoint field definitions
    For Each fld In SourceTable.fields

        Set newField = TargetTable.CreateField( _
            fld.name, fld.Type, fld.Size)

        On Error Resume Next
        newField.Attributes = fld.Attributes
        On Error GoTo ErrorHandler

        'ID must be a Number, not AutoNumber
        If fld.name = "ID" Then
            Set newField = TargetTable.CreateField( _
                fld.name, dbLong)
        End If

        TargetTable.fields.Append newField

    Next fld

    'Add archive tracking fields
    TargetTable.fields.Append _
        TargetTable.CreateField("SUPP_ImportedDate", dbDate)

    TargetTable.fields.Append _
        TargetTable.CreateField("SUPP_ImportedBy", dbText, 100)

    'Save table
    db.TableDefs.Append TargetTable
    db.TableDefs.Refresh

    MsgBox "Supplier archive table created successfully!", _
           vbInformation

ExitHandler:

    Set newField = Nothing
    Set fld = Nothing
    Set TargetTable = Nothing
    Set SourceTable = Nothing
    Set tdf = Nothing
    Set db = Nothing

    Exit Sub

ErrorHandler:

    MsgBox "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Archive Table Creation"

    Resume ExitHandler

End Sub




