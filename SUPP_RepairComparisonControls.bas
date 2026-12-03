Attribute VB_Name = "SUPP_RepairComparisonControls"


Public Sub SUPP_RepairComparisonControls()

    Dim frm As Access.Form
    Dim duplicates As Variant
    Dim i As Long

    On Error GoTo RepairError

    DoCmd.OpenForm "ExistingItemGTIN", acDesign
    Set frm = Forms("ExistingItemGTIN")

    duplicates = Array( _
        "Label9", _
        "Label16", _
        "Label17", _
        "Label18", _
        "Label20", _
        "Label21", _
        "Label22", _
        "Text15", _
        "Text19")

    For i = LBound(duplicates) To UBound(duplicates)

        frm.Controls(CStr(duplicates(i))).Visible = False

    Next i

    DoCmd.Save acForm, "ExistingItemGTIN"

    MsgBox "Comparison form cleaned successfully." & vbCrLf & _
           "Correctly named controls retained." & vbCrLf & _
           "Duplicate controls hidden.", _
           vbInformation, "Supplier Checking Tool"

    Exit Sub

RepairError:

    MsgBox "Cleanup stopped." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.description, _
           vbCritical, "Comparison Form Cleanup"

End Sub



Public Sub SUPP_ListBankSourceTables()

    Dim db As DAO.Database
    Dim td As DAO.TableDef

    Set db = CurrentDb

    Debug.Print String(70, "=")
    Debug.Print "CURRENT ACCESS TABLE DEFINITIONS"
    Debug.Print String(70, "=")

    For Each td In db.TableDefs

        If Left$(td.name, 4) <> "MSys" Then

            Debug.Print "LOCAL NAME: " & td.name
            Debug.Print "SOURCE NAME: " & td.SourceTableName

            If Len(td.Connect) > 0 Then
                Debug.Print "CONNECT: " & td.Connect
            End If

            Debug.Print String(50, "-")

        End If

    Next td

    Debug.Print "END OF TABLE LIST"

    Set td = Nothing
    Set db = Nothing

End Sub




