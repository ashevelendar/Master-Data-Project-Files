Attribute VB_Name = "SUPP_ListComparisonControls"

Public Sub SUPP_ListComparisonControls()

    Dim frm As Access.Form
    Dim ctl As Access.Control

    DoCmd.OpenForm "ExistingItemGTIN", acDesign

    Set frm = Forms("ExistingItemGTIN")

    Debug.Print "EXISTINGITEMGTIN CONTROLS"

    For Each ctl In frm.Controls
        Debug.Print ctl.name & " | " & _
                    ctl.ControlType & " | " & _
                    ctl.Left & " | " & ctl.Top
    Next ctl

End Sub



