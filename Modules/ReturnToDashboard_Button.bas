Attribute VB_Name = "ReturnToDashboard_Button"
Sub ReturnToDashboard()
    ' Clear all checkboxes on all sheets and return to Dashboard

    Dim ws As Worksheet
    Dim shp As Shape

    ' Loop through all sheets
    For Each ws In ThisWorkbook.Worksheets
        ' Loop through all shapes in each sheet
        For Each shp In ws.Shapes
            If shp.Type = msoFormControl Then
                ' Check if the shape is a checkbox (Form Control)
                If shp.FormControlType = xlCheckBox Then
                    shp.ControlFormat.Value = xlOff ' Uncheck the checkbox
                End If
            End If
        Next shp
    Next ws

    ' Navigate to the Dashboard
    Sheets("Dashboard").Activate
End Sub

