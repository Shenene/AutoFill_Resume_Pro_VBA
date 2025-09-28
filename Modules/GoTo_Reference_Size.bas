Attribute VB_Name = "GoTo_Reference_Size"
Sub GoToReferences()
    ' Activates the ReferenceLetter_Size sheet
    On Error Resume Next ' Avoids errors if the sheet doesn't exist
    Worksheets("ReferenceLetter_Size").Activate
    On Error GoTo 0
End Sub

