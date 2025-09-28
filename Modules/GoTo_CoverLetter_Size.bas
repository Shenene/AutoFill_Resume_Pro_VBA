Attribute VB_Name = "GoTo_CoverLetter_Size"
Sub GoToCoverLetter()
    ' Activates the CoverLetter_Size sheet
    On Error Resume Next ' Avoids errors if the sheet doesn't exist
    Worksheets("CoverLetter_Size").Activate
    On Error GoTo 0
End Sub

