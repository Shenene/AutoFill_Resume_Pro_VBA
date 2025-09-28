Attribute VB_Name = "Save"
Sub SaveWorkbookAs()
    Dim filePath As Variant ' Changed from String to Variant to properly handle "False"
    
    ' Open the Save As dialog, defaulting to the same folder where the template is stored
    filePath = Application.GetSaveAsFilename( _
        InitialFileName:=ThisWorkbook.Path & "\My_Resume.xlsx", _
        FileFilter:="Excel Macro-Enabled Workbook (*.xlsm), *.xlsm", _
        Title:="Save Your Resume As")

    ' If the user cancels, exit without an error
    If filePath = False Then
        MsgBox "Save operation was canceled.", vbExclamation, "Save Canceled"
        Exit Sub
    End If

    ' Attempt to save the file, handling potential errors (e.g., clicking "No" on overwrite)
    On Error Resume Next
    ActiveWorkbook.SaveAs fileName:=filePath, FileFormat:=xlOpenXMLWorkbookMacroEnabled
    If Err.Number <> 0 Then
        MsgBox "File was not saved. Please try again.", vbExclamation, "Save Error"
        Err.Clear
    Else
        MsgBox "Your resume has been saved successfully!", vbInformation, "Save Successful"
    End If
    On Error GoTo 0
End Sub


