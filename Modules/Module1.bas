Attribute VB_Name = "Module1"
Sub ToggleFAQVisibility()
    Static isVisible As Boolean
    isVisible = Not isVisible
    
    Application.DisplayFormulaBar = isVisible
    ThisWorkbook.Windows(1).DisplayWorkbookTabs = isVisible
    ThisWorkbook.Windows(1).DisplayHeadings = isVisible
    
    If isVisible Then
        MsgBox "FAQData tab and UI elements are now visible.", vbInformation, "Visibility Toggled"
    Else
        MsgBox "UI elements are now hidden again.", vbInformation, "Visibility Toggled"
    End If
End Sub

