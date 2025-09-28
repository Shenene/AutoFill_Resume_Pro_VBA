Attribute VB_Name = "ToggleMenuButton"
Public Sub ToggleMenu()
    Dim isHidden As Boolean
    Dim btn As Object
    
    ' Get the ToggleMenuButton from the active sheet
    On Error Resume Next
    Set btn = ActiveSheet.OLEObjects("ToggleMenuButton")
    On Error GoTo 0
    
    ' Ensure the button exists on the active sheet
    If btn Is Nothing Then Exit Sub
    
    ' Determine the current button state based on UI elements
    isHidden = Application.DisplayFullScreen  ' If fullscreen mode is ON, menu is hidden

    ' Toggle the menu state
    isHidden = Not isHidden

    ' Hide or show UI elements based on the new state
    With ThisWorkbook.Windows(1)
        .DisplayHorizontalScrollBar = Not isHidden
        .DisplayVerticalScrollBar = Not isHidden
        .DisplayHeadings = False  ' Always keep row/column headings hidden
        .DisplayWorkbookTabs = False ' Ensure the sheet tabs are always hidden
    End With

    ' Permanently hide the Formula Bar
    Application.DisplayFormulaBar = False

    ' Toggle Status Bar visibility
    Application.DisplayStatusBar = Not isHidden

    ' Toggle Full-Screen Mode
    Application.DisplayFullScreen = isHidden

    ' Toggle Ribbon visibility
    If isHidden Then
        Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", False)"
    Else
        Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
    End If

    ' Keep the button caption static to avoid inconsistencies
    btn.Object.Caption = "Hide/Show Menu"

    ' Ensure Excel always stays maximized
    Application.WindowState = xlMaximized
End Sub

