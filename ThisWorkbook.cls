VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'Private Sub Workbook_Open()
'    Dim ws As Worksheet
'    Dim botIcon As Shape
'
'    Set ws = ThisWorkbook.Worksheets("Dashboard")
'    Set botIcon = ws.Shapes("Chat_Bot_Icon")
'
'    botIcon.OnAction = "ChatbotClick"
'End Sub

Dim disableZoomChange As Boolean ' Global flag to prevent spin button zoom interference

Private Sub Workbook_Open()

    ' Ensure the Excel window is maximized when the workbook opens
    Application.WindowState = xlMaximized

    ' Ensure the button starts with the correct caption
    On Error Resume Next
    ActiveSheet.ToggleMenuButton.Caption = "Show Menu"  ' Set button caption to "Show Menu" initially
    On Error GoTo 0 ' Restore normal error handling

    ' Automatically hide UI elements when the workbook is opened
    Dim isHidden As Boolean
    isHidden = True ' We want everything hidden at startup (Hide Menu)

    ' Hide or show UI elements based on button value
    With ThisWorkbook.Windows(1)
        .DisplayHorizontalScrollBar = Not isHidden
        .DisplayVerticalScrollBar = Not isHidden
        .DisplayHeadings = False  ' Always keep row/column headings hidden
        .DisplayWorkbookTabs = False ' Explicitly hide sheet tabs
    End With

    ' Permanently hide the Formula Bar
    Application.DisplayFormulaBar = False

    ' Hide Status Bar
    Application.DisplayStatusBar = Not isHidden

    ' Set Full-Screen Mode
    Application.DisplayFullScreen = isHidden

    ' Hide Ribbon
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", False)"

    ' ==============================
    ' Default Zoom Levels Setup
    ' ==============================

    ' Disable SpinButton zoom temporarily to avoid conflicts
    disableZoomChange = True

    ' Set default zoom levels for specific sheets
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        Select Case ws.CodeName
            ' Sheets that should be at 85% zoom
            Case "Sheet13", "Sheet16", "Sheet17", "Sheet18", "Sheet19", "Sheet20", _
                 "Sheet21", "Sheet22", "Sheet23", "Sheet24", "Sheet26", "Sheet28", _
                 "Sheet29", "Sheet30"
                ws.Activate
                ActiveWindow.Zoom = 85

            ' Templates that should be at 73% zoom
            Case "A4_Resume", "A4_Resume1", "A4_Resume2", "A4_Resume3", "A4_Resume4", "A4_Resume5"
                ws.Activate
                ActiveWindow.Zoom = 73
        End Select
    Next ws

    ' Re-enable SpinButton zoom adjustment after workbook has opened
    disableZoomChange = False

    ' ==============================
    ' Ensure the workbook opens on the "Dashboard" sheet LAST
    ' ==============================
    Sheet13.Activate  ' This guarantees Excel always opens on the Dashboard

    ' Uncheck all checkboxes on the Dashboard
    Dim ctrl As Object
    For Each ctrl In Sheet13.Shapes
        If TypeName(ctrl.OLEFormat.Object) = "CheckBox" Then
            ctrl.OLEFormat.Object.Value = False  ' Uncheck the checkbox
        End If
    Next ctrl

End Sub


