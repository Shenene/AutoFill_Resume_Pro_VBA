VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet13"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub UserForm_Initialize()
    ' Initialize FullName_Dashboard with placeholder text
    Me.FullName_Dashboard.Text = "AIDEN WALSH"
    Me.FullName_Dashboard.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.FullName_Dashboard.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize ProfessionalTitle_Dashboard with placeholder text
    Me.ProfessionalTitle_Dashboard.Text = "POSITION TITLE"
    Me.ProfessionalTitle_Dashboard.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.ProfessionalTitle_Dashboard.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize Phone_Dashboard with placeholder text
    Me.Phone_Dashboard.Text = "(212) 555-1234"
    Me.Phone_Dashboard.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.Phone_Dashboard.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize Email_Dashboard with placeholder text
    Me.Email_Dashboard.Text = "youremail@mail.com"
    Me.Email_Dashboard.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.Email_Dashboard.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize Location_Dashboard with placeholder text
    Me.Location_Dashboard.Text = "New York, NY"
    Me.Location_Dashboard.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.Location_Dashboard.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize LinkedIn_Dashboard with placeholder text
    Me.LinkedIn_Dashboard.Text = "linkedin.com/in/username"
    Me.LinkedIn_Dashboard.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.LinkedIn_Dashboard.BackColor = RGB(240, 240, 240) ' Light background color
End Sub

Private Sub FullName_Dashboard_GotFocus()
    ' Clear placeholder text when the textbox gains focus
    If Me.FullName_Dashboard.Text = "AIDEN WALSH" Then
        Me.FullName_Dashboard.Text = ""
        Me.FullName_Dashboard.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.FullName_Dashboard.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub FullName_Dashboard_LostFocus()
    ' Restore placeholder text when the textbox loses focus and is empty
    If Len(Trim(Me.FullName_Dashboard.Text)) = 0 Then
        Me.FullName_Dashboard.Text = "AIDEN WALSH"
        Me.FullName_Dashboard.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.FullName_Dashboard.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub FullName_Dashboard_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_Resume", "USLetter_Resume", "A4_CoverLetter", "US_CoverLetter", "A4_References", "USLetter_References")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C2").Value = Me.FullName_Dashboard.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub Hide_Button_Click()

End Sub

Private Sub ProfessionalTitle_Dashboard_GotFocus()
    ' Clear placeholder text when the textbox gains focus
    If Me.ProfessionalTitle_Dashboard.Text = "POSITION TITLE" Then
        Me.ProfessionalTitle_Dashboard.Text = ""
        Me.ProfessionalTitle_Dashboard.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.ProfessionalTitle_Dashboard.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub ProfessionalTitle_Dashboard_LostFocus()
    ' Restore placeholder text when the textbox loses focus and is empty
    If Len(Trim(Me.ProfessionalTitle_Dashboard.Text)) = 0 Then
        Me.ProfessionalTitle_Dashboard.Text = "POSITION TITLE"
        Me.ProfessionalTitle_Dashboard.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.ProfessionalTitle_Dashboard.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub ProfessionalTitle_Dashboard_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_Resume", "USLetter_Resume", "A4_CoverLetter", "US_CoverLetter", "A4_References", "USLetter_References")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C5").Value = Me.ProfessionalTitle_Dashboard.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub Phone_Dashboard_GotFocus()
    ' Clear placeholder text when the textbox gains focus
    If Me.Phone_Dashboard.Text = "(212) 555-1234" Then
        Me.Phone_Dashboard.Text = ""
        Me.Phone_Dashboard.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.Phone_Dashboard.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub Phone_Dashboard_LostFocus()
    ' Restore placeholder text when the textbox loses focus and is empty
    If Len(Trim(Me.Phone_Dashboard.Text)) = 0 Then
        Me.Phone_Dashboard.Text = "(212) 555-1234"
        Me.Phone_Dashboard.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.Phone_Dashboard.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub Phone_Dashboard_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_Resume", "USLetter_Resume", "A4_CoverLetter", "US_CoverLetter", "A4_References", "USLetter_References")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("J2").Value = Me.Phone_Dashboard.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub Email_Dashboard_GotFocus()
    ' When the user clicks into the text box, if it's still showing the placeholder, clear it.
    If Me.Email_Dashboard.Text = "youremail@mail.com" Then
        Me.Email_Dashboard.Text = ""
        Me.Email_Dashboard.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.Email_Dashboard.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub Email_Dashboard_LostFocus()
    ' When the text box loses focus and is empty, restore the placeholder text
    If Len(Trim(Me.Email_Dashboard.Text)) = 0 Then
        Me.Email_Dashboard.Text = "youremail@mail.com"
        Me.Email_Dashboard.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.Email_Dashboard.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub Email_Dashboard_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_Resume", "USLetter_Resume", "A4_CoverLetter", "US_CoverLetter", "A4_References", "USLetter_References")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("J3").Value = Me.Email_Dashboard.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub Location_Dashboard_GotFocus()
    ' Clear placeholder text when the textbox gains focus
    If Me.Location_Dashboard.Text = "New York, NY" Then
        Me.Location_Dashboard.Text = ""
        Me.Location_Dashboard.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.Location_Dashboard.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub Location_Dashboard_LostFocus()
    ' Restore placeholder text when the textbox loses focus and is empty
    If Len(Trim(Me.Location_Dashboard.Text)) = 0 Then
        Me.Location_Dashboard.Text = "New York, NY"
        Me.Location_Dashboard.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.Location_Dashboard.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub Location_Dashboard_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_Resume", "USLetter_Resume", "A4_CoverLetter", "US_CoverLetter", "A4_References", "USLetter_References")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("J4").Value = Me.Location_Dashboard.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub LinkedIn_Dashboard_GotFocus()
    ' Clear placeholder text when the textbox gains focus
    If Me.LinkedIn_Dashboard.Text = "linkedin.com/in/username" Then
        Me.LinkedIn_Dashboard.Text = ""
        Me.LinkedIn_Dashboard.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.LinkedIn_Dashboard.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub LinkedIn_Dashboard_LostFocus()
    ' Restore placeholder text when the textbox loses focus and is empty
    If Len(Trim(Me.LinkedIn_Dashboard.Text)) = 0 Then
        Me.LinkedIn_Dashboard.Text = "linkedin.com/in/username"
        Me.LinkedIn_Dashboard.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.LinkedIn_Dashboard.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub LinkedIn_Dashboard_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_Resume", "USLetter_Resume", "A4_CoverLetter", "US_CoverLetter", "A4_References", "USLetter_References")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("J5").Value = Me.LinkedIn_Dashboard.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub FullName_Dashboard_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "FullName_Dashboard", "Dashboard"
End Sub

Private Sub ProfessionalTitle_Dashboard_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "ProfessionalTitle_Dashboard", "Dashboard"
End Sub

Private Sub Phone_Dashboard_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "Phone_Dashboard", "Dashboard"
End Sub

Private Sub Email_Dashboard_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "Email_Dashboard", "Dashboard"
End Sub

Private Sub Location_Dashboard_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "Location_Dashboard", "Dashboard"
End Sub

Private Sub LinkedIn_Dashboard_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "LinkedIn_Dashboard", "Dashboard"
End Sub

Private Sub SpinButton1_Change()
    ' Only allow zoom change if startup zoom setting is completed
    If Not disableZoomChange Then
        ActiveWindow.Zoom = SpinButton1.Value
    End If
End Sub


