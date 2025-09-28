VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet21"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub CommandButton1_Click()
    Sheets("USLetter_Form_Skills").Activate
End Sub

Private Sub UserForm_Initialize()
    ' Initialize TextBox_ProfessionalSummary with placeholder text
    Me.TextBox_ProfessionalSummary.Text = "Use this section to make a strong first impression by summarizing your key skills, experiences, and career highlights. Focus on what makes you an exceptional candidate for a wide range of roles, showcasing your versatility and ability to adapt to different industries. Highlight your core competencies and notable achievements to capture the reader's attention and set the tone for the rest of your resume."
    Me.TextBox_ProfessionalSummary.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_ProfessionalSummary.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Cert_1 with placeholder text
    Me.TextBox_Cert_1.Text = "Degree / Diploma / Certificate"
    Me.TextBox_Cert_1.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Cert_1.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Major_1 with placeholder text
    Me.TextBox_Major_1.Text = "Major"
    Me.TextBox_Major_1.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Major_1.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_College_1 with placeholder text
    Me.TextBox_College_1.Text = "College, University"
    Me.TextBox_College_1.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_College_1.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Year_Year_1 with placeholder text
    Me.TextBox_Year_Year_1.Text = "Year - Year"
    Me.TextBox_Year_Year_1.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Year_Year_1.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Cert_2 with placeholder text
    Me.TextBox_Cert_2.Text = "Degree / Diploma / Certificate"
    Me.TextBox_Cert_2.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Cert_2.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Major_2 with placeholder text
    Me.TextBox_Major_2.Text = "Major"
    Me.TextBox_Major_2.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Major_2.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_College_2 with placeholder text
    Me.TextBox_College_2.Text = "College, University"
    Me.TextBox_College_2.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_College_2.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Year_Year_2 with placeholder text
    Me.TextBox_Year_Year_2.Text = "Year - Year"
    Me.TextBox_Year_Year_2.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Year_Year_2.BackColor = RGB(240, 240, 240) ' Light background color
End Sub

Private Sub TextBox_ProfessionalSummary_GotFocus()
    ' Check if the placeholder text is present and remove it when the user clicks into the textbox
    If Me.TextBox_ProfessionalSummary.Text = "Use this section to make a strong first impression by summarizing your key skills, experiences, and career highlights. Focus on what makes you an exceptional candidate for a wide range of roles, showcasing your versatility and ability to adapt to different industries. Highlight your core competencies and notable achievements to capture the reader's attention and set the tone for the rest of your resume." Then
        Me.TextBox_ProfessionalSummary.Text = ""  ' Clear the placeholder text
        Me.TextBox_ProfessionalSummary.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_ProfessionalSummary.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_ProfessionalSummary_LostFocus()
    ' If the user leaves the textbox empty, revert to placeholder
    If Len(Trim(Me.TextBox_ProfessionalSummary.Text)) = 0 Then
        Me.TextBox_ProfessionalSummary.Text = "Use this section to make a strong first impression by summarizing your key skills, experiences, and career highlights. Focus on what makes you an exceptional candidate for a wide range of roles, showcasing your versatility and ability to adapt to different industries. Highlight your core competencies and notable achievements to capture the reader's attention and set the tone for the rest of your resume."
        Me.TextBox_ProfessionalSummary.ForeColor = RGB(150, 150, 150) ' Placeholder text color
        Me.TextBox_ProfessionalSummary.BackColor = RGB(240, 240, 240) ' Placeholder background color
    End If
End Sub

Private Sub TextBox_ProfessionalSummary_Change()
    Dim summaryText As String
    Dim placeholderText As String
    Dim maxLength As Long

    ' Define placeholder and max length
    placeholderText = "Use this section to make a strong first impression by summarizing your key skills, experiences, and career highlights. Focus on what makes you an exceptional candidate for a wide range of roles, showcasing your versatility and ability to adapt to different industries. Highlight your core competencies and notable achievements to capture the reader's attention and set the tone for the rest of your resume. "
    maxLength = 650 ' Set character limit

    ' Get the current text and trim any spaces
    summaryText = Trim(Me.TextBox_ProfessionalSummary.Text)

    ' If the user types something, stop placeholder from coming back
    If Len(summaryText) > 0 And summaryText <> placeholderText Then
        ' Restrict text length to maxLength
        If Len(summaryText) > maxLength Then
            summaryText = Left(summaryText, maxLength)
            Me.TextBox_ProfessionalSummary.Text = summaryText
            Me.TextBox_ProfessionalSummary.SelStart = maxLength ' Keep cursor at the end
        End If

        ' Normal text, user typed something
        Me.TextBox_ProfessionalSummary.ForeColor = RGB(0, 0, 0) ' Black text
        Me.TextBox_ProfessionalSummary.BackColor = RGB(255, 255, 255) ' White background
        
        ' Update the corresponding cell on "USLetter_Resume" with the entered text
        Worksheets("USLetter_Resume").Range("C9:J13").Value = summaryText
    End If
End Sub

Private Sub TextBox_Cert_1_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C17").Value = Me.TextBox_Cert_1.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Cert_1_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_Cert_1.Text = "Degree / Diploma / Certificate" Then
        Me.TextBox_Cert_1.Text = ""
        Me.TextBox_Cert_1.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_Cert_1.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_Cert_1_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_Cert_1.Text)) = 0 Then
        Me.TextBox_Cert_1.Text = "Degree / Diploma / Certificate" ' Placeholder text
        Me.TextBox_Cert_1.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Cert_1.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub
    
Private Sub TextBox_Major_1_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C18").Value = Me.TextBox_Major_1.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Major_1_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_Major_1.Text = "Major" Then
        Me.TextBox_Major_1.Text = ""
        Me.TextBox_Major_1.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_Major_1.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_Major_1_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_Major_1.Text)) = 0 Then
        Me.TextBox_Major_1.Text = "Major" ' Placeholder text
        Me.TextBox_Major_1.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Major_1.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_College_1_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C19").Value = Me.TextBox_College_1.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_College_1_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_College_1.Text = "College, University" Then
        Me.TextBox_College_1.Text = ""
        Me.TextBox_College_1.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_College_1.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_College_1_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_College_1.Text)) = 0 Then
        Me.TextBox_College_1.Text = "College, University" ' Placeholder text
        Me.TextBox_College_1.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_College_1.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Year_Year_1_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C20").Value = Me.TextBox_Year_Year_1.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Year_Year_1_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_Year_Year_1.Text = "Year - Year" Then
        Me.TextBox_Year_Year_1.Text = ""
        Me.TextBox_Year_Year_1.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_Year_Year_1.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_Year_Year_1_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_Year_Year_1.Text)) = 0 Then
        Me.TextBox_Year_Year_1.Text = "Year - Year" ' Placeholder text
        Me.TextBox_Year_Year_1.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Year_Year_1.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Cert_2_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C22").Value = Me.TextBox_Cert_2.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Cert_2_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_Cert_2.Text = "Degree / Diploma / Certificate" Then
        Me.TextBox_Cert_2.Text = ""
        Me.TextBox_Cert_2.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_Cert_2.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_Cert_2_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_Cert_2.Text)) = 0 Then
        Me.TextBox_Cert_2.Text = "Degree / Diploma / Certificate" ' Placeholder text
        Me.TextBox_Cert_2.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Cert_2.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Major_2_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C23").Value = Me.TextBox_Major_2.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Major_2_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_Major_2.Text = "Major" Then
        Me.TextBox_Major_2.Text = ""
        Me.TextBox_Major_2.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_Major_2.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_Major_2_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_Major_2.Text)) = 0 Then
        Me.TextBox_Major_2.Text = "Major" ' Placeholder text
        Me.TextBox_Major_2.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Major_2.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_College_2_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C24").Value = Me.TextBox_College_2.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_College_2_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_College_2.Text = "College, University" Then
        Me.TextBox_College_2.Text = ""
        Me.TextBox_College_2.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_College_2.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_College_2_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_College_2.Text)) = 0 Then
        Me.TextBox_College_2.Text = "College, University" ' Placeholder text
        Me.TextBox_College_2.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_College_2.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Year_Year_2_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C25").Value = Me.TextBox_Year_Year_2.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Year_Year_2_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_Year_Year_2.Text = "Year - Year" Then
        Me.TextBox_Year_Year_2.Text = ""
        Me.TextBox_Year_Year_2.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_Year_Year_2.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_Year_Year_2_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_Year_Year_2.Text)) = 0 Then
        Me.TextBox_Year_Year_2.Text = "Year - Year" ' Placeholder text
        Me.TextBox_Year_Year_2.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Year_Year_2.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

' Tab Key Events
Private Sub TextBox_ProfessionalSummary_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_ProfessionalSummary", "USLetter_Form_ProfessionalInfo"
End Sub

Private Sub TextBox_Cert_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Cert_1", "USLetter_Form_ProfessionalInfo"
End Sub

Private Sub TextBox_Major_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Major_1", "USLetter_Form_ProfessionalInfo"
End Sub

Private Sub TextBox_College_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_College_1", "USLetter_Form_ProfessionalInfo"
End Sub

Private Sub TextBox_Year_Year_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Year_Year_1", "USLetter_Form_ProfessionalInfo"
End Sub

Private Sub TextBox_Cert_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Cert_2", "USLetter_Form_ProfessionalInfo"
End Sub

Private Sub TextBox_Major_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Major_2", "USLetter_Form_ProfessionalInfo"
End Sub

Private Sub TextBox_College_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_College_2", "USLetter_Form_ProfessionalInfo"
End Sub

Private Sub TextBox_Year_Year_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Year_Year_2", "USLetter_Form_ProfessionalInfo"
End Sub

Private Sub SpinButton1_Change()
    ' Only allow zoom change if startup zoom setting is completed
    If Not disableZoomChange Then
        ActiveWindow.Zoom = SpinButton1.Value
    End If
End Sub

