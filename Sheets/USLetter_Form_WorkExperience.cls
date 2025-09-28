VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet30"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

Private Sub CommandButton1_Click()
    Sheets("USLetter_Resume").Activate
End Sub

Private Sub UserForm_Initialize()
    ' Initialize TextBox_PositionTitle_1 with placeholder text
    Me.TextBox_PositionTitle_1.Text = "POSITION TITLE HERE"
    Me.TextBox_PositionTitle_1.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_PositionTitle_1.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Company_1 with placeholder text
    Me.TextBox_Company_1.Text = "Company"
    Me.TextBox_Company_1.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Company_1.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Location_1 with placeholder text
    Me.TextBox_Location_1.Text = "City, State"
    Me.TextBox_Location_1.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Location_1.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Year_1 with placeholder text
    Me.TextBox_Year_1.Text = "Year - Present"
    Me.TextBox_Year_1.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Year_1.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize the TextBox with placeholder text and initial appearance
    Me.TextBox_WorkExperience_1.Text = "Recruiters seek relevant job experience, volunteer roles, and internships that demonstrate your skills and commitment." & vbCrLf & _
                                       "Highlight your ability to apply your knowledge in practical settings, collaborate effectively with diverse teams, and take initiative." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Quantify Results: Whenever possible, use numbers to showcase your achievements (e.g., increased sales by 20%, managed a team of 15)." & vbCrLf & _
                                       "• Highlight Responsibilities: Clearly outline your key responsibilities and how they contributed to the success of the organization." & vbCrLf & _
                                       "• Demonstrate Growth: Include examples of how you've grown in your roles, such as taking on additional responsibilities or earning promotions." & vbCrLf & _
                                       "• Focus on Impact: Describe how your contributions made a positive impact on the company, team, or project." & vbCrLf & _
                                       "• Use Action Verbs: Start each bullet point with a strong action verb to convey your contributions clearly (e.g., led, developed, implemented)."

    Me.TextBox_WorkExperience_1.ForeColor = RGB(150, 150, 150) ' Placeholder text color
    Me.TextBox_WorkExperience_1.BackColor = RGB(240, 240, 240) ' Placeholder background color
    
    ' Initialize TextBox_PositionTitle_2 with placeholder text
    Me.TextBox_PositionTitle_2.Text = "POSITION TITLE HERE"
    Me.TextBox_PositionTitle_2.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_PositionTitle_2.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Company_2 with placeholder text
    Me.TextBox_Company_2.Text = "Company"
    Me.TextBox_Company_2.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Company_2.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Location_2 with placeholder text
    Me.TextBox_Location_2.Text = "City, State"
    Me.TextBox_Location_2.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Location_2.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Year_2 with placeholder text
    Me.TextBox_Year_2.Text = "Year - Year"
    Me.TextBox_Year_2.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Year_2.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize the TextBox with placeholder text and initial appearance
    Me.TextBox_WorkExperience_2.Text = "Recruiters value experience in various roles that highlight your versatility and ability to learn quickly." & vbCrLf & _
                                       "Focus on your ability to meet deadlines, work under pressure, and your accomplishments in delivering high-quality work." & vbCrLf & _
                                       "• Keywords: Include key words from the job description in your resume." & vbCrLf & _
                                       "• Showcase Versatility: Emphasize your ability to handle various tasks and adapt to different roles or environments." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Provide Context: Briefly explain the context of your achievements to help recruiters understand the significance of your contributions." & vbCrLf & _
                                       "• Tailor to Job Description: Align your work experience with the job description by emphasizing the skills and experiences most relevant to the position you're applying for." & vbCrLf & _
                                       "• Show Problem-Solving Skills: Highlight instances where you identified problems and implemented effective solutions, demonstrating your critical thinking and problem-solving abilities."
    
    Me.TextBox_WorkExperience_2.ForeColor = RGB(150, 150, 150) ' Placeholder text color
    Me.TextBox_WorkExperience_2.BackColor = RGB(240, 240, 240) ' Placeholder background color
End Sub

Private Sub TextBox_PositionTitle_1_GotFocus()
    ' When the user clicks into the text box, if it's still showing the placeholder, clear it.
    If Me.TextBox_PositionTitle_1.Text = "POSITION TITLE HERE" Then
        Me.TextBox_PositionTitle_1.Text = ""
        Me.TextBox_PositionTitle_1.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.TextBox_PositionTitle_1.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub TextBox_PositionTitle_1_LostFocus()
    ' When the text box loses focus and is empty, restore the placeholder text
    If Len(Trim(Me.TextBox_PositionTitle_1.Text)) = 0 Then
        Me.TextBox_PositionTitle_1.Text = "POSITION TITLE HERE"
        Me.TextBox_PositionTitle_1.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_PositionTitle_1.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_PositionTitle_1_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("F17").Value = Me.TextBox_PositionTitle_1.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Company_1_GotFocus()
    ' When the user clicks into the text box, if it's still showing the placeholder, clear it.
    If Me.TextBox_Company_1.Text = "Company" Then
        Me.TextBox_Company_1.Text = ""
        Me.TextBox_Company_1.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.TextBox_Company_1.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub TextBox_Company_1_LostFocus()
    ' When the text box loses focus and is empty, restore the placeholder text
    If Len(Trim(Me.TextBox_Company_1.Text)) = 0 Then
        Me.TextBox_Company_1.Text = "Company"
        Me.TextBox_Company_1.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Company_1.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Company_1_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("F18").Value = Me.TextBox_Company_1.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Location_1_GotFocus()
    ' When the user clicks into the text box, if it's still showing the placeholder, clear it.
    If Me.TextBox_Location_1.Text = "City, State" Then
        Me.TextBox_Location_1.Text = ""
        Me.TextBox_Location_1.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.TextBox_Location_1.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub TextBox_Location_1_LostFocus()
    ' When the text box loses focus and is empty, restore the placeholder text
    If Len(Trim(Me.TextBox_Location_1.Text)) = 0 Then
        Me.TextBox_Location_1.Text = "City, State"
        Me.TextBox_Location_1.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Location_1.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Location_1_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("J18").Value = Me.TextBox_Location_1.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Year_1_GotFocus()
    ' When the user clicks into the text box, if it's still showing the placeholder, clear it.
    If Me.TextBox_Year_1.Text = "Year - Present" Then
        Me.TextBox_Year_1.Text = ""
        Me.TextBox_Year_1.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.TextBox_Year_1.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub TextBox_Year_1_LostFocus()
    ' When the text box loses focus and is empty, restore the placeholder text
    If Len(Trim(Me.TextBox_Year_1.Text)) = 0 Then
        Me.TextBox_Year_1.Text = "Year - Present"
        Me.TextBox_Year_1.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Year_1.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Year_1_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("F19").Value = Me.TextBox_Year_1.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_WorkExperience_1_GotFocus()
    If Trim(Me.TextBox_WorkExperience_1.Text) = "Recruiters seek relevant job experience, volunteer roles, and internships that demonstrate your skills and commitment." & vbCrLf & _
                                       "Highlight your ability to apply your knowledge in practical settings, collaborate effectively with diverse teams, and take initiative." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Quantify Results: Whenever possible, use numbers to showcase your achievements (e.g., increased sales by 20%, managed a team of 15)." & vbCrLf & _
                                       "• Highlight Responsibilities: Clearly outline your key responsibilities and how they contributed to the success of the organization." & vbCrLf & _
                                       "• Demonstrate Growth: Include examples of how you've grown in your roles, such as taking on additional responsibilities or earning promotions." & vbCrLf & _
                                       "• Focus on Impact: Describe how your contributions made a positive impact on the company, team, or project." & vbCrLf & _
                                       "• Use Action Verbs: Start each bullet point with a strong action verb to convey your contributions clearly (e.g., led, developed, implemented)." Then
        Me.TextBox_WorkExperience_1.Text = ""  ' Clear the placeholder text
        Me.TextBox_WorkExperience_1.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_WorkExperience_1.BackColor = RGB(255, 255, 255) ' Set background to white
        Me.TextBox_WorkExperience_1.Text = "• " ' Add a bullet point when user starts typing
    End If
End Sub

' When TextBox loses focus, restore placeholder text if it's empty
Private Sub TextBox_WorkExperience_1_LostFocus()
    If Len(Trim(Me.TextBox_WorkExperience_1.Text)) = 0 Then
        Me.TextBox_WorkExperience_1.Text = "Recruiters seek relevant job experience, volunteer roles, and internships that demonstrate your skills and commitment." & vbCrLf & _
                                       "Highlight your ability to apply your knowledge in practical settings, collaborate effectively with diverse teams, and take initiative." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Quantify Results: Whenever possible, use numbers to showcase your achievements (e.g., increased sales by 20%, managed a team of 15)." & vbCrLf & _
                                       "• Highlight Responsibilities: Clearly outline your key responsibilities and how they contributed to the success of the organization." & vbCrLf & _
                                       "• Demonstrate Growth: Include examples of how you've grown in your roles, such as taking on additional responsibilities or earning promotions." & vbCrLf & _
                                       "• Focus on Impact: Describe how your contributions made a positive impact on the company, team, or project." & vbCrLf & _
                                       "• Use Action Verbs: Start each bullet point with a strong action verb to convey your contributions clearly (e.g., led, developed, implemented)."
        Me.TextBox_WorkExperience_1.ForeColor = RGB(150, 150, 150) ' Placeholder color
        Me.TextBox_WorkExperience_1.BackColor = RGB(240, 240, 240) ' Placeholder background color
    End If
End Sub

' Handle bullet points and character limit when pressing Enter
Private Sub TextBox_WorkExperience_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Dim bullet As String
    bullet = "• " ' Bullet point character
    Dim currentText As String
    currentText = Me.TextBox_WorkExperience_1.Text

    ' Check if Enter key is pressed and enforce the character limit
    If KeyCode = vbKeyReturn Then
        ' Ensure the textbox has less than 1040 characters
        If Len(currentText) + Len(bullet) <= 1040 Then
            ' Check if the placeholder is still present
            If Trim(currentText) <> "Recruiters seek relevant job experience, volunteer roles, and internships that demonstrate your skills and commitment." & vbCrLf & _
                                       "Highlight your ability to apply your knowledge in practical settings, collaborate effectively with diverse teams, and take initiative." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Quantify Results: Whenever possible, use numbers to showcase your achievements (e.g., increased sales by 20%, managed a team of 15)." & vbCrLf & _
                                       "• Highlight Responsibilities: Clearly outline your key responsibilities and how they contributed to the success of the organization." & vbCrLf & _
                                       "• Demonstrate Growth: Include examples of how you've grown in your roles, such as taking on additional responsibilities or earning promotions." & vbCrLf & _
                                       "• Focus on Impact: Describe how your contributions made a positive impact on the company, team, or project." & vbCrLf & _
                                       "• Use Action Verbs: Start each bullet point with a strong action verb to convey your contributions clearly (e.g., led, developed, implemented)." Then
                ' Insert a bullet point at the current position
                Me.TextBox_WorkExperience_1.Text = currentText & vbCrLf & bullet
                Me.TextBox_WorkExperience_1.SelStart = Len(Me.TextBox_WorkExperience_1.Text) ' Move the cursor to the end
            End If
        Else
            MsgBox "Character limit of 1040 has been reached.", vbExclamation
        End If
        KeyCode = 0 ' Prevent the default Enter behavior
    End If
End Sub

' Automatically transfer TextBox content to F21 on USLetter_Resume tab
Private Sub TextBox_WorkExperience_1_Change()
    ' Transfer the TextBox content to F21 on USLetter_Resume sheet automatically
    Sheets("USLetter_Resume").Range("F21").Value = Me.TextBox_WorkExperience_1.Text
End Sub

Private Sub TextBox_PositionTitle_2_GotFocus()
    ' When the user clicks into the text box, if it's still showing the placeholder, clear it.
    If Me.TextBox_PositionTitle_2.Text = "POSITION TITLE HERE" Then
        Me.TextBox_PositionTitle_2.Text = ""
        Me.TextBox_PositionTitle_2.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.TextBox_PositionTitle_2.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub TextBox_PositionTitle_2_LostFocus()
    ' When the text box loses focus and is empty, restore the placeholder text
    If Len(Trim(Me.TextBox_PositionTitle_2.Text)) = 0 Then
        Me.TextBox_PositionTitle_2.Text = "POSITION TITLE HERE"
        Me.TextBox_PositionTitle_2.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_PositionTitle_2.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_PositionTitle_2_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("F37").Value = Me.TextBox_PositionTitle_2.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Company_2_GotFocus()
    ' When the user clicks into the text box, if it's still showing the placeholder, clear it.
    If Me.TextBox_Company_2.Text = "Company" Then
        Me.TextBox_Company_2.Text = ""
        Me.TextBox_Company_2.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.TextBox_Company_2.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub TextBox_Company_2_LostFocus()
    ' When the text box loses focus and is empty, restore the placeholder text
    If Len(Trim(Me.TextBox_Company_2.Text)) = 0 Then
        Me.TextBox_Company_2.Text = "Company"
        Me.TextBox_Company_2.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Company_2.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Company_2_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("F38").Value = Me.TextBox_Company_2.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Location_2_GotFocus()
    ' When the user clicks into the text box, if it's still showing the placeholder, clear it.
    If Me.TextBox_Location_2.Text = "City, State" Then
        Me.TextBox_Location_2.Text = ""
        Me.TextBox_Location_2.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.TextBox_Location_2.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub TextBox_Location_2_LostFocus()
    ' When the text box loses focus and is empty, restore the placeholder text
    If Len(Trim(Me.TextBox_Location_2.Text)) = 0 Then
        Me.TextBox_Location_2.Text = "City, State"
        Me.TextBox_Location_2.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Location_2.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Location_2_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("J38").Value = Me.TextBox_Location_2.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Year_2_GotFocus()
    ' When the user clicks into the text box, if it's still showing the placeholder, clear it.
    If Me.TextBox_Year_2.Text = "Year - Year" Then
        Me.TextBox_Year_2.Text = ""
        Me.TextBox_Year_2.ForeColor = RGB(0, 0, 0) ' Set color to black for user input
        Me.TextBox_Year_2.BackColor = RGB(255, 255, 255) ' Set white background for input
    End If
End Sub

Private Sub TextBox_Year_2_LostFocus()
    ' When the text box loses focus and is empty, restore the placeholder text
    If Len(Trim(Me.TextBox_Year_2.Text)) = 0 Then
        Me.TextBox_Year_2.Text = "Year - Year"
        Me.TextBox_Year_2.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Year_2.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Year_2_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("USLetter_Resume")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("F39").Value = Me.TextBox_Year_2.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_WorkExperience_2_GotFocus()
    If Trim(Me.TextBox_WorkExperience_2.Text) = "Recruiters value experience in various roles that highlight your versatility and ability to learn quickly." & vbCrLf & _
                                       "Focus on your ability to meet deadlines, work under pressure, and your accomplishments in delivering high-quality work." & vbCrLf & _
                                       "• Keywords: Include key words from the job description in your resume." & vbCrLf & _
                                       "• Showcase Versatility: Emphasize your ability to handle various tasks and adapt to different roles or environments." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Provide Context: Briefly explain the context of your achievements to help recruiters understand the significance of your contributions." & vbCrLf & _
                                       "• Tailor to Job Description: Align your work experience with the job description by emphasizing the skills and experiences most relevant to the position you're applying for." & vbCrLf & _
                                       "• Show Problem-Solving Skills: Highlight instances where you identified problems and implemented effective solutions, demonstrating your critical thinking and problem-solving abilities." Then
        Me.TextBox_WorkExperience_2.Text = ""  ' Clear the placeholder text
        Me.TextBox_WorkExperience_2.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_WorkExperience_2.BackColor = RGB(255, 255, 255) ' Set background to white
        Me.TextBox_WorkExperience_2.Text = "• " ' Add a bullet point when user starts typing
    End If
End Sub

' When TextBox loses focus, restore placeholder text if it's empty
Private Sub TextBox_WorkExperience_2_LostFocus()
    If Len(Trim(Me.TextBox_WorkExperience_2.Text)) = 0 Then
        Me.TextBox_WorkExperience_2.Text = "Recruiters value experience in various roles that highlight your versatility and ability to learn quickly." & vbCrLf & _
                                       "Focus on your ability to meet deadlines, work under pressure, and your accomplishments in delivering high-quality work." & vbCrLf & _
                                       "• Keywords: Include key words from the job description in your resume." & vbCrLf & _
                                       "• Showcase Versatility: Emphasize your ability to handle various tasks and adapt to different roles or environments." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Provide Context: Briefly explain the context of your achievements to help recruiters understand the significance of your contributions." & vbCrLf & _
                                       "• Tailor to Job Description: Align your work experience with the job description by emphasizing the skills and experiences most relevant to the position you're applying for." & vbCrLf & _
                                       "• Show Problem-Solving Skills: Highlight instances where you identified problems and implemented effective solutions, demonstrating your critical thinking and problem-solving abilities."
        Me.TextBox_WorkExperience_2.ForeColor = RGB(150, 150, 150) ' Placeholder color
        Me.TextBox_WorkExperience_2.BackColor = RGB(240, 240, 240) ' Placeholder background color
    End If
End Sub

' Handle bullet points and character limit when pressing Enter
Private Sub TextBox_WorkExperience_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Dim bullet As String
    bullet = "• " ' Bullet point character
    Dim currentText As String
    currentText = Me.TextBox_WorkExperience_2.Text

    ' Check if Enter key is pressed and enforce the character limit
    If KeyCode = vbKeyReturn Then
        ' Ensure the textbox has less than 1040 characters
        If Len(currentText) + Len(bullet) <= 1040 Then
            ' Check if the placeholder is still present
            If Trim(currentText) <> "Recruiters value experience in various roles that highlight your versatility and ability to learn quickly." & vbCrLf & _
                                       "Focus on your ability to meet deadlines, work under pressure, and your accomplishments in delivering high-quality work." & vbCrLf & _
                                       "• Keywords: Include key words from the job description in your resume." & vbCrLf & _
                                       "• Showcase Versatility: Emphasize your ability to handle various tasks and adapt to different roles or environments." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Provide Context: Briefly explain the context of your achievements to help recruiters understand the significance of your contributions." & vbCrLf & _
                                       "• Tailor to Job Description: Align your work experience with the job description by emphasizing the skills and experiences most relevant to the position you're applying for." & vbCrLf & _
                                       "• Show Problem-Solving Skills: Highlight instances where you identified problems and implemented effective solutions, demonstrating your critical thinking and problem-solving abilities." Then
                ' Insert a bullet point at the current position
                Me.TextBox_WorkExperience_2.Text = currentText & vbCrLf & bullet
                Me.TextBox_WorkExperience_2.SelStart = Len(Me.TextBox_WorkExperience_2.Text) ' Move the cursor to the end
            End If
        Else
            MsgBox "Character limit of 1040 has been reached.", vbExclamation
        End If
        KeyCode = 0 ' Prevent the default Enter behavior
    End If
End Sub

' Automatically transfer TextBox content to F41 on USLetter_Resume tab
Private Sub TextBox_WorkExperience_2_Change()
    ' Transfer the TextBox content to F41 on USLetter_Resume sheet automatically
    Sheets("USLetter_Resume").Range("F41").Value = Me.TextBox_WorkExperience_2.Text
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)

End Sub

' Tab Key Events
Private Sub TextBox_PositionTitle_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_PositionTitle_1", "USLetter_Form_WorkExperience"
End Sub

Private Sub TextBox_Company_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Company_1", "USLetter_Form_WorkExperience"
End Sub

Private Sub TextBox_Location_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Location_1", "USLetter_Form_WorkExperience"
End Sub

Private Sub TextBox_Year_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Year_1", "USLetter_Form_WorkExperience"
End Sub

Private Sub Text_Box_WorkExperience_1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
HandleKeyDown KeyCode, Shift, "TextBox_WorkExperience_1", "USLetter_Form_WorkExperience"
End Sub

Private Sub TextBox_PositionTitle_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_PositionTitle_2", "USLetter_Form_WorkExperience"
End Sub

Private Sub TextBox_Company_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Company_2", "USLetter_Form_WorkExperience"
End Sub

Private Sub TextBox_Location_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Location_2", "USLetter_Form_WorkExperience"
End Sub

Private Sub TextBox_Year_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Year_2", "USLetter_Form_WorkExperience"
End Sub

Private Sub Text_Box_WorkExperience_2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
HandleKeyDown KeyCode, Shift, "TextBox_WorkExperience_2", "USLetter_Form_WorkExperience"
End Sub

Private Sub SpinButton1_Change()
    ' Only allow zoom change if startup zoom setting is completed
    If Not disableZoomChange Then
        ActiveWindow.Zoom = SpinButton1.Value
    End If
End Sub


