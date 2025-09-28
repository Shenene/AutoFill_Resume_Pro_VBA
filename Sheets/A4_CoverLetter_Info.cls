VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet22"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub CommandButton1_Click()
    Sheets("A4_CoverLetter").Activate
End Sub

Private Sub UserForm_Initialize()
   ' Initialize the TextBox with placeholder text and initial appearance
    Me.TextBox_BodyText.Text = "Introduction: Introduce yourself with your name and a brief professional background. State the position you're applying for, where you found the job listing, and why you're interested in this position and the company." & vbCrLf & _
                                       "Highlight your ability to apply your knowledge in practical settings, collaborate effectively with diverse teams, and take initiative." & vbCrLf & _
                                       "Highlight Qualifications and Experience: Summarize your relevant qualifications, including education and certifications. Highlight your professional experience with roles and achievements that align with the job description, providing specific examples." & vbCrLf & _
                                       "Show Enthusiasm and Fit: Express your enthusiasm for the job and the company. Mention specific aspects of the company that appeal to you and explain how the opportunity fits with your career goals. Highlight your strengths and how they align with the company's needs." & vbCrLf & _
                                       "Conclusion and Call to Action: Thank the hiring manager for their time and consideration. Invite them to review your resume for more details and encourage them to contact you to schedule an interview. Mention your eagerness to discuss how you can contribute to the company's success. " & vbCrLf & _
                                       "Editing and Proofreading: Thoroughly edit and proofread your cover letter to ensure there are no errors. Ensure the letter is clear, concise, and tailored to the specific job and company." & vbCrLf & _
                                       "Yours sincerely,"
    Me.TextBox_BodyText.ForeColor = RGB(150, 150, 150) ' Placeholder text color
    Me.TextBox_BodyText.BackColor = RGB(240, 240, 240) ' Placeholder background color
    
    ' Initialize TextBox_Date with placeholder text
    Me.TextBox_Date.Text = "Date"
    Me.TextBox_Date.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Date.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_HiringManagerName with placeholder text
    Me.TextBox_HiringManagerName.Text = "John Smith"
    Me.TextBox_HiringManagerName.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_HiringManagerName.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_CompanyName with placeholder text
    Me.TextBox_CompanyName.Text = "XYZ Solutions, Inc."
    Me.TextBox_CompanyName.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_CompanyName.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_CompanyAddress with placeholder text
    Me.TextBox_CompanyAddress.Text = "1234 Madison Avenue"
    Me.TextBox_CompanyAddress.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_CompanyAddress.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_City with placeholder text
    Me.TextBox_City.Text = "New York, NY 10110"
    Me.TextBox_City.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_City.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_HiringManager_Last_Name with placeholder text
    Me.TextBox_HiringManager_Last_Name.Text = "Dear Mr. Smith,"
    Me.TextBox_HiringManager_Last_Name.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_HiringManager_Last_Name.BackColor = RGB(240, 240, 240) ' Light background color
    
    ' Initialize TextBox_Your_FullName with placeholder text
    Me.TextBox_Your_FullName.Text = "Aiden Walsh"
    Me.TextBox_Your_FullName.ForeColor = RGB(150, 150, 150) ' Placeholder color
    Me.TextBox_Your_FullName.BackColor = RGB(240, 240, 240) ' Light background color
End Sub

Private Sub TextBox_BodyText_GotFocus()
    ' Check if the placeholder text is present and remove it when the user clicks into the textbox
    If Me.TextBox_BodyText.Text = "Introduction: Introduce yourself with your name and a brief professional background. State the position you're applying for, where you found the job listing, and why you're interested in this position and the company." & vbCrLf & _
                                       "Highlight your ability to apply your knowledge in practical settings, collaborate effectively with diverse teams, and take initiative." & vbCrLf & _
                                       "Highlight Qualifications and Experience: Summarize your relevant qualifications, including education and certifications. Highlight your professional experience with roles and achievements that align with the job description, providing specific examples." & vbCrLf & _
                                       "Show Enthusiasm and Fit: Express your enthusiasm for the job and the company. Mention specific aspects of the company that appeal to you and explain how the opportunity fits with your career goals. Highlight your strengths and how they align with the company's needs." & vbCrLf & _
                                       "Conclusion and Call to Action: Thank the hiring manager for their time and consideration. Invite them to review your resume for more details and encourage them to contact you to schedule an interview. Mention your eagerness to discuss how you can contribute to the company's success. " & vbCrLf & _
                                       "Editing and Proofreading: Thoroughly edit and proofread your cover letter to ensure there are no errors. Ensure the letter is clear, concise, and tailored to the specific job and company." & vbCrLf & _
                                       "Yours sincerely," Then
        Me.TextBox_BodyText.Text = ""  ' Clear the placeholder text
        Me.TextBox_BodyText.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_BodyText.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_BodyText_LostFocus()
    ' If the user leaves the textbox empty, revert to placeholder
    If Len(Trim(Me.TextBox_BodyText.Text)) = 0 Then
    Me.TextBox_BodyText.Text = "Introduction: Introduce yourself with your name and a brief professional background. State the position you're applying for, where you found the job listing, and why you're interested in this position and the company." & vbCrLf & _
                                       "Highlight your ability to apply your knowledge in practical settings, collaborate effectively with diverse teams, and take initiative." & vbCrLf & _
                                       "Highlight Qualifications and Experience: Summarize your relevant qualifications, including education and certifications. Highlight your professional experience with roles and achievements that align with the job description, providing specific examples." & vbCrLf & _
                                       "Show Enthusiasm and Fit: Express your enthusiasm for the job and the company. Mention specific aspects of the company that appeal to you and explain how the opportunity fits with your career goals. Highlight your strengths and how they align with the company's needs." & vbCrLf & _
                                       "Conclusion and Call to Action: Thank the hiring manager for their time and consideration. Invite them to review your resume for more details and encourage them to contact you to schedule an interview. Mention your eagerness to discuss how you can contribute to the company's success. " & vbCrLf & _
                                       "Editing and Proofreading: Thoroughly edit and proofread your cover letter to ensure there are no errors. Ensure the letter is clear, concise, and tailored to the specific job and company." & vbCrLf & _
                                       "Yours sincerely,"
        Me.TextBox_BodyText.ForeColor = RGB(150, 150, 150) ' Placeholder text color
        Me.TextBox_BodyText.BackColor = RGB(240, 240, 240) ' Placeholder background color
    End If
End Sub

Private Sub TextBox_BodyText_Change()
    Dim summaryText As String
    Dim maxLength As Long
    maxLength = 1768 ' Set the maximum length

    ' Ensure the TextBox doesn't exceed the maxLength
    If Len(Me.TextBox_BodyText.Text) > maxLength Then
        Me.TextBox_BodyText.Text = Left(Me.TextBox_BodyText.Text, maxLength) ' Trim text to fit maxLength
    End If

    ' Update the summaryText with the content from TextBox_BodyText
    summaryText = Me.TextBox_BodyText.Text
    
    ' Transfer the text to the specified worksheet cell (C20)
    Worksheets("A4_CoverLetter").Range("C20").Value = summaryText
End Sub

Private Sub TextBox_BodyText_AfterUpdate()
    Dim summaryText As String
    Dim maxLength As Long
    maxLength = 1768 ' Set the maximum length

    ' Ensure the TextBox doesn't exceed the maxLength
    If Len(Me.TextBox_BodyText.Text) > maxLength Then
        Me.TextBox_BodyText.Text = Left(Me.TextBox_BodyText.Text, maxLength) ' Trim text to fit maxLength
    End If

    ' Update the summaryText with the content from TextBox_BodyText
    summaryText = Me.TextBox_BodyText.Text
    
    ' Transfer the text to the specified worksheet cell (C20)
    Worksheets("A4_CoverLetter").Range("C20").Value = summaryText
End Sub

Private Sub TextBox_Date_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_CoverLetter")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C9").Value = Me.TextBox_Date.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Date_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_Date.Text = "Date" Then
        Me.TextBox_Date.Text = ""
        Me.TextBox_Date.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_Date.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_Date_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_Date.Text)) = 0 Then
        Me.TextBox_Date.Text = "Date" ' Placeholder text
        Me.TextBox_Date.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Date.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub
    
Private Sub TextBox_HiringManagerName_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_CoverLetter")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C11").Value = Me.TextBox_HiringManagerName.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_HiringManagerName_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_HiringManagerName.Text = "John Smith" Then
        Me.TextBox_HiringManagerName.Text = ""
        Me.TextBox_HiringManagerName.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_HiringManagerName.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_HiringManagerName_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_HiringManagerName.Text)) = 0 Then
        Me.TextBox_HiringManagerName.Text = "John Smith" ' Placeholder text
        Me.TextBox_HiringManagerName.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_HiringManagerName.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_CompanyName_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_CoverLetter")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C12").Value = Me.TextBox_CompanyName.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_CompanyName_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_CompanyName.Text = "XYZ Solutions, Inc." Then
        Me.TextBox_CompanyName.Text = ""
        Me.TextBox_CompanyName.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_CompanyName.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_CompanyName_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_CompanyName.Text)) = 0 Then
        Me.TextBox_CompanyName.Text = "XYZ Solutions, Inc." ' Placeholder text
        Me.TextBox_CompanyName.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_CompanyName.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_CompanyAddress_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_CoverLetter")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C13").Value = Me.TextBox_CompanyAddress.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_CompanyAddress_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_CompanyAddress.Text = "1234 Madison Avenue" Then
        Me.TextBox_CompanyAddress.Text = ""
        Me.TextBox_CompanyAddress.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_CompanyAddress.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_CompanyAddress_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_CompanyAddress.Text)) = 0 Then
        Me.TextBox_CompanyAddress.Text = "1234 Madison Avenue" ' Placeholder text
        Me.TextBox_CompanyAddress.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_CompanyAddress.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_City_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_CoverLetter")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C14").Value = Me.TextBox_City.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_City_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_City.Text = "New York, NY 10110" Then
        Me.TextBox_City.Text = ""
        Me.TextBox_City.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_City.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_City_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_City.Text)) = 0 Then
        Me.TextBox_City.Text = "New York, NY 10110" ' Placeholder text
        Me.TextBox_City.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_City.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_HiringManager_Last_Name_Change()
    ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_CoverLetter")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C18").Value = Me.TextBox_HiringManager_Last_Name.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_HiringManager_Last_Name_GotFocus()
    ' Automatically add "Dear" when the user starts typing, and place the cursor between "Dear" and the comma
    If Me.TextBox_HiringManager_Last_Name.Text = "Dear Mr. Smith," Then
        Me.TextBox_HiringManager_Last_Name.Text = "Dear ,"
        Me.TextBox_HiringManager_Last_Name.SelStart = Len("Dear ") ' Move the cursor to the correct position
        Me.TextBox_HiringManager_Last_Name.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_HiringManager_Last_Name.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_HiringManager_Last_Name_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_HiringManager_Last_Name.Text)) = 0 Then
        Me.TextBox_HiringManager_Last_Name.Text = "Dear Mr. Smith," ' Placeholder text
        Me.TextBox_HiringManager_Last_Name.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_HiringManager_Last_Name.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

Private Sub TextBox_Your_FullName_Change()
 ' Update the corresponding cell in the specified sheets
    Dim sheetNames As Variant
    Dim ws As Worksheet
    sheetNames = Array("A4_CoverLetter")
    
    ' Loop through all sheets and update the cell where needed
    For Each ws In ThisWorkbook.Worksheets
        If Not IsError(Application.Match(ws.Name, sheetNames, 0)) Then
            ws.Range("C44").Value = Me.TextBox_Your_FullName.Text ' Update the corresponding cell in each sheet
        End If
    Next ws
End Sub

Private Sub TextBox_Your_FullName_GotFocus()
    ' Clear placeholder text when the text box gets focus
    If Me.TextBox_Your_FullName.Text = "Aiden Walsh" Then
        Me.TextBox_Your_FullName.Text = ""
        Me.TextBox_Your_FullName.ForeColor = RGB(0, 0, 0) ' Set text color to black
        Me.TextBox_Your_FullName.BackColor = RGB(255, 255, 255) ' Set background to white
    End If
End Sub

Private Sub TextBox_Your_FullName_LostFocus()
    ' Restore placeholder text if the text box is empty when focus is lost
    If Len(Trim(Me.TextBox_Your_FullName.Text)) = 0 Then
        Me.TextBox_Your_FullName.Text = "Aiden Walsh" ' Placeholder text
        Me.TextBox_Your_FullName.ForeColor = RGB(150, 150, 150) ' Set color to light gray
        Me.TextBox_Your_FullName.BackColor = RGB(240, 240, 240) ' Set light gray background
    End If
End Sub

' Tab Key Events
Private Sub TextBox_Date_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Date", "A4_CoverLetter_Info"
End Sub

Private Sub TextBox_HiringManagerName_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_HiringManagerName", "A4_CoverLetter_Info"
End Sub

Private Sub TextBox_CompanyName_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_CompanyName", "A4_CoverLetter_Info"
End Sub

Private Sub TextBox_CompanyAddress_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_CompanyAddress", "A4_CoverLetter_Info"
End Sub

Private Sub TextBox_City_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_City", "A4_CoverLetter_Info"
End Sub

Private Sub TextBox_HiringManager_Last_Name_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_HiringManager_Last_Name", "A4_CoverLetter_Info"
End Sub

Private Sub TextBox_BodyText_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_BodyText", "A4_CoverLetter_Info"
End Sub

Private Sub TextBox_Your_FullName_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKeyDown KeyCode, Shift, "TextBox_Your_FullName", "A4_CoverLetter_Info"
End Sub

Private Sub SpinButton1_Change()
    ' Only allow zoom change if startup zoom setting is completed
    If Not disableZoomChange Then
        ActiveWindow.Zoom = SpinButton1.Value
    End If
End Sub


