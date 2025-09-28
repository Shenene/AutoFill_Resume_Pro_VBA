Attribute VB_Name = "PrintTo_PDF_Resume_A4Size"
Sub CheckIfDocumentIsOpenAndExportPDF_A4_Resume()
    Dim ws As Worksheet
    Dim PDFName As String
    Dim cell As Range
    Dim placeholders As Variant
    Dim placeholderCellAddresses As Collection
    Dim originalTexts As Collection
    Dim i As Integer
    Dim j As Integer

    ' Set the worksheet
    Set ws = Worksheets("A4_Resume") ' Update to the correct sheet name

    ' Define all placeholder texts in an array
    placeholders = Array("AIDEN WALSH", "POSITION TITLE", "(212) 555-1234", "youremail@mail.com", "New York, NY", "linkedin.com/in/username", _
                         "Use this section to make a strong first impression by summarizing your key skills, experiences, and career highlights. Focus on what makes you an exceptional candidate for a wide range of roles, showcasing your versatility and ability to adapt to different industries. Highlight your core competencies and notable achievements to capture the reader's attention and set the tone for the rest of your resume.", _
                         "Degree / Diploma / Certificate", "Major", "College, University", "Year - Year", "Degree / Diploma / Certificate", "Major", "College, University", "Year - Year", _
                         "Effective Communication", "Team Collaboration", "Problem-Solving Abilities", "Time Management", "Customer Service Excellence", "Strategic Thinking", "Adaptability and Flexibility", _
                         "Interpersonal Skills", "Attention to Detail", "Add More Skills", "Add More Skills", "Add More Skills", "Add More Skills", "Add More Skills", "Microsoft Office Suite", "Email Management Systems", "Basic Data Entry and Analysis", "Internet Research Skills", "Basic Graphic Design", "Database Management", "Enterprise Resource Planning", _
                         "Social Media Management", "Video Conferencing Tools", "Client Support", "Document Management", "Add More Skills", "Add More Skills", "Add More Skills", _
                         "Recruiters seek relevant job experience, volunteer roles, and internships that demonstrate your skills and commitment." & vbCrLf & _
                                       "Highlight your ability to apply your knowledge in practical settings, collaborate effectively with diverse teams, and take initiative." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Quantify Results: Whenever possible, use numbers to showcase your achievements (e.g., increased sales by 20%, managed a team of 15)." & vbCrLf & _
                                       "• Highlight Responsibilities: Clearly outline your key responsibilities and how they contributed to the success of the organization." & vbCrLf & _
                                       "• Demonstrate Growth: Include examples of how you've grown in your roles, such as taking on additional responsibilities or earning promotions." & vbCrLf & _
                                       "• Focus on Impact: Describe how your contributions made a positive impact on the company, team, or project." & vbCrLf & _
                                       "• Use Action Verbs: Start each bullet point with a strong action verb to convey your contributions clearly (e.g., led, developed, implemented).", _
                         "POSITION TITLE HERE", "Company", "Year - Present", "City, State", _
                         "Recruiters value experience in various roles that highlight your versatility and ability to learn quickly." & vbCrLf & _
                                       "Focus on your ability to meet deadlines, work under pressure, and your accomplishments in delivering high-quality work." & vbCrLf & _
                                       "• Keywords: Include key words from the job description in your resume." & vbCrLf & _
                                       "• Showcase Versatility: Emphasize your ability to handle various tasks and adapt to different roles or environments." & vbCrLf & _
                                       "• Bullet Points: Describe your job role in 2-3 bullet points. Avoid using too many Bullets." & vbCrLf & _
                                       "• Provide Context: Briefly explain the context of your achievements to help recruiters understand the significance of your contributions." & vbCrLf & _
                                       "• Tailor to Job Description: Align your work experience with the job description by emphasizing the skills and experiences most relevant to the position you're applying for." & vbCrLf & _
                                       "• Show Problem-Solving Skills: Highlight instances where you identified problems and implemented effective solutions, demonstrating your critical thinking and problem-solving abilities.", _
                         "POSITION TITLE HERE", "Company", "Year - Year", "City, State", "Enter Placeholder Text")

    ' Initialize collections for original text and cell addresses
    Set originalTexts = New Collection
    Set placeholderCellAddresses = New Collection

    ' Save original placeholder text and its cell address in the collection
    For Each cell In ws.UsedRange
        For i = LBound(placeholders) To UBound(placeholders)
            If cell.Value = placeholders(i) Then
                originalTexts.Add cell.Value ' Save the original placeholder text
                placeholderCellAddresses.Add cell.Address ' Save the address of the placeholder cell
            End If
        Next i
    Next cell

    ' Loop through all used cells on the worksheet and clear placeholder text
    For Each cell In ws.UsedRange
        For i = LBound(placeholders) To UBound(placeholders)
            If cell.Value = placeholders(i) Then
                cell.Value = "" ' Clear the placeholder
                Exit For ' Exit inner loop once a match is found
            End If
        Next i
    Next cell

    ' Define the PDF file name
    PDFName = ws.Range("C64").Value & "_Resume.pdf"

    ' Adjust page setup for A4 printing
    With ws.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .PrintArea = "B2:K59" ' Adjust as needed for your resume content
        .CenterHorizontally = True
        .CenterVertically = True
    End With

    ' Check if the PDF file is open
    If IsFileOpen(ThisWorkbook.Path & "\" & PDFName) Then
        ' Ensure placeholders are restored before asking user to close the PDF
        For j = 1 To originalTexts.Count
            ws.Range(placeholderCellAddresses(j)).Value = originalTexts(j)
        Next j
        MsgBox "Please close the PDF document before trying to export again.", vbExclamation
        Exit Sub ' Exit here after showing the message
    End If

    ' Export worksheet to PDF
    On Error GoTo ExportError
    ws.ExportAsFixedFormat Type:=xlTypePDF, _
        fileName:=ThisWorkbook.Path & "\" & PDFName, _
        OpenAfterPublish:=True, _
        IgnorePrintAreas:=False

    ' Restore placeholder text after export to the exact original cells
    For j = 1 To originalTexts.Count
        ws.Range(placeholderCellAddresses(j)).Value = originalTexts(j)
    Next j

    ' Successful export message
    MsgBox "PDF exported successfully to " & ThisWorkbook.Path & "\" & PDFName, vbInformation
    Exit Sub

ExportError:
    MsgBox "An error occurred during the PDF export process.", vbCritical

End Sub

Function IsFileOpen(fileName As String) As Boolean
    Dim fileNumber As Integer
    Dim errNumber As Integer

    ' First, check if the file exists
    If Dir(fileName) = "" Then
        IsFileOpen = False
        Exit Function
    End If

    ' Attempt to open the file
    On Error Resume Next
    fileNumber = FreeFile
    Open fileName For Binary Access Read Write Lock Read Write As #fileNumber
    errNumber = Err.Number
    Close #fileNumber
    On Error GoTo 0

    ' If an error occurred, the file is likely open
    IsFileOpen = (errNumber <> 0)
End Function

