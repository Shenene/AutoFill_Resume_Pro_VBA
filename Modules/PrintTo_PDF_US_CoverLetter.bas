Attribute VB_Name = "PrintTo_PDF_US_CoverLetter"
Sub CheckIfDocumentIsOpenAndExportPDF_US_CoverLetter()
    Dim ws As Worksheet
    Dim PDFName As String
    Dim placeholders As Variant
    Dim targetRanges As Collection
    Dim cell As Range
    Dim originalValues As Collection
    Dim filePath As String
    Dim i As Long
    Dim area As Range

    ' Set the worksheet
    Set ws = Worksheets("US_CoverLetter") ' Update to the correct sheet name

    ' Define all placeholder texts
    placeholders = Array("AIDEN WALSH", "POSITION TITLE", "(212) 555-1234", "youremail@mail.com", "New York, NY", "linkedin.com/in/username", _
                         "Date", "John Smith", "XYZ Solutions, Inc.", "1234 Madison Avenue", "New York, NY 10110", "Dear Mr. Smith,", "Aiden Walsh", _
                         "Introduction: Introduce yourself with your name and a brief professional background. State the position you're applying for, where you found the job listing, and why you're interested in this position and the company." & vbCrLf & _
                         "Highlight your ability to apply your knowledge in practical settings, collaborate effectively with diverse teams, and take initiative." & vbCrLf & _
                         "Highlight Qualifications and Experience: Summarize your relevant qualifications, including education and certifications. Highlight your professional experience with roles and achievements that align with the job description, providing specific examples." & vbCrLf & _
                         "Show Enthusiasm and Fit: Express your enthusiasm for the job and the company. Mention specific aspects of the company that appeal to you and explain how the opportunity fits with your career goals. Highlight your strengths and how they align with the company's needs." & vbCrLf & _
                         "Conclusion and Call to Action: Thank the hiring manager for their time and consideration. Invite them to review your resume for more details and encourage them to contact you to schedule an interview. Mention your eagerness to discuss how you can contribute to the company's success. " & vbCrLf & _
                         "Editing and Proofreading: Thoroughly edit and proofread your cover letter to ensure there are no errors. Ensure the letter is clear, concise, and tailored to the specific job and company." & vbCrLf & _
                         "Yours sincerely,")

    ' Define all target cells/ranges with placeholders
    Set targetRanges = New Collection
    targetRanges.Add ws.Range("C2")
    targetRanges.Add ws.Range("C5")
    targetRanges.Add ws.Range("J2")
    targetRanges.Add ws.Range("J3")
    targetRanges.Add ws.Range("J4")
    targetRanges.Add ws.Range("J5")
    targetRanges.Add ws.Range("C9")
    targetRanges.Add ws.Range("C11")
    targetRanges.Add ws.Range("C12")
    targetRanges.Add ws.Range("C13")
    targetRanges.Add ws.Range("C14")
    targetRanges.Add ws.Range("C18")
    targetRanges.Add ws.Range("C20:J41")
    targetRanges.Add ws.Range("C44")

    ' Save original values of target ranges
    Set originalValues = New Collection
    For Each area In targetRanges
        originalValues.Add area.Value
    Next area

    ' Replace placeholders with empty strings temporarily
    For Each area In targetRanges
        For Each cell In area
            For i = LBound(placeholders) To UBound(placeholders)
                If Trim(cell.Value) = Trim(placeholders(i)) Then
                    cell.Value = "" ' Temporarily clear placeholder text
                    Exit For
                End If
            Next i
        Next cell
    Next area

    ' Define the PDF file name and file path
    PDFName = ws.Range("C64").Value & "_Cover Letter.pdf"
    filePath = ThisWorkbook.Path & "\" & PDFName

    ' Check if the PDF file is open
    If IsFileOpen(filePath) Then
        MsgBox "Please close the PDF document before trying to export again.", vbExclamation
        ' Restore original values before exiting
        RestoreOriginalValues targetRanges, originalValues
        Exit Sub
    End If

    ' Adjust page setup for US Letter printing
    With ws.PageSetup
        .PaperSize = xlPaperLetter
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .PrintArea = "B2:K56" ' Adjust as needed for your resume content
        .CenterHorizontally = True
        .CenterVertically = True
    End With

    ' Export worksheet to PDF
    On Error GoTo ExportError
    ws.ExportAsFixedFormat Type:=xlTypePDF, _
                           fileName:=filePath, _
                           OpenAfterPublish:=True, _
                           IgnorePrintAreas:=False

    ' Restore original values after exporting the PDF
    RestoreOriginalValues targetRanges, originalValues

    ' Success message
    MsgBox "PDF exported successfully to " & filePath, vbInformation
    Exit Sub

ExportError:
    MsgBox "An error occurred during the PDF export process.", vbCritical
    ' Restore original values in case of error
    RestoreOriginalValues targetRanges, originalValues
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

Sub RestoreOriginalValues(targetRanges As Collection, originalValues As Collection)
    Dim i As Long
    Dim area As Range

    ' Restore the original values in the cells
    For i = 1 To targetRanges.Count
        Set area = targetRanges(i)
        area.Value = originalValues(i)
    Next i
End Sub




