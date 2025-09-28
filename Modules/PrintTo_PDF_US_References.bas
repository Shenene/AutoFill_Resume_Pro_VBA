Attribute VB_Name = "PrintTo_PDF_US_References"
Sub CheckIfDocumentIsOpenAndExportPDF_USLetter_References()
    Dim ws As Worksheet
    Dim PDFName As String
    Dim cell As Range
    Dim placeholders As Variant
    Dim placeholderCellAddresses As Collection
    Dim originalTexts As Collection
    Dim i As Integer
    Dim j As Integer

    ' Set the worksheet
    Set ws = Worksheets("USLetter_References") ' Update to the correct sheet name

    ' Define all placeholder texts in an array
    placeholders = Array("AIDEN WALSH", "POSITION TITLE", "(212) 555-1234", "youremail@mail.com", "New York, NY", "linkedin.com/in/username", _
    "Enter Reference Name", "Enter Position Title", "Enter Organization", "Enter Phone No", "Enter Email")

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
    PDFName = ws.Range("C64").Value & "_References.pdf"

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



