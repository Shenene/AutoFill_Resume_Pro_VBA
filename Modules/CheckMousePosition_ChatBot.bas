Attribute VB_Name = "CheckMousePosition_ChatBot"
Dim ChatbotForm As Object

Function GetFAQResponse(userMessage As String) As String
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long
    Dim question As String, answer As String
    Dim keyword As Variant
    Dim userWords As Variant
    Dim answerFound As Boolean
    Dim result As String
    
    ' Set the FAQ worksheet
    Set ws = ThisWorkbook.Sheets("FAQData")
    
    ' Find the last row in column B (Questions)
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    
    ' Trim the user input and convert to lowercase for case-insensitive comparison
    userMessage = LCase(Trim(userMessage))
    
    ' Initialize answerFound flag
    answerFound = False
    
    ' Split the user message into individual words for better keyword comparison
    userWords = Split(userMessage, " ")
    
    ' Loop through all FAQ questions
    For i = 2 To lastRow
        question = LCase(Trim(ws.Cells(i, 2).Value)) ' Column B for questions
        answer = ws.Cells(i, 3).Value ' Column C for answers
        
        ' Check if any of the user message words appear in the question
        For Each keyword In userWords
            If InStr(1, question, keyword) > 0 Then
                If Not answerFound Then
                    result = "Q: " & ws.Cells(i, 2).Value & vbCrLf & "A: " & answer
                    answerFound = True
                    Exit For
                End If
            End If
        Next keyword
    Next i
    
    ' If no match is found, return a default response
    If Not answerFound Then
        result = "Sorry, I couldn't find an answer to your question."
    End If
    
    ' Return the result
    GetFAQResponse = result
End Function

Sub ChatbotClick()
    ' Check if the ChatbotForm object is set
    On Error Resume Next
    If ChatbotForm Is Nothing Or Not ChatbotForm.Visible Then
        Set ChatbotForm = New ChatbotForm
        On Error GoTo 0
    End If
    
    ' Clear the chat history and show the form
    If ChatbotForm.Visible = False Then
        ChatbotForm.txtChatHistory.Text = "Hello! How can I help you today?" & vbCrLf
        ChatbotForm.Show
    End If

    Application.Cursor = xlDefault
End Sub

Sub UpdateSuggestions(userMessage As String)
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long
    Dim question As String
    Dim keyword As Variant
    Dim userWords As Variant
    
    ' Set the FAQ worksheet
    Set ws = ThisWorkbook.Sheets("FAQData")
    
    ' Find the last row in column B (Questions)
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    
    ' Trim the user input and convert to lowercase
    userMessage = LCase(Trim(userMessage))
    
    ' Split the user message into words
    userWords = Split(userMessage, " ")
    
    ' Clear existing items
    ChatbotForm.Suggestions.Clear
    
    ' Loop through all FAQ questions
    For i = 2 To lastRow
        question = LCase(Trim(ws.Cells(i, 2).Value)) ' Column B
        
        ' Check if any user words match
        For Each keyword In userWords
            If InStr(1, question, keyword) > 0 Then
                ChatbotForm.Suggestions.AddItem ws.Cells(i, 2).Value
                Exit For
            End If
        Next keyword
    Next i
    
    ' Show the ListBox if there are suggestions
    ChatbotForm.Suggestions.Visible = (ChatbotForm.Suggestions.ListCount > 0)
End Sub

Private Sub Suggestions_Click()
    Dim selectedQuestion As String
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long
    Dim answer As String
    Dim found As Boolean
    
    ' Ensure an item is selected
    If Me.Suggestions.ListIndex = -1 Then Exit Sub
    
    ' Get the correct selected question from the ListBox
    selectedQuestion = Me.Suggestions.List(Me.Suggestions.ListIndex)
    
    ' Set the FAQ worksheet
    Set ws = ThisWorkbook.Sheets("FAQData")
    
    ' Find the last row
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    
    found = False
    
    ' Loop through all rows to find an exact match of the selected question
    For i = 2 To lastRow
        If ws.Cells(i, 2).Value = selectedQuestion Then
            answer = ws.Cells(i, 3).Value ' Answer in column C
            found = True
            Exit For
        End If
    Next i
    
    ' Display the question and answer in the chat history
    If found Then
        Me.txtChatHistory.Text = Me.txtChatHistory.Text & vbCrLf & "Q: " & selectedQuestion & vbCrLf & "A: " & answer & vbCrLf
    Else
        Me.txtChatHistory.Text = Me.txtChatHistory.Text & vbCrLf & "Sorry, I couldn't find an answer to your question."
    End If
End Sub

