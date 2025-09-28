VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ChatbotForm 
   Caption         =   "Chatbot Assistant"
   ClientHeight    =   12930
   ClientLeft      =   96
   ClientTop       =   432
   ClientWidth     =   6036
   OleObjectBlob   =   "ChatbotForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ChatbotForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub UserForm_Activate()
    Dim appWidth As Long
    Dim appHeight As Long
    Dim appTop As Long
    Dim appLeft As Long

    ' Get the Excel application window dimensions
    appWidth = Application.Width
    appHeight = Application.Height
    appTop = Application.Top
    appLeft = Application.Left

    ' Resize the UserForm to match the right side of the Excel window
    With Me
        .Width = 300 ' Adjust width as needed
        .Height = appHeight
        .Top = appTop
        .Left = appLeft + appWidth - .Width
    End With

    ' Resize Chat History Box
    With Me.txtChatHistory
        .Top = 10
        .Left = 10
        .Width = Me.Width - 30
        .Height = Me.Height * 0.75 ' Adjust height to allow space for ListBox
        .Locked = True
        .MultiLine = True
        .ScrollBars = fmScrollBarsVertical
        .WordWrap = True
        .BackColor = RGB(244, 244, 244)
        .ForeColor = RGB(30, 30, 30)
        .BorderColor = RGB(200, 200, 200)
        .BorderStyle = fmBorderStyleSingle
        .Font.Name = "Calibri"
        .Font.Size = 12
        .Font.Bold = True
    End With

    ' Resize User Input Box
    With Me.txtUserInput
        .Top = Me.txtChatHistory.Top + Me.txtChatHistory.Height + 5
        .Left = 10
        .Width = 245
        .Height = Me.Height * 0.08
        .MultiLine = True
        .BackColor = RGB(255, 255, 255)
        .ForeColor = RGB(30, 30, 30)
        .BorderColor = RGB(200, 200, 200)
        .BorderStyle = fmBorderStyleSingle
        .Font.Name = "Calibri"
        .Font.Size = 12
    End With

    ' Position the ListBox Below Input (Ensures It's Visible)
    With Me.Suggestions
        .Top = Me.txtUserInput.Top + Me.txtUserInput.Height + 2
        .Left = Me.txtUserInput.Left
        .Width = Me.txtUserInput.Width
        .Height = 60 ' Adjust height as needed
        .Visible = False ' Initially hidden
    End With

    ' Position the Arrow Image (Replacing Send Button)
    With Me.SendButton
        .Top = Me.txtUserInput.Top
        .Left = Me.txtUserInput.Left + Me.txtUserInput.Width + 5
        .Width = 30
        .Height = 30
        .PictureSizeMode = fmPictureSizeModeStretch
    End With
End Sub

Private Sub txtUserInput_Change()
    If Len(Me.txtUserInput.Text) > 0 Then
        Me.Suggestions.Visible = True
        UpdateSuggestions Me.txtUserInput.Text
    Else
        Me.Suggestions.Visible = False
    End If
End Sub

Private Sub SendButton_Click()
    Dim selectedQuestion As String
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long
    Dim answer As String
    Dim found As Boolean
    
    ' Check if a question is selected from the ListBox
    If Me.Suggestions.ListIndex = -1 Then
        Me.txtChatHistory.Text = Me.txtChatHistory.Text & vbCrLf & "Sorry, I couldn't find an answer to your question." & vbCrLf
        ScrollToBottom
        Exit Sub
    End If

    ' Get the selected question from the ListBox
    selectedQuestion = Me.Suggestions.List(Me.Suggestions.ListIndex)

    ' Set the worksheet
    Set ws = ThisWorkbook.Sheets("FAQData")

    ' Find the last row
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    
    found = False
    
    ' Loop through FAQData to find the exact question match
    For i = 2 To lastRow
        If Trim(ws.Cells(i, 2).Value) = Trim(selectedQuestion) Then
            answer = ws.Cells(i, 3).Value ' Get the corresponding answer from Column C
            found = True
            Exit For
        End If
    Next i
    
    ' Update chat history with the selected question & its answer
    If found Then
        Me.txtChatHistory.Text = Me.txtChatHistory.Text & vbCrLf & "Q: " & selectedQuestion & vbCrLf & "A: " & answer & vbCrLf
    Else
        Me.txtChatHistory.Text = Me.txtChatHistory.Text & vbCrLf & "Sorry, I couldn't find an answer to your question." & vbCrLf
    End If
    
    ' Scroll to the bottom after adding text
    ScrollToBottom
End Sub

Private Sub ScrollToBottom()
    Debug.Print "Scrolling to bottom..." ' Check if this runs
    With Me.txtChatHistory
        .Enabled = False ' Temporarily disable
        .Enabled = True  ' Re-enable to force update
        DoEvents ' Allow UI refresh
        .SelStart = Len(.Text) ' Move cursor to end
        .SelLength = 0
    End With
End Sub

