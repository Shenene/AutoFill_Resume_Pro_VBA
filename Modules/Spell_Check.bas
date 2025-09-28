Attribute VB_Name = "Spell_Check"
Sub SpellCheckActiveSheetTextBoxes()
    Dim ctrl As OLEObject
    Dim textBoxContent As String
    Dim words() As String
    Dim currentWord As Variant
    Dim spellingErrors As String
    Dim replaceWord As String
    Dim userResponse As VbMsgBoxResult
    Dim updatedText As String
    Dim checkAgain As Boolean
    Dim correctedWords As Collection ' Collection to track corrected words
    Dim correctedWord As Variant
    Dim correctedWordList As String ' String to accumulate corrected words
    
    ' Initialize variables
    spellingErrors = ""
    Set correctedWords = New Collection ' Properly initialize the Collection
    correctedWordList = ""
    
    ' Loop through all OLEObjects (ActiveX controls) on the active sheet
    For Each ctrl In ActiveSheet.OLEObjects
        ' Check if the control is a TextBox
        If TypeName(ctrl.Object) = "TextBox" Then
            ' Get the content of the TextBox
            textBoxContent = ctrl.Object.Text
            
            ' Split the content into individual words
            words = Split(textBoxContent, " ")
            
            ' Initialize updatedText as the original text in the textbox
            updatedText = textBoxContent
            
            ' Loop until all spelling errors are corrected
            checkAgain = True
            Do While checkAgain
                checkAgain = False ' Set checkAgain to False to exit the loop unless we need to check again
                ' Check each word for spelling errors
                For Each currentWord In words
                    ' Skip if the word was already corrected
                    If Len(currentWord) > 0 And Not IsInCollection(correctedWords, currentWord) Then
                        If Not Application.CheckSpelling(currentWord) Then
                            ' Add the misspelled word to the list
                            spellingErrors = spellingErrors & currentWord & vbNewLine
                            
                            ' Ask the user if they want to replace the word
                            userResponse = MsgBox("The word '" & currentWord & "' may be misspelled. Do you want to correct it?", vbYesNo + vbQuestion, "Spell Check - Misspelled Word")
                            
                            ' If the user chooses "Yes", prompt for a replacement word
                            If userResponse = vbYes Then
                                replaceWord = InputBox("Enter the correct word for '" & currentWord & "':", "Correct Spelling")
                                If Len(replaceWord) > 0 Then
                                    ' Replace the word in the TextBox content
                                    updatedText = Replace(updatedText, currentWord, replaceWord)
                                    ' Add the corrected word to the collection
                                    correctedWords.Add currentWord ' Add to the collection
                                    correctedWordList = correctedWordList & currentWord & " -> " & replaceWord & vbNewLine
                                    ' Set checkAgain to True to re-check the updated content
                                    checkAgain = True
                                End If
                            End If
                        End If
                    End If
                Next currentWord
                
                ' Update the TextBox only if the content has been modified
                If updatedText <> textBoxContent Then
                    ctrl.Object.Text = updatedText ' Update the TextBox with the corrected word(s)
                    ' Get the new content to check again
                    textBoxContent = updatedText
                    words = Split(updatedText, " ") ' Split the updated text into words
                End If
            Loop
        End If
    Next ctrl
    
    ' Display results to the user, listing the corrected words
    If Len(correctedWordList) > 0 Then
        MsgBox "The following words were corrected:" & vbNewLine & correctedWordList, vbInformation, "Spell Check Complete"
    Else
        MsgBox "No spelling errors found!", vbInformation, "Spell Check Complete"
    End If
End Sub

' Helper function to check if a word is in the collection
Function IsInCollection(coll As Collection, item As Variant) As Boolean
    On Error Resume Next
    IsInCollection = False
    coll.item item ' Try to get the item
    If Err.Number = 0 Then ' Item exists in the collection
        IsInCollection = True
    End If
    On Error GoTo 0
End Function

