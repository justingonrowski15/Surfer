Attribute VB_Name = "modComSpellCheck"
Option Explicit

Public Function checkWordApp() As Boolean
On Error GoTo ErrorHandler
    
    Dim objWord As Object
    
    Set objWord = CreateObject("word.Application")
    
    objWord.Application.Quit True
    Set objWord = Nothing
    
    checkWordApp = True
    
ErrorExiting:
    Exit Function
ErrorHandler:
    If Err.Number = 429 Then
        checkWordApp = False
    Else
        Call ErrorLogWrite("ERR", "spellCheck: " & Err.Number & "  " & Err.Description)
    End If
    Resume ErrorExiting
End Function


Public Sub spellCheck(rtfComponent As RichTextBox)
On Error GoTo ErrorHandler

    Dim objWord As Object
    Dim objDoc  As Object
    Dim strResult As String
    
    'Create a new instance of word Application
    Set objWord = CreateObject("word.Application")
    Select Case objWord.version
        'Office 2000
        Case "9.0"
            Set objDoc = objWord.Documents.Add(, , 1, True)
        'Office XP
        Case "10.0"
            Set objDoc = objWord.Documents.Add(, , 1, True)
        'Office 97
        Case Else ' Office 97
            Set objDoc = objWord.Documents.Add
    End Select
    
    objDoc.content = rtfComponent.text
    objDoc.CheckSpelling
    strResult = Left(objDoc.content, Len(objDoc.content) - 1)
    strResult = Replace(strResult, Chr(13), Chr(13) & Chr(10))
    
    If rtfComponent.text = strResult Then
        ' There were no spelling errors, so give the user a
        ' visual signal that something happened
        'MsgBox sysCaptions_admintools_expression_news, vbInformation + vbOKOnly, defApplicationName  '"A helyesírás-ellenõrzés megtörtént."
    End If
    
    'Clean up
    objDoc.close False
    Set objDoc = Nothing
    objWord.Application.Quit True
    Set objWord = Nothing
    
    ' Replace the selected text with the corrected text.It 's important that
    ' this be done after the "Clean Up" because otherwise there are problems
    ' with the screen not repainting
    rtfComponent.text = strResult

ErrorExiting:
    Exit Sub
ErrorHandler:
    If Err.Number = 429 Then
        'MsgBox sysCaptions_admintools_news(2), vbExclamation + vbOKOnly, defApplicationName   '"Nincs telepített szövegszerkesztõ!"
    Else
        Call ErrorLogWrite("ERR", "spellCheck: " & Err.Number & "  " & Err.Description)
    End If
    Resume ErrorExiting
End Sub

