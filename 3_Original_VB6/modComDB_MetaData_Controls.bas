Attribute VB_Name = "modComDB_MetaData_Controls"
Option Explicit

Public Const highlightBackColor As Long = &H80FFFF
Public Const normalBackColor As Long = vbWhite

'************************************************************************************************************
'************************************************************************************************************
'*** got focus functions
'************************************************************************************************************
'************************************************************************************************************
' change to yellow if red
Public Sub gotFocusText(txt As textbox)
On Error GoTo ErrorHandler

    With txt
        If .Locked = True Then Exit Sub
        If .backColor <> highlightBackColor Then .backColor = highlightBackColor
    End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "GotFocusText:" & Err.Number & "" & Err.Description)
End Sub

Public Sub gotFocusTextPrompt(txt As MaskEdBox)
On Error GoTo ErrorHandler

 With txt
  .selStart = 0
  .selLength = 1 'Len(.text)
  If .backColor = normalBackColor Then .backColor = &H80FFFF
 End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "GotFocusTextPrompt:" & Err.Number & "" & Err.Description)
End Sub

Public Sub gotFocusRtf(txt As RichTextBox, sha As Shape)
On Error GoTo ErrorHandler
   
    
    With txt
        If .Locked = True Then Exit Sub
        If .backColor <> highlightBackColor Then .backColor = highlightBackColor
    End With
    
    If sha.backColor <> highlightBackColor Then sha.backColor = highlightBackColor
 
Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "gotFocusRtf:" & Err.Number & "" & Err.Description)
End Sub

Public Sub lostFocusText(txt As textbox)
On Error GoTo ErrorHandler
 
 With txt
    If .backColor = highlightBackColor Then .backColor = normalBackColor
  'If Len(Trim$(.text)) = 0 Then .text = "-"
 End With
 
Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "lostFocusText:" & Err.Number & "" & Err.Description)
End Sub

Public Sub lostFocusTextWithPrompt(txt As MaskEdBox)
On Error GoTo ErrorHandler
 
 With txt
  If .backColor = &H80FFFF Then .backColor = vbWhite
 End With
 
Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "lostFocusText:" & Err.Number & "" & Err.Description)
End Sub

Public Sub lostFocusRtf(txt As RichTextBox, sha As Shape)
On Error GoTo ErrorHandler
 
    With txt
       If .backColor = highlightBackColor Then .backColor = vbWhite
    End With
    
    If sha.backColor = highlightBackColor Then sha.backColor = vbWhite
 
Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "lostFocusRtf:" & Err.Number & "" & Err.Description)
End Sub

Public Sub gotFocusDataCBO(cbo As DataCombo)
On Error GoTo ErrorHandler

    With cbo
        If .Locked = True Then Exit Sub
        If .backColor <> highlightBackColor Then .backColor = highlightBackColor
    End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "GotFocusDataCBO:" & Err.Number & "" & Err.Description)
End Sub

Public Sub lostFocusDataCBO(cbo As DataCombo)
On Error GoTo ErrorHandler
 
    With cbo
        If .Locked = True Then Exit Sub
        If .backColor = highlightBackColor Then .backColor = vbWhite
    End With
 
Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "lostFocusDataCBO:" & Err.Number & "" & Err.Description)
End Sub

Public Sub gotFocusCBO(cbo As ComboBox)
On Error GoTo ErrorHandler

    With cbo
        If .backColor <> highlightBackColor Then .backColor = highlightBackColor
    End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "GotFocusCBO:" & Err.Number & "" & Err.Description)
End Sub

Public Sub lostFocusCBO(cbo As ComboBox)
On Error GoTo ErrorHandler
 
    With cbo
        If .backColor = highlightBackColor Then .backColor = vbWhite
    End With
 
Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "lostFocusCBO:" & Err.Number & "" & Err.Description)
End Sub

' change to yellow if red
Public Sub changeToYellowIfRedText(txt As textbox)
On Error GoTo ErrorHandler

 With txt
  If .backColor = vbRed Then
   If Len(Trim(.text)) > 1 Then .backColor = &H80FFFF
  End If
 End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "changeToYellowIfRedText:" & Err.Number & "" & Err.Description)
End Sub



Public Sub changeToYellowIfRedTextPrompt(txt As MaskEdBox)
On Error GoTo ErrorHandler

 With txt
  If .backColor = vbRed Then
   If Len(Trim(Replace$(.text, "_", ""))) > 1 Then .backColor = &H80FFFF
  End If
 End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "changeToYellowIfRedTextPrompt:" & Err.Number & "" & Err.Description)
End Sub

' change to yellow if red
Public Sub changeToYellowIfRedNumericText(txt As textbox)
On Error GoTo ErrorHandler

 With txt
  If .backColor = vbRed Then
   If checkLongNumeric(.text) > 0 Then .backColor = &H80FFFF
  End If
 End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "changeToYellowIfRedNumericText:" & Err.Number & "" & Err.Description)
End Sub

Public Sub changeToYellowIfRedRTF(txt As RichTextBox)
On Error GoTo ErrorHandler

 With txt
  If .backColor = vbRed Then
   If Len(Trim(.text)) > 1 Then .backColor = &H80FFFF
  End If
 End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "changeToYellowIfRedRTF:" & Err.Number & "" & Err.Description)
End Sub


Public Sub changeToYellowIfRedDataCBO(cbo As DataCombo)
On Error GoTo ErrorHandler
 
    Dim str As String
    
    With cbo
        If .backColor = vbRed Then
            str = .text
            If Len(Trim(.text)) > 1 Then .backColor = &H80FFFF
        End If
    End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "changeToYellowIfRedDataCBO:" & Err.Number & "" & Err.Description)
End Sub

Public Sub changeToYellowIfRedCBO(cbo As ComboBox)
On Error GoTo ErrorHandler
 
 Dim str As String
 
 With cbo
  If .backColor = vbRed Then
   str = .text
   If Len(Trim(str)) > 1 Then .backColor = &H80FFFF
  End If
 End With

Exit Sub
ErrorHandler:
 Call ErrorLogWrite("ERR", "changeToYellowIfRedCBO:" & Err.Number & "" & Err.Description)
End Sub


