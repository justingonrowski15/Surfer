Attribute VB_Name = "modCommon_Internationalisation_Copy"
Option Explicit

Public sysCaptions_copy_warning(10) As String
Public sysCaptions_copy_question(10) As String
Public sysCaptions_copy_expression(10) As String


Public Sub setLanguage(index As Integer)
On Error GoTo ErrorHandler
    
    
    Select Case index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageCopy_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageCopy_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageCopy_English()
On Error GoTo ErrorHandler
    
    sysCaptions_copy_expression(1) = "Source folder"
    sysCaptions_copy_expression(2) = "Select a Voice category"
    sysCaptions_copy_expression(3) = "Select files you want to copy"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageCopy_English: " & Err.Number)
    Resume ExitFromSub
End Sub


Public Sub setLanguageCopy_Hungarian()
On Error GoTo ErrorHandler
    
    sysCaptions_copy_expression(1) = "Forrás mappa"
    sysCaptions_copy_expression(2) = "Válasszon Voice kategóriát"
    sysCaptions_copy_expression(3) = "Válassza ki a másolandó fájlokat!"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageCopy_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsCopy()
On Error GoTo ErrorHandler
    
    With frm42Encoder
        .fraSource.Caption = sysCaptions_copy_expression(1) '  Forrás mappa
        .cboVoiceGroups.text = sysCaptions_copy_expression(2)
        .cmdCopy.Caption = sysCaptions_common_expression(111)
        .cmdCancel.Caption = sysCaptions_common_expression(43)
        .cmdPlay.Caption = sysCaptions_common_expression(46)
        .cmdFileInfo.Caption = sysCaptions_common_expression(112)
     
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsCopy: " & Err.Number)
    Resume ExitFromSub
End Sub


'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_Copy()
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim thisKey As String
    Dim thisID As Long
    
    If (Not xmlLanguageArray_ID) = True Then
    
    Else
        For i = LBound(xmlLanguageArray_ID) To UBound(xmlLanguageArray_ID)
            thisKey = Left$(xmlLanguageArray_ID(i), 7)
            thisID = checkNumeric(Mid$(xmlLanguageArray_ID(i), 9, 3))
            
            Select Case thisKey
                Case "cpy_wrn"
                    If thisID <= UBound(sysCaptions_copy_warning) Then sysCaptions_copy_warning(thisID) = xmlLanguageArray_Text(i)
                Case "cpy_qst"
                    If thisID <= UBound(sysCaptions_copy_question) Then sysCaptions_copy_question(thisID) = xmlLanguageArray_Text(i)
                Case "cpy_exp"
                    If thisID <= UBound(sysCaptions_copy_expression) Then sysCaptions_copy_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
     
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_Copy: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

