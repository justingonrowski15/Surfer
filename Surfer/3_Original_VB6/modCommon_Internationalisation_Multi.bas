Attribute VB_Name = "modCommon_Internationalisation_Multi"
Option Explicit

Public sysCaptions_multi_warning(10) As String
Public sysCaptions_multi_question(10) As String
Public sysCaptions_multi_expression(10) As String

Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    ' inner language
    
    'Debug.Print "inner language: " & Index
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageMulti_Hungarian
            setLanguageMetadata_Hungarian
            setLanguagePermissions_Hungarian
            
        Case Else
            setLanguageCommon_English
            setLanguageMulti_English
            setLanguageMetadata_English
            setLanguagePermissions_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageMulti_English()
On Error GoTo ErrorHandler

    'question
    sysCaptions_multi_question(1) = ""
    sysCaptions_multi_question(2) = "*Biztos kilép a Player programokból?"
    sysCaptions_multi_question(3) = ""
    sysCaptions_multi_question(4) = ""
    sysCaptions_multi_question(5) = ""
    
    
    'warning
    sysCaptions_multi_warning(1) = ""
    sysCaptions_multi_warning(2) = ""
    sysCaptions_multi_warning(3) = ""
    sysCaptions_multi_warning(4) = ""
    sysCaptions_multi_warning(5) = ""
    
    'expression
    sysCaptions_multi_expression(1) = "All stations"
    sysCaptions_multi_expression(2) = ""
    sysCaptions_multi_expression(3) = ""
    sysCaptions_multi_expression(4) = ""
    sysCaptions_multi_expression(5) = ""
 

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageMulti_English: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageMulti_Hungarian()
On Error GoTo ErrorHandler
    
    'question
    sysCaptions_multi_question(1) = ""
    sysCaptions_multi_question(2) = "Biztos kilép a Player programokból?"
    sysCaptions_multi_question(3) = ""
    sysCaptions_multi_question(4) = ""
    sysCaptions_multi_question(5) = ""
    
    
    'warning
    sysCaptions_multi_warning(1) = ""
    sysCaptions_multi_warning(2) = ""
    sysCaptions_multi_warning(3) = ""
    sysCaptions_multi_warning(4) = ""
    sysCaptions_multi_warning(5) = ""
    
    'expression
    sysCaptions_multi_expression(1) = "Minden rádió"
    sysCaptions_multi_expression(2) = ""
    sysCaptions_multi_expression(3) = ""
    sysCaptions_multi_expression(4) = ""
    sysCaptions_multi_expression(5) = ""
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageMulti_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub


Public Sub setCaptionsMultiPlayer()
On Error GoTo ErrorHandler
    
    With frm42Multi
        
    
        .btnRadioAll.Caption = UCase(sysCaptions_multi_expression(1)) ' was sysCaptions_common_browser(30)
        .btnLoadOnair.Caption = UCase(sysCaptions_common_expression(139))
        
        
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsMultiPlayer: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptions_Calendar()
On Error GoTo ErrorHandler
    
    'With frmCalendar
        '.Caption = "" '"Mûsor beolvasása"
    'End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptions_Calendar: " & Err.Number)
    Resume ExitFromSub
End Sub


'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_Multi()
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
                Case "mul_wrn"
                    If thisID <= UBound(sysCaptions_multi_warning) Then sysCaptions_multi_warning(thisID) = xmlLanguageArray_Text(i)
                Case "mul_qst"
                    If thisID <= UBound(sysCaptions_multi_question) Then sysCaptions_multi_question(thisID) = xmlLanguageArray_Text(i)
                Case "mul_exp"
                    If thisID <= UBound(sysCaptions_multi_expression) Then sysCaptions_multi_expression(thisID) = xmlLanguageArray_Text(i)

            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_Multi: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
