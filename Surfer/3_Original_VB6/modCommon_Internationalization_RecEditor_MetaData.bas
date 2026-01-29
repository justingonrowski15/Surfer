Attribute VB_Name = "modCommon_Internationalization_RecEditor_MetaData"
Option Explicit


Public sysCaptions_receditor_expression(40) As String
Public sysCaptions_receditor_warning(40) As String
Public sysCaptions_receditor_question(40) As String

Public Sub setLanguageRecEditor(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageRecEditor_Hungarian
        Case Else
            setLanguageRecEditor_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageRecEditor: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageRecEditor_English()
On Error GoTo ErrorHandler
      
    '*******************************************************************************
    '*** INTERACTION question english
    '*******************************************************************************
    sysCaptions_receditor_warning(0) = ""
    
    sysCaptions_receditor_question(0) = "Are you sure you want to close without saving?"
    sysCaptions_receditor_question(1) = "Are you sure you want to overwrite: "
    sysCaptions_receditor_question(2) = "Save selection to new file"
    
    sysCaptions_receditor_expression(0) = ""
    sysCaptions_receditor_expression(1) = "Sound title"
    sysCaptions_receditor_expression(2) = "(Category: all voices)"
    sysCaptions_receditor_expression(3) = "NO"
    
    sysCaptions_receditor_expression(10) = "kijelölés eleje"
    sysCaptions_receditor_expression(11) = "kijelölés vége"
    sysCaptions_receditor_expression(12) = "kijelölés hossza"
    sysCaptions_receditor_expression(13) = "teljes hossz"
    sysCaptions_receditor_expression(14) = "Please specify title"
    
    sysCaptions_receditor_expression(15) = "new recording"
    sysCaptions_receditor_expression(16) = "continue recording"
    
    sysCaptions_receditor_expression(17) = "Effects"
    sysCaptions_receditor_expression(18) = "Markers"
    
    sysCaptions_receditor_expression(20) = "Volume"
    sysCaptions_receditor_expression(21) = "Silence"
    sysCaptions_receditor_expression(22) = "EQ"
    sysCaptions_receditor_expression(23) = "Tempo"
    
    sysCaptions_receditor_expression(24) = "Normalize"
    
    sysCaptions_receditor_expression(25) = "Change tempo"
    sysCaptions_receditor_expression(26) = "Current length"
    sysCaptions_receditor_expression(27) = "Needed length"
    
    sysCaptions_receditor_expression(28) = "Instert silence"
    sysCaptions_receditor_expression(29) = "Trim silence"
    sysCaptions_receditor_expression(30) = "volume"
    sysCaptions_receditor_expression(31) = "min. length"
    
    sysCaptions_receditor_expression(32) = "presets"
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageRecEditor_English: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageRecEditor_Hungarian()
On Error GoTo ErrorHandler
      
    '*******************************************************************************
    '*** INTERACTIONS question hungarian
    '*******************************************************************************
    sysCaptions_receditor_warning(0) = ""
    
    sysCaptions_receditor_question(0) = "Bezárja anélkül, hogy mentené a hanganyagot?"
    sysCaptions_receditor_question(1) = "Felülírja a hanganyagot: "
    sysCaptions_receditor_question(2) = "Kijelölt rész másolása új hanganyagba"
    'sysCaptions_receditor_question(2) =
    
    sysCaptions_receditor_expression(0) = ""
    sysCaptions_receditor_expression(1) = "Hanganyag címe"
    sysCaptions_receditor_expression(2) = "(Kategória: minden voice)"
    sysCaptions_receditor_expression(3) = "NEM"
    
    sysCaptions_receditor_expression(10) = "kijelölés eleje"
    sysCaptions_receditor_expression(11) = "kijelölés vége"
    sysCaptions_receditor_expression(12) = "kijelölés hossza"
    sysCaptions_receditor_expression(13) = "teljes hossz"
    sysCaptions_receditor_expression(14) = "Kérlek, nevezd el a hanganyagot!"
    
    sysCaptions_receditor_expression(15) = "új felvétel"
    sysCaptions_receditor_expression(16) = "felvétel folytatása"
    
    sysCaptions_receditor_expression(17) = "Effektek"
    sysCaptions_receditor_expression(18) = "Markerek"
    
    sysCaptions_receditor_expression(20) = "Hangerõ"
    sysCaptions_receditor_expression(21) = "Szünet"
    sysCaptions_receditor_expression(22) = "Hangszín"
    sysCaptions_receditor_expression(23) = "Tempó"
    
    sysCaptions_receditor_expression(24) = "Normalizál"
    
    sysCaptions_receditor_expression(25) = "Tempó változtatása"
    sysCaptions_receditor_expression(26) = "Jelenlegi hossz"
    sysCaptions_receditor_expression(27) = "Szükséges hossz"
    
    sysCaptions_receditor_expression(28) = "Szünet beszúrása"
    sysCaptions_receditor_expression(29) = "Szünet törlése"
    sysCaptions_receditor_expression(30) = "hangerõ"
    sysCaptions_receditor_expression(31) = "min. hossz"
    
    sysCaptions_receditor_expression(32) = "presetek"
     
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageRecEditor_Hungarian: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub



'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_Recorder()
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
                Case "rec_exp"
                    If thisID <= UBound(sysCaptions_receditor_expression) Then sysCaptions_receditor_expression(thisID) = xmlLanguageArray_Text(i)
                Case "rec_wrn"
                    If thisID <= UBound(sysCaptions_receditor_warning) Then sysCaptions_receditor_warning(thisID) = xmlLanguageArray_Text(i)
                Case "rec_qst"
                    If thisID <= UBound(sysCaptions_receditor_question) Then sysCaptions_receditor_warning(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_Recorder: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

