Attribute VB_Name = "modCommon_Internationalisation_SwitchOut_Copy"
Option Explicit

Public sysCaptions_switchoutcopy_expression(20) As String


Public Sub setLanguage(index As Integer)
On Error GoTo ErrorHandler
   
    Select Case index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageSwitchOutCopy_Hungarian
            setLanguageMetadata_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageSwitchOutCopy_English
            setLanguageMetadata_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub


Public Sub setLanguageSwitchOutCopy_English()
On Error GoTo ErrorHandler
    
    sysCaptions_switchoutcopy_expression(1) = "To copy"
    sysCaptions_switchoutcopy_expression(2) = "Remote path"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSwitchOutCopy_English: " & Err.Number)
    Resume ExitFromSub
End Sub


Public Sub setLanguageSwitchOutCopy_Hungarian()
On Error GoTo ErrorHandler
    
    sysCaptions_switchoutcopy_expression(1) = "Másolni"
    sysCaptions_switchoutcopy_expression(2) = "Távoli elérési út"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSwitchOutCopy_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageCaptions()
On Error GoTo ErrorHandler
    
    With frm42SwitchOutCopy
        .cmdTabSelect(0).Caption = UCase(sysCaptions_common_expression(111))    ' másolás
        .cmdTabSelect(1).Caption = UCase(sysCaptions_common_expression(77))     '
        .cmdTabSelect(2).Caption = UCase(sysCaptions_common_expression(108))
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSwitchOutCopy_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub fetchLanguageArray_SwitchOutCopy()
On Error GoTo ErrorHandler

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_SwitchOutCopy: " & Err.Number)
    Resume ExitFromSub
End Sub

