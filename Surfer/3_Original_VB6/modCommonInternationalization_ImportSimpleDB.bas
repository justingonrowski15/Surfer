Attribute VB_Name = "modCommonInternationalization_ImportSimpleDB"
Option Explicit

Public Sub setLanguage(index As Integer)
On Error GoTo ErrorHandler
    
    Select Case index
        Case 0
            setLanguageCommon_Hungarian
            
        Case Else
            setLanguageCommon_English
            
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

