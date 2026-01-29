Attribute VB_Name = "modCommon_Internationalisation_Player_Own"
Option Explicit

Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguagePlayer_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguagePlayer_English
    End Select
    
    setLanguagePlayer_Log
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub


