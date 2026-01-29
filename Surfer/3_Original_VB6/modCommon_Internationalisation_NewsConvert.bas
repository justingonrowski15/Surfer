Attribute VB_Name = "modCommon_Internationalisation_NewsConvert"
Option Explicit

Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            'setLanguageCommercials_Hungarian
        Case Else
            setLanguageCommon_English
            'setLanguageCommercials_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub
