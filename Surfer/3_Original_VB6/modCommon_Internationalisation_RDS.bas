Attribute VB_Name = "modCommon_Internationalisation_RDS"
Option Explicit

Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            'setLanguageRDS_Hungarian
        Case Else
            setLanguageCommon_English
            'setLanguageRDS_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

