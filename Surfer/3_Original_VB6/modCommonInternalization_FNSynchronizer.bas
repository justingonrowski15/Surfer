Attribute VB_Name = "modCommonInternalization_FNSynchronizer"
Option Explicit


Public sysMessages_fnsynchronizer_question(20) As String


Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageFNSynchronizer_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageFNSynchronizer_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageFNSynchronizer_English()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** INTERACTION question English
    '*******************************************************************************
    sysMessages_fnsynchronizer_question(0) = "FNSynchronizer is already running !"


ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageFNSynchronizer_English: " & Err.Number)
    Resume ExitFromSub
End Sub
    

Public Sub setLanguageFNSynchronizer_Hungarian()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** INTERACTION question Hungarian
    '*******************************************************************************
    sysMessages_fnsynchronizer_question(0) = "Már fut az FNSynchronizer program!"

    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageFNSynchronizer_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub
