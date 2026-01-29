Attribute VB_Name = "modCommon_Internationalization_Reporter"
Option Explicit

Public sysCaption_reporter_custom_list_item(20) As String

Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageReporter_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageReporter_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub


Public Sub setLanguageReporter_English()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** Menu English
    '*******************************************************************************
    sysCaption_reporter_custom_list_item(0) = ""
    sysCaption_reporter_custom_list_item(1) = "ID"
    sysCaption_reporter_custom_list_item(2) = "Performer"
    sysCaption_reporter_custom_list_item(3) = "Title"
    sysCaption_reporter_custom_list_item(4) = "Version"
    sysCaption_reporter_custom_list_item(5) = "Publisher"
    sysCaption_reporter_custom_list_item(6) = "Author"
    sysCaption_reporter_custom_list_item(7) = "Year"
    sysCaption_reporter_custom_list_item(8) = "Language"
    sysCaption_reporter_custom_list_item(9) = "Length"
    sysCaption_reporter_custom_list_item(10) = "PlayLength"
    sysCaption_reporter_custom_list_item(11) = "PlayDay"
    sysCaption_reporter_custom_list_item(12) = "PlayTime"
    sysCaption_reporter_custom_list_item(13) = "AirCode"
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageReporter_English: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageReporter_Hungarian()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** MENU hungarian
    '*******************************************************************************
    sysCaption_reporter_custom_list_item(0) = ""
    sysCaption_reporter_custom_list_item(1) = "ID"
    sysCaption_reporter_custom_list_item(2) = "Performer"
    sysCaption_reporter_custom_list_item(3) = "Title"
    sysCaption_reporter_custom_list_item(4) = "Version"
    sysCaption_reporter_custom_list_item(5) = "Publisher"
    sysCaption_reporter_custom_list_item(6) = "Author"
    sysCaption_reporter_custom_list_item(7) = "Year"
    sysCaption_reporter_custom_list_item(8) = "Language"
    sysCaption_reporter_custom_list_item(9) = "Length"
    sysCaption_reporter_custom_list_item(10) = "PlayLength"
    sysCaption_reporter_custom_list_item(11) = "PlayDay"
    sysCaption_reporter_custom_list_item(12) = "PlayTime"
    sysCaption_reporter_custom_list_item(13) = "AirCode"
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageReporter_Hungarian: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub
