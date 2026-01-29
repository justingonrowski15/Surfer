Attribute VB_Name = "modOwn_ProgressBar"
Option Explicit

Public Sub ProgressBar_Initialize_Login(max As Long, indicator As String)
On Error GoTo ErrorHandler
    
    With frmLogin
        .pgbRetrieving.Visible = True
        .lblIndicator.Visible = True
        .pgbRetrieving.min = 0
        .pgbRetrieving.value = 0
        .pgbRetrieving.max = max
        .lblIndicator.ForeColor = vbWhite
        .lblIndicator = indicator
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ProgressBar_Initialize_Login: " & Err.Description & " " & max)
    Resume ExitFromSub
End Sub

'Public Sub ProgressBar_Initialize_Player(max As Long, indicator As String)
'On Error GoTo ErrorHandler
'
'        With frm42SoundBrowser
'            statusIndicatorElse = True
'            ErrorString = ""
'            .pgbRetrieving.Visible = True
'            '.lblIndicator.Visible = True
'            .pgbRetrieving.Min = 0
'            .pgbRetrieving.value = 0
'            .pgbRetrieving.max = max
'            .lblIndicator.ForeColor = &HE0E0E0       '&H808080
'            .lblIndicator = indicator
'            tempIndication = indicator
'            'Screen.MousePointer = vbHourglass
'        End With
'
'ExitFromSub:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "ProgressBar_Initialize_Player: " & Err.Number & " " & max)
'    Resume ExitFromSub
'End Sub

Public Sub ProgressBar_Close_Login()
On Error GoTo ErrorHandler

    With frmLogin
        .pgbRetrieving.Visible = False
        .lblIndicator.Caption = ""
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ProgressBar_Close_Login: " & Err.Number)
    Resume ExitFromSub
End Sub

'Public Sub ProgressBar_Close_Player()
'On Error GoTo ErrorHandler
'
'    With frm42SoundBrowser
'        .pgbRetrieving.Visible = False
'        .lblIndicator.Caption = ""
'        tempIndication = ""
'        statusIndicatorElse = False
'    End With
'
'ExitFromSub:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "ProgressBar_Close: " & Err.Number)
'    Resume ExitFromSub
'End Sub

Public Sub ProgressBar_Set_Login(value As Long, showValue As String)
On Error GoTo ErrorHandler
    
    If App.LogMode = 0 Then showValue = "(" & Str(value) & ") " & showValue
    
    With frmLogin
        If value < .pgbRetrieving.max Then
            .pgbRetrieving.value = value
            .lblIndicator.Caption = showValue
        End If
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "ProgressBar_Set_Login: " & Err.Number)
    Resume ExitFromSub
End Sub

'Public Sub ProgressBar_Set_Player(value As Long, showValue As String)
'On Error GoTo ErrorHandler
'
'    If value < frm42SoundBrowser.pgbRetrieving.max Then frm42SoundBrowser.pgbRetrieving.value = value
'
'ExitFromSub:
'    Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "ProgressBar_Set_Player: " & Err.Number)
'    Resume ExitFromSub
'End Sub
