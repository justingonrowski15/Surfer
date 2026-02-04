Attribute VB_Name = "modComLogin"
Option Explicit

Public Sub setLoginCaptions(ByVal callerForm As Form)
On Error GoTo ErrorHandler
    
    With callerForm
        .lblLogin.Caption = sysCaptions_common_expression(40) & " "
        .lblPassword.Caption = sysCaptions_common_expression(41) & " "
        .OKButton.Caption = sysCaptions_common_expression(42)
        .CancelButton.Caption = sysCaptions_common_expression(43)
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWriteLogin("ERR", "setLoginCaptions: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub ErrorLogWriteLogin(flag As String, ErrorString As String)
    
    On Error GoTo ErrorHandler
    
    Dim file_name As String
    Dim fnum As Long
    Dim ErrorS As String
    
    fnum = FreeFile
    file_name = defErrorLogPath & "error-login-" & defApplicationName & "_" & Format(Date, "yyMMdd") & ".err"
    
    ErrorS = flag & vbTab & Format(Now, "yyyy.mm.dd HH:mm:ss") & vbTab & ErrorString
    
    Open file_name For Append As fnum
    Write #fnum, ErrorS
    
    Close #fnum

ExitFromSub:
    Exit Sub
ErrorHandler:
    Close #fnum
    Resume ExitFromSub
End Sub

Public Sub initLogin(ByVal callerForm As Form)
10    On Error GoTo ErrorHandler
          
20        With callerForm
30            .Width = 9030
40            .Height = 5445
              
50            .lblLoginMover.BackStyle = 0
          
              
60            .imgLogin(0).Width = 9005
70            .imgLogin(0).Height = 5415
80            .imgLogin(0).Left = 10
90            .imgLogin(0).top = 10
              
100           .imgLogin(1).Width = 9005
110           .imgLogin(1).Height = 5415
120           .imgLogin(1).Left = 10
130           .imgLogin(1).top = 10
              
140           .imgLogin(0).Visible = True
150           .imgLogin(1).Visible = False
              
              ' moved here 20111015
160           .lblLogin.Visible = False
170           .lblPassword.Visible = False
180           .txtUserName.Visible = False
190           .txtPassword.Visible = False
200           .OKButton.Visible = False
210           .CancelButton.Visible = False
              
220           .lblIndicator.Caption = ""
              
230           .ProgressBar1.Visible = False
240           .pgbRetrieving.Visible = False
250       End With
          
260   Exit Sub
ErrorHandler:
270       Call ErrorLogWriteLogin("ERR", "initLogin: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub showLogin(ByVal callerForm As Form, Index As Integer)
On Error GoTo ErrorHandler
    
    With callerForm
        If Index = 0 Then
            .imgLogin(0).Visible = True
            .imgLogin(1).Visible = False
        
            .txtUserName.text = ""
            .txtPassword.text = ""
        
            .lblLogin.Visible = True
            .lblPassword.Visible = True
            
            .txtUserName.Visible = True
            .txtPassword.Visible = True
            
            .OKButton.Visible = True
            .CancelButton.Visible = True
            
            Call setButton(.OKButton, True, btnColorOrange)
            Call setButton(.CancelButton, True, btnColorGray)
            
            .lblIndicator.Caption = ""
            
            .ProgressBar1.Visible = False
            .pgbRetrieving.Visible = False
        
        ElseIf Index = 1 Then
            .imgLogin(0).Visible = False
            .imgLogin(1).Visible = True
        
            .lblLogin.Visible = False
            .lblPassword.Visible = False
            .txtUserName.Visible = False
            .txtPassword.Visible = False
            
            .OKButton.Visible = False
            .CancelButton.Visible = False
            
            .lblIndicator.Caption = getLoginDisplayText(defLanguage)
            
            .ProgressBar1.top = 2595
            .ProgressBar1.Left = 165
            .ProgressBar1.Width = 8680
            'ProgressBar1.Visible = True
            
            .pgbRetrieving.top = 2595
            .pgbRetrieving.Left = 165
            .pgbRetrieving.Width = 8680
            .pgbRetrieving.Visible = True
            
        ElseIf Index = 2 Then
            .lblLogin.Visible = False
            .lblPassword.Visible = False
            .txtUserName.Visible = False
            .txtPassword.Visible = False
            .OKButton.Visible = False
            .CancelButton.Visible = False
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWriteLogin("ERR", "showLogin: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

