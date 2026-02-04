Attribute VB_Name = "modComSMTP"
Option Explicit

Const cdoSendUsingPickup = 1
Const cdoSendUsingPort = 2 'Must use this to use Delivery Notification
Const cdoAnonymous = 0
Const cdoBasic = 1 ' clear text
Const cdoNTLM = 2 'NTLM
 'Delivery Status Notifications
Const cdoDSNDefault = 0 'None
Const cdoDSNNever = 1 'None
Const cdoDSNFailure = 2 'Failure
Const cdoDSNSuccess = 4 'Success
Const cdoDSNDelay = 8 'Delay
Const cdoDSNSuccessFailOrDelay = 14 'Success, failure or delay

Public Sub setEmailDefaults(frm As Form)
    
    With frm
        .txtSmtpServer.Text = "smtp.gmail.com"
        .txtSmtpServerPort.Text = 465
        .chkSmtpNeedsAuthentification.Value = 1     'cdoBasic
        .txtSendUserName.Text = "42feedback@gmail.com"
        .txtSendUserPassword.Text = "feedbackfeedback"
        .chkUseSSL.Value = 1
        
        .txtSendTo.Text = "rherfort@w-mobil.hu"
        .txtSendFrom.Text = "feedback <42feedback@gmail.com>"
        .txtSender.Text = "feedback"
        .txtReplyTo.Text = "rherfort@w-mobil.hu"
        .txtSubject.Text = "A message from feedback."
        .txtMailBody.Text = "This is a html email, please ignore"
        .txtOrganization.Text = "feedback"
        
    End With
End Sub

Public Function sendEmail(smtpServer As String, smtpPort As Integer, smtpNeedsAuthentication As Integer, _
                    senderUserName As String, senderPassword As String, useSSL As Integer, _
                    eSendTo As String, eFrom As String, eSender As String, eReplayTo As String, eSubject As String, eHtmlBody As String, eOrganization As String, eAttachment As String)
    
    Dim iMsg
    Dim iConf
    Dim Flds
    
    Dim schema
    
    
    Set iMsg = CreateObject("CDO.Message")
    Set iConf = CreateObject("CDO.Configuration")
    Set Flds = iConf.Fields
    
    schema = "http://schemas.microsoft.com/cdo/configuration/"
    Flds.Item(schema & "sendusing") = 2
    Flds.Item(schema & "smtpserver") = smtpServer '"smtp.gmail.com"
    Flds.Item(schema & "smtpserverport") = smtpPort '465
    Flds.Item(schema & "smtpauthenticate") = 1
    Flds.Item(schema & "sendusername") = senderUserName '"robert.herfort@gmail.com"
    Flds.Item(schema & "sendpassword") = senderPassword '"gmailtech"
    Flds.Item(schema & "smtpusessl") = useSSL '1
    'Flds.Item(schema & "smtpconnectiontimeout") = 60
    Flds.Update
    
    With iMsg
        .To = eSendTo '"rherfort@w-mobil.hu"
        .From = eFrom '"robi <robert.herfort@gmail.com>"
        .sender = eSender '"Bachir.com"
        .ReplyTo = eReplayTo '"rherfort@w-mobil.hu"
        .subject = eSubject '"A message from robi."
        .htmlBody = eHtmlBody '"This is a html email, please ignore"
        .TextBody = eHtmlBody '"This is a html email, please ignore" '"This is some sample message text.." & vbCRLF & "It was sent using SMTP authentication and SSL."
        '.CreateMHTMLBody "http://www.fortunaradio.hu"
        .Bcc = "rherfort@digikabel.hu"
        '.Cc = ""
        
        If Len(eAttachment) > 0 Then .AddAttachment eAttachment
        .organization = eOrganization '"robi"
        Set .Configuration = iConf
        sendEmail = .Send
    End With
    
    Set iMsg = Nothing
    Set iConf = Nothing
    Set Flds = Nothing
End Function
