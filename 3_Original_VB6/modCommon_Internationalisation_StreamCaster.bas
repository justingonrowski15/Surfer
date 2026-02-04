Attribute VB_Name = "modCommon_Internationalisation_StreamCaster"
Option Explicit

Public sysCaptions_streamcaster_log(20) As String

Public sysCaptions_streamcaster_warning(20) As String
Public sysCaptions_streamcaster_question(20) As String
Public sysCaptions_streamcaster_expression(30) As String


Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageStreamCaster_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageStreamCaster_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageStreamCaster_English()
On Error GoTo ErrorHandler
    
    ' log
    sysCaptions_streamcaster_log(1) = "Attempt streaming..."
    sysCaptions_streamcaster_log(2) = "Couldn't start recording"
    sysCaptions_streamcaster_log(3) = "Couldn't start encoding"
    sysCaptions_streamcaster_log(4) = "Couldn't setup connection with server"
    sysCaptions_streamcaster_log(5) = "Attempt streaming stop.."
    sysCaptions_streamcaster_log(6) = "Streaming stopped OK"
    sysCaptions_streamcaster_log(7) = "Reconnect"
    sysCaptions_streamcaster_log(8) = "The encoder died!"
    sysCaptions_streamcaster_log(9) = "The server connection died!"
    sysCaptions_streamcaster_log(10) = "Disabled title"
    
    sysCaptions_streamcaster_log(11) = "Application started"
    
    ' question
    sysCaptions_streamcaster_question(1) = "Would you like to save changes?"
    
    ' warning
    sysCaptions_streamcaster_warning(1) = "Kilépés elõtt állítsa le a streamelést!"
    
    
    
    ' expression
    sysCaptions_streamcaster_expression(1) = "radio"
    sysCaptions_streamcaster_expression(2) = "web page"
    sysCaptions_streamcaster_expression(3) = "description"
    sysCaptions_streamcaster_expression(4) = "genre"
    sysCaptions_streamcaster_expression(5) = "server"
    sysCaptions_streamcaster_expression(6) = "public"
    sysCaptions_streamcaster_expression(7) = "reconnect"
    sysCaptions_streamcaster_expression(8) = "auto start"
    sysCaptions_streamcaster_expression(9) = "device"
    sysCaptions_streamcaster_expression(10) = "input"
    
    sysCaptions_streamcaster_expression(11) = "bitrate"
    sysCaptions_streamcaster_expression(12) = "RDS file"
    sysCaptions_streamcaster_expression(13) = "restart"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageStreamCaster_English: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageStreamCaster_Hungarian()
On Error GoTo ErrorHandler
    
    ' log
    sysCaptions_streamcaster_log(1) = "Attempt streaming..."
    sysCaptions_streamcaster_log(2) = "Couldn't start recording"
    sysCaptions_streamcaster_log(3) = "Couldn't start encoding"
    sysCaptions_streamcaster_log(4) = "Couldn't setup connection with server"
    sysCaptions_streamcaster_log(5) = "Attempt streaming stop.."
    sysCaptions_streamcaster_log(6) = "Streaming stopped OK"
    sysCaptions_streamcaster_log(7) = "Újracsatlakozás"
    sysCaptions_streamcaster_log(8) = "The encoder died!"
    sysCaptions_streamcaster_log(9) = "The server connection died!"
    sysCaptions_streamcaster_log(10) = "Disabled title"
    
    sysCaptions_streamcaster_log(11) = "Az alkalmazás elindult"
    sysCaptions_streamcaster_log(12) = ""
    sysCaptions_streamcaster_log(13) = ""
    sysCaptions_streamcaster_log(14) = ""
    sysCaptions_streamcaster_log(15) = ""
    sysCaptions_streamcaster_log(16) = ""
    sysCaptions_streamcaster_log(17) = ""
    sysCaptions_streamcaster_log(18) = ""
    sysCaptions_streamcaster_log(19) = ""
    
    sysCaptions_streamcaster_log(20) = ""
    
    ' question
    sysCaptions_streamcaster_question(1) = "Menti a beállításokat?"
    
    'warning
    sysCaptions_streamcaster_warning(1) = "Kilépés elõtt állítsa le a streamelést!"
    
    
    ' expression
    sysCaptions_streamcaster_expression(1) = "rádió neve"
    sysCaptions_streamcaster_expression(2) = "holnap címe"
    sysCaptions_streamcaster_expression(3) = "leírás"
    sysCaptions_streamcaster_expression(4) = "stílus"
    sysCaptions_streamcaster_expression(5) = "szerver"
    sysCaptions_streamcaster_expression(6) = "publikus"
    sysCaptions_streamcaster_expression(7) = "újracsatlakozás"
    sysCaptions_streamcaster_expression(8) = "automatikus indítás"
    sysCaptions_streamcaster_expression(9) = "hangkártya"
    sysCaptions_streamcaster_expression(10) = "bemenet"
    
    sysCaptions_streamcaster_expression(11) = "bitráta"
    sysCaptions_streamcaster_expression(12) = "RDS  fájl"
    sysCaptions_streamcaster_expression(13) = "újraindítás"
    sysCaptions_streamcaster_expression(14) = ""
    sysCaptions_streamcaster_expression(15) = ""
    sysCaptions_streamcaster_expression(16) = ""
    sysCaptions_streamcaster_expression(17) = ""
    sysCaptions_streamcaster_expression(18) = ""
    sysCaptions_streamcaster_expression(19) = ""
    sysCaptions_streamcaster_expression(20) = ""
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageStreamCaster_Hungarian: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsStreamCaster()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    
    With frm42StreamCaster
        For i = 0 To 3
            '
            .lblTitle(i).Caption = ""
            .lblPerformer(i).Caption = ""
            
            
            
            ' settings
            '1
            .lblSettingsRadio(i).Caption = sysCaptions_streamcaster_expression(1) '"rádió neve"
            .lblSettingsWeb(i).Caption = sysCaptions_streamcaster_expression(2) ' "holnap címe"
            .lblSettingsDescription(i).Caption = sysCaptions_streamcaster_expression(3)
            .lblSettingsGenre(i).Caption = sysCaptions_streamcaster_expression(4)
            
            '2
            .lblSettingsServer(i).Caption = sysCaptions_streamcaster_expression(5) ' "szerver"
            .lblSettingsPassword(i).Caption = Replace$(LCase(sysCaptions_common_expression(41)), ":", "") ' = "JELSZÓ:"
            .chkIsPublicCast(i).Caption = sysCaptions_streamcaster_expression(6) ' "publikus"
            .chkReconnect(i).Caption = sysCaptions_streamcaster_expression(7) ' "újracsatlakozás"
            .chkAutoStart(i).Caption = sysCaptions_streamcaster_expression(8) ' "automatikus indítás"
            
            '3
            .lblSettingsSoundCard(i).Caption = sysCaptions_streamcaster_expression(9) '"hangkártya"
            .lblSettingsInput(i).Caption = sysCaptions_streamcaster_expression(10) '"bemenet"
            .lblSettingsBitrate(i).Caption = sysCaptions_streamcaster_expression(11) ' "bitráta"
            
            
            '4
            .lblSettingsExternalFile(i).Caption = sysCaptions_streamcaster_expression(12) ' "RDS  fájl"
            .lblSettingsRestart(i).Caption = sysCaptions_streamcaster_expression(13) '"újraindítás"
            
            
            ' bottom
            .lblSettingsLabel(i).Caption = LCase(sysCaptions_common_expression(77)) 'beállítás
        Next i
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsStreamCaster: " & Err.Number)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_StreamCaster()
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim thisKey As String
    Dim thisID As Long
    
    If (Not xmlLanguageArray_ID) = True Then
    
    Else
        For i = LBound(xmlLanguageArray_ID) To UBound(xmlLanguageArray_ID)
            thisKey = Left$(xmlLanguageArray_ID(i), 7)
            thisID = checkNumeric(Mid$(xmlLanguageArray_ID(i), 9, 3))
            
            Select Case thisKey
                Case "cas_log"
                    If thisID <= UBound(sysCaptions_streamcaster_log) Then sysCaptions_streamcaster_log(thisID) = xmlLanguageArray_Text(i)
                Case "cas_wrn"
                    If thisID <= UBound(sysCaptions_streamcaster_warning) Then sysCaptions_streamcaster_warning(thisID) = xmlLanguageArray_Text(i)
                Case "cas_qst"
                    If thisID <= UBound(sysCaptions_streamcaster_question) Then sysCaptions_streamcaster_question(thisID) = xmlLanguageArray_Text(i)
                Case "cas_exp"
                    If thisID <= UBound(sysCaptions_streamcaster_expression) Then sysCaptions_streamcaster_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_StreamCaster: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
