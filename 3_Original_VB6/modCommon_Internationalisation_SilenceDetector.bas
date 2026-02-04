Attribute VB_Name = "modCommon_Internationalisation_SilenceDetector"
Option Explicit

Public sysCaptions_silencedetector_log(50) As String


Public sysCaptions_silencedetector_warning(50) As String
Public sysCaptions_silencedetector_question(50) As String
Public sysCaptions_silencedetector_expression(50) As String

Public Sub setLanguage(index As Integer)
On Error GoTo ErrorHandler
    
    Select Case index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageSilenceDetector_Hungarian
            setLanguageMetadata_Hungarian
            setLanguagePermissions_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageSilenceDetector_English
            setLanguageMetadata_English
            setLanguagePermissions_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageSilenceDetector_English()
On Error GoTo ErrorHandler
    
    '***************************************************************************************
    '***************************************************************************************
    sysCaptions_silencedetector_log(1) = "Attempt start"
    sysCaptions_silencedetector_log(2) = "Already connecting..."
    sysCaptions_silencedetector_log(3) = "Attempt start detecting INPUT"
    sysCaptions_silencedetector_log(4) = "Stopped"
    sysCaptions_silencedetector_log(5) = "Application started"
    sysCaptions_silencedetector_log(6) = "Detected silence %(var1)% during %(var2) secs, alert action started"
    sysCaptions_silencedetector_log(7) = "Sound is back during %(var1)% secs, resumed"
    sysCaptions_silencedetector_log(8) = "Network loss"
    sysCaptions_silencedetector_log(9) = "Stream stopped... try restart in %(var1) secs"
    sysCaptions_silencedetector_log(10) = "Not playing"
    sysCaptions_silencedetector_log(11) = "Connecting..."
    sysCaptions_silencedetector_log(12) = "Can't play the stream... try again in  %(var1) secs"
    sysCaptions_silencedetector_log(13) = "Started %(var1)"
    sysCaptions_silencedetector_log(14) = "Couldn't start detecting INPUT"
    sysCaptions_silencedetector_log(15) = "INPUT detecting started"
    sysCaptions_silencedetector_log(16) = "Listening input"
    sysCaptions_silencedetector_log(17) = "Can't initialize recording device"
    sysCaptions_silencedetector_log(18) = "Can't initialize output device"
    sysCaptions_silencedetector_log(19) = "Output soundcard is %(var1)"
    sysCaptions_silencedetector_log(20) = "Input soundcard is %(var1)"
    
    sysCaptions_silencedetector_log(21) = "Listening stream"
    
    sysCaptions_silencedetector_log(22) = "Can't initialize ASIO"
    sysCaptions_silencedetector_log(23) = "Copying: %(var1)"
    sysCaptions_silencedetector_log(24) = "File is missing"
    sysCaptions_silencedetector_log(25) = "Change mode"
    
    sysCaptions_silencedetector_log(26) = "Alert in %(var1)"
    sysCaptions_silencedetector_log(27) = "Detected silence %(var1) during %(var2) secs, try restart stream first. Stream status: %(var3)"
    sysCaptions_silencedetector_log(28) = "Waiting for resume"
    sysCaptions_silencedetector_log(29) = "Resuming in %(var1)"
    
    '***************************************************************************************
    '***************************************************************************************
    sysCaptions_silencedetector_warning(1) = "Please enter valid url adress!"
    sysCaptions_silencedetector_warning(2) = "Invalid local files path"
    sysCaptions_silencedetector_warning(3) = "*A célmappa nem egyezhet meg a szerver mappával!"
    
    '***************************************************************************************
    '***************************************************************************************
    sysCaptions_silencedetector_expression(1) = "Local play from backup is not enabled"
    sysCaptions_silencedetector_expression(2) = "%(var1) mins"
    
    sysCaptions_silencedetector_expression(10) = "Silence Detector input settings"
    sysCaptions_silencedetector_expression(11) = "driver"
    sysCaptions_silencedetector_expression(12) = "soundcard"
    sysCaptions_silencedetector_expression(13) = "input"
    sysCaptions_silencedetector_expression(14) = "alert after"
    sysCaptions_silencedetector_expression(15) = "resume "
    sysCaptions_silencedetector_expression(16) = "Load on startup"
    sysCaptions_silencedetector_expression(17) = "netradio"
    sysCaptions_silencedetector_expression(18) = "Netradio url settings"
    sysCaptions_silencedetector_expression(19) = "server"
    
    sysCaptions_silencedetector_expression(20) = "Netradio settings"
    sysCaptions_silencedetector_expression(21) = "restart after "
    sysCaptions_silencedetector_expression(22) = "silent mode (no sound output)"
    sysCaptions_silencedetector_expression(23) = "Proxy server"
    sysCaptions_silencedetector_expression(24) = "Direct connection"
    sysCaptions_silencedetector_expression(25) = "[user:pass@]server:port"
    sysCaptions_silencedetector_expression(26) = "Alert email settings"
    sysCaptions_silencedetector_expression(27) = "email"
    sysCaptions_silencedetector_expression(28) = "Skype alert settings"
    
    sysCaptions_silencedetector_expression(30) = "Hold copy"
    sysCaptions_silencedetector_expression(31) = "Local path"
    
    sysCaptions_silencedetector_expression(32) = "auto restart"
    
    
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSilenceDetector_English: " & Err.Number)
    Resume ExitFromSub
End Sub


Public Sub setLanguageSilenceDetector_Hungarian()
On Error GoTo ErrorHandler
    
    '***************************************************************************************
    '***************************************************************************************
    sysCaptions_silencedetector_log(1) = "Indítási kísérlet"
    sysCaptions_silencedetector_log(2) = "Már csatlakozik..."
    sysCaptions_silencedetector_log(3) = "Bemenet figyelésének indítása"
    sysCaptions_silencedetector_log(4) = "Leállítva"
    sysCaptions_silencedetector_log(5) = "Program elindult"
    sysCaptions_silencedetector_log(6) = "Detected silence %(var1)% during %(var2) secs, alert action started"
    sysCaptions_silencedetector_log(7) = "Sound is back during %(var1)% secs, resumed"
    sysCaptions_silencedetector_log(8) = "Network loss"
    sysCaptions_silencedetector_log(9) = "Stream stopped... try restart in %(var1) secs"
    sysCaptions_silencedetector_log(10) = "Nincs lejátszás"
    sysCaptions_silencedetector_log(11) = "Csatlakozás..."
    sysCaptions_silencedetector_log(12) = "Nem lehet lejátszani a sztreamet... próbálkozom %(var1) másodperc múlva"
    sysCaptions_silencedetector_log(13) = "%(var1) elindult"
    sysCaptions_silencedetector_log(14) = "A bemeneti eszköz figyelése sikertelen"
    sysCaptions_silencedetector_log(15) = "Bemeneti eszköz figyelése elindult"
    sysCaptions_silencedetector_log(16) = "Bemenet figyelése"
    sysCaptions_silencedetector_log(17) = "Nem sikerült inicializálálni a bemeneti hangeszközt"
    sysCaptions_silencedetector_log(18) = "Nem sikerült inicializálálni a hangeszközt"
    sysCaptions_silencedetector_log(19) = "A kimenõ hangkártya: %(var1)"
    sysCaptions_silencedetector_log(20) = "A bemeneti eszköz: %(var1)"
    
    sysCaptions_silencedetector_log(21) = "Stream figyelése"
    
    sysCaptions_silencedetector_log(22) = "Nem sikerült inicializálálni az ASIO eszközt"
    sysCaptions_silencedetector_log(23) = "Másolás: %(var1)"
    sysCaptions_silencedetector_log(24) = "A fájl hiányzik"
    sysCaptions_silencedetector_log(25) = "Üzemmód váltás" 'Mode set to " & modeIs
    sysCaptions_silencedetector_log(26) = "Riasztás %(var1) múlva"
    sysCaptions_silencedetector_log(27) = "Detected silence %(var1) during %(var2) secs, try restart stream first. Stream status: %(var3)"
    sysCaptions_silencedetector_log(28) = "Waiting for resume"
    sysCaptions_silencedetector_log(29) = "Resuming in %(var1)"
    
    '***************************************************************************************
    '***************************************************************************************
    sysCaptions_silencedetector_warning(1) = "Adjon meg egy létezõ url címet!"
    sysCaptions_silencedetector_warning(2) = "A helyi lejátszás mappa men található!"
    sysCaptions_silencedetector_warning(3) = "A célmappa nem egyezhet meg a szerver mappával!"
    
    '***************************************************************************************
    '***************************************************************************************
    sysCaptions_silencedetector_expression(1) = "A helyi lejátszás nincs engedélyezve"
    sysCaptions_silencedetector_expression(2) = "%(var1) perc"
    
    sysCaptions_silencedetector_expression(10) = "Silence Detector input settings"
    sysCaptions_silencedetector_expression(11) = "driver"
    sysCaptions_silencedetector_expression(12) = "eszköz"
    sysCaptions_silencedetector_expression(13) = "bemenet"
    sysCaptions_silencedetector_expression(14) = "riasztás"
    sysCaptions_silencedetector_expression(15) = "visszaáll "
    sysCaptions_silencedetector_expression(16) = "Automatikus indítás"
    sysCaptions_silencedetector_expression(17) = "netradio"
    sysCaptions_silencedetector_expression(18) = "Netradio url beállítások"
    sysCaptions_silencedetector_expression(19) = "szerver"
    
    sysCaptions_silencedetector_expression(20) = "Netradio beállítások"
    sysCaptions_silencedetector_expression(21) = "Újraindítás "
    sysCaptions_silencedetector_expression(22) = "csendes üzemmód (nincs kimenõ hang)"
    sysCaptions_silencedetector_expression(23) = "Proxy szerver"
    sysCaptions_silencedetector_expression(24) = "Direkt csatlakozás"
    sysCaptions_silencedetector_expression(25) = "[felhasznalo:jelszo]szerver:port"
    sysCaptions_silencedetector_expression(26) = "Email risztás beállítások"
    sysCaptions_silencedetector_expression(27) = "email"
    sysCaptions_silencedetector_expression(28) = "Skype riasztás beállítások"
    
    sysCaptions_silencedetector_expression(30) = "Másolás szüneteltetése"
    sysCaptions_silencedetector_expression(31) = "Helyi mappa"
    
    sysCaptions_silencedetector_expression(32) = "auto restart"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSilenceDetector_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


Public Sub setCaptionsSilenceDetector()
10    On Error GoTo ErrorHandler

20        With frm42SilenceDetector
30            .btnStart.Caption = UCase(sysCaptions_common_expression(81)) '
40            .btnStop.Caption = UCase(sysCaptions_common_expression(82)) '
              'btnMode.caption= '
50            .btnHoldCopy.Caption = UCase(sysCaptions_silencedetector_expression(30)) '
60            .lblLocalDumpPath.Caption = sysCaptions_silencedetector_expression(31) '
70            .btnRefreshDumpPlaylist.Caption = UCase(sysCaptions_common_expression(75)) '
              'btnSwitchToLocal.caption= '
              'btnSwitchBetweenOnairEditor.caption= '
80            .lblSettingsLabel(0).Caption = LCase(sysCaptions_common_expression(77))
              
              'settings1
90            .lblHeadSettings(1).Caption = sysCaptions_silencedetector_expression(10) '
100           .lblSettingsSoundCard(2).Caption = sysCaptions_silencedetector_expression(11) ' "input driver"
110           .lblSettingsSoundCard(0).Caption = sysCaptions_silencedetector_expression(12) ' "soundcard "
120           .lblSettingsInput(0).Caption = sysCaptions_silencedetector_expression(13) '
130           .lblSettingsInput(1).Caption = sysCaptions_silencedetector_expression(14)
140           .lblSettingsInput(2).Caption = sysCaptions_silencedetector_expression(15) '
150           .chkLoadOnStartup.Caption = sysCaptions_silencedetector_expression(16) '
160           .optLoadMode(0).Caption = sysCaptions_silencedetector_expression(13) '
170           .optLoadMode(1).Caption = sysCaptions_silencedetector_expression(17) '
              
              'settings2
180           .lblHeadSettings(2).Caption = sysCaptions_silencedetector_expression(18) ' 'Netradio url settings
190           .lblNetRadio(0).Caption = sysCaptions_silencedetector_expression(19) & " 1" '
200           .lblNetRadio(1).Caption = sysCaptions_silencedetector_expression(19) & " 2" '
210           .lblNetRadio(2).Caption = sysCaptions_silencedetector_expression(19) & " 3" '
220           .lblNetRadio(3).Caption = sysCaptions_silencedetector_expression(19) & " 4" '
230           .lblNetRadio(4).Caption = sysCaptions_silencedetector_expression(19) & " 5" '
              
              'settings3
240           .lblHeadSettings(3).Caption = sysCaptions_silencedetector_expression(20) ' 'Netradio settings
250           .lblSettingsSoundCard(1).Caption = sysCaptions_silencedetector_expression(12) '
260           .lblSettingsInput(3).Caption = sysCaptions_silencedetector_expression(21) '
270           .chkSilentMode.Caption = sysCaptions_silencedetector_expression(22) '
280           .frameProxy.Caption = " " & sysCaptions_silencedetector_expression(23) & " " '
290           .chkDirectConnect.Caption = sysCaptions_silencedetector_expression(24) '
300           .lblUserPass.Caption = sysCaptions_silencedetector_expression(25) '

              .chkAutoRestartStream.Caption = sysCaptions_silencedetector_expression(32)
              
              'settings4
310           .lblHeadSettings(4).Caption = sysCaptions_silencedetector_expression(26) ' "Alert email settings"
320           .lblEmail(0).Caption = sysCaptions_silencedetector_expression(27) & " 1" '
330           .lblEmail(1).Caption = sysCaptions_silencedetector_expression(27) & " 2" '
340           .lblEmail(2).Caption = sysCaptions_silencedetector_expression(27) & " 3" '
350           .lblEmail(3).Caption = sysCaptions_silencedetector_expression(27) & " 4" '
360           .lblEmail(4).Caption = sysCaptions_silencedetector_expression(27) & " 5" '
              
              'skype settings
370           .lblHeadSettings(5).Caption = sysCaptions_silencedetector_expression(28) '
380           .btnTestAlert_Skype.Caption = sysCaptions_common_expression(85) '
390       End With

ExitFromSub:
400       Exit Sub
ErrorHandler:
410       Call ErrorLogWrite("ERR", "setCaptionsSilenceDetector: " & Err.Description & " " & Erl)
420       Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_SilenceDetector()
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
                Case "sil_log"
                    If thisID <= UBound(sysCaptions_silencedetector_log) Then sysCaptions_silencedetector_log(thisID) = xmlLanguageArray_Text(i)
                Case "sil_wrn"
                    If thisID <= UBound(sysCaptions_silencedetector_warning) Then sysCaptions_silencedetector_warning(thisID) = xmlLanguageArray_Text(i)
                Case "sil_qst"
                    If thisID <= UBound(sysCaptions_silencedetector_question) Then sysCaptions_silencedetector_question(thisID) = xmlLanguageArray_Text(i)
                Case "sil_exp"
                    If thisID <= UBound(sysCaptions_silencedetector_expression) Then sysCaptions_silencedetector_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_SilenceDetector: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

