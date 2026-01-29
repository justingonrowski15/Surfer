Attribute VB_Name = "modCommon_Internationalisation_SwitchOut"
Option Explicit

Public sysCaptions_switchout_log(40) As String

Public sysCaptions_switchout_expression(30) As String
Public sysCaptions_switchout_warning(20) As String



Public Sub setLanguage(index As Integer)
On Error GoTo ErrorHandler
   
    Select Case index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageSwitchOut_Hungarian
            setLanguageMetadata_Hungarian
            setLanguagePermissions_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageSwitchOut_English
            setLanguageMetadata_English
            setLanguagePermissions_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageSwitchOut_English()
On Error GoTo ErrorHandler
    
    ' log
    sysCaptions_switchout_log(0) = "Starting Player"
    sysCaptions_switchout_log(1) = ""
    sysCaptions_switchout_log(2) = "Stop player"
    sysCaptions_switchout_log(3) = "Start program manually"
    sysCaptions_switchout_log(4) = "Application started"
    sysCaptions_switchout_log(5) = "Signal from satellite"
    sysCaptions_switchout_log(6) = "Check local window"
    sysCaptions_switchout_log(7) = "*Switch program kapcsolása"
    sysCaptions_switchout_log(8) = "Start program"
    sysCaptions_switchout_log(9) = "No connection with Player"
    sysCaptions_switchout_log(10) = "*Az átkapcsolás helyi mûsorra befejezõdött"
    sysCaptions_switchout_log(11) = "*Az átkapcsolás külsõ mûsorra befejezõdött"
    sysCaptions_switchout_log(12) = "Reload timing data"
    sysCaptions_switchout_log(13) = "Attempt to reconnect Player"
    sysCaptions_switchout_log(14) = "Not existing serial port"
    sysCaptions_switchout_log(15) = "*Átkapcsolás helyi mûsorra indítása"
    sysCaptions_switchout_log(16) = "*Átkapcsolás külsõ mûsorra indítása"
    sysCaptions_switchout_log(17) = "Timing activated"
    sysCaptions_switchout_log(18) = "Timing inactivated"
    sysCaptions_switchout_log(19) = "ORM xml diszpó letöltése"
    sysCaptions_switchout_log(20) = "ORM: paralell port command %(var1) arrived on register %(var2)"
    sysCaptions_switchout_log(21) = "ORM: file load into playlist"
    sysCaptions_switchout_log(22) = "ORM: closest block %(var1) is too far %(var2)"
    sysCaptions_switchout_log(23) = "ORM: closest block is %(var1) (%(var2))"
    sysCaptions_switchout_log(24) = "ORM: no items is this block"
    
    sysCaptions_switchout_log(25) = "ORM: playlist for %(var1) loaded"
    sysCaptions_switchout_log(26) = "ORM: total blocks: %(var1)"
    sysCaptions_switchout_log(27) = "ORM: total items: %(var1)"
    sysCaptions_switchout_log(28) = "ORM: preparing block for play"
    
    sysCaptions_switchout_log(29) = "ORM: item started"
    sysCaptions_switchout_log(30) = "ORM: Play PFL"
    
    sysCaptions_switchout_log(31) = "ORM: DTMF recognizer command arrived"

    
    ' warning
    sysCaptions_switchout_warning(1) = "*Nem megfelelõ owner beállítás"
    sysCaptions_switchout_warning(2) = "*Nem megfelelõ InputMaxVolume beállítás"
    sysCaptions_switchout_warning(3) = "*Állítsa be a megfelelõ értékeket az AdminTools programban!"
    sysCaptions_switchout_warning(4) = "Please specify radio in ORM settings"
    
    ' expression
    sysCaptions_switchout_expression(0) = "Local program"
    sysCaptions_switchout_expression(1) = "External program"
    sysCaptions_switchout_expression(2) = "SwitchOver"
    sysCaptions_switchout_expression(3) = "*Lekapcsolás neve"
    
    
    sysCaptions_switchout_expression(6) = "Next local program"
    sysCaptions_switchout_expression(7) = "Next external program"
    sysCaptions_switchout_expression(8) = "%(var1) s"
    
    sysCaptions_switchout_expression(11) = "Volume position by timer table"
    sysCaptions_switchout_expression(12) = "Activate timer"
    sysCaptions_switchout_expression(13) = "Start Player on local"
    sysCaptions_switchout_expression(14) = "Stop Player on external"
    
    sysCaptions_switchout_expression(16) = "RS232 test"
    sysCaptions_switchout_expression(17) = "ORM test"
    sysCaptions_switchout_expression(18) = "Max. block distance"
    sysCaptions_switchout_expression(19) = "Buffer soundbyte"
    sysCaptions_switchout_expression(20) = "Status registers"
    sysCaptions_switchout_expression(21) = "Inverse commands"
    sysCaptions_switchout_expression(22) = "Serial port"
    
    

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSwitchOut_English: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageSwitchOut_Hungarian()
On Error GoTo ErrorHandler
    
    ' log
    sysCaptions_switchout_log(0) = "Player lejátszás indítása"
    sysCaptions_switchout_log(1) = ""
    sysCaptions_switchout_log(2) = "Player lejátszás megállítása"
    sysCaptions_switchout_log(3) = "Mûsor indítása kézzel"
    sysCaptions_switchout_log(4) = "Program elindult"
    sysCaptions_switchout_log(5) = "Vezérlés mûholdról"
    sysCaptions_switchout_log(6) = "Helyi ablak ellenõrzése"
    sysCaptions_switchout_log(7) = "Mûsor kapcsolása"
    sysCaptions_switchout_log(8) = "Mûsor indítása"
    sysCaptions_switchout_log(9) = "Nincs kapcsolat a Playerrel"
    sysCaptions_switchout_log(10) = "Az átkapcsolás helyi mûsorra befejezõdött"
    sysCaptions_switchout_log(11) = "Az átkapcsolás külsõ mûsorra befejezõdött"
    sysCaptions_switchout_log(12) = "Idõzítések újraolvasása"
    sysCaptions_switchout_log(13) = "Újracsatlakozási kísérlet a Playerhez"
    sysCaptions_switchout_log(14) = "Nem létezõ soros port"
    sysCaptions_switchout_log(15) = "Átkapcsolás helyi mûsorra indítása"
    sysCaptions_switchout_log(16) = "Átkapcsolás külsõ mûsorra indítása"
    sysCaptions_switchout_log(17) = "Idõzítés aktiválva"
    sysCaptions_switchout_log(18) = "Idõzítés inaktiválva"
    sysCaptions_switchout_log(19) = "ORM: xml diszpó letöltése"
    sysCaptions_switchout_log(20) = "ORM: párhuzamos port parancs %(var1) érkezett a %(var2) regiszterre"
    sysCaptions_switchout_log(21) = "ORM: fájl betöltése mûsorlistába"
    sysCaptions_switchout_log(22) = "ORM: a legközelebbi blokk (%(var1)) túl távol helyezkedik el (%(var2))"
    sysCaptions_switchout_log(23) = "ORM: a legközelebbi blokk %(var1) (%(var2))"
    sysCaptions_switchout_log(24) = "ORM: a blokk üres"
    
    sysCaptions_switchout_log(25) = "ORM: a %(var1) napra szóló mûsorlista beolvasva"
    sysCaptions_switchout_log(26) = "ORM: összesen %(var1) db blokk"
    sysCaptions_switchout_log(27) = "ORM: összesen %(var1) db hanganyag"
    sysCaptions_switchout_log(28) = "ORM: mûsorlista elõkészítése lejátszásra"
    sysCaptions_switchout_log(29) = "ORM: tétel elindult"
    sysCaptions_switchout_log(30) = "ORM: belehallgatás indítása"
    sysCaptions_switchout_log(31) = "ORM: DTMF recognizer parancs érkezett"
    
    ' warning
    sysCaptions_switchout_warning(1) = "Nem megfelelõ owner beállítás"
    sysCaptions_switchout_warning(2) = "Nem megfelelõ InputMaxVolume beállítás"
    sysCaptions_switchout_warning(3) = "Állítsa be a megfelelõ értékeket az AdminTools programban!"
    sysCaptions_switchout_warning(4) = "Állítsa be a radiót az ORM beállításokban"
    
    ' expression
    sysCaptions_switchout_expression(0) = "Helyi mûsor"
    sysCaptions_switchout_expression(1) = "Külsõ mûsor"
    sysCaptions_switchout_expression(2) = "Lekapcsolás"
    sysCaptions_switchout_expression(3) = "Lekapcsolás neve"
   
   
    sysCaptions_switchout_expression(6) = "Következõ helyi mûsor"
    sysCaptions_switchout_expression(7) = "Következõ külsõ mûsor"
    sysCaptions_switchout_expression(8) = "%(var1) mp"
    
    
    sysCaptions_switchout_expression(11) = "Lekapcsolások a táblázat alapján"
    sysCaptions_switchout_expression(12) = "Idõzítõ aktiválása"
    sysCaptions_switchout_expression(13) = "Player indítása helyi kapcsolásnál"
    sysCaptions_switchout_expression(14) = "Player stop külsõ kapcsolásnál"
    
    sysCaptions_switchout_expression(16) = "RS232 teszt"
    sysCaptions_switchout_expression(17) = "ORM teszt"
    
    sysCaptions_switchout_expression(18) = "Max. blokk távolság"
    sysCaptions_switchout_expression(19) = "Kitöltõ hanganyag"
    sysCaptions_switchout_expression(20) = "Státusz regiszter"
    sysCaptions_switchout_expression(21) = "Inverz parancsok"
    sysCaptions_switchout_expression(22) = "Soros port"

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSwitchOut_Hungarian: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageCaptions()
On Error GoTo ErrorHandler
    
    With frm42SwitchOut
        .cmdTabSelect(0).Caption = UCase(sysCaptions_switchout_expression(2))
        .cmdTabSelect(1).Caption = UCase(sysCaptions_common_expression(77))
        .cmdTabSelect(2).Caption = UCase(sysCaptions_common_expression(108))
        
        .lblSettings_SwitchOut.Caption = "SwitchOut " & sysCaptions_common_expression(77)
        
        
        .chkOnStartup_FindActual.Caption = sysCaptions_switchout_expression(11)
        .chkOnStartup_EnableTimer.Caption = sysCaptions_switchout_expression(12)
        .chkStartPlayer.Caption = sysCaptions_switchout_expression(13)
        .chkStopPlayer.Caption = sysCaptions_switchout_expression(14)
        
        
        .btnTimingMode.Caption = UCase(sysCaptions_common_expression(110))
        
        .btnFoundAndPlayActual.Caption = sysCaptions_switchout_expression(17)
        .btnStopLocal.Caption = sysCaptions_common_expression(82)
        
        .lblSettings_SerialPort.Caption = sysCaptions_switchout_expression(22)
        .cmdCheckSwitchPosition.Caption = UCase(sysCaptions_switchout_expression(16)) ' "SOR. T."
        
        ' ORM
        .lblSettings_ORM.Caption = "ORM " & sysCaptions_common_expression(77)
        .btnLoadPlaylist(0).Caption = sysCaptions_common_expression(75)
        
        .chkOrm_Enabled.Caption = sysCaptions_common_metadata(219)
        .lblOrm_Source.Caption = sysCaptions_common_metadata(264)
        
        .lblOrmSettings_Radio.Caption = sysCaptions_common_metadata(69)
        .lblOrmSettings_TimeDifference.Caption = sysCaptions_switchout_expression(18)
        .lblOrm_PufferSoundByte.Caption = sysCaptions_switchout_expression(19)
        .lblOrm_ParalellPortStatusRegister.Caption = sysCaptions_switchout_expression(20)
        .chkOrm_ParalellPortInverseCommands.Caption = sysCaptions_switchout_expression(21)
        
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageCaptions: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_SwitchOut()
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
                Case "swi_log"
                    If thisID <= UBound(sysCaptions_switchout_log) Then sysCaptions_switchout_log(thisID) = xmlLanguageArray_Text(i)
                Case "swi_exp"
                    If thisID <= UBound(sysCaptions_switchout_expression) Then sysCaptions_switchout_expression(thisID) = xmlLanguageArray_Text(i)
                Case "swi_wrn"
                    If thisID <= UBound(sysCaptions_switchout_warning) Then sysCaptions_switchout_warning(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
   
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_SwitchOut: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub
