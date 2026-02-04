Attribute VB_Name = "modFadeEditor_Common_PFLOptions"
Option Explicit

''***************************************************************************************************************************************
''*** Track options settings
''***************************************************************************************************************************************
'Public Sub resetTrackOptionsColors()
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        ' track
'        .btnTrackVolume(1).backColor = &H808080: .btnTrackVolume(1).TextColor = &H80000005
'        .btnTrackVolume(2).backColor = &H808080: .btnTrackVolume(2).TextColor = &H80000005
'        .btnTrackVolume(3).backColor = &H808080: .btnTrackVolume(3).TextColor = &H80000005
'
'        ' dropin
'        .btnDropInVolume.backColor = &H808080: .btnDropInVolume.TextColor = &H80000005
'
'        ' dropin duck
'        .btnDropInDuckVolume.backColor = &H808080: .btnDropInDuckVolume.TextColor = &H80000005
'        .btnDropInDuckStart.backColor = &H808080: .btnDropInDuckStart.TextColor = &H80000005
'        .btnDropInDuckEnd.backColor = &H808080: .btnDropInDuckEnd.TextColor = &H80000005
'
'        .btnDropInDuckNextVolume.backColor = &H808080: .btnDropInDuckNextVolume.TextColor = &H80000005
'
'        ' track 1/3 duck
'        .btnDuckVolume.backColor = &H808080: .btnDuckVolume.TextColor = &H80000005
'        .btnDuckStart.backColor = &H808080: .btnDuckStart.TextColor = &H80000005
'        .btnDuckEnd.backColor = &H808080: .btnDuckEnd.TextColor = &H80000005
'
'        .btnDuckNextVolume.backColor = &H808080: .btnDuckNextVolume.TextColor = &H80000005
'
'        ' clx
'        .btnCLXBegEndVolume(1).backColor = &H808080: .btnCLXBegEndVolume(1).TextColor = &H80000005
'        .btnCLXItemVolume(1).backColor = &H808080: .btnCLXItemVolume(1).TextColor = &H80000005
'        .btnCLXUnderlayVolume(1).backColor = &H808080: .btnCLXUnderlayVolume(1).TextColor = &H80000005
'
'        .btnCLXBegEndVolume(2).backColor = &H808080: .btnCLXBegEndVolume(2).TextColor = &H80000005
'        .btnCLXItemVolume(2).backColor = &H808080: .btnCLXItemVolume(2).TextColor = &H80000005
'        .btnCLXUnderlayVolume(2).backColor = &H808080: .btnCLXUnderlayVolume(2).TextColor = &H80000005
'
'        .btnCLXBegEndVolume(3).backColor = &H808080: .btnCLXBegEndVolume(3).TextColor = &H80000005
'        .btnCLXItemVolume(3).backColor = &H808080: .btnCLXItemVolume(3).TextColor = &H80000005
'        .btnCLXUnderlayVolume(3).backColor = &H808080: .btnCLXUnderlayVolume(3).TextColor = &H80000005
'
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "resetTrackOptionsColors: " & Err.Number)
'End Sub
'
''***************************************************************************************************************************************
''*** TRACK
''***************************************************************************************************************************************
'Public Sub setPFLOptionsTrackVolume(Index As Integer, newVolume As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newVolume > 4 Then Exit Sub
'        If newVolume < -9 Then Exit Sub
'
'        pfl_intVolume(Index) = newVolume
'        pfl_Volume(Index) = SetVolume(pfl_intVolume(Index))
'        .btnTrackVolume(Index).Caption = pfl_intVolume(Index) & " dB"
'
'        If pfl_isCLX(Index) = 0 Then
'            If BASS_ChannelIsActive(PFL_Handle(Index)) Then Call BASS_ChannelSetAttributes(PFL_Handle(Index), -1, pfl_Volume(Index), -101)
'        Else
'            If BASS_ChannelIsActive(PFL_ClxBegHandle(Index)) Then Call BASS_ChannelSetAttributes(PFL_ClxBegHandle(Index), -1, pfl_Volume(Index), -101)
'            If BASS_ChannelIsActive(PFL_ClxEndHandle(Index)) Then Call BASS_ChannelSetAttributes(PFL_ClxEndHandle(Index), -1, pfl_Volume(Index), -101)
'        End If
'
'        .asxTracksChanged.Caption = time
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsTrackVolume: " & Err.Number & "  " & Erl)
'End Sub
'
''***************************************************************************************************************************************
''*** TRACK duck
''***************************************************************************************************************************************
'Public Sub setPFLOptionsDuckVolume(newVolume As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newVolume > 0 Then Exit Sub
'        If newVolume < -9 Then Exit Sub
'
'        defDuckIntVolume = newVolume
'        .btnDuckVolume.Caption = newVolume & " dB"
'
'        'Call .setTrackDuckComponentSize(1, .lnSoundNextCue(1).x1, .fraTrack(2).Width, pfl_DuckStart(2), pfl_DuckEnd(2), pfl_intDuck(2))
'        'Call .setTrackDuckComponentSize(3, 0, .fraTrack(2).Width - .lnSoundNextCue(2).x1 + (pfl_newStartCue(3) / trackLengthDiv), pfl_DuckStart(2), pfl_DuckEnd(2), pfl_intDuck_Next(2))
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsDuckVolume: " & Err.Number & "  " & Erl)
'End Sub
'
'Public Sub setPFLOptionsDuckStartLength(newLength As Long)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newLength > 2000 Then Exit Sub
'        If newLength < 100 Then Exit Sub
'
'        defDuckStart = newLength
'        .btnDuckStart.Caption = newLength / 1000 & " s"
'
'        'Call .setTrackDuckComponentSize(1, .lnSoundNextCue(1).x1, .fraTrack(2).Width, pfl_DuckStart(2), pfl_DuckEnd(2), pfl_intDuck(2))
'        'Call .setTrackDuckComponentSize(3, 0, .fraTrack(2).Width - .lnSoundNextCue(2).x1 + (pfl_newStartCue(3) / trackLengthDiv), pfl_DuckStart(2), pfl_DuckEnd(2), pfl_intDuck_Next(2))
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsDuckStartVolume: " & Err.Number & "  " & Erl)
'End Sub
'
'Public Sub setPFLOptionsDuckEndLength(newLength As Long)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newLength > 2000 Then Exit Sub
'        If newLength < 100 Then Exit Sub
'
'        defDuckEnd = newLength
'        .btnDuckEnd.Caption = newLength / 1000 & " s"
'
'        'Call .setTrackDuckComponentSize(1, .lnSoundNextCue(1).x1, .fraTrack(2).Width, pfl_DuckStart(2), pfl_DuckEnd(2), pfl_intDuck(2))
'        'Call .setTrackDuckComponentSize(3, 0, .fraTrack(2).Width - .lnSoundNextCue(2).x1 + (pfl_newStartCue(3) / trackLengthDiv), pfl_DuckStart(2), pfl_DuckEnd(2), pfl_intDuck_Next(2))
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsDuckEndLength: " & Err.Number & "  " & Erl)
'End Sub
'
'Public Sub setPFLOptionsDuckNextVolume(newVolume As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newVolume > 0 Then Exit Sub
'        If newVolume < -9 Then Exit Sub
'
'        defDuckNextIntVolume = newVolume
'        .btnDuckNextVolume.Caption = newVolume & " dB"
'
'        'Call .setTrackDuckComponentSize(1, .lnSoundNextCue(1).x1, .fraTrack(2).Width, pfl_DuckStart(2), pfl_DuckEnd(2), pfl_intDuck(2))
'        'Call .setTrackDuckComponentSize(3, 0, .fraTrack(2).Width - .lnSoundNextCue(2).x1 + (pfl_newStartCue(3) / trackLengthDiv), pfl_DuckStart(2), pfl_DuckEnd(2), pfl_intDuck_Next(2))
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsDuckNextVolume: " & Err.Description & "  " & Erl)
'End Sub
'
''***************************************************************************************************************************************
''*** dropIn
''***************************************************************************************************************************************
'Public Sub setPFLOptionsDropInVolume(Index As Integer, newVolume As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newVolume > 4 Then Exit Sub
'        If newVolume < -9 Then Exit Sub
'
'        dropInIntVolume(selScrollComponentIndex) = newVolume
'        .btnDropInVolume.Caption = newVolume & " dB"
'
'        .asxTracksChanged.Caption = time
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsDropInVolume: " & Err.Number & "  " & Erl)
'End Sub
'
''***************************************************************************************************************************************
''*** dropIn duck
''***************************************************************************************************************************************
'Public Sub setPFLOptionsDropInDuckVolume(newVolume As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newVolume > 0 Then Exit Sub
'        If newVolume < -9 Then Exit Sub
'
'        defDropInDuckIntVolume = newVolume
'        .btnDropInDuckVolume.Caption = newVolume & " dB"
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsDropInDuckVolume: " & Err.Number & "  " & Err.Description)
'End Sub
'
'Public Sub setPFLOptionsDropInDuckNextVolume(newVolume As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newVolume > 0 Then Exit Sub
'        If newVolume < -9 Then Exit Sub
'
'        defDropInDuckNextIntVolume = newVolume
'        .btnDropInDuckNextVolume.Caption = newVolume & " dB"
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsDropInDuckNextVolume: " & Err.Number & "  " & Erl)
'End Sub
'
'Public Sub setPFLOptionsDropInDuckStartLength(newLength As Long)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newLength > 2000 Then Exit Sub
'        If newLength < 100 Then Exit Sub
'
'        defDropInDuckStart = newLength
'        .btnDropInDuckStart.Caption = newLength / 1000 & " s"
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsDropInDuckStartLength: " & Err.Number & "  " & Erl)
'End Sub
'
'Public Sub setPFLOptionsDropInDuckEndLength(newLength As Long)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newLength > 2000 Then Exit Sub
'        If newLength < 100 Then Exit Sub
'
'        defDropInDuckEnd = newLength
'        .btnDropInDuckEnd.Caption = newLength / 1000 & " s"
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsDropInDuckEndLength: " & Err.Number & "  " & Erl)
'End Sub
'
'
''***************************************************************************************************************************************
''*** CLX
''***************************************************************************************************************************************
'Public Sub setPFLOptionsCLXBegEndVolume(Index As Integer, newVolume As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newVolume > 4 Then Exit Sub
'        If newVolume < -6 Then Exit Sub
'
'        pfl_intVolume(Index) = newVolume
'        pfl_Volume(Index) = SetVolume(pfl_intVolume(Index))
'        .btnCLXBegEndVolume(Index).Caption = pfl_intVolume(Index) & " dB"
'        If BASS_ChannelIsActive(PFL_ClxBegHandle(Index)) Then Call BASS_ChannelSetAttributes(PFL_ClxBegHandle(Index), -1, pfl_Volume(Index), -101)
'        If BASS_ChannelIsActive(PFL_ClxEndHandle(Index)) Then Call BASS_ChannelSetAttributes(PFL_ClxEndHandle(Index), -1, pfl_Volume(Index), -101)
'
'        .asxTracksChanged.Caption = time
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsCLXBegEndVolume: " & Err.Number & "  " & Erl)
'End Sub
'
'Public Sub setPFLOptionsCLXItemVolume(Index As Integer, newVolume As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newVolume > 4 Then Exit Sub
'        If newVolume < -6 Then Exit Sub
'
'        pfl_CLXIntVolume(Index) = newVolume
'        pfl_CLXVolume(Index) = SetVolume(pfl_CLXIntVolume(Index))
'        .btnCLXItemVolume(Index).Caption = pfl_CLXIntVolume(Index) & " dB"
'
'        Select Case Index
'            Case 1
'                If IsNumeric(PFL_CLX(1)) Then
'                    If (Not PFLclx1ItemHandle) = True Then
'                        ' do nothing
'                    Else
'                        If (BASS_ChannelIsActive(PFLclx1ItemHandle(PFL_CLX(1)))) Then Call BASS_ChannelSetAttributes(PFLclx1ItemHandle(PFL_CLX(1)), -1, pfl_CLXVolume(1), -101)
'                    End If
'                End If
'            Case 2
'                If IsNumeric(PFL_CLX(2)) Then
'                    If (Not PFLclx2ItemHandle) = True Then
'                        ' do nothing
'                    Else
'                        If (BASS_ChannelIsActive(PFLclx2ItemHandle(PFL_CLX(2)))) Then Call BASS_ChannelSetAttributes(PFLclx2ItemHandle(PFL_CLX(2)), -1, pfl_CLXVolume(2), -101)
'                    End If
'                End If
'            Case 3
'                If IsNumeric(PFL_CLX(3)) Then
'                    If (Not PFLclx3ItemHandle) = True Then
'                        ' do nothing
'                    Else
'                        If (BASS_ChannelIsActive(PFLclx3ItemHandle(PFL_CLX(3)))) Then Call BASS_ChannelSetAttributes(PFLclx3ItemHandle(PFL_CLX(3)), -1, pfl_CLXVolume(3), -101)
'                    End If
'                End If
'        End Select
'
'        .asxTracksChanged.Caption = time
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsCLXItemVolume: " & Err.Number & "  " & Erl)
'End Sub
'
'Public Sub setPFLOptionsCLXUnderlayVolume(Index As Integer, newVolume As Integer)
'On Error GoTo ErrorHandler
'
'    With frm42FadeEditor
'        If .formLoaded = False Then Exit Sub
'        If newVolume > 4 Then Exit Sub
'        If newVolume < -6 Then Exit Sub
'
'        pfl_underlayIntVolume(Index) = newVolume
'        pfl_underlayVolume(Index) = SetVolume(pfl_underlayIntVolume(Index))
'        .btnCLXUnderlayVolume(Index).Caption = pfl_underlayIntVolume(Index) & " dB"
'        If (BASS_ChannelIsActive(PFL_ClxUndHandle(Index))) Then Call BASS_ChannelSetAttributes(PFL_ClxUndHandle(Index), -1, pfl_underlayVolume(Index), -101)
'
'        .asxTracksChanged.Caption = time
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("PLAYER-ERR", "setPFLOptionsCLXUnderlayVolume: " & Err.Number & "  " & Erl)
'End Sub
'
