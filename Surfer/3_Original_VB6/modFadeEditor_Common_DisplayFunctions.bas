Attribute VB_Name = "modFadeEditor_Common_DisplayFunctions"
Option Explicit

Public Sub showThisTracksPFLTitle(showTitle As String, clearPrevious As Boolean)
On Error GoTo ErrorHandler
    
    Dim previousTitle As String
    
    With pflMainForm
        previousTitle = .lblPFL.Caption
        If clearPrevious = True Then
            .lblPFL.Caption = Replace(showTitle, vbNewLine, " -- ")
        Else
            .lblPFL.Caption = previousTitle & " " & Replace(showTitle, vbNewLine, " -- ")
        End If
    End With

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "showThisTracksPFLTitle: " & Err.Number)
End Sub

Public Sub showTracks()
On Error GoTo ErrorHandler
    
    With frm42FadeEditor
        .fraTrack(1).Visible = True
        .fraTrack(2).Visible = True
        .fraTrack(3).Visible = True
    
        .asxTrack(1).Visible = True
        .asxTrack(2).Visible = True
        .asxTrack(3).Visible = True
    
        .asxTrack(4).Visible = True
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "showTracks: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub hideTracks()
On Error GoTo ErrorHandler

    With frm42FadeEditor
        .fraTrack(1).Visible = False
        .fraTrack(2).Visible = False
        .fraTrack(3).Visible = False
    
        .asxTrack(1).Visible = False
        .asxTrack(2).Visible = False
        .asxTrack(3).Visible = False
        .asxTrack(4).Visible = False
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "hideTracks: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub disableTrackerButtons()
On Error GoTo ErrorHandler

    With frm42FadeEditor
        .cmdTracker(2).Enabled = False
        .cmdTracker(3).Enabled = False
        .cmdTracker(4).Enabled = False
        .cmdTracker(5).Enabled = False
        .cmdTracker(6).Enabled = False
        .cmdTracker(7).Enabled = False
        
        .cmdTracker(11).Enabled = False
        .cmdTracker(12).Enabled = False
    
        .fraTrack(1).Enabled = False
        .fraTrack(2).Enabled = False
        .fraTrack(3).Enabled = False
        
        .cmdAddJingle.Enabled = False
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "disableTrackerButtons: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub enableTrackerButtons()
On Error GoTo ErrorHandler

    With frm42FadeEditor
        .cmdTracker(2).Enabled = True
        .cmdTracker(3).Enabled = True
        .cmdTracker(4).Enabled = True
        .cmdTracker(5).Enabled = True
        .cmdTracker(6).Enabled = True
        .cmdTracker(7).Enabled = True
        
        .cmdTracker(11).Enabled = True
        .cmdTracker(12).Enabled = True
    
        .fraTrack(1).Enabled = True
        .fraTrack(2).Enabled = True
        .fraTrack(3).Enabled = True
        
        .cmdAddJingle.Enabled = True
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player enableTrackerButtons: " & Err.Number)
End Sub



' divider incremenation
' zoom in
Public Sub TrackerCommand_DividerIncr()
On Error GoTo ErrorHandler
    
    Dim checkTrackLengthDiv As Double
    Dim divider As Double
    
    checkTrackLengthDiv = trackLengthDiv * 2
    
    If ((pfl_length(2) + pfl_toldani(2)) / checkTrackLengthDiv) > 80 Then
    
        trackLengthDiv = trackLengthDiv * 2
        
        With frm42FadeEditor
            If .cmdTracker(1).Enabled = False Then .cmdTracker(1).Enabled = True
        
            Call setTracksWidth
            Call .setTrackerToThisPosition
             
            If trackLengthDiv > 1024 Then .cmdTracker(0).Enabled = False
            
            If .fraMain.Left > 0 Then .fraMain.Left = -100
            
        End With
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "TrackerCommand_DividerIncr: " & Err.Number)
End Sub


' divider decremenation
' zoom out
Public Sub TrackerCommand_DividerDecr()
On Error GoTo ErrorHandler
    
    Dim checkTrackLengthDiv As Double
    Dim divider As Double
    
    If trackLengthDiv > 2 Then
        divider = 0.5
    Else
        divider = 0.8
    End If
    
    checkTrackLengthDiv = trackLengthDiv * divider
    
    If ((pfl_length(1) + pfl_toldani(1)) / checkTrackLengthDiv) < 245000 And _
        ((pfl_length(2) + pfl_toldani(2)) / checkTrackLengthDiv) < 245000 And _
        ((pfl_length(3) + pfl_toldani(3)) / checkTrackLengthDiv) < 245000 Then
    
    
        trackLengthDiv = trackLengthDiv * divider
    
        If frm42FadeEditor.cmdTracker(0).Enabled = False Then frm42FadeEditor.cmdTracker(0).Enabled = True
    
        Call setTracksWidth
        
        Call frm42FadeEditor.setTrackerToThisPosition
        
        If t_trackWidth(1) > 245000 Or t_trackWidth(2) > 245000 Or t_trackWidth(3) > 245000 Then
            Call TrackerCommand_DividerIncr
        End If
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "TrackerCommand_DividerDecr: " & Err.Number)
End Sub

Public Sub preparePFL()
10    On Error GoTo ErrorHandler
          
          Dim iFile As String
          Dim i As Integer
          Dim s As Integer
          
          ' track 1 prepare
20        'frm42FadeEditor.lblTrackPosition.Caption = "Elõkészítés: track1"
30        DoEvents
          
120       If pfl_isCLX(1) = 0 Then
130           If PFL_Handle(1) Then
140               Call BASS_StreamFree(PFL_Handle(1))
150               PFL_Handle(1) = 0
160           End If
170           If lastDeviceNR <> 2 Then Call setPFLTracksDevice
180           PFL_Handle(1) = BASS_StreamCreateFile(BASSFALSE, pfl_playFile(1), 0, 0, BASS_STREAM_AUTOFREE)
              'Call BASS_ChannelPreBuf(PFL_Handle(1), defSoundBufferTracks)
              
              '******************************************
              '*** dropins
              '******************************************
190           If PFL_dropIn_Items(1) > 0 Then
200               If (Not PFL_DropInHandle1) = True Then
                      'WriteLog "do nothing1"
                      ' do nothing
210               Else
220                   For i = 0 To UBound(PFL_DropInHandle1)
230                       If PFL_DropInHandle1(i) Then
240                           Call BASS_StreamFree(PFL_DropInHandle1(i))
250                           PFL_DropInHandle1(i) = 0
260                       End If
270                   Next i
280               End If
                  
290               ReDim Preserve PFL_DropInHandle1(PFL_dropIn_Items(1))
                  ' handles are created in PlayDropInPFL_1
300           End If
310       Else
              ' clx beginning
320           If PFL_CLX_BegLength(1) > 0 Then
330               If PFL_ClxBegHandle(1) Then
340                   Call BASS_StreamFree(PFL_ClxBegHandle(1))
350                   PFL_ClxBegHandle(1) = 0
360               End If
370               If lastDeviceNR <> 2 Then Call setPFLTracksDevice
380               PFL_ClxBegHandle(1) = BASS_StreamCreateFile(BASSFALSE, GetTotalPath("S", PFL_CLX_BegID(1)), 0, 0, BASS_STREAM_AUTOFREE)
                  'Call BASS_ChannelPreBuf(PFL_ClxBegHandle(1), defSoundBufferTracks)
390           End If
              
              ' clx underlay
400           If PFL_CLX_UndLength(1) > 0 Then
410               If PFL_ClxUndHandle(1) Then
420                   Call BASS_StreamFree(PFL_ClxUndHandle(1))
430                   PFL_ClxUndHandle(1) = 0
440               End If
450               If lastDeviceNR <> 2 Then Call setPFLTracksDevice
460               PFL_ClxUndHandle(1) = BASS_StreamCreateFile(BASSFALSE, GetTotalPath("S", PFL_CLX_UndID(1)), 0, 0, BASS_SAMPLE_LOOP Or BASS_STREAM_AUTOFREE)
                  'Call BASS_ChannelPreBuf(PFL_ClxUndHandle(1), defSoundBufferTracks)
470           End If
              
              ' clx ending
480           If PFL_CLX_EndLength(1) > 0 Then
490               If PFL_ClxEndHandle(1) Then
500                   Call BASS_StreamFree(PFL_ClxEndHandle(1))
510                   PFL_ClxEndHandle(1) = 0
520               End If
530               If lastDeviceNR <> 2 Then Call setPFLTracksDevice
540               PFL_ClxEndHandle(1) = BASS_StreamCreateFile(BASSFALSE, GetTotalPath("S", PFL_CLX_EndID(1)), 0, 0, BASS_STREAM_AUTOFREE)
                  'Call BASS_ChannelPreBuf(PFL_ClxEndHandle(1), defSoundBufferTracks)
550           End If
              
              ' clx items
560           If PFL_CLXItems(1) > 0 Then
570               If (Not PFLclx1ItemHandle) = True Then
                      ' do nothing
580               Else
590                   For i = 0 To UBound(PFLclx1ItemHandle)
600                       If PFLclx1ItemHandle(i) Then
610                           Call BASS_StreamFree(PFLclx1ItemHandle(i))
620                           PFLclx1ItemHandle(i) = 0
630                       End If
640                   Next i
650               End If
                  
660               ReDim Preserve PFLclx1ItemHandle(PFL_CLXItems(1))
                  
670               For s = 0 To UBound(PFL_CLXpathArray1)
680                   iFile = getTotalPathBySoundPath(CStr(PFL_CLXflagArray1(s)), CStr(PFL_CLXpathArray1(s)))
690                   If lastDeviceNR <> 2 Then Call setPFLTracksDevice
700                   PFLclx1ItemHandle(s) = BASS_StreamCreateFile(BASSFALSE, iFile, 0, 0, BASS_STREAM_AUTOFREE)
710                   Call BASS_ChannelPreBuf(PFLclx1ItemHandle(s), defSoundBufferTracks)
720               Next s
730           End If
740       End If
          
          ' track 2 prepare
750       'frm42FadeEditor.lblTrackPosition.Caption = "Elõkészítés: track2"
760       DoEvents
          
860       If pfl_isCLX(2) = 0 Then
870           If PFL_Handle(2) Then
880               Call BASS_StreamFree(PFL_Handle(2))
890               PFL_Handle(2) = 0
900           End If
910           If lastDeviceNR <> 2 Then Call setPFLTracksDevice
920           PFL_Handle(2) = BASS_StreamCreateFile(BASSFALSE, pfl_playFile(2), 0, 0, BASS_STREAM_AUTOFREE)
930           Call BASS_ChannelPreBuf(PFL_Handle(2), defSoundBufferTracks)
              
              '******************************************
              '*** dropins
              '******************************************
940           If PFL_dropIn_Items(2) > 0 Then
950               If (Not PFL_DropInHandle2) = True Then
                      'WriteLog "do nothing2"
960               Else
970                   For i = 0 To UBound(PFL_DropInHandle2)
980                       If PFL_DropInHandle2(i) Then
990                           Call BASS_StreamFree(PFL_DropInHandle2(i))
1000                          PFL_DropInHandle2(i) = 0
1010                      End If
1020                  Next i
1030              End If
                  
1040              ReDim Preserve PFL_DropInHandle2(PFL_dropIn_Items(2))
                  ' handles of dropins are created dynamically in PlayDropInPFL_2
1050          End If
1060      Else
              ' clx beginning
1070          If PFL_CLX_BegLength(2) > 0 Then
1080              If PFL_ClxBegHandle(2) Then
1090                  Call BASS_StreamFree(PFL_ClxBegHandle(2))
1100                  PFL_ClxBegHandle(2) = 0
1110              End If
1120              If lastDeviceNR <> 2 Then Call setPFLTracksDevice
1130              PFL_ClxBegHandle(2) = BASS_StreamCreateFile(BASSFALSE, GetTotalPath("S", PFL_CLX_BegID(2)), 0, 0, BASS_STREAM_AUTOFREE)
1140              Call BASS_ChannelPreBuf(PFL_ClxBegHandle(2), defSoundBufferTracks)
1150          End If
              
              ' clx underlay
1160          If PFL_CLX_UndLength(2) > 0 Then
1170              If PFL_ClxUndHandle(2) Then
1180                  Call BASS_StreamFree(PFL_ClxUndHandle(2))
1190                  PFL_ClxUndHandle(2) = 0
1200              End If
1210              If lastDeviceNR <> 2 Then Call setPFLTracksDevice
1220              PFL_ClxUndHandle(2) = BASS_StreamCreateFile(BASSFALSE, GetTotalPath("S", PFL_CLX_UndID(2)), 0, 0, BASS_SAMPLE_LOOP Or BASS_STREAM_AUTOFREE)
1230              Call BASS_ChannelPreBuf(PFL_ClxUndHandle(2), defSoundBufferTracks)
1240          End If
              
              ' clx ending
1250          If PFL_CLX_EndLength(2) > 0 Then
1260              If PFL_ClxEndHandle(2) Then
1270                  Call BASS_StreamFree(PFL_ClxEndHandle(2))
1280                  PFL_ClxEndHandle(2) = 0
1290              End If
1300              If lastDeviceNR <> 2 Then Call setPFLTracksDevice
1310              PFL_ClxEndHandle(2) = BASS_StreamCreateFile(BASSFALSE, GetTotalPath("S", PFL_CLX_EndID(2)), 0, 0, BASS_STREAM_AUTOFREE)
1320              Call BASS_ChannelPreBuf(PFL_ClxEndHandle(2), defSoundBufferTracks)
1330          End If
              
              ' clx items
1340          If PFL_CLXItems(2) > 0 Then
1350              If (Not PFLclx2ItemHandle) = True Then
                      ' do nothing
1360              Else
1370                  For i = 0 To UBound(PFLclx2ItemHandle)
1380                      If PFLclx2ItemHandle(i) Then
1390                          Call BASS_StreamFree(PFLclx2ItemHandle(i))
1400                          PFLclx2ItemHandle(i) = 0
1410                      End If
1420                  Next i
1430              End If
                  
1440              ReDim Preserve PFLclx2ItemHandle(PFL_CLXItems(2))
                  
                  For s = 0 To UBound(PFL_CLXpathArray2)
                      iFile = getTotalPathBySoundPath(CStr(PFL_CLXflagArray2(s)), CStr(PFL_CLXpathArray2(s)))
                      If lastDeviceNR <> 2 Then Call setPFLTracksDevice
                      PFLclx2ItemHandle(s) = BASS_StreamCreateFile(BASSFALSE, iFile, 0, 0, BASS_STREAM_AUTOFREE)
                      Call BASS_ChannelPreBuf(PFLclx2ItemHandle(s), defSoundBufferTracks)
                  Next s
1450          End If
1460      End If
          
          ' track 3 prepare
1470      'frm42FadeEditor.lblTrackPosition.Caption = "Elõkészítés: track3"
1480      DoEvents
          
1590      If pfl_isCLX(3) = 0 Then
1600          If PFL_Handle(3) Then
1610              Call BASS_StreamFree(PFL_Handle(3))
1620              PFL_Handle(3) = 0
1630          End If
1640          If lastDeviceNR <> 2 Then Call setPFLTracksDevice
1650          PFL_Handle(3) = BASS_StreamCreateFile(BASSFALSE, pfl_playFile(3), 0, 0, BASS_STREAM_AUTOFREE)
1660          Call BASS_ChannelPreBuf(PFL_Handle(3), defSoundBufferTracks)
              
              '******************************************
              '*** dropins
              '******************************************
1670          If PFL_dropIn_Items(3) > 0 Then
1680              If (Not PFL_DropInHandle3) = True Then
                      'WriteLog "do nothing3"
1690              Else
1700                  For i = 0 To UBound(PFL_DropInHandle3)
1710                      If PFL_DropInHandle3(i) Then
1720                          Call BASS_StreamFree(PFL_DropInHandle3(i))
1730                          PFL_DropInHandle3(i) = 0
1740                      End If
1750                  Next i
1760              End If
                  
1770              ReDim Preserve PFL_DropInHandle3(PFL_dropIn_Items(3))
                ' handles are created in PlayDropInPFL_3
1830          End If
1840      Else
              ' clx beginning
1850          If PFL_CLX_BegLength(3) > 0 Then
1860              If PFL_ClxBegHandle(3) Then
1870                  Call BASS_StreamFree(PFL_ClxBegHandle(3))
1880                  PFL_ClxBegHandle(3) = 0
1890              End If
1900              If lastDeviceNR <> 2 Then Call setPFLTracksDevice
1910              PFL_ClxBegHandle(3) = BASS_StreamCreateFile(BASSFALSE, GetTotalPath("S", PFL_CLX_BegID(3)), 0, 0, BASS_STREAM_AUTOFREE)
1920              Call BASS_ChannelPreBuf(PFL_ClxBegHandle(3), defSoundBufferTracks)
1930          End If
              
              ' clx underlay
1940          If PFL_CLX_UndLength(3) > 0 Then
1950              If PFL_ClxUndHandle(3) Then
1960                  Call BASS_StreamFree(PFL_ClxUndHandle(3))
1970                  PFL_ClxUndHandle(3) = 0
1980              End If
1990              If lastDeviceNR <> 2 Then Call setPFLTracksDevice
2000              PFL_ClxUndHandle(3) = BASS_StreamCreateFile(BASSFALSE, GetTotalPath("S", PFL_CLX_UndID(3)), 0, 0, BASS_SAMPLE_LOOP Or BASS_STREAM_AUTOFREE)
2010              Call BASS_ChannelPreBuf(PFL_ClxUndHandle(3), defSoundBufferTracks)
2020          End If
              
              ' clx ending
2030          If PFL_CLX_EndLength(3) > 0 Then
2040              If PFL_ClxEndHandle(3) Then
2050                  Call BASS_StreamFree(PFL_ClxEndHandle(3))
2060                  PFL_ClxEndHandle(3) = 0
2070              End If
2080              If lastDeviceNR <> 2 Then Call setPFLTracksDevice
2090              PFL_ClxEndHandle(3) = BASS_StreamCreateFile(BASSFALSE, GetTotalPath("S", PFL_CLX_EndID(3)), 0, 0, BASS_STREAM_AUTOFREE)
2100              Call BASS_ChannelPreBuf(PFL_ClxEndHandle(3), defSoundBufferTracks)
2110          End If
              
              ' clx items
2120          If PFL_CLXItems(3) > 0 Then
2130              If (Not PFLclx3ItemHandle) = True Then
                      ' do nothing
2140              Else
2150                  For i = 0 To UBound(PFLclx3ItemHandle)
2160                      If PFLclx3ItemHandle(i) Then
2170                          Call BASS_StreamFree(PFLclx3ItemHandle(i))
2180                          PFLclx3ItemHandle(i) = 0
2190                      End If
2200                  Next i
2210              End If
                  
2220              ReDim Preserve PFLclx3ItemHandle(PFL_CLXItems(3))
                 
2230              For s = 0 To UBound(PFL_CLXpathArray3)
2240                  iFile = getTotalPathBySoundPath(CStr(PFL_CLXflagArray3(s)), CStr(PFL_CLXpathArray3(s)))
2250                  If lastDeviceNR <> 2 Then Call setPFLTracksDevice
2260                  PFLclx3ItemHandle(s) = BASS_StreamCreateFile(BASSFALSE, iFile, 0, 0, BASS_STREAM_AUTOFREE)
2270                  Call BASS_ChannelPreBuf(PFLclx3ItemHandle(s), defSoundBufferTracks)
2280              Next s
2290          End If
2300      End If
          
2310      preventDoublePreparing_Changed = False

ExitFromSub:
2320      Exit Sub
ErrorHandler:
2330      Call ErrorLogWrite("PLAYER-ERR", "preparePFL: " & Err.Description & " " & Erl)
2340      Resume ExitFromSub
End Sub

' play tracker
Public Sub TrackerCommand_TrackerPlay()
On Error GoTo ErrorHandler
    
    Dim clickPos1MinusStartcue1 As Long
    Dim clickPos2MinusStartcue2 As Long
    Dim clickPos3MinusStartcue3 As Long
    
    Dim adjustedFadeout1 As Long
    Dim adjustedFadeout2 As Long
    Dim adjustedFadeout3 As Long
    
    Dim i As Integer
    
    If defEnablePFL = 0 Then
        Call ErrorLogWrite("CATCH-ERR", sysMessages_player_warning(45))
        Exit Sub
    End If
    
    If pflOn = True Then
        Call OffPFL
    Else
        Call pflMainForm.pflAction(1)
    End If
    
    With frm42FadeEditor
        '.lblTrackPosition.Caption = "Lejátszás elõkészítése..."
        DoEvents
        
        COND_PFL1StartNext = False
        COND_PFL2StartNext = False
       
        COND_PFL1End = False
        COND_PFL2End = False
        
        COND_PFL1CLXBeginningPlayed = False
        COND_PFL2CLXBeginningPlayed = False
        COND_PFL3CLXBeginningPlayed = False
        
        
        PFL_dropIn_IsLooped(1) = False
        PFL_dropIn_IsLooped(2) = False
        PFL_dropIn_IsLooped(3) = False
        
        timePFLDropIn_Looped(1) = 0
        timePFLDropIn_Looped(2) = 0
        timePFLDropIn_Looped(3) = 0
        
        Call setPFLvalues
        
        If pfl_isCLX(1) = 0 Then
            Call setPFL_dropInData_forAction(1)
            If PFL_dropIn_Items(1) > 0 Then Call SortPFLArray1_ByPosition
        End If
            
        If pfl_isCLX(2) = 0 Then
            Call setPFL_dropInData_forAction(2)
            If PFL_dropIn_Items(2) > 0 Then Call SortPFLArray2_ByPosition
        End If
        
        If pfl_isCLX(3) = 0 Then
            Call setPFL_dropInData_forAction(3)
            If PFL_dropIn_Items(3) > 0 Then Call SortPFLArray3_ByPosition
        End If
        
        Call preparePFL
        
        '****************************************************************************************************
        '***
        '****************************************************************************************************
        clickPos1MinusStartcue1 = clickPos(1) - pfl_startCue(1) - pfl_newStartCue(1)
        clickPos2MinusStartcue2 = clickPos(2) - pfl_startCue(2) - pfl_newStartCue(2) + pfl_toldani(2)
        clickPos3MinusStartcue3 = clickPos(3) - pfl_startCue(3) - pfl_newStartCue(3) + pfl_toldani(3)
        
        pfl_loopCycles(1) = 0
        pfl_loopCycles(2) = 0   ' reset present loop cycle
        pfl_loopCycles(3) = 0
        
        ' prevent fadeIn if clicked after fadeincue
        'If clickPos1MinusStartcue1 > pfl_fadeIn(1) Then pfl_fadeIn(1) = 0
        'If clickPos2MinusStartcue2 > pfl_fadeIn(2) Then pfl_fadeIn(2) = 0
        'If clickPos3MinusStartcue3 > pfl_fadeIn(3) Then pfl_fadeIn(3) = 0
        
        If (clickPos2MinusStartcue2 - pfl_newStartCue(2)) > 0 Then PFL_action_FadeInDiff(2) = clickPos2MinusStartcue2 '- PFL_NewStartCue(2)
        If (clickPos3MinusStartcue3 - pfl_newStartCue(3)) > 0 Then PFL_action_FadeInDiff(3) = clickPos3MinusStartcue3 '- PFL_NewStartCue(3)
                    
        '****************************************************************************************************
        '*** loop wizard
        '****************************************************************************************************
        If pfl_loopEnabled(2) = 1 Then
            pfl_loopDuration(2) = pfl_loopEnd(2) - pfl_loopStart(2)
    
            If pfl_dropInLoopMSLength(2) > 0 Then
               pfl_isLooped(2) = True
                pfl_newStartCue(2) = 0
            End If
        Else
            pfl_isLooped(2) = False
            pfl_toldani(2) = 0
        End If
        
        If pfl_loopEnabled(3) = 1 Then
            pfl_loopDuration(3) = pfl_loopEnd(3) - pfl_loopStart(3)
    
            If pfl_dropInLoopMSLength(3) > 0 Then
               pfl_isLooped(3) = True
                pfl_newStartCue(3) = 0
            End If
        Else
            pfl_isLooped(3) = False
            pfl_toldani(3) = 0
        End If
        
'        If pfl_dropInLoopMSLength(2) > 0 Then
'            'PFL_DropInLoopedHandle(2) = PFL_DropInHandle1(0)
'            'PFL_DropInLoopedHandle(2) = PFL_DropInHandle2(0)
'        End If
        
'        'PFL_SignalStartCue(1) = -1
'        If pfl_dropInLoopMSLength(1) > 0 Then
'            PFL_SignalStartCue(1) = (clickPos(1) - pfl_signalPos(1) - pfl_startCue(1)) / 1000
'        End If
'
'        'PFL_SignalStartCue(2) = -1
'        If pfl_dropInLoopMSLength(2) > 0 Then
'            PFL_SignalStartCue(2) = (clickPos(2) - pfl_signalPos(2) - pfl_startCue(2) + pfl_toldani(2)) / 1000
'
'            If pfl_isLooped(2) = True Then
'                If clickTrack = 2 Then
'                    ' use this correcting only if clicked in track2
'                    pfl_loopedArea(2) = pfl_dropInLoopMSLength(2) - (PFL_SignalStartCue(2) * 1000) - (pfl_intro(2) - pfl_loopEnd(2))
'                Else
'                    ' else use original values
'                    pfl_loopedArea(2) = pfl_dropInLoopMSLength(2) - (pfl_intro(2) - pfl_loopEnd(2))
'                End If
'                pfl_loopTotalCycles(2) = Val(pfl_loopedArea(2) \ pfl_loopDuration(2))
'                pfl_loopRest(2) = pfl_loopedArea(2) Mod pfl_loopDuration(2)
'             Else
'                pfl_loopedArea(2) = 0
'                pfl_loopRest(2) = 0
'                pfl_loopTotalCycles(2) = 0
'            End If
'        End If
'
'        'PFL_SignalStartCue(3) = -1
'        If pfl_dropInLoopMSLength(3) > 0 Then
'            PFL_SignalStartCue(3) = (clickPos(3) - pfl_signalPos(3) - pfl_startCue(3) + pfl_toldani(3)) / 1000
'
'            If pfl_isLooped(3) = True Then
'                If clickTrack = 3 Then
'                    ' use this correcting only if clicked in track2
'                    pfl_loopedArea(3) = pfl_dropInLoopMSLength(3) - (PFL_SignalStartCue(3) * 1000) - (pfl_intro(3) - pfl_loopEnd(3))
'                Else
'                    ' else use original values
'                    pfl_loopedArea(3) = pfl_dropInLoopMSLength(3) - (pfl_intro(3) - pfl_loopEnd(3))
'                End If
'                pfl_loopTotalCycles(3) = Val(pfl_loopedArea(3) \ pfl_loopDuration(3))
'                pfl_loopRest(3) = pfl_loopedArea(3) Mod pfl_loopDuration(3)
'             Else
'                pfl_loopedArea(3) = 0
'                pfl_loopRest(3) = 0
'                pfl_loopTotalCycles(3) = 0
'            End If
'        End If
        
        '****************************************************************************************************
        '*** PLAY tracks
        '****************************************************************************************************
        
       
        
        
        ' dropin positions must be set before play
        If pfl_isCLX(1) = 0 Then
            If PFL_dropIn_Items(1) > 0 Then Call setPFL_actualDropInLong(1, clickPos(1), -1)
            If clickTrack = 1 Then
                Call setPFL_slidePositions(1)
                Call setPFL_actualVolumeAndSlideLong(1, clickPos(1))
            End If
        End If
        
        If pfl_isCLX(2) = 0 Then
            If PFL_dropIn_Items(2) > 0 Then Call setPFL_actualDropInLong(2, clickPos(2), -1)
            If clickTrack < 3 Then
                Call setPFL_slidePositions(2)
                Call setPFL_actualVolumeAndSlideLong(2, clickPos(2))
            End If
        End If
        
        If pfl_isCLX(3) = 0 Then
            If PFL_dropIn_Items(3) > 0 Then Call setPFL_actualDropInLong(3, clickPos(3), -1)
            Call setPFL_slidePositions(3)
            Call setPFL_actualVolumeAndSlideLong(3, clickPos(3))
        End If
        
         ' immediate dropins
        PFL_immediate_dropIn_Items = 0
        Erase PFL_immediate_dropIn_TitleArray
        Erase PFL_immediate_dropIn_TotalPathArray
        Erase PFL_immediate_dropIn_VolumeArray
        Erase PFL_immediate_dropIn_StartCueArray
        
        If PFL_dropIn_Items(1) > 0 Or PFL_dropIn_Items(2) > 0 Or PFL_dropIn_Items(3) > 0 Then Call setPFL_immediateDropIn
        
        ' set conditions to true, but setPFL_UnderlayPosition will override it!!!
        If pfl_isCLX(1) = 1 Then
            If PFL_CLX_UndLength(1) > 0 Then
                COND_PFLCLXUnderlayCanFadeIn(1) = True
                COND_PFLCLXUnderlayCanFadeOut(1) = True
            Else
                COND_PFLCLXUnderlayCanFadeIn(1) = False
                COND_PFLCLXUnderlayCanFadeOut(1) = False
            End If
        End If
        
        If pfl_isCLX(2) = 1 Then
            If PFL_CLX_UndLength(2) > 0 Then
                COND_PFLCLXUnderlayCanFadeIn(2) = True
                COND_PFLCLXUnderlayCanFadeOut(2) = True
            Else
                COND_PFLCLXUnderlayCanFadeIn(2) = False
                COND_PFLCLXUnderlayCanFadeOut(2) = False
            End If
        End If
        
        If pfl_isCLX(3) = 1 Then
            If PFL_CLX_UndLength(3) > 0 Then
                COND_PFLCLXUnderlayCanFadeIn(3) = True
                COND_PFLCLXUnderlayCanFadeOut(3) = True
            Else
                COND_PFLCLXUnderlayCanFadeIn(3) = False
                COND_PFLCLXUnderlayCanFadeOut(3) = False
            End If
        End If
        
        
        
        Select Case clickTrack
            Case 1
                If pfl_isCLX(1) = 0 Then
                    Call playPFL1(clickPos(1))
                Else
                    Call setPFL_CLXposition(1, clickPos(1))
                    Call playPFL_CLX1(PFL_CLX_position(1), True)
                    
                    If PFL_CLX_UndLength(1) > 0 Then
                        'WriteLog "PFL_CLX_UndLength(1): " & PFL_CLX_UndLength(1)
                        If clickPos(1) > PFL_CLX_BegLength(1) And clickPos(1) < (pfl_length(1) - PFL_CLX_EndLength(1)) Then
                            Call setPFL_UnderlayPosition(1, clickPos(1))
                            Call playPFLCLX_ImmediateUnderlay(1, PFL_ClxUndHandle(1), PFL_CLX_Underlay_position(1) / 1000)
                        End If
                    End If
                End If
                                       
                If clickPos2MinusStartcue2 > 0 Then
                    COND_PFL1StartNext = True ' prevent starting again after end of clx
                    COND_PFL1End = False ' prevent staring pfl2 after end of pfl1
                    
                    If pfl_isCLX(2) = 0 Then
                        Call playPFL2(clickPos(2))
                    Else
                        Call setPFL_CLXposition(2, clickPos(2))
                        Call playPFL_CLX2(PFL_CLX_position(2), True)
                        
                        If PFL_CLX_UndLength(2) > 0 Then
                            If clickPos(2) > PFL_CLX_BegLength(2) And clickPos(2) < (pfl_length(2) - PFL_CLX_EndLength(2)) Then
                                Call setPFL_UnderlayPosition(2, clickPos(2))
                                Call playPFLCLX_ImmediateUnderlay(2, PFL_ClxUndHandle(2), PFL_CLX_Underlay_position(2) / 1000)
                            End If
                        End If
                    End If
                End If

                If clickPos3MinusStartcue3 > 0 Then
                    COND_PFL2StartNext = True ' prevent starting again after end of clx
                    COND_PFL2End = False ' prevent starting again after end of track2
                    
                    If pfl_isCLX(3) = 0 Then
                        Call playPFL3(clickPos(3))
                    Else
                        Call setPFL_CLXposition(3, clickPos(3))
                        Call playPFL_CLX3(PFL_CLX_position(3), True)
                        
                        If PFL_CLX_UndLength(3) > 0 Then
                            If clickPos(3) > PFL_CLX_BegLength(3) And clickPos(3) < (pfl_length(3) - PFL_CLX_EndLength(3)) Then
                                Call setPFL_UnderlayPosition(3, clickPos(3))
                                Call playPFLCLX_ImmediateUnderlay(3, PFL_ClxUndHandle(3), PFL_CLX_Underlay_position(3) / 1000)
                            End If
                        End If
                    End If
                End If
                
            Case 2
                If pfl_isCLX(2) = 0 Then
                    Call playPFL2(clickPos(2))
                Else
                    Call setPFL_CLXposition(2, clickPos(2))
                    Call playPFL_CLX2(PFL_CLX_position(2), True)
                    
                    If PFL_CLX_UndLength(2) > 0 Then
                        If clickPos(2) > PFL_CLX_BegLength(2) And clickPos(2) < (pfl_length(2) - PFL_CLX_EndLength(2)) Then
                            Call setPFL_UnderlayPosition(2, clickPos(2))
                            Call playPFLCLX_ImmediateUnderlay(2, PFL_ClxUndHandle(2), PFL_CLX_Underlay_position(2) / 1000)
                        End If
                    End If
                End If
                
                If clickPos3MinusStartcue3 > 0 Then
                    COND_PFL2StartNext = True ' prevent starting again after end of clx
                    COND_PFL2End = False ' prevent starting again after end of track2
                    
                    If pfl_isCLX(3) = 0 Then
                        Call playPFL3(clickPos(3))
                    Else
                        Call setPFL_CLXposition(3, clickPos(3))
                        Call playPFL_CLX3(PFL_CLX_position(3), True)
                        
                        If PFL_CLX_UndLength(3) > 0 Then
                            If clickPos(3) > PFL_CLX_BegLength(3) And clickPos(3) < (pfl_length(3) - PFL_CLX_EndLength(3)) Then
                                Call setPFL_UnderlayPosition(3, clickPos(3))
                                Call playPFLCLX_ImmediateUnderlay(3, PFL_ClxUndHandle(3), PFL_CLX_Underlay_position(3) / 1000)
                            End If
                        End If
                    End If
                End If
                
            Case 3
                If pfl_isCLX(3) = 0 Then
                    Call playPFL3(clickPos(3))
                Else
                    Call setPFL_CLXposition(3, clickPos(3))
                    Call playPFL_CLX3(PFL_CLX_position(3), True)
                    
                    If PFL_CLX_UndLength(3) > 0 Then
                        If clickPos(3) > PFL_CLX_BegLength(3) And clickPos(3) < (pfl_length(3) - PFL_CLX_EndLength(3)) Then
                            Call setPFL_UnderlayPosition(3, clickPos(3))
                            Call playPFLCLX_ImmediateUnderlay(3, PFL_ClxUndHandle(3), PFL_CLX_Underlay_position(3) / 1000)
                        End If
                    End If
                End If
            End Select
                      
            '****************************************************************************************************
            '*** PLAY immediate dropins
            '****************************************************************************************************
            If PFL_immediate_dropIn_Items > 0 Then
                For i = 0 To PFL_immediate_dropIn_Items - 1
                    Call PlayImmediateDropInPFL(i, PFL_immediate_dropIn_StartCueArray(i))
                Next i
            End If


'1570          If pfl_dropInLoopMSLength(1) > 0 Then
'                  '!!! player 90325 added condition PFL_toldani(2) = 0
'1580              If pfl_toldani(2) = 0 And clickPos(2) > signalPosInNext(1) Then
'1590                  COND_PFL1SignalCanStart = False
'1600                  COND_PFL1SignalOverlapsNextTrack = False
'1610              Else
'1620                  If PFL_SignalStartCue(1) >= 0 And PFL_SignalStartCue(1) < pfl_dropInLoopMSLength(1) / 1000 Then
'1630                      Call PlaySignalPFL_1
'1640                      COND_PFL1SignalCanStart = False
'1650                  ElseIf PFL_SignalStartCue(1) < 0 Then
'1660                      COND_PFL1SignalCanStart = True
'1670                  End If
'1680              End If
'1690          End If
'
'1700          If pfl_dropInLoopMSLength(2) > 0 Then
'1710              If pfl_isLooped(2) = False And (clickPos(3)) > signalPosInNext(2) Then
'1720                  COND_PFL2SignalCanStart = False
'1730                  COND_PFL2SignalOverlapsNextTrack = False
'1740              Else
'                      ' clicked in signal
'1750                  If PFL_SignalStartCue(2) >= 0 And PFL_SignalStartCue(2) < pfl_dropInLoopMSLength(2) / 1000 Then
'                          ' if looped, in tmrTracks show signal position
'1760                      If pfl_isLooped(2) = True Then COND_PFL2LoopDropInToIntro = True
'1770                      Call PlaySignalPFL_2
'1780                      COND_PFL2SignalCanStart = False
'1790                  ElseIf PFL_SignalStartCue(2) < 0 Then
'1800                      COND_PFL2SignalCanStart = True
'1810                  End If
'1820              End If
'1830          End If
'
'1840          If pfl_dropInLoopMSLength(3) > 0 Then
'1850              If PFL_SignalStartCue(3) >= 0 And PFL_SignalStartCue(3) < pfl_dropInLoopMSLength(3) / 1000 Then
'                      ' if looped, in tmrTracks show signal position
'1860                  If pfl_isLooped(3) = True Then COND_PFL3LoopDropInToIntro = True
'1870                  Call PlaySignalPFL_3
'1880                  COND_PFL3SignalCanStart = False
'1890              ElseIf PFL_SignalStartCue(3) < 0 Then
'1900                  COND_PFL3SignalCanStart = True
'1910              End If
'
'1920          End If
        
        trackerIsPlaying = True
        Call disableTrackerButtons
        
        If .isTracksTimerEnabled = False Then Call .setTracksTimer(True)
        
        .asxCursor.Visible = False
        .asxPosition.Visible = True
        
        Call showTracksPFL
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "TrackerCommand_TrackerPlay: " & Err.Description & " " & Erl)
    PFL_dropIn_Items(1) = 0
    PFL_dropIn_Items(2) = 0
    PFL_dropIn_Items(3) = 0
End Sub

' stop tracker
Public Sub TrackerCommand_TrackerStop()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim j As Integer
    Dim K As Integer
    

    With frm42FadeEditor
        If .checkTimer("tmrRecorder") = True Then
            Call frm42FadeEditor.setFormTimer("tmrRecorder", False)
            If isRecording = True Then
                isRecording = False
                'Call frm42Player.sendCommandsToRecorder("recordstopsilent")
            End If
        End If
        
        If .isTracksTimerEnabled() = False Then Exit Sub
        Call .setTracksTimer(False)
        
        
        .cmdTracker(8).Enabled = False
        DoEvents
        
        .fraTrack(1).Enabled = True
        .fraTrack(2).Enabled = True
        .fraTrack(3).Enabled = True
        
        
        PFL_clx1On = False
        PFL_clx2On = False
        PFL_clx3On = False
        
        If (BASS_ChannelIsActive(PFL_Handle(1))) Then Call stopPFL(PFL_Handle(1), True)
        If (BASS_ChannelIsActive(PFL_Handle(2))) Then Call stopPFL(PFL_Handle(2), True)
        If (BASS_ChannelIsActive(PFL_Handle(3))) Then Call stopPFL(PFL_Handle(3), True)
        
'160           If (BASS_ChannelIsActive(PFL_SignalHandle(1))) Then Call stopPFL(PFL_SignalHandle(1), True)
'170           If (BASS_ChannelIsActive(PFL_SignalHandle(2))) Then Call stopPFL(PFL_SignalHandle(2), True)
'180           If (BASS_ChannelIsActive(PFL_SignalHandle(3))) Then Call stopPFL(PFL_SignalHandle(3), True)
      
        If (Not PFL_Immediate_DropInHandle) = True Then
        
        Else
             For i = 0 To UBound(PFL_Immediate_DropInHandle)
                  If PFL_Immediate_DropInHandle(i) Then
                      Call BASS_StreamFree(PFL_Immediate_DropInHandle(i))
                      PFL_Immediate_DropInHandle(i) = 0
                  End If
              Next i
              Erase PFL_Immediate_DropInHandle
        End If
      
        ' dropins
        If (Not PFL_DropInHandle1) = True Then
        
        Else
              For i = 0 To UBound(PFL_DropInHandle1)
                  If PFL_DropInHandle1(i) Then
                      Call BASS_StreamFree(PFL_DropInHandle1(i))
                      PFL_DropInHandle1(i) = 0
                  End If
              Next i
              Erase PFL_DropInHandle1
        End If
          
        If (Not PFL_DropInHandle2) = True Then
        
        Else
              For j = 0 To UBound(PFL_DropInHandle2)
                  'WriteLog "pfl2 " & J & " " & PFL_DropInHandle2(J)
                  If PFL_DropInHandle2(j) Then
                      'WriteLog "free: " & J
                      Call BASS_StreamFree(PFL_DropInHandle2(j))
                      PFL_DropInHandle2(j) = 0
                  End If
              Next j
              Erase PFL_DropInHandle2
        End If
        
        If (Not PFL_DropInHandle3) = True Then
        
        Else
              For K = 0 To UBound(PFL_DropInHandle3)
                  'WriteLog "pfl3 " & K & " " & PFL_DropInHandle3(K)
                  If PFL_DropInHandle3(K) Then
                      'WriteLog "free: " & K
                      Call BASS_StreamFree(PFL_DropInHandle3(K))
                      PFL_DropInHandle3(K) = 0
                  End If
              Next K
              Erase PFL_DropInHandle3
        End If
        
        ' clx
        If (BASS_ChannelIsActive(PFL_ClxBegHandle(1))) Then Call stopPFL(PFL_ClxBegHandle(1), True)
        If (BASS_ChannelIsActive(PFL_ClxBegHandle(2))) Then Call stopPFL(PFL_ClxBegHandle(2), True)
        If (BASS_ChannelIsActive(PFL_ClxBegHandle(3))) Then Call stopPFL(PFL_ClxBegHandle(3), True)
        
        If (BASS_ChannelIsActive(PFL_ClxUndHandle(1))) Then Call stopPFL(PFL_ClxUndHandle(1), True)
        If (BASS_ChannelIsActive(PFL_ClxUndHandle(2))) Then Call stopPFL(PFL_ClxUndHandle(2), True)
        If (BASS_ChannelIsActive(PFL_ClxUndHandle(3))) Then Call stopPFL(PFL_ClxUndHandle(3), True)
        
        If (BASS_ChannelIsActive(PFL_ClxEndHandle(1))) Then Call stopPFL(PFL_ClxEndHandle(1), True)
        If (BASS_ChannelIsActive(PFL_ClxEndHandle(2))) Then Call stopPFL(PFL_ClxEndHandle(2), True)
        If (BASS_ChannelIsActive(PFL_ClxEndHandle(3))) Then Call stopPFL(PFL_ClxEndHandle(3), True)
        
        If (BASS_ChannelIsActive(PFL_ClxBreHandle(1))) Then Call stopPFL(PFL_ClxBreHandle(1), True)
        If (BASS_ChannelIsActive(PFL_ClxBreHandle(2))) Then Call stopPFL(PFL_ClxBreHandle(2), True)
        If (BASS_ChannelIsActive(PFL_ClxBreHandle(3))) Then Call stopPFL(PFL_ClxBreHandle(3), True)
        
        If (Not PFLclx1ItemHandle) = True Then
            ' do nothing
        Else
            For i = 0 To UBound(PFLclx1ItemHandle)
                If PFLclx1ItemHandle(i) Then
                    Call BASS_StreamFree(PFLclx1ItemHandle(i))
                    PFLclx1ItemHandle(i) = 0
                End If
            Next i
            Erase PFLclx1ItemHandle
        End If
        
        If (Not PFLclx2ItemHandle) = True Then
            ' do nothing
        Else
            For j = 0 To UBound(PFLclx2ItemHandle)
                If PFLclx2ItemHandle(j) Then
                    Call BASS_StreamFree(PFLclx2ItemHandle(j))
                    PFLclx2ItemHandle(j) = 0
                End If
            Next j
            
            Erase PFLclx2ItemHandle
        End If
        
        If (Not PFLclx3ItemHandle) = True Then
            ' do nothing
        Else
            For K = 0 To UBound(PFLclx3ItemHandle)
                If PFLclx3ItemHandle(K) Then
                    Call BASS_StreamFree(PFLclx3ItemHandle(K))
                    PFLclx3ItemHandle(K) = 0
                End If
            Next K
            
            Erase PFLclx3ItemHandle
        End If
        
        COND_PFL1StartNext = False
        COND_PFL2StartNext = False
        
        COND_PFL1End = False
        COND_PFL2End = False
        
        
        trackerIsPlaying = False
        enableTrackerButtons
        
        .asxCursor.Visible = True
        .asxPosition.Visible = False
        
        Call offTracksPFL
        
        .cmdTracker(8).Enabled = True
        DoEvents
        
        Call frm42Player.pflAction(0)
    End With
    
Exit Sub
ErrorHandler:
    frm42FadeEditor.cmdTracker(8).Enabled = True
    trackerIsPlaying = False
    enableTrackerButtons
    Call ErrorLogWrite("PLAYER-ERR", "TrackerCommand_TrackerStop: " & Err.Description & " " & Erl)
End Sub

' debug
Private Function setAddedSignalRightPosition(Index As Integer, position As Long) As Long
On Error GoTo ErrorHandler
      
    If position < pfl_newStartCue(Index) Then
        setAddedSignalRightPosition = pfl_newStartCue(Index) + 500 - pfl_startCue(Index)
    ElseIf position > (pfl_length(Index) - pfl_nextCue(Index)) Then
        setAddedSignalRightPosition = pfl_length(Index) - pfl_nextCue(Index) - 1000 - pfl_startCue(Index)
    Else
        setAddedSignalRightPosition = position - pfl_startCue(Index)
    End If
        
Exit Function
ErrorHandler:
    setAddedSignalRightPosition = 500
    Call ErrorLogWrite("PLAYER-ERR", "setAddedSignalRightPosition: " & Err.Number)
End Function

