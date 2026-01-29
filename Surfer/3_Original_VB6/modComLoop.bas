Attribute VB_Name = "modComLoop"
Option Explicit

Public incDecrValue As Single
Public LOOP_INIT_WIDTH As Single
Public LOOP_WIDTH_ As Long  ' display width
Public LOOP_HEIGHT_ As Long  ' height (odd number for centre line)

Public bpp As Long          ' stream bytes per pixel
Public loop_cur_pos As Long
Public loop_(9) As Long

Public lsync As Long        ' looping sync

Private LP_wavebuf_L() As Long    ' wave buffer
Public setLoopHandle As Long         ' stream/music handle
Public setLoopDrawHandle As Long

Public LP_selectedTrack As Integer
Public LP_selectedRow As Integer

Public LOOP_songID As Long

Public LOOP_Total As Long

Public LOOP_StartCue As Long
Public LOOP_Intro As Long
Public LOOP_LoopStart As Long
Public LOOP_LoopEnd As Long
Public LOOP_SelStart As Long
Public LOOP_SelEnd As Long
Public LOOP_Outro As Long  ' is next start
Public LOOP_FadeOutCue As Long
Public LOOP_FadeOut As Long ' length of fadeout
Public LOOP_TrackEnd As Long

Public LOOP_Length As Long
Public LOOP_Volume As Long
Public LOOP_IntVolume As Integer


Public LOOP_File As String
Public LOOP_Title As String

Public LOOP_xStartCue As Integer
Public LOOP_xTrackEnd As Long
'Public LOOP_xFadeOutCue As Integer

Private LP_wDivider As Double

Public loopFile As String

Public loopIsFrom As String

Public loopclick As String
Public loop_track_down_X As Integer
' set zoom
Public loop_clickpos As Long
Public loop_clickposDiff As Long
' keep between range
Public loop_range_right As Boolean
Public loop_range_left As Boolean

Sub LoopSyncProc(ByVal handle As Long, ByVal channel As Long, ByVal data As Long, ByVal user As Long)
On Error GoTo ErrorHandler

    If loopclick = "loopendset" Or loopclick = "introset" Or loopclick = "loopend" Then Exit Sub
    If (BASS_ChannelSetPosition(channel, loop_(2)) = 0) Then ' try seeking to loop start
        Call BASS_ChannelSetPosition(channel, 0) ' failed, go to start of file instead
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "LoopSyncProc: " & Err.Number)
End Sub

Sub setChannelActivePaused()
On Error GoTo ErrorHandler
    
    If BASS_ChannelIsActive(setLoopHandle) Then Call BASS_ChannelStop(setLoopHandle)
    
    Call setPFLLoopDevice("Loop active paused")
    setLoopHandle = BASS_StreamCreateFile(BASSFALSE, LOOP_File, 0, 0, 0)
    If (setLoopHandle = 0) Then
            Call ErrorLogWrite("CATCH-ERR", "can't create loop stream: " & LOOP_File)
            Exit Sub
    End If
    
    Call BASS_ChannelPlay(setLoopHandle, BASSFALSE) ' start playing
    
    'Call BASS_ChannelPause(setLoopHandle)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "setChannelActivePaused: " & Err.Number)
End Sub

Sub setloopPlay(loop_cur_pos As Long)
On Error GoTo ErrorHandler

    ' check if it is openes
    If (setLoopHandle = 0) Then
        
        If BASS_ChannelIsActive(setLoopHandle) Then Call BASS_ChannelStop(setLoopHandle)
        Call setPFLLoopDevice("Loop set play")
        setLoopHandle = BASS_StreamCreateFile(BASSFALSE, LOOP_File, 0, 0, BASS_STREAM_AUTOFREE)
    End If
    
    If (setLoopHandle = 0) Then
            Call ErrorLogWrite("CATCH-ERR", "can't create loop stream: " & LOOP_File)
            Exit Sub
    End If
    
    If loop_(3) > 0 Then Call SetLoopEnd(loop_(3))
    
    
    If (BASS_ChannelSetPosition(setLoopHandle, loop_cur_pos) = 0) Then ' try seeking current position
        Call BASS_ChannelSetPosition(setLoopHandle, 0) ' failed, go to start of file instead
    End If
    Call BASS_ChannelSetAttributes(setLoopHandle, -1, LOOP_Volume, -101)
    Call BASS_ChannelPlay(setLoopHandle, BASSFALSE) ' start playing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "setloopPlay: " & Err.Number)
End Sub

Sub setLoopStop()
On Error GoTo ErrorHandler

    If BASS_ChannelIsActive(setLoopHandle) Then Call BASS_ChannelPause(setLoopHandle)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "setLoopStop: " & Err.Number)
End Sub

'LOOP_IntVolume = .pdpTrackVolume(9).value
'LOOP_Volume = SetVolume(LOOP_IntVolume)
'.asxTrackvolume(9).Caption = LOOP_IntVolume & " dB"
'If BASS_ChannelIsActive(setLoopHandle) Then Call BASS_ChannelSetAttributes(setLoopHandle, -1, LOOP_Volume, -101)

Sub SetStartCue(ByVal pos As Long)
    loop_(0) = pos
End Sub

Sub SetIntro(ByVal pos As Long)
    loop_(1) = pos
End Sub

Sub SetLoopStart(ByVal pos As Long)
    loop_(2) = pos
End Sub

Sub SetLoopEnd(ByVal pos As Long)
On Error GoTo ErrorHandler

    loop_(3) = pos
    Call BASS_ChannelRemoveSync(setLoopHandle, lsync) ' remove old sync
    lsync = BASS_ChannelSetSync(setLoopHandle, BASS_SYNC_POS Or BASS_SYNC_MIXTIME, loop_(3), AddressOf LoopSyncProc, 0) ' set new sync

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "SetLoopEnd: " & Err.Number)
End Sub

Sub SetSelStart(ByVal pos As Long)
    loop_(4) = pos
End Sub

Sub SetSelEnd(ByVal pos As Long)
    loop_(5) = pos
End Sub

Sub SetNextStart(ByVal pos As Long)
    loop_(6) = pos
End Sub

Sub SetFadeOut(ByVal pos As Long)
    loop_(7) = pos
End Sub

Sub setTrackEnd(ByVal pos As Long)
    'Dim prevTrackEnd As Long
    'Dim diff As Long
    'prevTrackEnd = loop_(8)
    'diff = prevTrackEnd - pos
    loop_(8) = pos
    'loop_(6) = loop_(6) - diff
    'loop_(7) = loop_(7) - diff
End Sub

Public Function initLoopWaveform(frmHolder As Form) As Boolean
10    On Error GoTo ErrorHandler

20        With frmHolder.pctLoop
30            .Cls
40            .Left = 0
50            LOOP_WIDTH_ = .Width '49152
60            LOOP_HEIGHT_ = .Height
70            LOOP_INIT_WIDTH = .Width
80        End With
          
90        incDecrValue = 1.2
          
100       If setLoopDrawHandle Then Call BASS_StreamFree(setLoopDrawHandle)
          
          Call setPFLLoopDevice("Init Loop WaveForm")
120       setLoopDrawHandle = BASS_StreamCreateFile(BASSFALSE, LOOP_File, 0, 0, BASS_STREAM_DECODE) 'BASS_STREAM_AUTOFREE
          
130       If (setLoopDrawHandle = 0) Then
              'Sleep 1
140           'MsgBox "handle not created " & " " & LOOP_File
              'Call initLoopWaveform(frmCueEditor)
150           Exit Function
160       End If
          
170       LOOP_Total = GetMSDuration(setLoopDrawHandle)
180       bpp = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, (LOOP_Total) / 1000) / LOOP_WIDTH_ 'LOOP_Length + LOOP_StartCue
          
190       If whichCue = "song" Then
              ' existing length
200           If LOOP_Length > 0 Then
210               LOOP_TrackEnd = LOOP_Length - ssEndCue
              ' new track
220           Else
230               LOOP_TrackEnd = LOOP_Total
240           End If
          
250           LOOP_Outro = LOOP_TrackEnd - ssNextCue
260           LOOP_FadeOutCue = LOOP_TrackEnd - ssFadeCue
270           LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
280       ElseIf whichCue = "signal" Then
              ' existing length
290           If LOOP_Length > 0 Then
300               LOOP_TrackEnd = LOOP_Length
              ' new track
310           Else
320               LOOP_TrackEnd = LOOP_Total
330           End If
          
340           LOOP_Outro = LOOP_TrackEnd - ssignalNextCue
350           LOOP_FadeOutCue = LOOP_TrackEnd - ssignalFadeCue
360           LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
370       End If
          
          'frm42Player.asxMainInfo.Caption = LOOP_Total
         
380       loop_(0) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_StartCue / 1000) ' startcue
390       loop_(1) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_Intro / 1000) ' intro
          
400       loop_(2) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_LoopStart / 1000)  ' loop start
410       loop_(3) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_LoopEnd / 1000) ' loop end
          
420       loop_(4) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_SelStart / 1000)  ' loop start
430       loop_(5) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_SelEnd / 1000) ' loop end

          
440       loop_(6) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_Outro / 1000) ' outro is next start
450       loop_(7) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_FadeOutCue / 1000) ' fadeoutcue
460       loop_(8) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_TrackEnd / 1000) ' total length of track
          
                 
470       With frmHolder
480           .asxLoop(2).Visible = False: .lblLoop(2).Visible = False
490           .asxLoop(3).Visible = False: .lblLoop(3).Visible = False
500           .asxLoop(4).Visible = False: .lblLoop(4).Visible = False
510           .asxLoop(5).Visible = False: .lblLoop(5).Visible = False
              
520           If loop_(2) > 0 Then
530               .asxLoop(2).Visible = True: .lblLoop(2).Visible = True
540           End If
              
550           If loop_(3) > 0 Then
560               .asxLoop(3).Visible = True: .lblLoop(3).Visible = True
570           End If
              
580           If loop_(4) > 0 Then
590               .asxLoop(4).Visible = True: .lblLoop(4).Visible = True
600           End If
              
610           If loop_(5) > 0 Then
620               .asxLoop(5).Visible = True: .lblLoop(5).Visible = True
630           End If
              
640           .asxLoopPosition(0).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(0)))
650           If loop_(1) > 0 And loop_(1) > loop_(0) Then .asxLoopPosition(1).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(1) - loop_(0)))
660           If loop_(2) > 0 Then .asxLoopPosition(2).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(2) - loop_(0)))
670           If loop_(3) > 0 Then .asxLoopPosition(3).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(3) - loop_(0)))
680           If loop_(4) > 0 Then .asxLoopPosition(4).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(4) - loop_(0)))
690           If loop_(5) > 0 Then .asxLoopPosition(5).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(5) - loop_(0)))
700           .asxLoopPosition(6).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(6) - loop_(0)))
710           .asxLoopPosition(7).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(7) - loop_(0)))
720           .asxLoopPosition(8).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(8) - loop_(0)))
              
730           .asxLoop(0).Left = (loop_(0) / bpp)
740           .lblLoop(0).Left = loop_(0) / bpp
              
750           .asxLoop(1).Left = (loop_(1) / bpp)
760           .lblLoop(1).Left = loop_(1) / bpp
              
770           .asxLoop(2).Left = (loop_(2) / bpp)
780           .lblLoop(2).Left = loop_(2) / bpp
              
790           .asxLoop(3).Left = (loop_(3) / bpp)
800           .lblLoop(3).Left = loop_(3) / bpp
              
810           .asxLoop(4).Left = (loop_(4) / bpp)
820           .lblLoop(4).Left = loop_(4) / bpp
              
830           .asxLoop(5).Left = (loop_(5) / bpp)
840           .lblLoop(5).Left = loop_(5) / bpp
              
850           .asxLoop(6).Left = (loop_(6) / bpp)
860           .lblLoop(6).Left = (loop_(6) / bpp) - .lblLoop(6).Width
              
870           .asxLoop(7).Left = (loop_(7) / bpp)
880           .lblLoop(7).Left = (loop_(7) / bpp) - .lblLoop(7).Width
              
890           .asxLoop(8).Left = (loop_(8) / bpp)
900           .lblLoop(8).Left = (loop_(8) / bpp) - .lblLoop(8).Width

              
              'If LOOP_IntVolume > 6 Then LOOP_IntVolume = 6
              If LOOP_IntVolume > 4 Then LOOP_IntVolume = 4
              
910           .pdpTrackVolume(9).value = checkNumeric(LOOP_IntVolume)

920           .asxTrackvolume(9).Caption = LOOP_IntVolume & " dB"
              
              
930       End With
940       initLoopWaveform = True
         
950   Exit Function
ErrorHandler:
960       Call ErrorLogWrite("COM-ERR", "initLoopWaveform: " & Err.Number & "  " & Err.Description & " " & Erl)
970       initLoopWaveform = False
End Function

' scan the peaks
Sub ScanLoopPeaks(setLoopDrawHandle, frmHolder As Form)
10    On Error GoTo ErrorHandler

          Dim cpos As Long, peak As Long
          Dim Level As Long, pos As Long
          
          frmHolder.pgbLoadingLoop.value = 0
20        frmHolder.pgbLoadingLoop.max = LOOP_WIDTH_
30        frmHolder.pgbLoadingLoop.min = 0
40        frmHolder.pgbLoadingLoop.Visible = True
          
50        Do While (pos > -1)
          
60            Level = BASS_ChannelGetLevel(setLoopDrawHandle)  ' scan peaks
70            pos = (BASS_ChannelGetPosition(setLoopDrawHandle) / bpp)
              
80            ReDim Preserve LP_wavebuf_L(pos)
              
90            If (peak < LoWord(Level)) Then peak = LoWord(Level) ' set left peak
              
100           If (BASS_ChannelIsActive(setLoopDrawHandle) = 0) Then
110               pos = -1 ' reached the end
120           Else
130               pos = (BASS_ChannelGetPosition(setLoopDrawHandle) / bpp)
140           End If
150           If (pos > cpos) Then
160               LP_wavebuf_L(pos) = peak
170
180               If (pos >= LOOP_WIDTH_) Then Exit Do ' gone off end of display
                  frmHolder.pgbLoadingLoop.value = pos
190               cpos = pos
200               peak = 0
210           End If
              
220           DoEvents
230       Loop
          
240       frmHolder.pgbLoadingLoop.Visible = False
          
250       Call BASS_StreamFree(setLoopDrawHandle) ' free the decoder

260   Exit Sub
ErrorHandler:
270       Call ErrorLogWrite("EDITOR-ERR", "ScanLoopPeaks: " & Err.Description & " " & Erl)
280       Call BASS_StreamFree(setLoopDrawHandle)
End Sub

Sub LoopDraw(frmHolder As Form)
10    On Error GoTo ErrorHandler
             
              Dim lLine As Long
              Dim xStart As Long
              Dim xFadeIn As Long
              Dim xTrackEnd As Long
              Dim xStartCoeff As Double ' if starcue, multiply x /lLine/ with 1000/(1000-xStart)
              
              Dim L_HEIGHT As Integer, R_HEIGHT As Integer
              
20            With frmHolder.pctLoop
                  .Visible = False
                  .AutoRedraw = True
                  
100               L_HEIGHT = (.Height - 1) * 0.5
110               R_HEIGHT = (.Height + 1) * 0.5
                  
120               .Cls
                  
130               LP_wDivider = .Width / (LOOP_WIDTH_ * Screen.TwipsPerPixelX)
140               xStart = LOOP_xStartCue
150               xFadeIn = 0
160               xTrackEnd = LOOP_xTrackEnd
170               xStartCoeff = 1 ' LOOP_WIDTH_ / (LOOP_WIDTH_ - xStart) ' not used here, used only if draw from startcue
                                     
                  .DrawWidth = 1
                  
270               If (Not LP_wavebuf_L) = True Then Exit Sub
                      
280               For lLine = 0 To UBound(LP_wavebuf_L) ' Step 10
290                   'If lLine < xStart Then
300                       '.ForeColor = &H8000&
310                   'ElseIf lLine > xTrackEnd Then
320                       '.ForeColor = &H8000&
330                   'Else
340                       .ForeColor = &H80FF80
350                   'End If
                  
360                   frmHolder.pctLoop.Line (lLine * Screen.TwipsPerPixelX * LP_wDivider * xStartCoeff, L_HEIGHT)-(lLine * Screen.TwipsPerPixelX * LP_wDivider * xStartCoeff, L_HEIGHT - ((LP_wavebuf_L(lLine) * L_HEIGHT) / 36000))
370                   frmHolder.pctLoop.Line (lLine * Screen.TwipsPerPixelX * LP_wDivider * xStartCoeff, R_HEIGHT)-(lLine * Screen.TwipsPerPixelX * LP_wDivider * xStartCoeff, R_HEIGHT + ((LP_wavebuf_L(lLine) * R_HEIGHT) / 36000))
380               Next lLine
                .AutoRedraw = False
                .Visible = True
390           End With
400       Exit Sub

ErrorHandler:
410       Call ErrorLogWrite("EDITOR-ERR", "LoopDraw: " & Err.Description & " " & Erl)
End Sub

Sub setCursorcolor(Index As Integer, frmHolder As Form)
On Error GoTo ErrorHandler

    Dim C As Integer
    
    With frmHolder
        
        ' uncolor controls
        For C = 0 To 9
            .asxLoopName(C).backColor = &H404040
            .asxLoopName(C).TextColor = &H80000005
            If C < 9 Then
                .asxLoop(C).ShadowColor = vbWhite
                .asxLoop(C).HighlightColor = vbWhite
                .lblLoop(C).backColor = vbWhite
            End If
        Next C
        
        ' color commands only with valid Index
        If Index < 10 Then
        
            ' color selected button
            .asxLoopName(Index).backColor = &HC0FFFF
            .asxLoopName(Index).TextColor = vbBlack
            If Index < 9 Then
                .asxLoop(Index).ShadowColor = &HFFFF&
                .asxLoop(Index).HighlightColor = &HFFFF&
                .lblLoop(Index).backColor = &HFFFF&
            End If
        End If
        
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "LoopDraw: " & Err.Number)
End Sub

