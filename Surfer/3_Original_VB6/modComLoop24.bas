Attribute VB_Name = "modComLoop24"
Option Explicit

Public whichCue As String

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

Public LOOP_PowerIntroID As Long
Public LOOP_PowerIntroPos As Long
Public LOOP_PowerIntroMSLength As Long
Public LOOP_PowerIntroDuck As Integer
Public LOOP_PowerIntroTitle As String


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
    If (BASS_ChannelSetPosition(channel, loop_(2), BASS_POS_BYTE) = 0) Then ' try seeking to loop start
        Call BASS_ChannelSetPosition(channel, 0, BASS_POS_BYTE) ' failed, go to start of file instead
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "LoopSyncProc: " & Err.Number)
End Sub

Sub setChannelActivePaused()
On Error GoTo ErrorHandler
    
    If BASS_ChannelIsActive(setLoopHandle) Then Call BASS_ChannelStop(setLoopHandle)
    
    Call setPFLLoopDevice("Loop active paused")
    setLoopHandle = BASS_StreamCreateFile(False, StrPtr(LOOP_File), 0, 0, 0)
    If (setLoopHandle = 0) Then
            Call ErrorLogWrite("CATCH - ERR", "can't create loop stream: " & LOOP_File)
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
        setLoopHandle = BASS_StreamCreateFile(False, StrPtr(LOOP_File), 0, 0, BASS_STREAM_AUTOFREE)
    End If
    
    If (setLoopHandle = 0) Then
            Call ErrorLogWrite("CATCH - ERR", "can't create loop stream: " & LOOP_File)
            Exit Sub
    End If
    
    If loop_(3) > 0 Then Call SetLoopEnd(loop_(3))
    
    
    If (BASS_ChannelSetPosition(setLoopHandle, loop_cur_pos, BASS_POS_BYTE) = 0) Then ' try seeking current position
        Call BASS_ChannelSetPosition(setLoopHandle, 0, BASS_POS_BYTE) ' failed, go to start of file instead
    End If
    Call BASS_ChannelSetAttribute(pflHandle, BASS_ATTRIB_VOL, LOOP_Volume)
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
'If BASS_ChannelIsActive(setLoopHandle) Then Call BASS_ChannelSetAttribute(setLoopHandle, -1, LOOP_Volume, -101)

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
On Error GoTo ErrorHandler

    With frmHolder.pctLoop
        .Cls
        .Left = 0
        LOOP_WIDTH_ = .Width '49152
        LOOP_HEIGHT_ = .Height
        LOOP_INIT_WIDTH = .Width
    End With
    
    incDecrValue = 1.2
    
    If setLoopDrawHandle Then Call BASS_StreamFree(setLoopDrawHandle)
    
    Call setPFLLoopDevice("Init Loop WaveForm")
    setLoopDrawHandle = BASS_StreamCreateFile(False, StrPtr(LOOP_File), 0, 0, BASS_STREAM_DECODE) 'BASS_STREAM_AUTOFREE
    
    If (setLoopDrawHandle = 0) Then
        'Sleep 1
        'MsgBox "handle not created " & " " & LOOP_File
        'Call initLoopWaveform(frmCueEditor)
        Exit Function
    End If
    
    LOOP_Total = GetMSDuration(setLoopDrawHandle)
    bpp = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, (LOOP_Total) / 1000) / LOOP_WIDTH_ 'LOOP_Length + LOOP_StartCue
    
    If whichCue = "song" Then
        ' existing length
        If LOOP_Length > 0 Then
            LOOP_TrackEnd = LOOP_Length - ssEndCue
        ' new track
        Else
            LOOP_TrackEnd = LOOP_Total
        End If
    
        LOOP_Outro = LOOP_TrackEnd - ssNextCue
        LOOP_FadeOutCue = LOOP_TrackEnd - ssFadeCue
        LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
    ElseIf whichCue = "signal" Then
        ' existing length
        If LOOP_Length > 0 Then
            LOOP_TrackEnd = LOOP_Length
        ' new track
        Else
            LOOP_TrackEnd = LOOP_Total
        End If
    
        LOOP_Outro = LOOP_TrackEnd - ssignalNextCue
        LOOP_FadeOutCue = LOOP_TrackEnd - ssignalFadeCue
        LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
    End If
    
    'frm42Player.asxMainInfo.Caption = LOOP_Total
   
    loop_(0) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_StartCue / 1000) ' startcue
    loop_(1) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_Intro / 1000) ' intro
    
    loop_(2) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_LoopStart / 1000)  ' loop start
    loop_(3) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_LoopEnd / 1000) ' loop end
    
    loop_(4) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_SelStart / 1000)  ' loop start
    loop_(5) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_SelEnd / 1000) ' loop end

    
    loop_(6) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_Outro / 1000) ' outro is next start
    loop_(7) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_FadeOutCue / 1000) ' fadeoutcue
    loop_(8) = BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_TrackEnd / 1000) ' total length of track
    
           
    With frmHolder
        .asxLoop(2).Visible = False: .lblLoop(2).Visible = False
        .asxLoop(3).Visible = False: .lblLoop(3).Visible = False
        .asxLoop(4).Visible = False: .lblLoop(4).Visible = False
        .asxLoop(5).Visible = False: .lblLoop(5).Visible = False
        
        If loop_(2) > 0 Then
            .asxLoop(2).Visible = True: .lblLoop(2).Visible = True
        End If
        
        If loop_(3) > 0 Then
            .asxLoop(3).Visible = True: .lblLoop(3).Visible = True
        End If
        
        If loop_(4) > 0 Then
            .asxLoop(4).Visible = True: .lblLoop(4).Visible = True
        End If
        
        If loop_(5) > 0 Then
            .asxLoop(5).Visible = True: .lblLoop(5).Visible = True
        End If
        
        .asxLoopPosition(0).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(0)))
        If loop_(1) > 0 And loop_(1) > loop_(0) Then .asxLoopPosition(1).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(1) - loop_(0)))
        If loop_(2) > 0 Then .asxLoopPosition(2).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(2) - loop_(0)))
        If loop_(3) > 0 Then .asxLoopPosition(3).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(3) - loop_(0)))
        If loop_(4) > 0 Then .asxLoopPosition(4).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(4) - loop_(0)))
        If loop_(5) > 0 Then .asxLoopPosition(5).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(5) - loop_(0)))
        .asxLoopPosition(6).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(6) - loop_(0)))
        .asxLoopPosition(7).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(7) - loop_(0)))
        .asxLoopPosition(8).Caption = GetShortMSTime(BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_(8) - loop_(0)))
        
        .asxLoop(0).Left = (loop_(0) / bpp)
        .lblLoop(0).Left = loop_(0) / bpp
        
        .asxLoop(1).Left = (loop_(1) / bpp)
        .lblLoop(1).Left = loop_(1) / bpp
        
        .asxLoop(2).Left = (loop_(2) / bpp)
        .lblLoop(2).Left = loop_(2) / bpp
        
        .asxLoop(3).Left = (loop_(3) / bpp)
        .lblLoop(3).Left = loop_(3) / bpp
        
        .asxLoop(4).Left = (loop_(4) / bpp)
        .lblLoop(4).Left = loop_(4) / bpp
        
        .asxLoop(5).Left = (loop_(5) / bpp)
        .lblLoop(5).Left = loop_(5) / bpp
        
        .asxLoop(6).Left = (loop_(6) / bpp)
        .lblLoop(6).Left = (loop_(6) / bpp) - .lblLoop(6).Width
        
        .asxLoop(7).Left = (loop_(7) / bpp)
        .lblLoop(7).Left = (loop_(7) / bpp) - .lblLoop(7).Width
        
        .asxLoop(8).Left = (loop_(8) / bpp)
        .lblLoop(8).Left = (loop_(8) / bpp) - .lblLoop(8).Width

        
        'If LOOP_IntVolume > 6 Then LOOP_IntVolume = 6
        If LOOP_IntVolume > 4 Then LOOP_IntVolume = 4
        
        .pdpTrackVolume(9).value = checkNumeric(LOOP_IntVolume)

        .asxTrackvolume(9).Caption = LOOP_IntVolume & " dB"
        
        
    End With
    initLoopWaveform = True
   
Exit Function
ErrorHandler:
    Call ErrorLogWrite("COM-ERR", "initLoopWaveform: " & Err.Number & "  " & Err.Description & " " & Erl)
    initLoopWaveform = False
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
70            pos = (BASS_ChannelGetPosition(setLoopDrawHandle, BASS_POS_BYTE) / bpp)
              
80            ReDim Preserve LP_wavebuf_L(pos)
              
90            If (peak < LoWord(Level)) Then peak = LoWord(Level) ' set left peak
              
100           If (BASS_ChannelIsActive(setLoopDrawHandle) = 0) Then
110               pos = -1 ' reached the end
120           Else
130               pos = (BASS_ChannelGetPosition(setLoopDrawHandle, BASS_POS_BYTE) / bpp)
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
                  .ForeColor = &HFF00&
                  
270               If (Not LP_wavebuf_L) = True Then Exit Sub
                      
280               For lLine = 0 To UBound(LP_wavebuf_L) ' Step 10
290                   'If lLine < xStart Then
300                       '.ForeColor = &H8000&
310                   'ElseIf lLine > xTrackEnd Then
320                       '.ForeColor = &H8000&
330                   'Else
340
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

'Sub setCursorcolor(index As Integer, frmHolder As Form)
'On Error GoTo ErrorHandler
'
'    Dim c As Integer
'
'    With frmHolder
'
'        ' uncolor controls
'        For c = 0 To 9
'            '.asxLoopName(c).BackColor = &H404040
'            '.asxLoopName(c).TextColor = &H80000005
'            If c < 9 Then
'                .asxLoop(c).ShadowColor = vbWhite
'                .asxLoop(c).HighlightColor = vbWhite
'                .lblLoop(c).BackColor = vbWhite
'            End If
'        Next c
'
'        ' color commands only with valid Index
'        If index < 10 Then
'
'            ' color selected button
'            '.asxLoopName(index).BackColor = &HC0FFFF
'            '.asxLoopName(index).TextColor = vbBlack
'            If index < 9 Then
'                .asxLoop(index).ShadowColor = &HFFFF&
'                .asxLoop(index).HighlightColor = &HFFFF&
'                .lblLoop(index).BackColor = &HFFFF&
'            End If
'        End If
'
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("EDITOR-ERR", "LoopDraw: " & Err.Number)
'End Sub

