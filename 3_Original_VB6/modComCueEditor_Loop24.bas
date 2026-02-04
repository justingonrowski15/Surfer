Attribute VB_Name = "modComCueEditor_Loop24"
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
    
    Call setPFLLoopDevice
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
        Call setPFLLoopDevice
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
    Call BASS_ChannelSetAttribute(setLoopHandle, BASS_ATTRIB_VOL, LOOP_Volume / 100)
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
'If BASS_ChannelIsActive(setLoopHandle) Then Call BASS_ChannelSetAttribute(setLoopHandle, -1, LOOP_Volume)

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

