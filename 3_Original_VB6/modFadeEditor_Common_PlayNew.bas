Attribute VB_Name = "modFadeEditor_Common_PlayNew"
Option Explicit

Public pflMainForm As Form

'*******************************************************
'**  PFL
'*******************************************************

' PFL values
Public PFL_Handle(1 To 3) As Long

Public PFL_SignalHandle(1 To 3) As Long

' clx
Public PFL_ClxBegHandle(1 To 3) As Long
Public PFL_ClxUndHandle(1 To 3) As Long
Public PFL_ClxEndHandle(1 To 3) As Long
Public PFL_ClxBreHandle(1 To 3) As Long

Public PFLclx1ItemHandle() As Long
Public PFLclx2ItemHandle() As Long
Public PFLclx3ItemHandle() As Long

Public PFL_Immediate_DropInHandle() As Long

Public PFL_DropInHandle1() As Long
Public PFL_DropInHandle2() As Long
Public PFL_DropInHandle3() As Long

Public PFL_DropInLoopedHandle(1 To 3) As Long

' pfl loop sync
Dim PFL_LoopStartBytes(1 To 3) As Long

Dim lsyncLoopPFL1 As Long
Dim lsyncLoopPFL2 As Long
Dim lsyncLoopPFL3 As Long

'*******************************************************************************************************
'*******************************************************************************************************
'*******************************************************************************************************
'*******************************************************************************************************
'** P F L
'*******************************************************************************************************
'*******************************************************************************************************
'*******************************************************************************************************
Public Sub playPFL1(fromCue As Long)
10    On Error GoTo ErrorHandler
         
         COND_PFL1LoopDropInToIntro = False
         
20        If pfl_loopEnabled(1) > 0 Then
30            If pfl_dropInLoopMSLength(1) > 0 And fromCue < pfl_dropInLoopMSLength(1) Then
40                COND_PFL1LoopDropInToIntro = True
50                fromCue = pfl_loopDuration(1) - pfl_loopRest(1) + pfl_loopStart(1)

60                If pfl_loopTotalCycles(1) > 0 Then
70                    PFL_LoopStartBytes(1) = BASS_ChannelSeconds2Bytes(PFL_Handle(1), pfl_loopStart(1) / 1000)
80                    Call PFL1_SetLoopEnd(PFL_Handle(1), BASS_ChannelSeconds2Bytes(PFL_Handle(1), pfl_loopEnd(1) / 1000))
90                Else
100                   fromCue = pfl_intro(1) - pfl_dropInLoopMSLength(1)
110               End If
120           Else
130               PFL_LoopStartBytes(1) = BASS_ChannelSeconds2Bytes(PFL_Handle(1), pfl_loopStart(1) / 1000)
140               Call PFL1_SetLoopEnd(PFL_Handle(1), BASS_ChannelSeconds2Bytes(PFL_Handle(1), pfl_loopEnd(1) / 1000))
150           End If
160       End If
170       If fromCue = -1 Then fromCue = pfl_startCue(1) + pfl_newStartCue(1)
180       Call playPFL_1(fromCue / 1000)
190       COND_PFL1End = True 'start playnext in case of no fadeout

200   Exit Sub
ErrorHandler:
210       Call ErrorLogWrite("ERR", "playPFL1: " & Err.Description & " " & Erl)
End Sub

Public Sub playPFL2(fromCue As Long)
On Error GoTo ErrorHandler
    
    COND_PFL2LoopDropInToIntro = False
    
    'Debug.Print pfl_loopEnabled(2) & " " & _
        pfl_dropInLoopMSLength(2) & " > 0 And (" & fromCue & " + " & pfl_toldani(2) & " ) < " & pfl_dropInLoopMSLength(2)
    
    If pfl_loopEnabled(2) > 0 Then
        If pfl_dropInLoopMSLength(2) > 0 And (fromCue + pfl_toldani(2)) < pfl_dropInLoopMSLength(2) Then
            ' clicked before intro
            COND_PFL2LoopDropInToIntro = True
            
            If pfl_loopTotalCycles(2) > 0 Then
                'WriteLog "case1"
                fromCue = pfl_loopDuration(2) - pfl_loopRest(2) + pfl_loopStart(2)
                PFL_LoopStartBytes(2) = BASS_ChannelSeconds2Bytes(PFL_Handle(2), pfl_loopStart(2) / 1000)
                Call PFL2_SetLoopEnd(PFL_Handle(2), BASS_ChannelSeconds2Bytes(PFL_Handle(2), pfl_loopEnd(2) / 1000))
            Else
                'WriteLog "case2"
                ' if clicked in previous track then short fromCue to signal length
                If clickTrack = 1 Then fromCue = pfl_intro(2) - pfl_dropInLoopMSLength(2)
            End If
        Else
            ' no looped signal
            If pfl_dropInLoopMSLength(2) = 0 Then
                PFL_LoopStartBytes(2) = BASS_ChannelSeconds2Bytes(PFL_Handle(2), pfl_loopStart(2) / 1000)
                Call PFL2_SetLoopEnd(PFL_Handle(2), BASS_ChannelSeconds2Bytes(PFL_Handle(2), pfl_loopEnd(2) / 1000))
            End If
        End If
    End If
    
    If fromCue = -1 Then fromCue = pfl_startCue(2) + pfl_newStartCue(2)
    Call playPFL_2(fromCue / 1000)
    COND_PFL2End = True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFL2: " & Err.Description & " " & Erl)
End Sub

Public Sub playPFL3(fromCue As Long)
10    On Error GoTo ErrorHandler
          
          'WriteLog "fromCue: " & fromCue
          COND_PFL3LoopDropInToIntro = False
          
20        If pfl_loopEnabled(3) > 0 Then
30            If pfl_dropInLoopMSLength(3) > 0 And (fromCue + pfl_toldani(3)) < pfl_dropInLoopMSLength(3) Then
                  ' clicked before intro
40                COND_PFL3LoopDropInToIntro = True
                  
50                If pfl_loopTotalCycles(3) > 0 Then
60                    fromCue = pfl_loopDuration(3) - pfl_loopRest(3) + pfl_loopStart(3)
                      
70                    PFL_LoopStartBytes(3) = BASS_ChannelSeconds2Bytes(PFL_Handle(3), pfl_loopStart(3) / 1000)
80                    Call PFL3_SetLoopEnd(PFL_Handle(3), BASS_ChannelSeconds2Bytes(PFL_Handle(3), pfl_loopEnd(3) / 1000))
90                Else
                      ' if clicked in previous track then short fromCue to signal length
100                   If clickTrack = 2 Then fromCue = pfl_intro(3) - pfl_dropInLoopMSLength(3)
110               End If
120           Else
                  ' no looped signal
130               If pfl_dropInLoopMSLength(3) = 0 Then
140                   PFL_LoopStartBytes(3) = BASS_ChannelSeconds2Bytes(PFL_Handle(3), pfl_loopStart(3) / 1000)
150                   Call PFL3_SetLoopEnd(PFL_Handle(3), BASS_ChannelSeconds2Bytes(PFL_Handle(3), pfl_loopEnd(3) / 1000))
160               End If
170           End If
180       End If
190       If fromCue = -1 Then fromCue = pfl_startCue(3) + pfl_newStartCue(3)
200       Call playPFL_3(fromCue / 1000)
210       COND_PFL3End = True
          
220   Exit Sub
ErrorHandler:
230       Call ErrorLogWrite("ERR", "playPFL3: " & Err.Description & " " & Erl)
End Sub

Public Sub playPFL_1(startCue As Double)
On Error GoTo ErrorHandler
    
    If startCue > 0 Then Call BASS_ChannelSetPosition(PFL_Handle(1), BASS_ChannelSeconds2Bytes(PFL_Handle(1), startCue))
    
    'WriteLog "start volume 1: " & PFL_action_Start_Volume(1)
    Call BASS_ChannelSetAttributes(PFL_Handle(1), -1, PFL_action_Start_Volume(1), -101)
    
    If (BASS_ChannelPlay(PFL_Handle(1), BASSFALSE) = 0) Then
        Call LogWrite(defPlaylistFileName, 1, "", "X", "P-TR", "Can't play 1: " & pfl_playTitle(1), 0, 0, 0, 0, 0, 0, 0, "")
    Else
        COND_PFL1Else = False
        COND_PFL1StartNext = False
        
        ' the first slide value setted in setPFL_actualVolumeAndSlideLong
        If PFL_action_Start_SlideLength(1) > 0 Then Call BASS_ChannelSlideAttributes(PFL_Handle(1), -1, PFL_action_Start_SlideVolumeTo(1), -101, PFL_action_Start_SlideLength(1))
        
        Call LogWrite(defPlaylistFileName, 1, "", "P", "P-TR", "PLAY 1: " & pfl_playTitle(1), 0, 0, 0, 0, 0, 0, 0, "")
        Call showThisTracksPFLTitle("TRACK1: " & pfl_playTitle(1), True)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFL_1: " & Err.Number)
End Sub

Public Sub playPFL_2(thisStartCue As Double)
On Error GoTo ErrorHandler
    
    If thisStartCue > 0 Then Call BASS_ChannelSetPosition(PFL_Handle(2), BASS_ChannelSeconds2Bytes(PFL_Handle(2), thisStartCue))
    
    Call BASS_ChannelSetAttributes(PFL_Handle(2), -1, PFL_action_Start_Volume(2), -101)
    
    If (BASS_ChannelPlay(PFL_Handle(2), BASSFALSE) = 0) Then
        Call LogWrite(defPlaylistFileName, 2, "", "X", "P-TR", "Can't play 2: " & pfl_playTitle(2), 0, 0, 0, 0, 0, 0, 0, "")
    Else
        COND_PFL2Else = False
        COND_PFL2StartNext = False
        
        ' the first slide value setted in setPFL_actualVolumeAndSlideLong
        If PFL_action_Start_SlideLength(2) > 0 Then Call BASS_ChannelSlideAttributes(PFL_Handle(2), -1, PFL_action_Start_SlideVolumeTo(2), -101, PFL_action_Start_SlideLength(2))
        
        Call LogWrite(defPlaylistFileName, 2, "", "P", "P-TR", "PLAY 2: " & pfl_playTitle(2), 0, 0, 0, 0, 0, 0, 0, "")
        Call showThisTracksPFLTitle("TRACK2: " & pfl_playTitle(2), True)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFL_2: " & Err.Number)
End Sub

Public Sub playPFL_3(thisStartCue As Double)
On Error GoTo ErrorHandler
    
    If thisStartCue > 0 Then Call BASS_ChannelSetPosition(PFL_Handle(3), BASS_ChannelSeconds2Bytes(PFL_Handle(3), thisStartCue))
    
    Call BASS_ChannelSetAttributes(PFL_Handle(3), -1, PFL_action_Start_Volume(3), -101)
   
    If (BASS_ChannelPlay(PFL_Handle(3), BASSFALSE) = 0) Then
        Call LogWrite(defPlaylistFileName, 3, "", "X", "P-TR", "Can't play 3: " & pfl_playTitle(3), 0, 0, 0, 0, 0, 0, 0, "")
    Else
        ' the first slide value setted in setPFL_actualVolumeAndSlideLong
        If PFL_action_Start_SlideLength(3) > 0 Then Call BASS_ChannelSlideAttributes(PFL_Handle(3), -1, PFL_action_Start_SlideVolumeTo(3), -101, PFL_action_Start_SlideLength(3))
        
        Call LogWrite(defPlaylistFileName, 3, "", "P", "P-TR", "PLAY 3: " & pfl_playTitle(3), 0, 0, 0, 0, 0, 0, 0, "")
        Call showThisTracksPFLTitle("TRACK3: " & pfl_playTitle(3), True)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFL_3: " & Err.Number)
End Sub

'*******************************************************************************************************
'*******************************************************************************************************
'** PFL CLX
'*******************************************************************************************************
'*******************************************************************************************************
Sub playPFL_CLX1(startCueMS As Long, isFirst As Boolean)
On Error GoTo ErrorHandler
    
    Call playPFLCLX_1(setPFL_CLXplayedHandle(1), startCueMS / 1000, isFirst)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFL_CLX1: " & Err.Number)
End Sub

Sub playPFL_CLX2(startCueMS As Long, isFirst As Boolean)
On Error GoTo ErrorHandler
    
    Call playPFLCLX_2(setPFL_CLXplayedHandle(2), startCueMS / 1000, isFirst)
    
    If isFirst = True Then
        If frm42FadeEditor.btnAcceptVoice(0).Visible = False Then
            'If frm42FadeEditor.pctRecordOptions.Visible = True And recordIs = "clx" Then Call frm42Player.sendCommandsToRecorder("recordstartsilent")
        End If
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFL_CLX2: " & Err.Number)
End Sub

Sub playPFL_CLX3(startCueMS As Long, isFirst As Boolean)
On Error GoTo ErrorHandler
    
    Call playPFLCLX_3(setPFL_CLXplayedHandle(3), startCueMS / 1000, isFirst)
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFL_CLX3: " & Err.Number)
End Sub

Public Sub playPFLCLX_1(handle As Long, startCue As Double, first As Boolean)
On Error GoTo ErrorHandler
    
    If startCue > 0 Then
        If (BASS_ChannelSetPosition(handle, BASS_ChannelSeconds2Bytes(handle, startCue)) = 0) Then _
            Call BASS_ChannelSetPosition(handle, 0)
    End If
    
    Select Case PFL_CLX(1)
        Case "BEG"
            Call BASS_ChannelSetAttributes(handle, -1, pfl_Volume(1), -101)
            Call showThisTracksPFLTitle("CLX 1: kezdõ szignál", True)
        Case "END"
            Call showThisTracksPFLTitle("CLX 1: lezáró szignál", True)
            Call BASS_ChannelSetAttributes(handle, -1, pfl_Volume(1), -101)
        Case "UND"
            ' allways start underlay  silent
            Call BASS_ChannelSetAttributes(handle, -1, 0, -101)
        Case Else
            Call BASS_ChannelSetAttributes(handle, -1, pfl_CLXVolume(1), -101)
            Call showThisTracksPFLTitle("CLX 1: " & PFL_CLXtitleArray1(PFL_CLX_SelItem(1)) & " (" & PFL_CLX_SelItem(1) + 1 & "/" & PFL_CLXItems(1) & ")", True)
    End Select
    
    If (BASS_ChannelPlay(handle, BASSFALSE) = 0) Then
        Call LogWrite(defPlaylistFileName, 1, "", "X", "P-TR", "Can't play 1: " & PFL_CLX(1), 0, 0, 0, 0, 0, 0, 0, "")
        Exit Sub
    Else
        If first = True Then
            PFL_clx1On = True
            COND_PFL1Else = False
            COND_PFL1StartNext = False
        End If
    End If
    
    If PFL_CLX(1) <> "UND" Then
        Call LogWrite(defPlaylistFileName, 1, "", "P", "P-TR", pflMainForm.lblPFL.Caption, 0, 0, 0, 0, 0, 0, 0, 0)
    Else
        Call LogWrite(defPlaylistFileName, 1, "", "P", "P-TR", "CLX1 uderlay", 0, 0, 0, 0, 0, 0, 0, 0)
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFLCLX_1: " & Err.Number)
End Sub

Public Sub playPFLCLX_2(handle As Long, startCue As Double, first As Boolean)
On Error GoTo ErrorHandler
    
    If startCue > 0 Then
        If (BASS_ChannelSetPosition(handle, BASS_ChannelSeconds2Bytes(handle, startCue)) = 0) Then _
            Call BASS_ChannelSetPosition(handle, 0)
    End If
    
    Select Case PFL_CLX(2)
        Case "BEG"
            Call BASS_ChannelSetAttributes(handle, -1, pfl_Volume(2), -101)
            Call showThisTracksPFLTitle("CLX 2: kezdõ szignál", True)
        Case "END"
            Call showThisTracksPFLTitle("CLX 2: lezáró szignál", True)
            Call BASS_ChannelSetAttributes(handle, -1, pfl_Volume(2), -101)
        Case "UND"
            ' allways start underlay  silent
            Call BASS_ChannelSetAttributes(handle, -1, 0, -101)
        Case Else
            Call BASS_ChannelSetAttributes(handle, -1, pfl_CLXVolume(2), -101)
            Call showThisTracksPFLTitle("CLX 2: " & PFL_CLXtitleArray2(PFL_CLX_SelItem(2)) & " (" & PFL_CLX_SelItem(2) + 1 & "/" & PFL_CLXItems(2) & ")", True)
    End Select
    
    If (BASS_ChannelPlay(handle, BASSFALSE) = 0) Then
        Call LogWrite(defPlaylistFileName, 2, "", "X", "P-TR", "Can't play 2: " & PFL_CLX(2), 0, 0, 0, 0, 0, 0, 0, "")
        Exit Sub
    Else
        If first = True Then
            PFL_clx2On = True
            COND_PFL2Else = False
            COND_PFL2StartNext = False
        End If
    End If
    
    If PFL_CLX(2) <> "UND" Then
        Call LogWrite(defPlaylistFileName, 2, "", "P", "P-TR", pflMainForm.lblPFL.Caption, 0, 0, 0, 0, 0, 0, 0, 0)
    Else
        Call LogWrite(defPlaylistFileName, 2, "", "P", "P-TR", "CLX2 uderlay", 0, 0, 0, 0, 0, 0, 0, 0)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFLCLX_2: " & Err.Description & " " & Erl)
End Sub

Public Sub playPFLCLX_3(handle As Long, startCue As Double, first As Boolean)
On Error GoTo ErrorHandler
    
    If startCue > 0 Then
        If (BASS_ChannelSetPosition(handle, BASS_ChannelSeconds2Bytes(handle, startCue)) = 0) Then _
            Call BASS_ChannelSetPosition(handle, 0)
    End If
    
    Select Case PFL_CLX(3)
        Case "BEG"
            Call BASS_ChannelSetAttributes(handle, -1, pfl_Volume(3), -101)
            Call showThisTracksPFLTitle("CLX 3: kezdõ szignál", True)
        Case "END"
            Call showThisTracksPFLTitle("CLX 3: lezáró szignál", True)
            Call BASS_ChannelSetAttributes(handle, -1, pfl_Volume(3), -101)
        Case "UND"
            ' allways start underlay  silent
            Call BASS_ChannelSetAttributes(handle, -1, 0, -101)
        Case Else
            Call BASS_ChannelSetAttributes(handle, -1, pfl_CLXVolume(3), -101)
            Call showThisTracksPFLTitle("CLX 3: " & PFL_CLXtitleArray3(PFL_CLX_SelItem(3)) & " (" & PFL_CLX_SelItem(3) + 1 & "/" & PFL_CLXItems(3) & ")", True)
    End Select
    
    If (BASS_ChannelPlay(handle, BASSFALSE) = 0) Then
        Call LogWrite(defPlaylistFileName, 3, "", "X", "P-TR", "Can't play 3: " & PFL_CLX(3), 0, 0, 0, 0, 0, 0, 0, "")
        Exit Sub
    Else
        If first = True Then
            PFL_clx3On = True
        End If
    End If
    
    If PFL_CLX(3) <> "UND" Then
        Call LogWrite(defPlaylistFileName, 3, "", "P", "P-TR", pflMainForm.lblPFL.Caption, 0, 0, 0, 0, 0, 0, 0, 0)
    Else
        Call LogWrite(defPlaylistFileName, 3, "", "P", "P-TR", "CLX3 uderlay", 0, 0, 0, 0, 0, 0, 0, 0)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFLCLX_3: " & Err.Number)
End Sub

Public Sub playPFLCLX_ImmediateUnderlay(track As Integer, handle As Long, startCue As Double)
On Error GoTo ErrorHandler
    
    If startCue > 0 Then
        If (BASS_ChannelSetPosition(handle, BASS_ChannelSeconds2Bytes(handle, startCue)) = 0) Then _
            Call BASS_ChannelSetPosition(handle, 0)
    End If
    
    ' start with initial volume
    Call BASS_ChannelSetAttributes(handle, -1, PFL_action_Underlay_Start_Volume(track), -101)
    
    If (BASS_ChannelPlay(handle, BASSFALSE) = 0) Then
        Call LogWrite(defPlaylistFileName, 3, "", "X", "P-TR", "Can't play " & track & ": immediate underlay", 0, 0, 0, 0, 0, 0, 0, "")
        Exit Sub
    Else
        If PFL_action_Underlay_Start_SlideLength(track) > 0 Then
            Call BASS_ChannelSlideAttributes(handle, -1, PFL_action_Underlay_Start_SlideVolumeTo(track), -101, PFL_action_Underlay_Start_SlideLength(track))
        End If
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "playPFLCLX_ImmediateUnderlay: " & Err.Number)
End Sub

Public Sub slidePFLUnderlay(track As Integer, toVolume As Integer, duringLength As Long)
On Error GoTo ErrorHandler

     If (BASS_ChannelIsActive(PFL_ClxUndHandle(track))) Then Call BASS_ChannelSlideAttributes(PFL_ClxUndHandle(track), -1, toVolume, -101, duringLength)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "slidePFLUnderlay: " & Err.Number)
End Sub

Public Sub fadeoutPFLUnderlay(track As Integer, duringLength As Long)
On Error GoTo ErrorHandler

     If (BASS_ChannelIsActive(PFL_ClxUndHandle(track))) Then Call BASS_ChannelSlideAttributes(PFL_ClxUndHandle(track), -1, -2, -101, duringLength)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "slidePFLUnderlay: " & Err.Number)
End Sub

'*******************************************************************************************************
'*******************************************************************************************************
'** PFL DropIn
'*******************************************************************************************************
'*******************************************************************************************************
Sub PlayImmediateDropInPFL(selItem As Integer, startCue As Double)
On Error GoTo ErrorHandler
    
    ' dynamically create dropIn handle
    If lastDeviceNR <> 2 Then Call setPFLTracksDevice
    
    If defSampleSoftware = 0 Then
        PFL_Immediate_DropInHandle(selItem) = BASS_StreamCreateFile(BASSFALSE, PFL_immediate_dropIn_TotalPathArray(selItem), 0, 0, BASS_STREAM_AUTOFREE)
    Else
        PFL_Immediate_DropInHandle(selItem) = BASS_StreamCreateFile(BASSFALSE, PFL_immediate_dropIn_TotalPathArray(selItem), 0, 0, BASS_STREAM_AUTOFREE Or BASS_SAMPLE_SOFTWARE)
    End If
    
    Call BASS_ChannelPreBuf(PFL_Immediate_DropInHandle(selItem), defSoundBufferTracks)

    Call BASS_ChannelSetAttributes(PFL_Immediate_DropInHandle(selItem), -1, PFL_immediate_dropIn_VolumeArray(selItem), -101)
    
    If startCue > 0 Then
        If (BASS_ChannelSetPosition(PFL_Immediate_DropInHandle(selItem), BASS_ChannelSeconds2Bytes(PFL_Immediate_DropInHandle(selItem), startCue)) = 0) Then
            WriteLog "dropin " & selItem & " start from beginning"
            Call BASS_ChannelSetPosition(PFL_Immediate_DropInHandle(selItem), 0)
        End If
    End If

    If (BASS_ChannelPlay(PFL_Immediate_DropInHandle(selItem), BASSFALSE) = 0) Then
        Call ErrorLogWrite("CATCH-ERR", "PFL dropin: can't play first dropin" & PFL_immediate_dropIn_TitleArray(selItem))
        Call LogWrite(defPlaylistFileName, 1, "", "X", "P-TR", "Can't play immediate dropin: " & PFL_immediate_dropIn_TitleArray(selItem), 0, 0, 0, 0, 0, 0, 0, "")
    Else
        Call showThisTracksPFLTitle(" signal: " & PFL_immediate_dropIn_TitleArray(selItem), False)
        Call LogWrite(defPlaylistFileName, 1, "", "P", "P-TR", "imm. dropin: " & PFL_immediate_dropIn_TitleArray(selItem), 0, 0, 0, 0, 0, 0, 0, "")
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PlayImmediateDropInPFL: " & Err.Number)
End Sub

Sub PlayDropInPFL_1(selItem As Integer, startCue As Double)
On Error GoTo ErrorHandler
    
    ' dynamically create dropIn handle
    If lastDeviceNR <> 2 Then Call setPFLTracksDevice
    PFL_DropInHandle1(PFL_dropIn_SelItem(1)) = BASS_StreamCreateFile(BASSFALSE, PFL_dropIn_TotalPathArray1(PFL_dropIn_SelItem(1)), 0, 0, BASS_STREAM_AUTOFREE)
    Call BASS_ChannelPreBuf(PFL_DropInHandle1(PFL_dropIn_SelItem(1)), defSoundBufferTracks)

    Call BASS_ChannelSetAttributes(PFL_DropInHandle1(selItem), -1, PFL_dropIn_VolumeArray1(selItem), -101)
    
    If startCue > 0 Then
        If (BASS_ChannelSetPosition(PFL_DropInHandle1(selItem), BASS_ChannelSeconds2Bytes(PFL_DropInHandle1(selItem), startCue)) = 0) Then
            WriteLog "dropin " & selItem & " start from beginning"
            Call BASS_ChannelSetPosition(PFL_DropInHandle1(selItem), 0)
        End If
    End If

    If (BASS_ChannelPlay(PFL_DropInHandle1(selItem), BASSFALSE) = 0) Then
        Call ErrorLogWrite("CATCH-ERR", "PFL dropin: can't play " & PFL_dropIn_TitleArray1(selItem))
        Call LogWrite(defPlaylistFileName, 1, "", "X", "P-TR", "Can't play dropin: " & PFL_dropIn_TitleArray1(selItem), 0, 0, 0, 0, 0, 0, 0, "")
    Else
        Call showThisTracksPFLTitle(" dropIn: " & PFL_dropIn_TitleArray1(selItem), False)
        Call LogWrite(defPlaylistFileName, 1, "", "P", "P-TR", "dropin1: " & PFL_dropIn_TitleArray1(selItem), 0, 0, 0, 0, 0, 0, 0, "")
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PlayDropInPFL_1: " & Err.Number)
End Sub

Sub PlayDropInPFL_2(selItem As Integer, startCue As Double)
On Error GoTo ErrorHandler
    'Debug.Print startCue & " " & PFL_dropIn_TotalPathArray2(PFL_dropIn_SelItem(2))
    ' dynamically create dropIn handle
    If lastDeviceNR <> 2 Then Call setPFLTracksDevice
    PFL_DropInHandle2(PFL_dropIn_SelItem(2)) = BASS_StreamCreateFile(BASSFALSE, PFL_dropIn_TotalPathArray2(PFL_dropIn_SelItem(2)), 0, 0, BASS_STREAM_AUTOFREE)
    Call BASS_ChannelPreBuf(PFL_DropInHandle2(PFL_dropIn_SelItem(2)), defSoundBufferTracks)
    'Debug.Print PFL_DropInHandle2(PFL_dropIn_SelItem(2))
    Call BASS_ChannelSetAttributes(PFL_DropInHandle2(selItem), -1, PFL_dropIn_VolumeArray2(selItem), -101)
    
    If startCue > 0 Then
        If (BASS_ChannelSetPosition(PFL_DropInHandle2(selItem), BASS_ChannelSeconds2Bytes(PFL_DropInHandle2(selItem), startCue)) = 0) Then
            WriteLog "dropin " & selItem & " start from beginning"
            Call BASS_ChannelSetPosition(PFL_DropInHandle2(selItem), 0)
        End If
    End If
    
    If (BASS_ChannelPlay(PFL_DropInHandle2(selItem), BASSFALSE) = 0) Then
        Call ErrorLogWrite("CATCH-ERR", "PFL dropin: can't play " & PFL_dropIn_TitleArray2(selItem))
        Call LogWrite(defPlaylistFileName, 2, "", "X", "P-TR", "Can't play dropin: " & PFL_dropIn_TitleArray2(selItem), 0, 0, 0, 0, 0, 0, 0, "")
    Else
        Call showThisTracksPFLTitle(" dropIn: " & PFL_dropIn_TitleArray2(selItem), False)
        Call LogWrite(defPlaylistFileName, 2, "", "P", "P-TR", "dropin2: " & PFL_dropIn_TitleArray2(selItem), 0, 0, 0, 0, 0, 0, 0, "")
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PlayDropInPFL_2: " & Err.Number)
End Sub

Sub PlayDropInPFL_3(selItem As Integer, startCue As Double)
On Error GoTo ErrorHandler
    
    ' dynamically create dropIn handle
    If lastDeviceNR <> 2 Then Call setPFLTracksDevice
    PFL_DropInHandle3(PFL_dropIn_SelItem(3)) = BASS_StreamCreateFile(BASSFALSE, PFL_dropIn_TotalPathArray3(PFL_dropIn_SelItem(3)), 0, 0, BASS_STREAM_AUTOFREE)
    Call BASS_ChannelPreBuf(PFL_DropInHandle3(PFL_dropIn_SelItem(3)), defSoundBufferTracks)
    
    Call BASS_ChannelSetAttributes(PFL_DropInHandle3(selItem), -1, PFL_dropIn_VolumeArray3(selItem), -101)
    
    If startCue > 0 Then
        If (BASS_ChannelSetPosition(PFL_DropInHandle3(selItem), BASS_ChannelSeconds2Bytes(PFL_DropInHandle3(selItem), startCue)) = 0) Then
            WriteLog "dropin " & selItem & " start from beginning"
            Call BASS_ChannelSetPosition(PFL_DropInHandle3(selItem), 0)
        End If
    End If
    
    If (BASS_ChannelPlay(PFL_DropInHandle3(selItem), BASSFALSE) = 0) Then
        Call ErrorLogWrite("CATCH-ERR", "PFL dropin: can't play " & PFL_dropIn_TitleArray3(selItem))
        Call LogWrite(defPlaylistFileName, 3, "", "X", "P-TR", "Can't play dropin: " & PFL_dropIn_TitleArray3(selItem), 0, 0, 0, 0, 0, 0, 0, "")
    Else
        Call showThisTracksPFLTitle(" dropIn: " & PFL_dropIn_TitleArray3(selItem), False)
        Call LogWrite(defPlaylistFileName, 3, "", "P", "P-TR", "dropin3: " & PFL_dropIn_TitleArray3(selItem), 0, 0, 0, 0, 0, 0, 0, "")
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PlayDropInPFL_3: " & Err.Number)
End Sub

'*******************************************************************************************************
'*******************************************************************************************************
'** PFL signal PFL
'*******************************************************************************************************
'*******************************************************************************************************
Public Sub stopPFL(handle As Long, toFree As Boolean)
On Error GoTo ErrorHandler

    If handle Then
        Call BASS_ChannelStop(handle)
        If toFree = True Then Call BASS_StreamFree(handle)
        handle = 0
    Else
        Exit Sub
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "stopPFL: " & Err.Number)
End Sub

'*******************************************************************************************************
'*******************************************************************************************************
'** PFL TIMER
'*******************************************************************************************************
'*******************************************************************************************************
' play next sync PFL
Sub PlayNextPFL1()
On Error GoTo ErrorHandler
    
    Dim isFirst As Boolean
    
    If pfl_isCLX(2) = 0 Then
        Call playPFL2(-1)
    Else
        ' existing beginning
        If PFL_CLX_BegLength(2) > 0 Then
            PFL_CLX(2) = "BEG"
            isFirst = True
            Call playPFL_CLX2(0, isFirst)
        Else
            isFirst = True
            If PFL_CLX_UndLength(2) > 0 Then
                PFL_CLX(2) = "UND"
                Call playPFL_CLX2(0, isFirst)
                isFirst = False
            End If
            
            ' there are some clx items
            If PFL_CLXItems(2) > 0 Then
                PFL_CLX(2) = 0
                Call playPFL_CLX2(0, isFirst)
            End If
        End If
    End If
   
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PlayNextPFL1: " & Err.Number)
End Sub

Sub PlayNextPFL2()
On Error GoTo ErrorHandler
    
    Dim isFirst As Boolean
    
    If pfl_isCLX(3) = 0 Then
        Call playPFL3(-1)
    Else
        ' existing beginning
        If PFL_CLX_BegLength(3) > 0 Then
            PFL_CLX(3) = "BEG"
            isFirst = True
            Call playPFL_CLX3(0, isFirst)
        Else
            isFirst = True
            If PFL_CLX_UndLength(3) > 0 Then
                PFL_CLX(3) = "UND"
                Call playPFL_CLX3(0, isFirst)
                isFirst = False
            End If
            
            ' there are some clx items
            If PFL_CLXItems(3) > 0 Then
                PFL_CLX(3) = 0
                Call playPFL_CLX3(0, isFirst)
            End If
        End If
        
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PlayNextPFL2: " & Err.Number)
End Sub

'*******************************************************************************************************
'*******************************************************************************************************
'** PFL Loop SyncProc
'*******************************************************************************************************
'*******************************************************************************************************
Sub PFL1_LoopSyncProc(ByVal handle As Long, ByVal channel As Long, ByVal data As Long, ByVal user As Long)
On Error GoTo ErrorHandler
    
    If (BASS_ChannelSetPosition(PFL_Handle(1), PFL_LoopStartBytes(1)) = 0) Then ' try seeking to loop start
        Call BASS_ChannelSetPosition(PFL_Handle(1), 0) ' failed, go to start of file instead
    End If
    
    
    pfl_loopCycles(1) = pfl_loopCycles(1) + 1
    
    If pfl_dropInLoopMSLength(1) > 0 Then
        If pfl_loopCycles(1) = pfl_loopTotalCycles(1) Then Call BASS_ChannelRemoveSync(PFL_Handle(1), lsyncLoopPFL1)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PFL1_LoopSyncProc: " & Err.Number)
End Sub

Sub PFL2_LoopSyncProc(ByVal handle As Long, ByVal channel As Long, ByVal data As Long, ByVal user As Long)
On Error GoTo ErrorHandler
    
    If (BASS_ChannelSetPosition(PFL_Handle(2), PFL_LoopStartBytes(2)) = 0) Then ' try seeking to loop start
            Call BASS_ChannelSetPosition(PFL_Handle(2), 0) ' failed, go to start of file instead
    End If
    
    pfl_loopCycles(2) = pfl_loopCycles(2) + 1
    
    If pfl_dropInLoopMSLength(2) > 0 Then
        If pfl_loopCycles(2) = pfl_loopTotalCycles(2) Then Call BASS_ChannelRemoveSync(PFL_Handle(2), lsyncLoopPFL2)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PFL2_LoopSyncProc: " & Err.Number)
End Sub

Sub PFL3_LoopSyncProc(ByVal handle As Long, ByVal channel As Long, ByVal data As Long, ByVal user As Long)
On Error GoTo ErrorHandler
    
    If (BASS_ChannelSetPosition(PFL_Handle(3), PFL_LoopStartBytes(3)) = 0) Then ' try seeking to loop start
            Call BASS_ChannelSetPosition(PFL_Handle(3), 0) ' failed, go to start of file instead
    End If
    
    pfl_loopCycles(3) = pfl_loopCycles(3) + 1
    
    If pfl_dropInLoopMSLength(3) > 0 Then
        If pfl_loopCycles(3) = pfl_loopTotalCycles(3) Then Call BASS_ChannelRemoveSync(PFL_Handle(3), lsyncLoopPFL3)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PFL3_LoopSyncProc: " & Err.Number)
End Sub

Sub PFL1_SetLoopEnd(ByVal handle As Long, ByVal pos As Long)
On Error GoTo ErrorHandler
    
    Call BASS_ChannelRemoveSync(handle, lsyncLoopPFL1) ' remove old sync
    If pos > 0 Then lsyncLoopPFL1 = BASS_ChannelSetSync(handle, BASS_SYNC_POS Or BASS_SYNC_MIXTIME, pos, AddressOf PFL1_LoopSyncProc, 0) ' set new sync

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PFL1_SetLoopEnd: " & Err.Number)
End Sub

Sub PFL2_SetLoopEnd(ByVal handle As Long, ByVal pos As Long)
On Error GoTo ErrorHandler
    
    Call BASS_ChannelRemoveSync(handle, lsyncLoopPFL2) ' remove old sync
    If pos > 0 Then lsyncLoopPFL2 = BASS_ChannelSetSync(handle, BASS_SYNC_POS Or BASS_SYNC_MIXTIME, pos, AddressOf PFL2_LoopSyncProc, 0) ' set new sync

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PFL2_SetLoopEnd: " & Err.Number)
End Sub

Sub PFL3_SetLoopEnd(ByVal handle As Long, ByVal pos As Long)
On Error GoTo ErrorHandler
    
    Call BASS_ChannelRemoveSync(handle, lsyncLoopPFL3) ' remove old sync
    If pos > 0 Then lsyncLoopPFL3 = BASS_ChannelSetSync(handle, BASS_SYNC_POS Or BASS_SYNC_MIXTIME, pos, AddressOf PFL3_LoopSyncProc, 0) ' set new sync

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PFL3_SetLoopEnd: " & Err.Number)
End Sub

Sub PFL_LoopSetToIntro(ByVal handle As Long, ByVal pos As Long)
On Error GoTo ErrorHandler
    
    Select Case handle
        Case PFL_Handle(1)
            Call BASS_ChannelRemoveSync(handle, lsyncLoopPFL1)
        Case PFL_Handle(2)
            Call BASS_ChannelRemoveSync(handle, lsyncLoopPFL2)
        Case PFL_Handle(3)
            Call BASS_ChannelRemoveSync(handle, lsyncLoopPFL3)
    End Select
'    If (BASS_ChannelSetPosition(handle, pos) = 0) Then ' try seeking to loop start
'        Call BASS_ChannelSetPosition(handle, 0) ' failed, go to start of file instead
'    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "PFL_LoopSetToIntro: " & Err.Number)
End Sub


