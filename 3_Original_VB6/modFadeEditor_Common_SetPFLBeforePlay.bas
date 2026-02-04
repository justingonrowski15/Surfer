Attribute VB_Name = "modFadeEditor_Common_SetPFL"
Option Explicit

Public playStartTime(3) As String
Public length(3) As Long
Public totalLength(3) As Long
Public endCue(3) As Long
Public clxLength(3) As Long
Public playLength(3) As Long

Public selPFLsongID(3) As Long ' used in setLoopsBack for editor

Public startCue(3) As Long
Public newStartCue(3) As Long
Public Intro(3) As Long
Public loopStart(3) As Long
Public loopEnd(3) As Long

Public isTeaser(3) As Boolean
Public isTeaserINT(3) As Integer

Public loopDuration(3) As Long
Public loopedArea(3) As Long
Public loopRest(3) As Long
Public toldani(3) As Long
Public loopTotalCycles(3) As Long
Public loopCycles(3) As Long
Public loopEnabled(3) As Integer
Public loopClicked(3) As Boolean
Public loopClickedINT(3) As Integer

Public isLooped(3) As Boolean   ' added 90327 enabling dinamic set of loop values on Play PFL

Public selStart(3) As Long
Public selEnd(3) As Long
Public fadeIn(3) As Long
Public fadeOut(3) As Long
Public Outro(3) As Long
Public fadeOutCue(3) As Long

Public flag(3) As String
Public PlayFile(3) As String
Public playTitle(3) As String

Public signalTitle(3) As String
Public signalMSLength(3) As Long
Public signalFile(3) As String
Public signalPos(3) As Long
Public signalPosInNext(3) As Long

Public pflVolume(3) As Integer
Public pflDuck(3) As Integer
Public pflDuckNext(3) As Integer

Public signalVolume(3) As Integer
Public signalDuck(3) As Integer
Public signalDuckNext(3) As Integer

Public clxVolume(3) As Integer
Public underlayVolume(3) As Integer



' track just opened
Public trackerJustOpened As Boolean ' prevent double width adjusting and waveform drawing
Public signalJustAdded As Boolean ' prevent double signal waveform drawing

' added 90320 prevent double preparing on tracks play
Public tracksChanged As Boolean

Public trackerRow As Integer


' playlist sound row
Public selSoundRow(3) As Integer

Public trackLengthDiv As Double


'***********************************************************************************
'***********************************************************************************
'** ' var: TRACKER PFL values
'***********************************************************************************
'***********************************************************************************

' PFL matter
Public timePFL1 As Double
Public timePFL2 As Double
Public timePFL3 As Double

' position of item play
Public timePFL1CLX As Double
Public timePFL2CLX As Double
Public timePFL3CLX As Double

' position of total block play
Public timePFL1CLX_Total As Double
Public timePFL2CLX_Total As Double
Public timePFL3CLX_Total As Double

' end of last clx item used in timer
Public PFL_CLX_end1 As Double
Public PFL_CLX_end2 As Double
Public PFL_CLX_end3 As Double


Public PFL_PlayTitle1 As String, PFL_playTitle2 As String, PFL_playTitle3 As String

Public PFL_playFile1 As String, PFL_playFile2 As String, PFL_playFile3 As String
Public PFL_Length1 As Long, PFL_StartCue1 As Long, PFL_PlayLength1 As Long, PFL_NewStartCue1 As Long, PFL_FadeIn1 As Long, PFL_nextTrackStart1 As Long, PFL_FadeOutCue1 As Long, PFL_FadeOut1 As Long
Public PFL_Length2 As Long, PFL_StartCue2 As Long, PFL_PlayLength2 As Long, PFL_NewStartCue2 As Long, PFL_FadeIn2 As Long, PFL_nextTrackStart2 As Long, PFL_FadeOutCue2 As Long, PFL_FadeOut2 As Long
Public PFL_Length3 As Long, PFL_StartCue3 As Long, PFL_PlayLength3 As Long, PFL_NewStartCue3 As Long, PFL_FadeIn3 As Long, PFL_nextTrackStart3 As Long, PFL_FadeOutCue3 As Long, PFL_FadeOut3 As Long

Public PFL_FadeIn2Diff As Long, PFL_FadeIn3Diff As Long ' if clicked into fadein area

Public PFL_CLXlength1 As Long, PFL_CLXlength2 As Long, PFL_CLXlength3 As Long

Public PFL_Intro1 As Long, PFL_Intro2 As Long, PFL_Intro3 As Long

Public PFL_LoopEnabled1 As Integer, PFL_LoopEnabled2 As Integer, PFL_LoopEnabled3 As Integer
Public PFL_LoopStart1 As Long, PFL_LoopStart2 As Long, PFL_LoopStart3 As Long
Public PFL_LoopEnd1 As Long, PFL_LoopEnd2 As Long, PFL_LoopEnd3 As Long

Public PFL_LoopStartBytes As Long
Public PFL_LoopEndBytes As Long
Public PFL_SelectedLoop As Integer

Public PFL1Volume As Integer, PFL2Volume As Integer, PFL3Volume As Integer   ' translated volume
Public PFL_IntVolume1 As Integer, PFL_IntVolume2 As Integer, PFL_IntVolume3 As Integer  'real volume

Public PFL_IntDuck1 As Integer, PFL_IntDuck2 As Integer, PFL_IntDuck3 As Integer
Public PFL_Duck1 As Integer, PFL_Duck2 As Integer, PFL_Duck3 As Integer

Public PFL_IntDuck1_Next As Integer, PFL_IntDuck2_Next As Integer, PFL_IntDuck3_Next As Integer
Public PFL_Duck1_Next As Integer, PFL_Duck2_Next As Integer, PFL_Duck3_Next As Integer


Public PFL1NextStart As Double
Public PFL2NextStart As Double
Public PFL1FadeOutCue As Double
Public PFL2FadeOutCue As Double

Public PFL1Length As Double ' added 090721 for stop PFL if > length
Public PFL2Length As Double

' important cause of signal duck back
Public PFL1SignalPlayLength As Double
Public PFL2SignalPlayLength As Double
Public PFL3SignalPlayLength As Double

Public PFL_SignalTitle1 As String, PFL_SignalTitle2 As String, PFL_SignalTitle3 As String
Public PFL_SignalLength1 As Long, PFL_SignalLength2 As Long, PFL_SignalLength3 As Long
Public PFL_SignalFile1 As String, PFL_SignalFile2 As String, PFL_SignalFile3 As String
Public PFL_SignalStart1 As Long, PFL_SignalStart2 As Long, PFL_SignalStart3 As Long

Public PFL_SignalIntVolume1 As Integer, PFL_SignalIntVolume2 As Integer, PFL_SignalIntVolume3 As Integer
Public PFL_SignalVolume1 As Integer, PFL_SignalVolume2 As Integer, PFL_SignalVolume3 As Integer

Public PFL_SignalIntDuck1 As Integer, PFL_SignalIntDuck2 As Integer, PFL_SignalIntDuck3 As Integer
Public PFL_SignalDuck1 As Integer, PFL_SignalDuck2 As Integer, PFL_SignalDuck3 As Integer

' if signal overlapes next beginning of the next pfl next pfl will start with duck_next volume
Public PFL_SignalIntDuck1_Next As Integer, PFL_SignalIntDuck2_Next As Integer, PFL_SignalIntDuck3_Next As Integer
Public PFL_SignalDuck1_Next As Integer, PFL_SignalDuck2_Next As Integer, PFL_SignalDuck3_Next As Integer

Public PFL1SignalStart As Double
Public PFL2SignalStart As Double
Public PFL3SignalStart As Double

Public PFL1_SignalStartCue As Double, PFL2_SignalStartCue As Double, PFL3_SignalStartCue As Double


Public PFL_CLXIntVolume1 As Integer, PFL_CLXIntVolume2 As Integer, PFL_CLXIntVolume3 As Integer
Public PFL_CLXVolume1 As Integer, PFL_CLXVolume2 As Integer, PFL_CLXVolume3 As Integer

Public PFL_UnderlayIntVolume1 As Integer, PFL_UnderlayIntVolume2 As Integer, PFL_UnderlayIntVolume3 As Integer
Public PFL_UnderlayVolume1 As Integer, PFL_UnderlayVolume2 As Integer, PFL_UnderlayVolume3 As Integer

' conditions
Public COND_PFL1StartNext As Boolean
Public COND_PFL2StartNext As Boolean

Public COND_PFL1SignalCanStart As Boolean
Public COND_PFL2SignalCanStart As Boolean
Public COND_PFL3SignalCanStart As Boolean

Public COND_PFL1SignalPlayed As Boolean
Public COND_PFL2SignalPlayed As Boolean
Public COND_PFL3SignalPlayed As Boolean

Public COND_PFL1SignalOverlapsNextTrack As Boolean
Public COND_PFL2SignalOverlapsNextTrack As Boolean


Public COND_PFL1FadeOut As Boolean
Public COND_PFL2FadeOut As Boolean

Public COND_PFL1Else As Boolean
Public COND_PFL2Else As Boolean

Public COND_PFL1LoopSignalToIntro As Boolean
Public COND_PFL2LoopSignalToIntro As Boolean
Public COND_PFL3LoopSignalToIntro As Boolean

Public COND_PFL1End As Boolean
Public COND_PFL2End As Boolean
Public COND_PFL3End As Boolean

Public COND_PFL1CLXBeginningPlayed As Boolean
Public COND_PFL2CLXBeginningPlayed As Boolean
Public COND_PFL3CLXBeginningPlayed As Boolean


Public COND_PFL2_DuckNext As Boolean

' playing pfl tracks
Public PFL_clx1On As Boolean
Public PFL_clx2On As Boolean
Public PFL_clx3On As Boolean

' tracker set mode
Public TRACK_ModeStart(3) As String
Public TRACK_ModeEnd(3) As String

Public TRACK_SetEnd(3) As Boolean
Public TRACK_SetStart(3) As Boolean

Public PFL_isCLX(3) As Boolean
Public PFL_isCLX_INT(3) As Integer


'******************************************************************************************
'*** PFL CLX
'******************************************************************************************

' PFL composition
Public PFL_CLX_BegID(3) As Long
Public PFL_CLX_UndID(3) As Long
Public PFL_CLX_EndID(3) As Long

Public PFL_CLX_BegLength(3) As Long
Public PFL_CLX_UndLength(3) As Long
Public PFL_CLX_EndLength(3) As Long

' PFL items
Public PFL_CLXItems(3) As Integer

Public PFL_CLXflagArray1() ' As String
Public PFL_CLXflagArray2() ' As String
Public PFL_CLXflagArray3() ' As String

Public PFL_CLXtitleArray1()
Public PFL_CLXtitleArray2()
Public PFL_CLXtitleArray3()

Public PFL_CLXpathArray1()
Public PFL_CLXpathArray2()
Public PFL_CLXpathArray3()

Public PFL_CLXlengthArray1()
Public PFL_CLXlengthArray2()
Public PFL_CLXlengthArray3()

Public PFL_CLXStartTimeArray1()
Public PFL_CLXStartTimeArray2()
Public PFL_CLXStartTimeArray3()


Public PFL_CLX_position(3) As Long
Public PFL_CLX(3) As String
Public PFL_CLX_SelItem(3) As Integer

'******************************************************************************************
'*** TRACKER PFL CONDITIONS
'******************************************************************************************
Public pflOn As Boolean


Public trackLeft As Boolean
Public trackRight As Boolean

Public clickTrack As Integer
Public clickTrackPos As Long
Public clickPos(3) As Long

Public trackerIsPlaying As Boolean
Public blockTrackerActions As Boolean

' 3 tracks
Public soundDown(3) As Boolean
Public sound_down_X(3) As Long

Public startTopDown(3) As Boolean
Public startBottomDown(3) As Boolean
Public startTop_down_X(3) As Long
Public startBottom_down_X(3) As Long

Public outroTopDown(3) As Boolean
Public outroBottomDown(3) As Boolean
Public outroTop_down_X(3) As Long
Public outroBottom_down_X(3) As Long

Public endCueDown(3) As Long
Public endCue_down_X(3) As Long

' 3 insert signals
Public soundDown_signal(3) As Boolean
Public sound_down_signal_X(3) As Long

' when click on main frame set actual track
' set tracks signal
Public addSignalTo As Integer
' set tracks clx
Public setCLXTo As Integer


Public signalCollisionDiv As Double

Public deb_clickPos1 As Long
Public deb_clickPos2 As Long
Public deb_clickPos3 As Long

Public deb_signalPos1 As Long
Public deb_signalPos2 As Long
Public deb_signalPos3 As Long

Public tracks_down_X As Long
Public tracksDown As Boolean

Public clickScroll As Long
Public clickDiff As Long

Public trackMoved As Boolean

' last played
Public lastPlayedRowTrack1 As Integer
Public lastPlayedRowTrack2 As Integer
Public lastPlayedRowTrack3 As Integer


Public Function setTrackDivider(track2length As Long) As Double
On Error GoTo ErrorHandler

    Dim lDiv As Integer
    
    For lDiv = 1 To 1024
        lDiv = 2 * lDiv
        'If (track2length / lDiv) < 4400 Then
        If (track2length / lDiv) < 23400 Then
            setTrackDivider = lDiv
             Exit For
        End If
    Next lDiv
    

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setTrackDivider: " & Err.Number & "  " & Erl)
    setTrackDivider = 30
End Function

Public Sub setPFLTracks_Step_2_Volumes()
On Error GoTo ErrorHandler
    
    PFL_IntVolume1 = pflVolume(1)
    PFL_IntVolume2 = pflVolume(2)
    PFL_IntVolume3 = pflVolume(3)
       
    PFL1Volume = SetVolume(PFL_IntVolume1)
    PFL2Volume = SetVolume(PFL_IntVolume2)
    PFL3Volume = SetVolume(PFL_IntVolume3)
    
    pflMainForm.asxTrackvolume(1).Caption = PFL_IntVolume1 & " dB"
    pflMainForm.asxTrackvolume(2).Caption = PFL_IntVolume2 & " dB"
    pflMainForm.asxTrackvolume(3).Caption = PFL_IntVolume3 & " dB"
       
    pflMainForm.pdpTrackVolume(1).value = checkNumeric(PFL_IntVolume1)
    pflMainForm.pdpTrackVolume(2).value = checkNumeric(PFL_IntVolume2)
    pflMainForm.pdpTrackVolume(3).value = checkNumeric(PFL_IntVolume3)
    
    PFL_IntDuck1 = pflDuck(1)
    PFL_IntDuck2 = pflDuck(2)
    PFL_IntDuck3 = pflDuck(3)
    
    PFL_Duck1 = SetVolume(PFL_IntVolume1 + PFL_IntDuck1)
    PFL_Duck2 = SetVolume(PFL_IntVolume2 + PFL_IntDuck2)
    PFL_Duck3 = SetVolume(PFL_IntVolume3 + PFL_IntDuck3)
    
    PFL_IntDuck1_Next = pflDuckNext(1)
    PFL_IntDuck2_Next = pflDuckNext(2)
    PFL_IntDuck3_Next = pflDuckNext(3)
    
    PFL_Duck1_Next = SetVolume(PFL_IntVolume2 + PFL_IntDuck1_Next)
    PFL_Duck2_Next = SetVolume(PFL_IntVolume3 + PFL_IntDuck2_Next)
    PFL_Duck3_Next = SetVolume(PFL_IntVolume1 + PFL_IntDuck3_Next)
    
    PFL_SignalIntVolume1 = signalVolume(1)
    PFL_SignalIntVolume2 = signalVolume(2)
    PFL_SignalIntVolume3 = signalVolume(3)
    
    PFL_SignalVolume1 = SetVolume(PFL_SignalIntVolume1)
    PFL_SignalVolume2 = SetVolume(PFL_SignalIntVolume2)
    PFL_SignalVolume3 = SetVolume(PFL_SignalIntVolume3)
    
    PFL_SignalIntDuck1 = signalDuck(1)
    PFL_SignalIntDuck2 = signalDuck(2)
    PFL_SignalIntDuck3 = signalDuck(3)
    
    PFL_SignalIntDuck1_Next = signalDuckNext(1)
    PFL_SignalIntDuck2_Next = signalDuckNext(2)
    PFL_SignalIntDuck3_Next = signalDuckNext(3)
    
    PFL_SignalDuck1 = SetVolume(PFL_IntVolume1 + PFL_SignalIntDuck1)
    PFL_SignalDuck2 = SetVolume(PFL_IntVolume2 + PFL_SignalIntDuck2)
    PFL_SignalDuck3 = SetVolume(PFL_IntVolume3 + PFL_SignalIntDuck3)
    
    PFL_SignalDuck1_Next = SetVolume(PFL_IntVolume2 + PFL_SignalIntDuck1_Next)
    PFL_SignalDuck2_Next = SetVolume(PFL_IntVolume3 + PFL_SignalIntDuck2_Next)
    PFL_SignalDuck3_Next = SetVolume(PFL_IntVolume1 + PFL_SignalIntDuck3_Next)
    
    PFL_CLXIntVolume1 = clxVolume(1)
    PFL_CLXIntVolume2 = clxVolume(2)
    PFL_CLXIntVolume3 = clxVolume(3)
           
    PFL_CLXVolume1 = SetVolume(PFL_CLXIntVolume1)
    PFL_CLXVolume2 = SetVolume(PFL_CLXIntVolume2)
    PFL_CLXVolume3 = SetVolume(PFL_CLXIntVolume3)
    
    PFL_UnderlayIntVolume1 = checkNumeric(underlayVolume(1))
    PFL_UnderlayIntVolume2 = checkNumeric(underlayVolume(2))
    PFL_UnderlayIntVolume3 = checkNumeric(underlayVolume(3))
    
    PFL_UnderlayVolume1 = SetVolume(PFL_UnderlayIntVolume1)
    PFL_UnderlayVolume2 = SetVolume(PFL_UnderlayIntVolume2)
    PFL_UnderlayVolume3 = SetVolume(PFL_UnderlayIntVolume3)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setPFLTracks_Step_2_Volumes: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume Next
End Sub

Public Sub setPFLTracks_Step_3(callerForm As Form)
On Error GoTo ErrorHandler
    
', row1 As Integer, row2 As Integer, row3 As Integer
    With callerForm
                
        ' color
        ' track 1
        Call setWaveFormFlagItem(1, flag(1))
        .pctLoopIs(1).Visible = False
        .shaLoop(1).Visible = False
        
        If flag(1) = "S" Or flag(1) = "C" Then
            .asxTrack(1).ForeColor = &H8080FF
        Else
            .asxTrack(1).ForeColor = &HFFFFFF
        End If

        ' track 2
        Call setWaveFormFlagItem(2, flag(2))
        
        
        .pctLoopIs(2).Visible = False
        .shaLoop(2).Visible = False
                
        If flag(2) = "S" Or flag(2) = "C" Then
            .asxTrack(2).ForeColor = &H8080FF
        Else
            .asxTrack(2).ForeColor = &HFFFFFF
        End If
        
        ' track 3
        Call setWaveFormFlagItem(3, flag(3))
        
        
        .pctLoopIs(3).Visible = False
        .shaLoop(3).Visible = False
                
        If flag(3) = "S" Or flag(3) = "C" Then
            .asxTrack(3).ForeColor = &H8080FF
        Else
            .asxTrack(3).ForeColor = &HFFFFFF
        End If
        
        ' titles
        .asxTrack(1).Caption = UCase$(Left$(playTitle(1), 40))
        .asxTrack(2).Caption = UCase$(Left$(playTitle(2), 40))
        .asxTrack(3).Caption = UCase$(Left$(playTitle(3), 40))
        
         
        
        .pdpDuckVolume(1).value = PFL_IntDuck2
        .asxDuck(1).Caption = PFL_IntDuck2 & " dB"
        
        
        
        .pdpDuckVolume(7).value = PFL_IntDuck2_Next
        .asxDuck(7).Caption = PFL_IntDuck2_Next & " dB"
        
        
        
        .fraTrack(1).Width = length(1) / trackLengthDiv
        .fraTrack(2).Width = length(2) / trackLengthDiv
        .fraTrack(3).Width = length(3) / trackLengthDiv
        
        If loopEnd(1) > 0 Then
            If loopDuration(1) > 0 Then
                .pctLoopIs(1).Visible = True
                If loopEnabled(1) > 0 Then
                    .pctLoopIs(1).Picture = .imlOthers.ListImages(1).Picture
                Else
                    .pctLoopIs(1).Picture = .imlOthers.ListImages(2).Picture
                End If
            End If
        End If

        If loopEnd(2) > 0 Then
            If loopDuration(2) > 0 Then
                .pctLoopIs(2).Visible = True
                If loopEnabled(2) > 0 Then
                    .pctLoopIs(2).Picture = .imlOthers.ListImages(1).Picture
                Else
                    .pctLoopIs(2).Picture = .imlOthers.ListImages(2).Picture
                End If
            End If
        End If
                
        If loopEnd(3) > 0 Then
            If loopDuration(3) > 0 Then
                .pctLoopIs(3).Visible = True
                If loopEnabled(3) > 0 Then
                    .pctLoopIs(3).Picture = .imlOthers.ListImages(1).Picture
                Else
                    .pctLoopIs(3).Picture = .imlOthers.ListImages(2).Picture
                End If
            End If
        End If
         
        ' changes 90326, Tracks and Signals are only prepared here, drawn are in setTracksWidth
        If flag(1) <> "C" Then
            Call prepareTrackWaveform(1)

            If signalMSLength(1) > 0 Then
                .fraSignal(1).Width = signalMSLength(1) / trackLengthDiv
                Call prepareTrackWaveform(4)
            End If
        Else
            Call setPFL_CLXcompData(selSoundRow(1), 1)
            Call PFL_CLX_ItemsData(selSoundRow(1), 1)
            Call showCLXWaveform(1)
            Call clxDraw(1, length(1))

            If PFL_CLXItems(1) > 0 Then PFL_CLX_end1 = (PFL_CLXStartTimeArray1(PFL_CLXItems(1) - 1) + PFL_CLXlengthArray1(PFL_CLXItems(1) - 1)) / 1000
        End If

        If flag(2) <> "C" Then
            Call prepareTrackWaveform(2)

            If signalMSLength(2) > 0 Then
                .fraSignal(2).Width = signalMSLength(2) / trackLengthDiv
                Call prepareTrackWaveform(5)
            End If
        Else
            Call setPFL_CLXcompData(selSoundRow(2), 2)
            Call PFL_CLX_ItemsData(selSoundRow(2), 2)
            Call showCLXWaveform(2)
            Call clxDraw(2, length(2))

            If PFL_CLXItems(2) > 0 Then PFL_CLX_end2 = (PFL_CLXStartTimeArray2(PFL_CLXItems(2) - 1) + PFL_CLXlengthArray2(PFL_CLXItems(2) - 1)) / 1000
        End If

        If flag(3) <> "C" Then
            Call prepareTrackWaveform(3)

            If signalMSLength(3) > 0 Then
                .fraSignal(3).Width = signalMSLength(3) / trackLengthDiv
                Call prepareTrackWaveform(6)
            End If
        Else
            Call setPFL_CLXcompData(selSoundRow(3), 3)
            Call PFL_CLX_ItemsData(selSoundRow(3), 3)
            Call showCLXWaveform(3)
            Call clxDraw(3, length(3))

            If PFL_CLXItems(3) > 0 Then PFL_CLX_end3 = (PFL_CLXStartTimeArray3(PFL_CLXItems(3) - 1) + PFL_CLXlengthArray3(PFL_CLXItems(3) - 1)) / 1000
        End If
        
        .asxTrackName(9).Caption = playStartTime(1)
        .asxTrackName(10).Caption = playStartTime(2)
        .asxTrackName(11).Caption = playStartTime(3)
        .asxTrackName(12).Caption = ""
        
        trackerJustOpened = True
        Call setTracksWidth(callerForm)
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setPFLTracks_Step_2: " & Err.Number & "  " & Err.Description & " " & Erl)
    callerForm.flxPlayFlex.Redraw = True
    Resume Next
End Sub

Public Sub setTracksWidth(callerForm As Form)
10    On Error GoTo ErrorHandler
          Dim Index As Integer
          
20        With callerForm
                
                'trackerJustOpened = False
              
30              If .asxCursor.Visible = True Then .asxCursor.Visible = False   ' added 90319 hide cursor during draw, cause play position will be changed anyway
                '.asxTrackPosition(10).Caption = "BETÖLTÉS... 2"
40               DoEvents
                 
                ' hide tracks
50              .pctStartCue(2).Visible = False: .pctStartCue(3).Visible = False
                '.pctStartBottom(2).Visible = False: .pctStartBottom(3).Visible = False
60              .lineFadeIn(2).Visible = False: .lineFadeIn(3).Visible = False
              
70              .pctOutroTop(1).Visible = False: .pctOutroTop(2).Visible = False
80              .pctOutroBottom(1).Visible = False: .pctOutroBottom(2).Visible = False
90              .lineFadeOut(1).Visible = False: .lineFadeOut(2).Visible = False
100             .pctEndCue(1).Visible = False: .pctEndCue(2).Visible = False
              
110             .lblOther(1).Visible = False: .lblOther(2).Visible = False: .lblOther(3).Visible = False
               
                
120             .fraTrack(1).Visible = False: .fraTrack(2).Visible = False: .fraTrack(3).Visible = False
                
130             .fraSignal(1).Visible = False: .fraSignal(2).Visible = False: .fraSignal(3).Visible = False
140             .lnSoundSignal(1).Visible = False: .lnSoundSignal(4).Visible = False: .lnSoundSignal(7).Visible = False
150             .lnSoundSignal(2).Visible = False: .lnSoundSignal(5).Visible = False: .lnSoundSignal(8).Visible = False
160             .lnSoundSignal(3).Visible = False: .lnSoundSignal(6).Visible = False: .lnSoundSignal(9).Visible = False
                
170             .lnSoundSignal(10).Visible = False: .lnSoundSignal(11).Visible = False
180             .lnSoundSignal(12).Visible = False: .lnSoundSignal(13).Visible = False
190             .lnSoundSignal(14).Visible = False: .lnSoundSignal(15).Visible = False
                
                'DoEvents
                
200             .pctLoopIs(1).Left = (loopStart(1) - startCue(1)) / trackLengthDiv
210             .pctLoopIs(2).Left = (loopStart(2) - startCue(2)) / trackLengthDiv
220             .pctLoopIs(3).Left = (loopStart(3) - startCue(3)) / trackLengthDiv
                
230             loopedArea(1) = 0
240             loopRest(1) = 0
250             toldani(1) = 0
                'loopDuration(1) = 0  ' !!!player 90325  12.51
260             loopTotalCycles(1) = 0
270             loopCycles(1) = 0
                
280             loopedArea(2) = 0
290             loopRest(2) = 0
300             toldani(2) = 0
                'loopDuration(2) = 0  ' !!!player 90325  12.51
310             loopTotalCycles(2) = 0
320             loopCycles(2) = 0
                
                
330             loopedArea(3) = 0
340             loopRest(3) = 0
350             toldani(3) = 0
                'loopDuration(3) = 0  ' !!!player 90325  12.51
360             loopTotalCycles(3) = 0
370             loopCycles(3) = 0
                
                '*************************************************************************
                '*** PFL1
                '*************************************************************************
380             If loopEnabled(1) = 1 Then
390                loopDuration(1) = loopEnd(1) - loopStart(1)
              
400                 If signalMSLength(1) > 0 Then
410                    newStartCue(1) = 0
420                    signalPos(1) = 100
              
430                   loopedArea(1) = signalMSLength(1) - (Intro(1) - loopEnd(1))
440                   loopTotalCycles(1) = Val(loopedArea(1) \ loopDuration(1))
450                   loopRest(1) = loopedArea(1) Mod loopDuration(1)
460                   toldani(1) = signalMSLength(1) - Intro(1) + startCue(1)
470                   toldani(1) = 0
480                 End If
490             Else
500                   toldani(1) = 0
510             End If
              
              
520             If loopDuration(1) > 0 Then
530                 If loopEnabled(1) = 1 Then
540                     If signalMSLength(1) > 0 Then
550                         .shaLoop(1).Left = 0
560                         .shaLoop(1).Width = (signalMSLength(1)) / trackLengthDiv
570                     Else
580                         .shaLoop(1).Left = .pctLoopIs(1).Left
590                         .shaLoop(1).Width = (loopEnd(1) - loopStart(1)) / trackLengthDiv
600                     End If
610                     .shaLoop(1).FillStyle = 5
620                 Else
630                     .shaLoop(1).Left = .pctLoopIs(1).Left
640                     .shaLoop(1).Width = (loopEnd(1) - loopStart(1)) / trackLengthDiv
650                     .shaLoop(1).FillStyle = 1
660                 End If
670                 .shaLoop(1).Visible = True
680             Else
                    'If PFL_isCLX(1) = False Then .pctStartCue(1).Visible = True  ' no startcue control in PFL1
690             End If
                
                '*************************************************************************
                '*** PFL2
                '*************************************************************************
700             If loopEnabled(2) = 1 Then
710                 loopDuration(2) = loopEnd(2) - loopStart(2)
                    
720                 If signalMSLength(2) > 0 Then
730                     newStartCue(2) = 0
740                     signalPos(2) = 100
                        
750                     loopedArea(2) = signalMSLength(2) - (Intro(2) - loopEnd(2))
760                     loopTotalCycles(2) = Val(loopedArea(2) \ loopDuration(2))
770                     loopRest(2) = loopedArea(2) Mod loopDuration(2)
780                     toldani(2) = signalMSLength(2) - Intro(2) + startCue(2)
790                 End If
800             Else
810                 toldani(2) = 0
820             End If
                
830             If loopDuration(2) > 0 Then
840                 If loopEnabled(2) = 1 Then
850                     .pctStartCue(2).Visible = False
860                     If signalMSLength(2) > 0 Then
870                         .shaLoop(2).Left = 0
880                         .shaLoop(2).Width = (Intro(2) - startCue(2) + toldani(2)) / trackLengthDiv
890                     Else
900                         .shaLoop(2).Left = .pctLoopIs(2).Left
910                         .shaLoop(2).Width = (loopEnd(2) - loopStart(2) + toldani(2)) / trackLengthDiv
920                     End If
930                     .shaLoop(2).FillStyle = 5
940                 Else
950                     If PFL_isCLX(2) = False Then .pctStartCue(2).Visible = True
                        
960                     .shaLoop(2).Left = .pctLoopIs(2).Left
970                     .shaLoop(2).Width = (loopEnd(2) - loopStart(2)) / trackLengthDiv
980                     .shaLoop(2).FillStyle = 1
990                 End If
1000                .shaLoop(2).Visible = True
1010            Else
1020                If PFL_isCLX(2) = False And isTeaser(2) = False Then .pctStartCue(2).Visible = True
1030            End If
              
                'If signalPos(2) < 200 Then signalPos(2) = 200
                
                '*************************************************************************
                '*** PFL3
                '*************************************************************************
1040            If loopEnabled(3) = 1 Then
1050                loopDuration(3) = loopEnd(3) - loopStart(3)
                    
1060                If signalMSLength(3) > 0 Then
1070                    newStartCue(3) = 0
1080                    signalPos(3) = 100
                        
1090                    loopedArea(3) = signalMSLength(3) - (Intro(3) - loopEnd(3))
1100                    loopTotalCycles(3) = Val(loopedArea(3) \ loopDuration(3))
1110                    loopRest(3) = loopedArea(3) Mod loopDuration(3)
1120                    toldani(3) = signalMSLength(3) - Intro(3) + startCue(3)
1130                End If
1140            Else
1150                toldani(3) = 0
1160            End If
                
1170            If loopDuration(3) > 0 Then
1180                If loopEnabled(3) = 1 Then
1190                    .pctStartCue(3).Visible = False
1200                    If signalMSLength(3) > 0 Then
1210                        .shaLoop(3).Left = 0
1220                        .shaLoop(3).Width = (Intro(3) - startCue(3) + toldani(3)) / trackLengthDiv
1230                    Else
1240                        .shaLoop(3).Left = .pctLoopIs(3).Left
1250                        .shaLoop(3).Width = (loopEnd(3) - loopStart(3) + toldani(3)) / trackLengthDiv
1260                    End If
1270                    .shaLoop(3).FillStyle = 5
1280                Else
1290                    If PFL_isCLX(3) = False Then .pctStartCue(3).Visible = True
                        
1300                    .shaLoop(3).Left = .pctLoopIs(3).Left
1310                    .shaLoop(3).Width = (loopEnd(3) - loopStart(3)) / trackLengthDiv
1320                    .shaLoop(3).FillStyle = 1
1330                End If
1340                .shaLoop(3).Visible = True
1350            Else
1360                If PFL_isCLX(3) = False And isTeaser(3) = False Then .pctStartCue(3).Visible = True
1370            End If
                
                'If trackerJustOpened = False Then
1380            .fraTrack(1).Width = length(1) / trackLengthDiv
1390            .fraTrack(1).Width = (length(1) + toldani(1)) / trackLengthDiv
1400            .fraTrack(2).Width = (length(2) + toldani(2)) / trackLengthDiv
1410            .fraTrack(3).Width = (length(3) + toldani(3)) / trackLengthDiv
                
1420            .fraTrack(1).Left = -1 * .fraTrack(1).Width + 12000 ' + toldani(0)
1430            .fraTrack(2).Left = (.fraTrack(1).Left + (length(1) + toldani(1) - Outro(1) - newStartCue(2)) / trackLengthDiv)
1440            .fraTrack(3).Left = (.fraTrack(2).Left + (length(2) + toldani(2) - Outro(2) - newStartCue(3)) / trackLengthDiv)
               
                
                ' track 1
1450            If signalMSLength(1) > 0 Then
                    ' set signal overlaping position
1460                signalPosInNext(1) = (signalPos(1) + signalMSLength(1)) - playLength(1)
1470                .fraSignal(1).Width = signalMSLength(1) / trackLengthDiv
1480                .fraSignal(1).Left = .fraTrack(1).Left + (1 + signalPos(1)) / trackLengthDiv
                        
1490                Call .setSignalDuckLines(1, signalPos(1), signalMSLength(1))
1500                Call .setSignalDuckDeepness(1, PFL_SignalIntDuck1, PFL_SignalIntDuck1_Next)
1510            End If
                
                ' track 2
1520            If signalMSLength(2) > 0 Then
                    ' set signal overlaping position
1530                signalPosInNext(2) = (signalPos(2) + signalMSLength(2)) - playLength(2)
                    
1540                .fraSignal(2).Width = signalMSLength(2) / trackLengthDiv
1550                .fraSignal(2).Left = .fraTrack(2).Left + ((1 + signalPos(2)) / trackLengthDiv)
                    
1560                Call .setSignalDuckLines(2, signalPos(2), signalMSLength(2))
1570                Call .setSignalDuckDeepness(2, PFL_SignalIntDuck2, PFL_SignalIntDuck2_Next)
1580            End If
              
              
                
                ' track 3
1590            If signalMSLength(3) > 0 Then
                    ' set signal overlaping position
1600                signalPosInNext(3) = (signalPos(3) + signalMSLength(3)) - playLength(3)
                    
1610                .fraSignal(3).Width = signalMSLength(3) / trackLengthDiv
1620                .fraSignal(3).Left = .fraTrack(3).Left + (1 + signalPos(3)) / trackLengthDiv
                    
1630                Call .setSignalDuckLines(3, signalPos(3), signalMSLength(3))
1640                Call .setSignalDuckDeepness(3, PFL_SignalIntDuck3, PFL_SignalIntDuck3_Next)
1650            End If
                        
                 ' sound 1
1660            For Index = 1 To 3
1670                If ((Intro(Index) - startCue(Index)) / trackLengthDiv) > 0 Then
1680                    .lnSoundIntro(Index).Visible = True
1690                    .lnSoundIntro(Index).X1 = (Intro(Index) + toldani(Index) - startCue(Index)) / trackLengthDiv
1700                    .lnSoundIntro(Index).X2 = .lnSoundIntro(Index).X1
1710                    .lnSoundIntro(Index).Y1 = 0
1720                    .lnSoundIntro(Index).Y2 = 800
1730                    .lblIntro(Index).Visible = True
1740                    .lblIntro(Index).Left = .lnSoundIntro(Index).X1
                        '.pctLoopIs(Index).left = .lnSoundIntro(Index).x1 + 10
1750                    .lblIntro(Index).Caption = GetShortTime((Intro(Index) + toldani(Index) - startCue(Index)) / 1000)
1760                Else
1770                    .lnSoundIntro(Index).Visible = False
1780                    .lblIntro(Index).Visible = False
1790                End If
                
1800                .lnSoundOutro(Index).X1 = ((length(Index) + toldani(Index) - Outro(Index)) / trackLengthDiv)
1810                .lnSoundOutro(Index).X2 = .lnSoundOutro(Index).X1
1820                .lnSoundOutro(Index).Y1 = 0
1830                .lnSoundOutro(Index).Y2 = 800
                    
                    
1840                .lblOutro(Index).Caption = GetShortTime(playLength(Index) / 1000)
1850                .lblOutro(Index).Left = .lnSoundOutro(Index).X1 - .lblOutro(Index).Width
                      
1860                If Index > 1 Then
                        '.pctStartCue(Index).left = (1 + NewStartCue(Index) + fadeIn(Index)) / trackLengthDiv
1870                    .pctStartCue(Index).Left = (1 + newStartCue(Index)) / trackLengthDiv
                        '.pctStartBottom(Index).left = (1 + NewStartCue(Index)) / trackLengthDiv
1880                    .lineFadeIn(Index).X1 = .pctStartCue(Index).Left
1890                    .lineFadeIn(Index).X2 = .pctStartCue(Index).Left
1900                End If
                
1910                If Index < 3 Then
1920                    .pctOutroTop(Index).Left = ((length(Index) + toldani(Index) - fadeOutCue(Index)) / trackLengthDiv) - 100
1930                    .lineFadeOut(Index).X1 = (length(Index) + toldani(Index) - fadeOutCue(Index)) / trackLengthDiv
                
1940                    If Outro(Index) > fadeOut(Index) Then
1950                        .pctOutroBottom(Index).Left = (.lineFadeOut(Index).X1 + (fadeOut(Index) / trackLengthDiv)) - 100
1960                        .lineFadeOut(Index).X2 = .lineFadeOut(Index).X1 + (fadeOut(Index) / trackLengthDiv)
1970                    Else
1980                        .pctOutroBottom(Index).Left = (.lineFadeOut(Index).X1 + (Outro(Index) / trackLengthDiv)) - 100
1990                        .lineFadeOut(Index).X2 = .lineFadeOut(Index).X1 + (Outro(Index) / trackLengthDiv)
2000                        fadeOut(Index) = Outro(Index)
2010                    End If
                        
2020                    .pctEndCue(Index).Left = .pctOutroTop(Index).Left - 100
              
2030                End If
2040            Next Index
              
2050            If isTeaser(1) = True Then
2060              .lblOther(1).Caption = "TEASER"
2070              .lblOther(1).Visible = True
2080            End If
                
2090            If isTeaser(2) = True Then
2100              .lblOther(2).Caption = "TEASER"
2110              .lblOther(2).Visible = True
2120            End If
                
2130            If isTeaser(3) = True Then
2140              .lblOther(3).Caption = "TEASER"
2150              .lblOther(3).Visible = True
2160            End If
                
2170            Call .setTrackDuckLine(1, .lnSoundOutro(1).X1, .fraTrack(2).Width, PFL_IntDuck2)
2180            Call .setTrackDuckLine(3, 0, .fraTrack(2).Width - .lnSoundOutro(2).X1, PFL_IntDuck2_Next)
                
2190            If PFL_isCLX(1) = False Then
2200                Call WaveFormDraw(1)

2210                If signalMSLength(1) > 0 Then
2220                    Call WaveFormDraw(4)
2230                End If
2240            Else
2250                If trackerJustOpened = False Then Call clxDraw(1, length(1))
2260            End If
                
2270            If PFL_isCLX(2) = False Then
2280                Call WaveFormDraw(2)
                    
2290                If signalMSLength(2) > 0 Then
2300                    Call WaveFormDraw(5)
2310                End If
2320            Else
2330                If trackerJustOpened = False Then Call clxDraw(2, length(2))
2340            End If
                
2350            If PFL_isCLX(3) = False Then
2360                Call WaveFormDraw(3)
                    
2370                If signalMSLength(3) > 0 Then
2380                    Call WaveFormDraw(6)
2390                End If
2400            Else
2410                If trackerJustOpened = False Then Call clxDraw(3, length(3))
2420            End If
                
2430            DoEvents
                
2440            If PFL_isCLX(1) = False Then
2450                .pctOutroTop(1).Visible = True
2460                .pctOutroBottom(1).Visible = True
                    
2470                .lineFadeOut(1).Visible = True
                    
2480                .pctEndCue(1).Visible = True
2490            End If
              
2500            If PFL_isCLX(2) = False Then
                    '.pctStartBottom(2).Visible = True
2510                .lineFadeIn(2).Visible = True
                    
2520                .pctOutroTop(2).Visible = True
2530                .pctOutroBottom(2).Visible = True
2540                .lineFadeOut(2).Visible = True
                    
2550                .pctEndCue(2).Visible = True
2560            End If
                
2570            If PFL_isCLX(3) = False Then
2580                .pctStartCue(3).Visible = True
                    '.pctStartBottom(3).Visible = True
2590                .lineFadeIn(3).Visible = True
2600            End If
                
                ' hide fadein/out components if signal is ducked
2610            If PFL_SignalIntDuck1 < 0 And signalPosInNext(1) > 0 Then
2620                .pctOutroTop(1).Visible = False
2630                .pctOutroBottom(1).Visible = False
2640                .lineFadeOut(1).Visible = False
2650                COND_PFL1FadeOut = True
2660                fadeIn(2) = 0
                                
                    '.pctStartCue(2).Visible = False
                    '.lineFadeIn(2).Visible = False
2670            Else
2680               .pctOutroTop(1).Visible = True
2690                .pctOutroBottom(1).Visible = True
2700                .lineFadeOut(1).Visible = True
                                
                    '.pctStartCue(2).Visible = True
                    '.lineFadeIn(2).Visible = True
2710                COND_PFL1FadeOut = False
2720            End If
                
2730            If PFL_SignalIntDuck2 < 0 And signalPosInNext(2) > 0 Then
2740                .pctOutroTop(2).Visible = False
2750                .pctOutroBottom(2).Visible = False
2760                .lineFadeOut(2).Visible = False
2770                COND_PFL2FadeOut = True
2780                fadeIn(3) = 0
                                
2790                .pctStartCue(3).Visible = False
                    '.lineFadeIn(3).Visible = False
2800            Else
2810                .pctOutroTop(2).Visible = True
2820                .pctOutroBottom(2).Visible = True
2830                .lineFadeOut(2).Visible = True
                                
                    '.pctStartCue(3).Visible = True
                    '.lineFadeIn(3).Visible = True
2840                COND_PFL1FadeOut = False
2850            End If
                
2860            .fraTrack(1).Visible = True: .fraTrack(2).Visible = True: .fraTrack(3).Visible = True
2870            If signalMSLength(1) > 0 Then .fraSignal(1).Visible = True
2880            If signalMSLength(2) > 0 Then .fraSignal(2).Visible = True
2890            If signalMSLength(3) > 0 Then .fraSignal(3).Visible = True
              
                
2900            trackerJustOpened = False
2910            signalJustAdded = False
2920            .asxTrackPosition(10).Caption = ""
2930      End With

2940  Exit Sub
ErrorHandler:
2950    Call ErrorLogWrite("PLAYER-ERR", "setTracksWidth: " & Err.Description & " " & Erl)
2960    Resume Next
End Sub
