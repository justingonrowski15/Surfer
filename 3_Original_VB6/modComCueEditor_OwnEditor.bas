Attribute VB_Name = "modComCueEditor_OwnEditor"
Option Explicit

Public Function openLoopFromSoundBrowser(mslength As Long) As Boolean
On Error GoTo ErrorHandler
    
    Dim powerIntroFile As String
    
    LOOP_Total = mslength
    
    If whichCue = "song" Then
        LOOP_PowerIntroID = ssPowerIntroID
        LOOP_PowerIntroPos = ssPowerIntroPosition
        LOOP_PowerIntroDuck = ssPowerIntroDuck
        LOOP_PowerIntroTitle = ssPowerIntroTitle
        
        If LOOP_PowerIntroID > 0 Then
            powerIntroFile = GetTotalPath("S", LOOP_PowerIntroID)
            If sFileExist(powerIntroFile) = True Then
                LOOP_PowerIntroMSLength = GetSoundMSLength(powerIntroFile)
                setPowerIntroVisible (True)
            Else
                LOOP_PowerIntroMSLength = 0
                setPowerIntroVisible (False)
            End If
        Else
            LOOP_PowerIntroMSLength = 0
            setPowerIntroVisible (False)
        End If
    
        LOOP_StartCue = ssStartcue
        LOOP_Intro = ssIntro1
        LOOP_LoopStart = ssLoopStart
        LOOP_LoopEnd = ssLoopEnd
        LOOP_SelStart = ssSelStart
        LOOP_SelEnd = ssSelEnd
    
        LOOP_Length = ssMSlength
        
        LOOP_File = ssFileName
        LOOP_Title = ssTitle
        
        LOOP_IntVolume = ssDtIntVolume
        LOOP_Volume = ssDtVolume
        
        If LOOP_Length > 0 Then
            ' existing length
            LOOP_TrackEnd = LOOP_Length - ssEndCue
        Else
            ' new track
            LOOP_TrackEnd = LOOP_Total
        End If
    
        LOOP_Outro = LOOP_TrackEnd - ssNextCue
        LOOP_FadeOutCue = LOOP_TrackEnd - ssFadeCue
        LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
        
    ElseIf whichCue = "signal" Then
        LOOP_PowerIntroID = 0
        LOOP_PowerIntroMSLength = 0
        LOOP_PowerIntroPos = 0
        LOOP_PowerIntroDuck = 0
        LOOP_PowerIntroTitle = ""
        
        setPowerIntroVisible (False)
        
        LOOP_StartCue = 0
        LOOP_Intro = ssignalIntro
        LOOP_LoopStart = 0
        LOOP_LoopEnd = 0
        LOOP_SelStart = 0
        LOOP_SelEnd = 0
        LOOP_Length = ssignalMSlength
        
        LOOP_File = ssignalFileName
        LOOP_Title = ssignalTitle
        
        LOOP_IntVolume = ssignalDtIntVolume
        LOOP_Volume = ssignalDtVolume
        
        If LOOP_Length > 0 Then
            ' existing length
            LOOP_TrackEnd = LOOP_Length
        Else
            ' new track
            LOOP_TrackEnd = LOOP_Total
        End If
    
        LOOP_Outro = LOOP_TrackEnd - ssignalNextCue
        LOOP_FadeOutCue = LOOP_TrackEnd - ssignalFadeCue
        LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
    End If
    
    
Exit Function
ErrorHandler:
        Call ErrorLogWrite("EDIT-ERR", "openLoopFromSoundBrowser: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function
