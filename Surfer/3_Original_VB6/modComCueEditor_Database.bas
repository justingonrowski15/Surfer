Attribute VB_Name = "modComCueEditor_Database"
Option Explicit

Public Sub resizeCueEditor(ByVal callerForm As Form)
10    On Error GoTo ErrorHandler

60            With callerForm
70                If frm42MetaData.pctForm(9).Visible = True Then
80                    .width = frm42MetaData.pctForm(9).ScaleWidth ' * Screen.TwipsPerPixelX
90                    .height = frm42MetaData.pctForm(9).ScaleHeight ' * Screen.TwipsPerPixelY
100                   .Move 0, 0 ' trick don't let child form dissapear
110               End If
120           End With
          
140   Exit Sub
ErrorHandler:
150       Call ErrorLogWrite("ERR", "resizeCueEditor: " & Err.Description & " " & Erl)
End Sub


Public Function openLoop(ID As Long, msLength As Long, Optional FineName As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim powerIntroFile As String
    
    Dim rs As ADODB.Recordset
    Dim thisIDField As String
    Dim correctEndCue As Long
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    
    Select Case whichCue
        Case "song"
            thisIDField = def_00_DataID
            rs.Open "SELECT * FROM " & defTblSong & " WHERE " & thisIDField & " = " & ID, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
            
            If rs.RecordCount = 0 Then
                rs.close
                Set rs = Nothing
                Exit Function
            End If
            
            LOOP_PowerIntroID = rs(def_07_PowerIntroID) 'ssPowerIntroID
            LOOP_PowerIntroPos = rs(def_07_PowerIntroPos)  'ssPowerIntroPosition
            LOOP_PowerIntroDuck = rs(def_07_PowerIntroDuck)  'ssPowerIntroDuck
            LOOP_PowerIntroTitle = "" & rs(def_07_PowerIntroTitle) 'ssPowerIntroTitle
            
            If LOOP_PowerIntroID > 0 Then
                powerIntroFile = GetTotalPath("S", LOOP_PowerIntroID)
                If sFileExist(powerIntroFile) = True Then
                    LOOP_PowerIntroMSLength = GetSoundMSLength(powerIntroFile)
                    frm42NetCueEditor.setPowerIntroVisible (True)
                Else
                    LOOP_PowerIntroMSLength = 0
                    frm42NetCueEditor.setPowerIntroVisible (False)
                End If
            Else
                LOOP_PowerIntroMSLength = 0
                frm42NetCueEditor.setPowerIntroVisible (False)
            End If
        
            LOOP_StartCue = rs(def_07_StartCue)   'ssStartcue
            LOOP_Intro = rs(def_07_Intro1)   'ssIntro1
            LOOP_LoopStart = rs(def_07_LoopStart)   'ssLoopStart
            LOOP_LoopEnd = rs(def_07_LoopEnd)   'ssLoopEnd
            LOOP_SelStart = rs(def_07_HookStart)   'ssSelStart
            LOOP_SelEnd = rs(def_07_HookEnd)   'ssSelEnd
            
            LOOP_File = GetTotalPath("D", ID)   'ssFileName
            LOOP_Title = "" & rs(def_00_Title)   'ssTitle
            
            LOOP_IntVolume = rs(def_00_Volume)   'ssDtIntVolume
            LOOP_Volume = SetVolume(LOOP_IntVolume)   'ssDtVolume
            
            correctEndCue = rs(def_07_EndCue)
            If correctEndCue < 0 Then correctEndCue = 0
            
            LOOP_Total = msLength
            LOOP_Length = msLength
            
            If LOOP_Length > 0 Then
                ' existing length
                LOOP_TrackEnd = LOOP_Length - correctEndCue
            Else
                ' new track
                LOOP_TrackEnd = LOOP_Total
            End If
        
            LOOP_Outro = LOOP_TrackEnd - rs(def_07_NextCue) 'ssNextCue
            LOOP_FadeOutCue = LOOP_TrackEnd - rs(def_07_FadeCue) 'ssFadeCue
            LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
        
        Case "mp3"
            LOOP_PowerIntroID = 0
            LOOP_PowerIntroMSLength = 0
            LOOP_PowerIntroPos = 0
            LOOP_PowerIntroDuck = 0
            LOOP_PowerIntroTitle = ""
            
            frm42NetCueEditor.setPowerIntroVisible (False)
            
            LOOP_StartCue = 0
            LOOP_Intro = 0
            LOOP_LoopStart = 0
            LOOP_LoopEnd = 0
            LOOP_SelStart = 0
            LOOP_SelEnd = 0
            
            LOOP_File = fileName
            LOOP_Title = ""
            
            LOOP_IntVolume = 0
            LOOP_Volume = SetVolume(LOOP_IntVolume)
            
            LOOP_Total = msLength
            LOOP_Length = LOOP_Total
            LOOP_TrackEnd = LOOP_Total
        
            LOOP_Outro = 0
            LOOP_FadeOutCue = 0
            LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
        
        Case "signal"
            thisIDField = def_00_ID
            rs.Open "SELECT * FROM " & defTblJingle & " WHERE " & thisIDField & " = " & ID, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
            
            If rs.RecordCount = 0 Then
                rs.close
                Set rs = Nothing
                Exit Function
            End If
    
            LOOP_PowerIntroID = 0
            LOOP_PowerIntroMSLength = 0
            LOOP_PowerIntroPos = 0
            LOOP_PowerIntroDuck = 0
            LOOP_PowerIntroTitle = ""
            
            frm42NetCueEditor.setPowerIntroVisible (False)
            
            LOOP_StartCue = 0
            LOOP_Intro = rs(def_07_Intro1)   'ssignalIntro
            LOOP_LoopStart = 0
            LOOP_LoopEnd = 0
            LOOP_SelStart = 0
            LOOP_SelEnd = 0
            
            
            LOOP_File = GetTotalPath("S", ID) 'ssignalFileName
            LOOP_Title = "" & rs(def_00_Title)   'ssignalTitle
            
            LOOP_IntVolume = rs(def_00_Volume)   'ssignalDtIntVolume
            LOOP_Volume = SetVolume(LOOP_IntVolume)   'ssignalDtVolume
            
            LOOP_Total = msLength
            LOOP_Length = msLength
            
            If LOOP_Length > 0 Then
                ' existing length
                LOOP_TrackEnd = LOOP_Length
            Else
                ' new track
                LOOP_TrackEnd = LOOP_Total
            End If
        
            LOOP_Outro = LOOP_TrackEnd - rs(def_07_NextCue) 'ssignalNextCue
            LOOP_FadeOutCue = LOOP_TrackEnd - rs(def_07_FadeCue) 'ssignalFadeCue
            LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue
        
        Case "voice"
            thisIDField = def_00_ID
            rs.Open "SELECT * FROM " & defTblVoice & " WHERE " & thisIDField & " = " & ID, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
            
            If rs.RecordCount = 0 Then
                rs.close
                Set rs = Nothing
                Exit Function
            End If
    
            LOOP_PowerIntroID = 0
            LOOP_PowerIntroMSLength = 0
            LOOP_PowerIntroPos = 0
            LOOP_PowerIntroDuck = 0
            LOOP_PowerIntroTitle = ""
            
            frm42NetCueEditor.setPowerIntroVisible (False)
            
            LOOP_StartCue = 0
            LOOP_Intro = 0   'ssignalIntro
            LOOP_LoopStart = 0
            LOOP_LoopEnd = 0
            LOOP_SelStart = 0
            LOOP_SelEnd = 0
                        
            LOOP_File = GetTotalPath("V", ID) 'ssignalFileName
            LOOP_Title = "" & rs(def_00_Title)   'ssignalTitle
            
            LOOP_IntVolume = rs(def_00_Volume)   'ssignalDtIntVolume
            LOOP_Volume = SetVolume(LOOP_IntVolume)   'ssignalDtVolume
            
            LOOP_Total = msLength
            LOOP_Length = LOOP_Total
            LOOP_TrackEnd = LOOP_Total
        
            LOOP_Outro = LOOP_TrackEnd - 0 'rs(def_07_NextCue) 'ssignalNextCue
            LOOP_FadeOutCue = LOOP_TrackEnd - 0 'rs(def_07_FadeCue) 'ssignalFadeCue
            LOOP_FadeOut = LOOP_TrackEnd - 0 'LOOP_FadeOutCue
    End Select
    

    openLoop = True
    
    rs.close
    Set rs = Nothing

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "openLoop: " & Err.Number & "  " & Err.Description & " " & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
End Function

Public Sub setLoopValuesBackToMetaData_Songs()
On Error GoTo ErrorHandler
    
    
    With frm42MetaData
        .txtMetaData_07_StartCue.Tag = LOOP_StartCue
        .txtMetaData_07_StartCue.text = GetShortMSTime(LOOP_StartCue / 1000)
        
        .txtMetaData_07_Intro1.Tag = LOOP_Intro
        .txtMetaData_07_Intro1.text = GetShortMSTime(LOOP_Intro / 1000)
        
        ' next cue
        If LOOP_TrackEnd <= LOOP_Outro Then
            .txtMetaData_07_NextCue.Tag = 1000
            .txtMetaData_07_NextCue.text = GetShortMSTime(1000 / 1000)
        Else
            .txtMetaData_07_NextCue.Tag = LOOP_TrackEnd - LOOP_Outro
            .txtMetaData_07_NextCue.text = GetShortMSTime((LOOP_TrackEnd - LOOP_Outro) / 1000)
        End If
        
        ' fade cue
        If LOOP_TrackEnd <= LOOP_FadeOutCue Then
           .txtMetaData_07_FadeCue.Tag = 0
           .txtMetaData_07_FadeCue.text = GetShortMSTime(1000 / 1000)
        Else
            .txtMetaData_07_FadeCue.Tag = LOOP_TrackEnd - LOOP_FadeOutCue
            .txtMetaData_07_FadeCue.text = GetShortMSTime((LOOP_TrackEnd - LOOP_FadeOutCue) / 1000)
        End If
        
        .txtMetaData_07_LoopStart.Tag = LOOP_LoopStart
        .txtMetaData_07_LoopStart.text = GetShortMSTime(LOOP_LoopStart / 1000)
        
        .txtMetaData_07_LoopEnd.Tag = LOOP_LoopEnd
        .txtMetaData_07_LoopEnd.text = GetShortMSTime(LOOP_LoopEnd / 1000)
        
        .txtMetaData_07_HookStart.Tag = LOOP_SelStart
        .txtMetaData_07_HookStart.text = LOOP_SelStart
        
        .txtMetaData_07_HookEnd.Tag = LOOP_SelEnd
        .txtMetaData_07_HookEnd.text = GetShortMSTime(LOOP_SelEnd / 1000)
        
        .txtMetaData_07_EndCue.Tag = LOOP_Total - LOOP_TrackEnd
        .txtMetaData_07_EndCue.text = GetShortMSTime((LOOP_Total - LOOP_TrackEnd) / 1000)
        
        .txtMetaData_07_TotalLength.Tag = LOOP_Total
        .txtMetaData_07_TotalLength.text = GetShortMSTime(LOOP_Total / 1000)
        
        .txtMetaData_07_Volume.Tag = LOOP_IntVolume
        .txtMetaData_07_Volume.text = LOOP_IntVolume
        
        'ssDtIntVolume = LOOP_IntVolume
        'ssDtVolume = LOOP_Volume
                
        ' not yet used
        'ssPowerIntroID = LOOP_PowerIntroID
        'ssPowerIntroPosition = LOOP_PowerIntroPos
        'ssPowerIntroDuck = LOOP_PowerIntroDuck
        'ssPowerIntroTitle = LOOP_PowerIntroTitle
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "setLoopValuesBackToMetaData_Songs: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setLoopValuesBackToMetaData_Jingles()
On Error GoTo ErrorHandler
    
    With frm42MetaData
        .txtMetaData_07_Intro1.Tag = LOOP_Intro
        .txtMetaData_07_Intro1.text = GetShortMSTime(LOOP_Intro / 1000)
        
        
        ' next cue
        If LOOP_TrackEnd <= LOOP_Outro Then
            .txtMetaData_07_NextCue.Tag = 1000
            .txtMetaData_07_NextCue.text = GetShortMSTime(1000 / 1000)
        Else
            .txtMetaData_07_NextCue.Tag = LOOP_TrackEnd - LOOP_Outro
            .txtMetaData_07_NextCue.text = GetShortMSTime((LOOP_TrackEnd - LOOP_Outro) / 1000)
        End If
        
        ' fade cue
        If LOOP_TrackEnd <= LOOP_FadeOutCue Then
            .txtMetaData_07_FadeCue.Tag = 0
            .txtMetaData_07_FadeCue.text = GetShortMSTime(0 / 1000)
        Else
            .txtMetaData_07_FadeCue.Tag = LOOP_TrackEnd - LOOP_FadeOutCue
            .txtMetaData_07_FadeCue.text = GetShortMSTime((LOOP_TrackEnd - LOOP_FadeOutCue) / 1000)
        End If
             
        If .txtMetaData_07_FadeCue.Tag < 200 Then .txtMetaData_07_FadeCue.Tag = 0
        
        .txtMetaData_07_TotalLength.Tag = LOOP_Total
        .txtMetaData_07_TotalLength.text = GetShortMSTime(LOOP_Total / 1000)
        
        .txtMetaData_07_Volume.Tag = LOOP_IntVolume
        .txtMetaData_07_Volume.text = LOOP_IntVolume
        'ssignalDtIntVolume = LOOP_IntVolume
        'ssignalDtVolume = LOOP_Volume
        
        'MsgBox "setLoopValuesBackToMetaData_Jingles: " & LOOP_Total
        
    End With
     
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("EDITOR-ERR", "setLoopValuesBackToMetaData_Jingles: " & Err.Number & "  " & Err.Description)
End Sub
