Attribute VB_Name = "modFadeEditor_Common_DrawWaveForm"
Option Explicit

Private Declare Function MoveToEx Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, ByVal Y As Long, lpPoint As Any) As Long
Private Declare Function LineTo Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, ByVal Y As Long) As Long


Dim writeBuf() As Long

Dim PFL1_readBuf() As Long       ' dim
Dim PFL2_readBuf() As Long
Dim PFL3_readBuf() As Long

Dim PFLSignal_01_ReadBuf() As Long
Dim PFLSignal_02_ReadBuf() As Long
Dim PFLSignal_03_ReadBuf() As Long
Dim PFLSignal_04_ReadBuf() As Long
Dim PFLSignal_05_ReadBuf() As Long
Dim PFLSignal_06_ReadBuf() As Long
Dim PFLSignal_07_ReadBuf() As Long
Dim PFLSignal_08_ReadBuf() As Long
Dim PFLSignal_09_ReadBuf() As Long
Dim PFLSignal_10_ReadBuf() As Long
Dim PFLSignal_11_ReadBuf() As Long
Dim PFLSignal_12_ReadBuf() As Long
Dim PFLSignal_13_ReadBuf() As Long
Dim PFLSignal_14_ReadBuf() As Long
Dim PFLSignal_15_ReadBuf() As Long
Dim PFLSignal_16_ReadBuf() As Long
Dim PFLSignal_17_ReadBuf() As Long
Dim PFLSignal_18_ReadBuf() As Long
Dim PFLSignal_19_ReadBuf() As Long
Dim PFLSignal_20_ReadBuf() As Long

Dim PFLSignal_21_ReadBuf() As Long
Dim PFLSignal_22_ReadBuf() As Long
Dim PFLSignal_23_ReadBuf() As Long
Dim PFLSignal_24_ReadBuf() As Long
Dim PFLSignal_25_ReadBuf() As Long
Dim PFLSignal_26_ReadBuf() As Long
Dim PFLSignal_27_ReadBuf() As Long
Dim PFLSignal_28_ReadBuf() As Long
Dim PFLSignal_29_ReadBuf() As Long
Dim PFLSignal_30_ReadBuf() As Long
Dim PFLSignal_31_ReadBuf() As Long
Dim PFLSignal_32_ReadBuf() As Long
Dim PFLSignal_33_ReadBuf() As Long
Dim PFLSignal_34_ReadBuf() As Long
Dim PFLSignal_35_ReadBuf() As Long
Dim PFLSignal_36_ReadBuf() As Long
Dim PFLSignal_37_ReadBuf() As Long
Dim PFLSignal_38_ReadBuf() As Long
Dim PFLSignal_39_ReadBuf() As Long
Dim PFLSignal_40_ReadBuf() As Long



Dim PFL1CLX_readBuf() As Long
Dim PFL2CLX_readBuf() As Long
Dim PFL3CLX_readBuf() As Long

Dim PFLInfo_readBuf() As Long

Dim bpp(3) As Long          ' stream bytes per pixel
Dim bpp_signal(1 To 40) As Long

Public chan As Long
Dim PFL_drawHandle(3) As Long         ' stream/music handle
Dim PFL_drawHandle_Signal(1 To 40) As Long         ' stream/music handle
Dim WF_flagItem(3) As String                                     ' dim

Private wDividerPFLInfo As Double

Public Sub readBuffArrays()
On Error GoTo ErrorHandler

    ReDim Preserve PFL1_readBuf(WF_WIDTH_)
    ReDim Preserve PFL2_readBuf(WF_WIDTH_)
    ReDim Preserve PFL3_readBuf(WF_WIDTH_)
    
    ReDim PFLSignal_01_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_02_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_03_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_04_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_05_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_06_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_07_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_08_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_09_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_10_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_11_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_12_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_13_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_14_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_15_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_16_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_17_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_18_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_19_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_20_ReadBuf(WF_WIDTH_)
    
    ReDim PFLSignal_21_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_22_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_23_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_24_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_25_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_26_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_27_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_28_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_29_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_30_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_31_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_32_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_33_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_34_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_35_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_36_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_37_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_38_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_39_ReadBuf(WF_WIDTH_)
    ReDim PFLSignal_40_ReadBuf(WF_WIDTH_)
    
    ReDim Preserve PFLInfo_readBuf(WF_WIDTH_)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "readBuffArrays: " & Err.Number)
End Sub

Public Sub redPFL2Readbuf()
On Error GoTo ErrorHandler

    ReDim Preserve PFL2CLX_readBuf(1)

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "redPFL2Readbuf: " & Err.Number)
End Sub


Sub setWaveFormFlagItem(track As Integer, flagItem As String)
On Error GoTo ErrorHandler

    WF_flagItem(track) = flagItem

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setWaveFormFlagItem: " & Err.Number)
End Sub

Function getWaveFormFlagItem(track As Integer) As String
On Error GoTo ErrorHandler

    getWaveFormFlagItem = WF_flagItem(track)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "getWaveFormFlagItem: " & Err.Number)
End Function

Function setWaveFormColor_Active(flagItem As String) As Long
On Error GoTo ErrorHandler
    
    Select Case flagItem
        Case "D"
            setWaveFormColor_Active = &HFF&
        Case "S"
            setWaveFormColor_Active = vbYellow
        Case "C"
            setWaveFormColor_Active = vbYellow
        Case "R"
            setWaveFormColor_Active = &H80FF&
        Case "M"
            setWaveFormColor_Active = 16744448 'vbBlue
        Case "V"
            setWaveFormColor_Active = vbGreen
        Case "N"
            setWaveFormColor_Active = vbGreen
    End Select

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setWaveFormColor_Active: " & Err.Number)
End Function

Function setWaveFormColor_nonActive(flagItem As String) As Long
On Error GoTo ErrorHandler

    Select Case flagItem
        Case "D"
            setWaveFormColor_nonActive = &H80&
        Case "S"
            setWaveFormColor_nonActive = &HC0C0&
        Case "C"
            setWaveFormColor_nonActive = &HC0C0&
        Case "R"
            setWaveFormColor_nonActive = &H40C0&
        Case "M"
            setWaveFormColor_nonActive = vbBlue '&HC00000
        Case "V"
            setWaveFormColor_nonActive = &HC000&
        Case "N"
            setWaveFormColor_nonActive = &HC000&
    End Select

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setWaveFormColor_nonActive: " & Err.Number)
End Function

Public Sub showCLXWaveform(track As Integer)
On Error GoTo ErrorHandler
    
    Dim peakFile As String
    Dim FileName As String
    
   
    blockTrackerActions = True
    Call disableTrackerButtons
    
    'clear clx peek array
    Call clearCLXPeekArrays(track)
    
    Call LogWrite(defPlaylistFileName, 0, "", "-", "W-PEAK", "(" & track & ") Waveform prepare CLX", 0, 0, 0, 0, 0, 0, 0, "")
   
    ' beginning
    If PFL_CLX_BegLength(track) > 0 Then
        FileName = GetTotalPath("S", PFL_CLX_BegID(track))
        peakFile = Replace(FileName, Right$(FileName, 4), ".42p")
    
        If sFileExist(peakFile) = True Then
            Call readCLXPeekFile(track, peakFile)
        Else
            Call CreateWaveFormPeakFile(FileName, frm42FadeEditor.pgbLoading)
            Call readCLXPeekFile(track, peakFile)
        End If
    End If
    
    ' clx items
    If PFL_CLXItems(track) > 0 Then
        Dim s As Integer
        
        Select Case track
            Case 1
                For s = 0 To UBound(PFL_CLXpathArray1)
                    FileName = getTotalPathBySoundPath(CStr(PFL_CLXflagArray1(s)), CStr(PFL_CLXpathArray1(s)))
                    peakFile = Replace(FileName, Right$(FileName, 4), ".42p")
                    
                    If sFileExist(peakFile) = True Then
                        Call readCLXPeekFile(track, peakFile)
                    Else
                        Call CreateWaveFormPeakFile(FileName, frm42FadeEditor.pgbLoading)
                        Call readCLXPeekFile(track, peakFile)
                    End If
                Next s
            Case 2
                For s = 0 To UBound(PFL_CLXpathArray2)
                    FileName = getTotalPathBySoundPath(CStr(PFL_CLXflagArray2(s)), CStr(PFL_CLXpathArray2(s)))
                    peakFile = Replace(FileName, Right$(FileName, 4), ".42p")
                    
                    If sFileExist(peakFile) = True Then
                        Call readCLXPeekFile(track, peakFile)
                    Else
                        Call CreateWaveFormPeakFile(FileName, frm42FadeEditor.pgbLoading)
                        Call readCLXPeekFile(track, peakFile)
                    End If
                Next s
            Case 3
                For s = 0 To UBound(PFL_CLXpathArray3)
                    FileName = getTotalPathBySoundPath(CStr(PFL_CLXflagArray3(s)), CStr(PFL_CLXpathArray3(s)))
                    peakFile = Replace(FileName, Right$(FileName, 4), ".42p")
                    
                    If sFileExist(peakFile) = True Then
                        Call readCLXPeekFile(track, peakFile)
                    Else
                        Call CreateWaveFormPeakFile(FileName, frm42FadeEditor.pgbLoading)
                        Call readCLXPeekFile(track, peakFile)
                    End If
                Next s
        End Select
    End If
    
    ' ending
    If PFL_CLX_EndLength(track) > 0 Then
        FileName = GetTotalPath("S", PFL_CLX_EndID(track))
        
        peakFile = Replace(FileName, Right$(FileName, 4), ".42p")
    
        If sFileExist(peakFile) = True Then
            Call readCLXPeekFile(track, peakFile)
        Else
            Call CreateWaveFormPeakFile(FileName, frm42FadeEditor.pgbLoading)
            Call readCLXPeekFile(track, peakFile)
        End If
    End If
    
    blockTrackerActions = False
    Call enableTrackerButtons
    
Exit Sub
ErrorHandler:
    blockTrackerActions = False
    Call enableTrackerButtons
    frm42FadeEditor.pgbLoading.Visible = False
    Call ErrorLogWrite("PLAYER-ERR", "showCLXWaveform: " & Err.Number)
End Sub

Public Sub showTrackWaveform(track As Integer)
On Error GoTo ErrorHandler
    
    Dim peakFile As String
    Dim showFileName As String
    
    showFileName = pfl_playFile(track)
    
    ' added 90319
    If sFileExist(showFileName) = False Then
        Exit Sub
    End If
    
    peakFile = Replace(showFileName, Right$(showFileName, 4), ".42p")
    
    blockTrackerActions = True
    Call disableTrackerButtons
    
    If sFileExist(peakFile) = True Then
        Call readPeekFile(track, peakFile)
        Call WaveFormDrawTrack(track)
    Else
        Call setWaveFormDrawHandle(track, showFileName)
        If PFL_drawHandle(track) Then
            Call setWaveFormBPP(track)
            Call ScanWaveFormPeaksTrack(track, peakFile)    ' start scanning peaks
        Else
            Call ErrorLogWrite("CATCH-ERR", "showTrackWaveform: can't create peek file " & showFileName)
        End If
    End If
    
    blockTrackerActions = False
    Call enableTrackerButtons

Exit Sub
ErrorHandler:
    blockTrackerActions = False
    Call enableTrackerButtons
    frm42FadeEditor.pgbLoading.Visible = False
    Call ErrorLogWrite("PLAYER-ERR", "showTrackWaveform: " & Err.Description & " " & Erl)
End Sub

Public Sub showSignalWaveform(flag As String, Index As Integer)
On Error GoTo ErrorHandler
    
    Dim peakFile As String
    Dim showFileName As String
    
    showFileName = getTotalPathBySoundPath(flag, dropInSoundPath(Index))
    
    ' added 90319
    If sFileExist(showFileName) = False Then
        Exit Sub
    End If
    
    peakFile = Replace(showFileName, Right$(showFileName, 4), ".42p")
    
    blockTrackerActions = True
    Call disableTrackerButtons
    
    If sFileExist(peakFile) = True Then
        Call readPeekFileSignal(Index, peakFile)
        Call WaveFormDrawSignal(flag, Index)
    Else
        Call setWaveFormDrawHandle_Signal(Index, showFileName)
        If PFL_drawHandle_Signal(Index) Then
            Call setWaveFormBPP_Signal(Index)
            Call ScanWaveFormPeaksSignal(flag, Index, peakFile)    ' start scanning peaks
        Else
            Call ErrorLogWrite("CATCH-ERR", "showSignalWaveform: can't create peek file " & showFileName)
        End If
    End If
    
    blockTrackerActions = False
    Call enableTrackerButtons

Exit Sub
ErrorHandler:
    blockTrackerActions = False
    Call enableTrackerButtons
    frm42FadeEditor.pgbLoading.Visible = False
    Call ErrorLogWrite("PLAYER-ERR", "showSignalWaveform: " & Err.Description & " " & Erl)
End Sub

Public Sub prepareTrackWaveform(track As Integer)
On Error GoTo ErrorHandler
    
    Dim peakFile As String
    Dim showFileName As String
    Dim title As String
    
    showFileName = pfl_playFile(track)
    title = pfl_playTitle(track)
   
    
    ' added 90319
    If sFileExist(showFileName) = False Then
        Exit Sub
    End If
    
    peakFile = Replace(showFileName, Right$(showFileName, 4), ".42p")
    
    blockTrackerActions = True
    Call disableTrackerButtons
    
    Call LogWrite(defPlaylistFileName, 0, "", "-", "W-PEAK", "(" & track & ") Waveform prepare: " & title, 0, 0, 0, 0, 0, 0, 0, "")
    
    If sFileExist(peakFile) = True Then
        Call readPeekFile(track, peakFile)
    Else
        Call setWaveFormDrawHandle(track, showFileName)
        If PFL_drawHandle(track) Then
            Call setWaveFormBPP(track)
            Call ScanWaveFormPeaksTrack(track, peakFile)    ' start scanning peaks
        Else
            Call ErrorLogWrite("CATCH-ERR", "prepareTrackWaveform: can't create peek file " & showFileName)
        End If
    End If
    
    blockTrackerActions = False
    Call enableTrackerButtons

Exit Sub
ErrorHandler:
    blockTrackerActions = False
    Call enableTrackerButtons
    frm42FadeEditor.pgbLoading.Visible = False
    Call ErrorLogWrite("PLAYER-ERR", "prepareTrackWaveform: " & Err.Number)
End Sub

Public Sub prepareSignalWaveform(flag As String, Index As Integer)
On Error GoTo ErrorHandler
    
    Dim peakFile As String
    Dim showFileName As String
    Dim title As String
    
    showFileName = getTotalPathBySoundPath(flag, dropInSoundPath(Index))
    title = dropInTitle(Index)
    
    ' added 90319
    If sFileExist(showFileName) = False Then
        Exit Sub
    End If
    
    peakFile = Replace(showFileName, Right$(showFileName, 4), ".42p")
    
    blockTrackerActions = True
    Call disableTrackerButtons
    
    Call LogWrite(defPlaylistFileName, 0, "", "-", "W-PEAK", "(jingle " & Index & ") Waveform prepare: " & title, 0, 0, 0, 0, 0, 0, 0, "")
    
    If sFileExist(peakFile) = True Then
        Call readPeekFileSignal(Index, peakFile)
    Else
        Call setWaveFormDrawHandle_Signal(Index, showFileName)
        If PFL_drawHandle_Signal(Index) Then
            Call setWaveFormBPP_Signal(Index)
            Call ScanWaveFormPeaksSignal(flag, Index, peakFile)    ' start scanning peaks
        Else
            Call ErrorLogWrite("CATCH-ERR", "prepareSignalWaveform: can't create peek file " & showFileName)
        End If
    End If
    
    blockTrackerActions = False
    Call enableTrackerButtons

Exit Sub
ErrorHandler:
    blockTrackerActions = False
    Call enableTrackerButtons
    frm42FadeEditor.pgbLoading.Visible = False
    Call ErrorLogWrite("PLAYER-ERR", "prepareSignalWaveform: " & Err.Number)
End Sub

Public Function getPFL_StartCue(track As Integer) As Long
On Error GoTo ErrorHandler
    
    getPFL_StartCue = pfl_startCue(track) / (pfl_length(track) / WF_WIDTH_)

Exit Function
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "getPFL_StartCue: " & Err.Number)
End Function

Public Function getPFL_FadeIn(track As Integer) As Long
On Error GoTo ErrorHandler
    
    'getPFL_FadeIn = fadeIn(track) / (length(track) / WF_WIDTH_)
    getPFL_FadeIn = pfl_newStartCue(track) / (pfl_length(track) / WF_WIDTH_)

Exit Function
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "getPFL_FadeIn: " & Err.Number)
End Function

Public Function getPFL_FadeOut(track As Integer) As Long
On Error GoTo ErrorHandler
    
    getPFL_FadeOut = (pfl_length(track) - pfl_fadeOutCue(track)) / (pfl_length(track) / WF_WIDTH_)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "getPFL_FadeOut: " & Err.Number)
End Function

Public Function getPFL_LoopIntro(track As Integer) As Long
On Error GoTo ErrorHandler

    getPFL_LoopIntro = (pfl_intro(track) + pfl_toldani(track)) / (pfl_length(track) / WF_WIDTH_)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "getPFL_LoopIntro: " & Err.Number)
End Function

Public Function getPFL_Toldani(track As Integer) As Long
On Error GoTo ErrorHandler

    getPFL_Toldani = pfl_toldani(track) / (pfl_length(track) / WF_WIDTH_)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "getPFL_Toldani: " & Err.Number)

End Function

Public Function getPFL_Intro(track As Integer) As Long
On Error GoTo ErrorHandler

    getPFL_Intro = pfl_intro(track) / (pfl_length(track) / WF_WIDTH_)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "getPFL_Intro: " & Err.Number)
End Function

Public Function getPFL_EndCue(track As Integer) As Long
On Error GoTo ErrorHandler

    getPFL_EndCue = (pfl_totalLength(track) - pfl_endCue(track)) / (pfl_length(track) / WF_WIDTH_)

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "getPFL_EndCue: " & Err.Number)
End Function

Sub readPeekFile(track As Integer, peakFile As String)
On Error GoTo ErrorHandler

    Dim iFile As Integer
    
    iFile = FreeFile

    Open peakFile For Binary As iFile
    
    Select Case track
        Case 1
            Get iFile, , PFL1_readBuf
        Case 2
            Get iFile, , PFL2_readBuf
        Case 3
            Get iFile, , PFL3_readBuf
    End Select

    Close iFile

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "readPeekFile: " & Err.Number)
End Sub

Sub readPeekFileSignal(Index As Integer, peakFile As String)
On Error GoTo ErrorHandler

    Dim iFile As Integer
    
    iFile = FreeFile

    Open peakFile For Binary As iFile
    
    Select Case Index
        Case 1
            Get iFile, , PFLSignal_01_ReadBuf
        Case 2
            Get iFile, , PFLSignal_02_ReadBuf
        Case 3
            Get iFile, , PFLSignal_03_ReadBuf
        Case 4
            Get iFile, , PFLSignal_04_ReadBuf
        Case 5
            Get iFile, , PFLSignal_05_ReadBuf
        Case 6
            Get iFile, , PFLSignal_06_ReadBuf
        Case 7
            Get iFile, , PFLSignal_07_ReadBuf
        Case 8
            Get iFile, , PFLSignal_08_ReadBuf
        Case 9
            Get iFile, , PFLSignal_09_ReadBuf
        Case 10
            Get iFile, , PFLSignal_10_ReadBuf
        Case 11
            Get iFile, , PFLSignal_11_ReadBuf
        Case 12
            Get iFile, , PFLSignal_12_ReadBuf
        Case 13
            Get iFile, , PFLSignal_13_ReadBuf
        Case 14
            Get iFile, , PFLSignal_14_ReadBuf
        Case 15
            Get iFile, , PFLSignal_15_ReadBuf
        Case 16
            Get iFile, , PFLSignal_16_ReadBuf
        Case 17
            Get iFile, , PFLSignal_17_ReadBuf
        Case 18
            Get iFile, , PFLSignal_18_ReadBuf
        Case 19
            Get iFile, , PFLSignal_19_ReadBuf
        Case 20
            Get iFile, , PFLSignal_20_ReadBuf
        Case 21
            Get iFile, , PFLSignal_21_ReadBuf
        Case 22
            Get iFile, , PFLSignal_22_ReadBuf
        Case 23
            Get iFile, , PFLSignal_23_ReadBuf
        Case 24
            Get iFile, , PFLSignal_24_ReadBuf
        Case 25
            Get iFile, , PFLSignal_25_ReadBuf
        Case 26
            Get iFile, , PFLSignal_26_ReadBuf
        Case 27
            Get iFile, , PFLSignal_27_ReadBuf
        Case 28
            Get iFile, , PFLSignal_28_ReadBuf
        Case 29
            Get iFile, , PFLSignal_29_ReadBuf
        Case 30
            Get iFile, , PFLSignal_30_ReadBuf
        Case 31
            Get iFile, , PFLSignal_31_ReadBuf
        Case 32
            Get iFile, , PFLSignal_32_ReadBuf
        Case 33
            Get iFile, , PFLSignal_33_ReadBuf
        Case 34
            Get iFile, , PFLSignal_34_ReadBuf
        Case 35
            Get iFile, , PFLSignal_35_ReadBuf
        Case 36
            Get iFile, , PFLSignal_36_ReadBuf
        Case 37
            Get iFile, , PFLSignal_37_ReadBuf
        Case 38
            Get iFile, , PFLSignal_38_ReadBuf
        Case 39
            Get iFile, , PFLSignal_39_ReadBuf
        Case 40
            Get iFile, , PFLSignal_40_ReadBuf
    End Select

    Close iFile

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "readPeekFileSignal: " & Err.Number)
End Sub

Sub readPeekFileSingle(peakFile As String)
10    On Error GoTo ErrorHandler

          Dim iFile As Integer
          Dim i As Integer
          
20        iFile = FreeFile

30        Open peakFile For Binary As iFile

40        Get iFile, , PFLInfo_readBuf

50        Close iFile

Exit Sub
ErrorHandler:
120       Call ErrorLogWrite("PLAYER-ERR", "readPeekFileSingle: " & Err.Number & " " & Erl)
End Sub

Sub clearCLXPeekArrays(track As Integer)
On Error GoTo ErrorHandler

    Select Case track
        Case 1
            Erase PFL1CLX_readBuf
        Case 2
            Erase PFL2CLX_readBuf
        Case 3
            Erase PFL3CLX_readBuf
    End Select

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "clearCLXPeekArrays: " & Err.Number)
End Sub

Sub readCLXPeekFile(track As Integer, peakFile As String)
On Error GoTo ErrorHandler
    
    Dim iFile As Integer
    Dim i As Integer
    
    Dim tmpBuf(3072) As Long
    
    If sFileExist(peakFile) = True Then
    
        iFile = FreeFile

        Open peakFile For Binary As iFile
        Get iFile, , tmpBuf
        Close iFile
    
    End If
    
    Select Case track
        Case 1
            If (Not PFL1CLX_readBuf) = True Then ReDim Preserve PFL1CLX_readBuf(WF_WIDTH_)
            ArrayMerge tmpBuf, PFL1CLX_readBuf
            
        Case 2
            If (Not PFL2CLX_readBuf) = True Then ReDim Preserve PFL2CLX_readBuf(WF_WIDTH_)
            ArrayMerge tmpBuf, PFL2CLX_readBuf
            
        Case 3
            If (Not PFL3CLX_readBuf) = True Then ReDim Preserve PFL3CLX_readBuf(WF_WIDTH_)
            ArrayMerge tmpBuf, PFL3CLX_readBuf
    End Select

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "readCLXPeekFile: " & Err.Number)
End Sub

Sub setWaveFormBPP(track As Integer)
On Error GoTo ErrorHandler
    
    Dim chLength As Long
    
    chLength = BASS_ChannelGetLength(PFL_drawHandle(track))
    bpp(track) = chLength \ WF_WIDTH_
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "setWaveFormBPP: " & Err.Description & " " & Erl)
End Sub

Sub setWaveFormBPP_Signal(Index As Integer)
On Error GoTo ErrorHandler
    
    Dim chLength As Long
    
    chLength = BASS_ChannelGetLength(PFL_drawHandle_Signal(Index))
    bpp_signal(Index) = chLength \ WF_WIDTH_
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "setWaveFormBPP_Signal: " & Err.Description & " " & Erl)
End Sub

Sub setWaveFormDrawHandle(track As Integer, FileName As String)
On Error GoTo ErrorHandler
    
    PFL_drawHandle(track) = 0
    PFL_drawHandle(track) = BASS_StreamCreateFile(BASSFALSE, FileName, 0, 0, BASS_STREAM_DECODE)

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "setWaveFormDrawHandle: " & Err.Number)
End Sub

Sub setWaveFormDrawHandle_Signal(Index As Integer, FileName As String)
On Error GoTo ErrorHandler
    
    PFL_drawHandle_Signal(Index) = 0
    PFL_drawHandle_Signal(Index) = BASS_StreamCreateFile(BASSFALSE, FileName, 0, 0, BASS_STREAM_DECODE)

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "setWaveFormDrawHandle_Signal: " & Err.Number)
End Sub

' scan the peaks
Sub ScanWaveFormPeaksTrack(track As Integer, peakFile As String)
On Error GoTo ErrorHandler

    Dim cpos As Long, peak(2) As Long
    Dim Level As Long, pos As Long
    
    Dim iFile As Integer
    
    If GetMSDuration(PFL_drawHandle(track)) > 900000 Then Exit Sub
    
    frm42FadeEditor.pgbLoading.value = 0
    frm42FadeEditor.pgbLoading.max = WF_WIDTH_
    frm42FadeEditor.pgbLoading.min = 0
    frm42FadeEditor.pgbLoading.Visible = True
   
    Do While (pos > -1)
    
        Level = BASS_ChannelGetLevel(PFL_drawHandle(track))  ' scan peaks
        pos = (BASS_ChannelGetPosition(PFL_drawHandle(track)) / bpp(track))
        
        ReDim Preserve writeBuf(pos)
        
        If (peak(0) < LoWord(Level)) Then peak(0) = LoWord(Level) ' set left peak
        If (peak(1) < HiWord(Level)) Then peak(1) = HiWord(Level) ' set right peak
        
        If (BASS_ChannelIsActive(PFL_drawHandle(track)) = 0) Then
            pos = -1 ' reached the end
        Else
            pos = (BASS_ChannelGetPosition(PFL_drawHandle(track)) / bpp(track))
        End If
        If (pos > cpos) Then
            writeBuf(pos) = peak(0)
            If (pos >= WF_WIDTH_) Then Exit Do ' gone off end of display
            frm42FadeEditor.pgbLoading.value = pos
            cpos = pos
            peak(0) = 0
            peak(1) = 0
        End If
        
        DoEvents
    Loop
    
    frm42FadeEditor.pgbLoading.Visible = False
   
    iFile = FreeFile
    
    If sFileExist(peakFile) = True Then
        removeFileAttr (peakFile)
        Kill (peakFile)
    End If
    
    Open peakFile For Binary As iFile

    Put iFile, , writeBuf

    Close iFile
    
    Call BASS_StreamFree(PFL_drawHandle(track)) ' free the decoder
    Call readPeekFile(track, peakFile)
    Call WaveFormDrawTrack(track)

Exit Sub
ErrorHandler:
    Close iFile
    Call ErrorLogWrite("PLAYER-ERR", "ScanWaveFormPeaksTrack: " & Err.Number & " " & Erl)
    frm42FadeEditor.pgbLoading.Visible = False
    Call BASS_StreamFree(PFL_drawHandle(track))
End Sub

Sub ScanWaveFormPeaksSignal(flag As String, Index As Integer, peakFile As String)
On Error GoTo ErrorHandler

    Dim cpos As Long, peak(2) As Long
    Dim Level As Long, pos As Long
    
    Dim iFile As Integer
    
    If GetMSDuration(PFL_drawHandle_Signal(Index)) > 900000 Then Exit Sub
    
    frm42FadeEditor.pgbLoading.value = 0
    frm42FadeEditor.pgbLoading.max = WF_WIDTH_
    frm42FadeEditor.pgbLoading.min = 0
    frm42FadeEditor.pgbLoading.Visible = True
   
    Do While (pos > -1)
    
        Level = BASS_ChannelGetLevel(PFL_drawHandle_Signal(Index))  ' scan peaks
        pos = (BASS_ChannelGetPosition(PFL_drawHandle_Signal(Index)) / bpp_signal(Index))
        
        ReDim Preserve writeBuf(pos)
        
        If (peak(0) < LoWord(Level)) Then peak(0) = LoWord(Level) ' set left peak
        If (peak(1) < HiWord(Level)) Then peak(1) = HiWord(Level) ' set right peak
        
        If (BASS_ChannelIsActive(PFL_drawHandle_Signal(Index)) = 0) Then
            pos = -1 ' reached the end
        Else
            pos = (BASS_ChannelGetPosition(PFL_drawHandle_Signal(Index)) / bpp_signal(Index))
        End If
        If (pos > cpos) Then
            writeBuf(pos) = peak(0)
            If (pos >= WF_WIDTH_) Then Exit Do ' gone off end of display
            frm42FadeEditor.pgbLoading.value = pos
            cpos = pos
            peak(0) = 0
            peak(1) = 0
        End If
        
        DoEvents
    Loop
    
    frm42FadeEditor.pgbLoading.Visible = False
   
    iFile = FreeFile
    
    If sFileExist(peakFile) = True Then
        removeFileAttr (peakFile)
        Kill (peakFile)
    End If
    
    Open peakFile For Binary As iFile

    Put iFile, , writeBuf

    Close iFile
    
    Call BASS_StreamFree(PFL_drawHandle_Signal(Index)) ' free the decoder
    Call readPeekFileSignal(Index, peakFile)
    Call WaveFormDrawSignal(flag, Index)

Exit Sub
ErrorHandler:
    Close iFile
    Call ErrorLogWrite("PLAYER-ERR", "ScanWaveFormPeaksSignal: " & Err.Number & " " & Erl)
    frm42FadeEditor.pgbLoading.Visible = False
    Call BASS_StreamFree(PFL_drawHandle_Signal(Index))
End Sub

Sub WaveFormDrawTrack(track As Integer)
10    On Error GoTo ErrorHandler

          'If (Not readBuf) = True Then Exit Sub
               
              Dim lLine As Integer
              Dim localLine As Integer
              Dim xStart As Long
              Dim xFadeIn As Long 'Integer
              Dim xFadeout As Long 'Integer
              
              Dim xLoopIntro As Long 'Integer
              Dim xIntro As Long 'Integer
              Dim xToldani As Long 'Integer
              Dim loopLine As Integer
              Dim L As Integer
              
              Dim xStartCoeff As Single ' if starcue, multiply x /lLine/ with 1000/(1000-xStart)
              Dim EndCueWidth As Long   ' draw only till end cue
              
              Dim multipleCoeffs As Double  ' added 90319, represents wDivider(track) * Screen.TwipsPerPixelX * xStartCoeff
              Dim lLine_xStart_xToldani_multipleCoeffs As Double ' added 90319, represents (lLine - xStart + xToldani) * multipleCoeffs
              Dim lLine_Height As Integer ' added 20091111, represents (tmpBuf(lLine) * HEIGHT_MIDDLE) / 40000)
              Dim setDrawWidth As Integer ' added 90319
              Dim foreColorActive As Long ' added 90319
              Dim foreColorNonActive As Long ' added 20091111
              
              Dim Screen_TwipsPerPixelX As Long
              
              Dim HEIGHT_MIDDLE As Integer
              Dim wDivider As Double

              Dim tmpBuf() As Long, t As Integer
20            ReDim Preserve tmpBuf(WF_WIDTH_)
              
              Dim track1Toldani As Boolean ' explicit enabling draw well loop if Track1 is looped, cause PFL_toldani(1) is allways 0 (outro issues)
              
              
              Dim lngStartTime As Long
              Dim sXRatio As Double
              Dim sYRatio As Double
              
30            lngStartTime = GetTickCount
             
40            sXRatio = 1 / Screen.TwipsPerPixelX
50            sYRatio = 1 / Screen.TwipsPerPixelY
              
                 
60            Select Case track
                  Case 1
70                    For t = 0 To WF_WIDTH_ - 1
80                        tmpBuf(t) = PFL1_readBuf(t)
90                    Next t
100               Case 2
110                   For t = 0 To WF_WIDTH_ - 1
120                       tmpBuf(t) = PFL2_readBuf(t)
130                   Next t
140               Case 3
150                   For t = 0 To WF_WIDTH_ - 1
160                       tmpBuf(t) = PFL3_readBuf(t)
170                   Next t
300           End Select
            
320               With frm42FadeEditor.fraTrack(track)
                      
330                   HEIGHT_MIDDLE = .Height * 0.5
                        
340                   Screen_TwipsPerPixelX = Screen.TwipsPerPixelX
                      .AutoRedraw = True
350                   .Cls
                      

360                   EndCueWidth = pfl_endCue(track) / trackLengthDiv ' draw only till endCue
                      
370                   If pfl_isTeaser(track) = 0 Then
380                       xStart = getPFL_StartCue(track)
390                   Else
400                       xStart = pfl_startCue(track) / (pfl_totalLength(track) / WF_WIDTH_)
410                   End If
          
420                   xFadeIn = getPFL_FadeIn(track)
430                   xFadeout = getPFL_FadeOut(track)
440                   xIntro = getPFL_Intro(track)
450                   xToldani = getPFL_Toldani(track)
                      
460                   xStartCoeff = WF_WIDTH_ / (WF_WIDTH_ - xStart)
                      
470                   If pfl_loopEnabled(track) = 1 And pfl_dropInLoopMSLength(track) > 0 Then
480                       xLoopIntro = getPFL_Intro(track)
490                       wDivider = (.Width - (pfl_toldani(track) / trackLengthDiv) + EndCueWidth) / (WF_WIDTH_ * Screen_TwipsPerPixelX)
500                   Else
510                       xLoopIntro = xStart
520                       wDivider = (.Width + EndCueWidth) / (WF_WIDTH_ * Screen_TwipsPerPixelX)
530                   End If
                                       
                      ' default value
540                   setDrawWidth = 1
                      
550                   If .Width < 50000 Then
560                       setDrawWidth = 1
570                   ElseIf .Width < 100000 Then
580                       setDrawWidth = 2
590                   ElseIf .Width < 120000 Then
600                       setDrawWidth = 3
610                   ElseIf .Width < 250000 Then
620                       setDrawWidth = 4
630                   Else
640                       setDrawWidth = 5
650                   End If
                      
                      
660                   foreColorActive = setWaveFormColor_Active(WF_flagItem(track))
670                   foreColorNonActive = setWaveFormColor_nonActive(WF_flagItem(track))
                    
680                   multipleCoeffs = wDivider * Screen_TwipsPerPixelX * xStartCoeff ' * sXRatio
                    
690                   .DrawWidth = setDrawWidth
                      
700                   For lLine = xStart To UBound(tmpBuf)
                          'DoEvents   'without doEvents is faster
710                       If lLine < xFadeIn Then
720                           .foreColor = foreColorNonActive
730                       ElseIf lLine > xFadeout Then
740                           .foreColor = foreColorNonActive
750                       Else
760                           .foreColor = foreColorActive
770                       End If
                          
780                       If lLine > xLoopIntro Then
790                           lLine_xStart_xToldani_multipleCoeffs = (lLine - xStart + xToldani) * multipleCoeffs * sXRatio
800                           lLine_Height = (tmpBuf(lLine) * HEIGHT_MIDDLE) / 40000
810                           DrawNewLine frm42FadeEditor.fraTrack(track).hdc, lLine_xStart_xToldani_multipleCoeffs, (HEIGHT_MIDDLE + lLine_Height) * sYRatio, lLine_xStart_xToldani_multipleCoeffs, (HEIGHT_MIDDLE - lLine_Height) * sYRatio
                              'frm42FadeEditor.fraTrack(track).Line (lLine_xStart_xToldani_multipleCoeffs, HEIGHT_MIDDLE + lLine_Height)-(lLine_xStart_xToldani_multipleCoeffs, HEIGHT_MIDDLE + lLine_Height) ', , BF
820                       End If
830                   Next lLine

840                   If track = 1 Then
850                     If pfl_loopedArea(1) <> 0 Then track1Toldani = True
                        'Debug.Print "track1Toldani"
860                   End If
                      
870                   If pfl_toldani(track) > 0 Or track1Toldani = True Then
880                       .foreColor = &H80&
                          
890                       loopLine = (pfl_loopStart(track) - pfl_startCue(track)) / trackLengthDiv
900                       frm42FadeEditor.fraTrack(track).Line (loopLine, 0)-(loopLine, .Height)
                         
910                       loopLine = (pfl_loopEnd(track) - pfl_startCue(track)) / trackLengthDiv
920                       frm42FadeEditor.fraTrack(track).Line (loopLine, 0)-(loopLine, .Height)
                         
930                       If pfl_loopTotalCycles(track) > 1 Then
940                           For L = 1 To pfl_loopTotalCycles(track) - 2
950                               loopLine = loopLine + (pfl_loopDuration(track) / trackLengthDiv)
960                               frm42FadeEditor.fraTrack(track).Line (loopLine, 0)-(loopLine, .Height)
970                           Next L
980                       End If
990                   End If
                      '.AutoRedraw = False
1000              End With


ExitFromSub:
1200      Exit Sub
ErrorHandler:
1210      Call ErrorLogWrite("PLAYER-ERR", "WaveFormDrawTrack: " & Err.Description & " " & Erl)
1220      Resume ExitFromSub
End Sub

Sub WaveFormDrawSignal(flag As String, Index As Integer)
On Error GoTo ErrorHandler

    Dim lLine As Integer
    Dim HEIGHT_SIGNAL As Integer
    Dim multipleCoeffs As Double  ' added 20091111, and HEIGHT_SIGNAL / 40000
    Dim lLine_SignalWidth As Integer ' added 20091111 represents lLine * wDividerSignal(track - 3) * Screen.TwipsPerPixelX
    Dim wDividerSignal As Double

    
    Dim tmpBuf() As Long, t As Integer
    ReDim Preserve tmpBuf(WF_WIDTH_)
    
    Select Case Index
        Case 1
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_01_ReadBuf(t)
            Next t
        Case 2
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_02_ReadBuf(t)
            Next t
        Case 3
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_03_ReadBuf(t)
            Next t
            
        Case 4
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_04_ReadBuf(t)
            Next t
        Case 5
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_05_ReadBuf(t)
            Next t
        Case 6
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_06_ReadBuf(t)
            Next t
        Case 7
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_07_ReadBuf(t)
            Next t
        Case 8
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_08_ReadBuf(t)
            Next t
        Case 9
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_09_ReadBuf(t)
            Next t
        Case 10
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_10_ReadBuf(t)
            Next t
        Case 11
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_11_ReadBuf(t)
            Next t
        Case 12
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_12_ReadBuf(t)
            Next t
        Case 13
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_13_ReadBuf(t)
            Next t
        Case 14
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_14_ReadBuf(t)
            Next t
        Case 15
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_15_ReadBuf(t)
            Next t
        Case 16
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_16_ReadBuf(t)
            Next t
        Case 17
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_17_ReadBuf(t)
            Next t
        Case 18
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_18_ReadBuf(t)
            Next t
        Case 19
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_19_ReadBuf(t)
            Next t
        Case 20
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_20_ReadBuf(t)
            Next t
                     
        Case 21
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_21_ReadBuf(t)
            Next t
        Case 22
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_22_ReadBuf(t)
            Next t
        Case 23
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_23_ReadBuf(t)
            Next t
        Case 24
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_24_ReadBuf(t)
            Next t
        Case 25
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_25_ReadBuf(t)
            Next t
        Case 26
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_26_ReadBuf(t)
            Next t
        Case 27
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_27_ReadBuf(t)
            Next t
        Case 28
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_28_ReadBuf(t)
            Next t
        Case 29
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_29_ReadBuf(t)
            Next t
        Case 30
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_30_ReadBuf(t)
            Next t
        Case 31
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_31_ReadBuf(t)
            Next t
        Case 32
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_32_ReadBuf(t)
            Next t
        Case 33
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_33_ReadBuf(t)
            Next t
        Case 34
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_34_ReadBuf(t)
            Next t
        Case 35
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_35_ReadBuf(t)
            Next t
        Case 36
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_36_ReadBuf(t)
            Next t
        Case 37
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_37_ReadBuf(t)
            Next t
        Case 38
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_38_ReadBuf(t)
            Next t
        Case 39
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_39_ReadBuf(t)
            Next t
        Case 40
            For t = 0 To WF_WIDTH_ - 1
                tmpBuf(t) = PFLSignal_40_ReadBuf(t)
            Next t
    End Select
    
    With frm42FadeEditor.fraDropIn(Index)
        HEIGHT_SIGNAL = .Height * 0.5
        .AutoRedraw = True
        .Cls
        
        .backColor = &H0&
          
        wDividerSignal = .Width / (WF_WIDTH_ * Screen.TwipsPerPixelX)
          
        .foreColor = setWaveFormColor_Active(flag)
        
        .DrawWidth = 1
        multipleCoeffs = HEIGHT_SIGNAL / 40000
        
        If (Not tmpBuf) = True Then Exit Sub
        For lLine = 0 To UBound(tmpBuf)
            lLine_SignalWidth = lLine * wDividerSignal * Screen.TwipsPerPixelX
            frm42FadeEditor.fraDropIn(Index).Line (lLine_SignalWidth, HEIGHT_SIGNAL + (tmpBuf(lLine) * multipleCoeffs))-(lLine_SignalWidth, HEIGHT_SIGNAL - (tmpBuf(lLine) * multipleCoeffs))
        Next lLine
        .AutoRedraw = False
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "WaveFormDrawSignal: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Sub clxDraw(track As Integer, clxTotalLength As Long)
On Error GoTo ErrorHandler
    
    Dim midLine As Long
    Dim firstLine As Long ' preserve first value of midline for use for draw underlay (start position)
    Dim prevLine As Long
    Dim lastLine As Long
    Dim summ As Long
    
    Dim CLX_HEIGHT As Integer
    Dim CLX_HEIGHT_ITEMS As Integer
    
    Dim bLine As Integer
    
    Dim Y As Integer ' nr of total items (including begginning and ending)
    
    Dim multipleCoeffs As Double ' added 20091111 represents (PFL1CLX_readBuf(bLine + WF_WIDTH_) * CLX_HEIGHT) / 36000
    Dim wDividerCLX As Double
    
    Dim calculatedTrackWidth As Long
    
    calculatedTrackWidth = clxTotalLength / trackLengthDiv      ' because clxDraw is before setTracksWidth!!! (where is fraTrack.width calculated)
    ' example: .fraTrack(1).Width = (pfl_length(1) + pfl_toldani(1)) / trackLengthDiv '+ 100
    
    With frm42FadeEditor.fraTrack(track)

        CLX_HEIGHT = .Height * 0.5
        If PFL_CLX_UndLength(track) > 0 Then
            CLX_HEIGHT_ITEMS = .Height * 0.36
        Else
            CLX_HEIGHT_ITEMS = CLX_HEIGHT
        End If
        
        
        .AutoRedraw = True
        .Cls
        .backColor = &H0&
        
        ' beginning
        If PFL_CLX_BegLength(track) > 0 Then
            Y = 1 'rise Y with 1
            
            midLine = PFL_CLX_BegLength(track) / trackLengthDiv
            firstLine = midLine
            
            ' draw line
            .foreColor = vbWhite
            .DrawWidth = 1
            frm42FadeEditor.fraTrack(track).Line (midLine, 0)-(midLine, .Height)
            
            ' draw waveform
            .foreColor = vbYellow
            .DrawWidth = 1
            wDividerCLX = midLine / WF_WIDTH_
            
            
            Select Case track
                Case 1
                    For bLine = 0 To WF_WIDTH_
                         If (IsArray(PFL1CLX_readBuf)) And (bLine + WF_WIDTH_) < UBound(PFL1CLX_readBuf) Then
                              multipleCoeffs = (PFL1CLX_readBuf(bLine + WF_WIDTH_) * CLX_HEIGHT) / 36000
                              frm42FadeEditor.fraTrack(track).Line (bLine * wDividerCLX, CLX_HEIGHT + multipleCoeffs)-(bLine * wDividerCLX, CLX_HEIGHT - multipleCoeffs)
                         End If
                    Next bLine
                Case 2
                    For bLine = 0 To WF_WIDTH_
                        If (IsArray(PFL2CLX_readBuf)) And (bLine + WF_WIDTH_) < UBound(PFL2CLX_readBuf) Then
                              multipleCoeffs = (PFL2CLX_readBuf(bLine + WF_WIDTH_) * CLX_HEIGHT) / 36000
                              frm42FadeEditor.fraTrack(track).Line (bLine * wDividerCLX, CLX_HEIGHT + multipleCoeffs)-(bLine * wDividerCLX, CLX_HEIGHT - multipleCoeffs)
                          End If
                    Next bLine
                Case 3
                    For bLine = 0 To WF_WIDTH_
                        If (IsArray(PFL3CLX_readBuf)) And (bLine + WF_WIDTH_) < UBound(PFL3CLX_readBuf) Then
                              multipleCoeffs = (PFL3CLX_readBuf(bLine + WF_WIDTH_) * CLX_HEIGHT) / 36000
                              frm42FadeEditor.fraTrack(track).Line (bLine * wDividerCLX, CLX_HEIGHT + multipleCoeffs)-(bLine * wDividerCLX, CLX_HEIGHT - multipleCoeffs)
                          End If
                    Next bLine
            End Select
            
        End If
        
        ' items
        If PFL_CLXItems(track) > 0 Then
            Dim i As Integer
            Dim tempLengthArray()
            Dim t As Integer
            
            Select Case track
                Case 1
                    ReDim Preserve tempLengthArray(UBound(PFL_CLXlengthArray1))
                    For t = 0 To UBound(PFL_CLXlengthArray1)
                        tempLengthArray(t) = PFL_CLXlengthArray1(t)
                    Next t
                Case 2
                  
                    ReDim Preserve tempLengthArray(UBound(PFL_CLXlengthArray2))
                    For t = 0 To UBound(PFL_CLXlengthArray2)
                        tempLengthArray(t) = PFL_CLXlengthArray2(t)
                    Next t
                    
                Case 3
                    ReDim Preserve tempLengthArray(UBound(PFL_CLXlengthArray3))
                    For t = 0 To UBound(PFL_CLXlengthArray3)
                        tempLengthArray(t) = PFL_CLXlengthArray3(t)
                    Next t
            End Select
            
            For i = 0 To UBound(tempLengthArray)
                Y = Y + 1
                prevLine = midLine
                midLine = midLine + tempLengthArray(i) / trackLengthDiv
                
                 ' draw lines except last item end (length problem)
                .DrawWidth = 2
                .foreColor = vbWhite
                If i < UBound(tempLengthArray) Then
                    frm42FadeEditor.fraTrack(track).Line (midLine, 0)-(midLine, CLX_HEIGHT_ITEMS * 2)
                End If
                
                ' draw waveform
                .foreColor = vbYellow
                wDividerCLX = (tempLengthArray(i) / trackLengthDiv) / WF_WIDTH_

                Select Case track
                    Case 1
                        .foreColor = setWaveFormColor_Active(CStr(PFL_CLXflagArray1(i)))
                        For bLine = 0 To WF_WIDTH_
                              If (IsArray(PFL1CLX_readBuf)) And (bLine + (WF_WIDTH_ * Y)) < UBound(PFL1CLX_readBuf) Then
                                  multipleCoeffs = (PFL1CLX_readBuf(bLine + (WF_WIDTH_ * Y)) * CLX_HEIGHT_ITEMS) / 36000
                                  frm42FadeEditor.fraTrack(track).Line (prevLine + (bLine * wDividerCLX), CLX_HEIGHT_ITEMS + multipleCoeffs)-(prevLine + (bLine * wDividerCLX), CLX_HEIGHT_ITEMS - multipleCoeffs)
                              End If
                        Next bLine
                    Case 2
                        .foreColor = setWaveFormColor_Active(CStr(PFL_CLXflagArray2(i)))
                          For bLine = 0 To WF_WIDTH_
                            If (IsArray(PFL2CLX_readBuf)) And (bLine + (WF_WIDTH_ * Y)) < UBound(PFL2CLX_readBuf) Then
                                  multipleCoeffs = (PFL2CLX_readBuf(bLine + (WF_WIDTH_ * Y)) * CLX_HEIGHT_ITEMS) / 36000
                                  frm42FadeEditor.fraTrack(track).Line (prevLine + (bLine * wDividerCLX), CLX_HEIGHT_ITEMS + multipleCoeffs)-(prevLine + (bLine * wDividerCLX), CLX_HEIGHT_ITEMS - multipleCoeffs)
                              End If
                        Next bLine
                    Case 3
                        .foreColor = setWaveFormColor_Active(CStr(PFL_CLXflagArray3(i)))
                        For bLine = 0 To WF_WIDTH_
                            If (IsArray(PFL3CLX_readBuf)) And (bLine + (WF_WIDTH_ * Y)) < UBound(PFL3CLX_readBuf) Then
                                  multipleCoeffs = (PFL3CLX_readBuf(bLine + (WF_WIDTH_ * Y)) * CLX_HEIGHT_ITEMS) / 36000
                                  frm42FadeEditor.fraTrack(track).Line (prevLine + (bLine * wDividerCLX), CLX_HEIGHT_ITEMS + multipleCoeffs)-(prevLine + (bLine * wDividerCLX), CLX_HEIGHT_ITEMS - multipleCoeffs)
                              End If
                        Next bLine
                End Select
            Next i
        End If
        
        ' ending
        lastLine = calculatedTrackWidth - (PFL_CLX_EndLength(track) / trackLengthDiv)
        If PFL_CLX_EndLength(track) > 0 Then
            Y = Y + 1
            lastLine = calculatedTrackWidth - (PFL_CLX_EndLength(track) / trackLengthDiv)
           
            ' draw line
            .DrawWidth = 1
            .foreColor = vbWhite
            frm42FadeEditor.fraTrack(track).Line (lastLine, 0)-(lastLine, .Height)
            
            ' draw waveform
            .foreColor = vbYellow
            wDividerCLX = (PFL_CLX_EndLength(track) / trackLengthDiv) / WF_WIDTH_
            
            Select Case track
                Case 1
                    For bLine = 0 To WF_WIDTH_
                        If (IsArray(PFL1CLX_readBuf)) And (bLine + (WF_WIDTH_ * Y)) < UBound(PFL1CLX_readBuf) Then
                              multipleCoeffs = (PFL1CLX_readBuf(bLine + (WF_WIDTH_ * Y)) * CLX_HEIGHT) / 36000
                              frm42FadeEditor.fraTrack(track).Line (lastLine + (bLine * wDividerCLX), CLX_HEIGHT + multipleCoeffs)-(lastLine + (bLine * wDividerCLX), CLX_HEIGHT - multipleCoeffs)
                        End If
                    Next bLine
                Case 2
                    For bLine = 0 To WF_WIDTH_
                        If (IsArray(PFL2CLX_readBuf)) And (bLine + (WF_WIDTH_ * Y)) < UBound(PFL2CLX_readBuf) Then
                              multipleCoeffs = (PFL2CLX_readBuf(bLine + (WF_WIDTH_ * Y)) * CLX_HEIGHT) / 36000
                              frm42FadeEditor.fraTrack(track).Line (lastLine + (bLine * wDividerCLX), CLX_HEIGHT + multipleCoeffs)-(lastLine + (bLine * wDividerCLX), CLX_HEIGHT - multipleCoeffs)
                          End If
                    Next bLine
                Case 3
                    For bLine = 0 To WF_WIDTH_
                        If (IsArray(PFL3CLX_readBuf)) And (bLine + (WF_WIDTH_ * Y)) < UBound(PFL3CLX_readBuf) Then
                              multipleCoeffs = (PFL3CLX_readBuf(bLine + (WF_WIDTH_ * Y)) * CLX_HEIGHT) / 36000
                              frm42FadeEditor.fraTrack(track).Line (lastLine + (bLine * wDividerCLX), CLX_HEIGHT + multipleCoeffs)-(lastLine + (bLine * wDividerCLX), CLX_HEIGHT - multipleCoeffs)
                          End If
                    Next bLine
            End Select
        End If
        
'        ' underlay
'        If PFL_CLX_UndLength(track) > 0 Then
'            .foreColor = vbWhite
'            For bLine = firstLine To lastLine
'                frm42FadeEditor.fraTrack(track).Line (bLine, .Height * 0.8)-(bLine, .Height * 0.8 - 10)
'            Next bLine
'        End If
        
        .AutoRedraw = False
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "CLXDraw: " & track & " " & Err.Number & " " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Sub WaveFormDrawSingle()
10    On Error GoTo ErrorHandler

'          'If (Not readBuf) = True Then Exit Sub
'
'              Dim lLine As Integer
'              Dim localLine As Integer
'              'Dim s As Integer
'              Dim xStart As Integer, xFadeIn As Integer, xFadeout As Integer
'              Dim xStartCoeff As Single ' if starcue, multiply x /lLine/ with 1000/(1000-xStart)
'              Dim EndCueWidth As Integer   ' draw only till end cue
'
'              Dim L_HEIGHT As Integer
'              Dim R_HEIGHT As Integer
'
'              Dim pctPFL As PictureBox
'              Set pctPFL = frm42Player.fraPFLsound
'
'
'              Dim tmpBuf() As Long, t As Integer
'20            ReDim Preserve tmpBuf(WF_WIDTH_)
'
'
'30           For t = 0 To WF_WIDTH_ - 1
'40                tmpBuf(t) = PFLInfo_readBuf(t)
'50            Next t
'
'60            With pctPFL
'
'140               L_HEIGHT = (.Height - 1) * 0.5
'150               R_HEIGHT = (.Height + 1) * 0.5
'                  .AutoRedraw = True
'160               .Cls
'
'170               EndCueWidth = 0 'PFL_endCue(track) / trackLengthDiv ' draw only till endCue
'180               wDividerPFLInfo = (.Width + EndCueWidth) / (WF_WIDTH_ * Screen.TwipsPerPixelX)
'                  xStart = getPFLINFO_StartCue
'                  'xFadeIn = getPFLINFO_FadeIn
'                  xFadeout = getPFLINFO_FadeOut
'190               xStartCoeff = WF_WIDTH_ / (WF_WIDTH_ - xStart)
'200               If .Width < 30000 Then
'210                   .DrawWidth = 2
'220               ElseIf .Width < 40000 Then
'230                   .DrawWidth = 3
'240               Else: .DrawWidth = 4
'250               End If
'
'260               For lLine = xStart To UBound(tmpBuf)
'270                   If lLine < xFadeIn Then
'280                       .foreColor = setWaveFormColor_nonActive("D")
'290                   ElseIf lLine > xFadeout Then
'300                       .foreColor = setWaveFormColor_nonActive("D")
'310                   Else
'320                       .foreColor = setWaveFormColor_Active("D")
'330                   End If
'
'340                   pctPFL.Line ((lLine - xStart) * wDividerPFLInfo * Screen.TwipsPerPixelX * xStartCoeff, L_HEIGHT)-((lLine - xStart) * wDividerPFLInfo * Screen.TwipsPerPixelX * xStartCoeff, L_HEIGHT - ((tmpBuf(lLine) * L_HEIGHT) / 40000))
'350                   pctPFL.Line ((lLine - xStart) * wDividerPFLInfo * Screen.TwipsPerPixelX * xStartCoeff, R_HEIGHT)-((lLine - xStart) * wDividerPFLInfo * Screen.TwipsPerPixelX * xStartCoeff, R_HEIGHT + ((tmpBuf(lLine) * R_HEIGHT) / 40000))
'
'360               Next lLine
'                  .AutoRedraw = False
'370           End With
              

ExitFromSub:
380       Exit Sub
ErrorHandler:
390       Call ErrorLogWrite("PLAYER-ERR", "WaveFormDrawSingle: " & Err.Number & " " & Err.Description & " " & Erl)
400       Resume ExitFromSub
End Sub

Public Sub ArrayMerge(SourceArray As Variant, DestArray As Variant, Optional KillSource As Boolean = False)
On Error GoTo ErrorHandler
    'MERGES TWO ARRAYS
    'SourceArray is appended to end of DestArray
    'If KillSource is set to true, then SourceArray
    'is erased following the merge

    'EXAMPLE

    'Dim i(2) As Integer
    'Dim j() As Integer
    'Dim iCtr As Integer
    '
    'ReDim j(2) As Integer
    'i(0) = 4
    'i(1) = 5
    'i(2) = 6
    'j(0) = 1
    'j(1) = 2
    'j(2) = 3
    'ArrayMerge i, j
    '
    'For iCtr = 0 To UBound(j)
    ' d.Print j(iCtr) 'Outputs 1 2 3 4 5 6
    'Next
   
    Dim L As Long, lngPos As Long, lngTemp As Long
    Dim lngUboundSource As Long
    Dim lngLBoundSource As Long
    Dim lngUboundDest As Long


    If (Not IsArray(SourceArray)) Or (Not IsArray(DestArray)) Then Exit Sub

    lngLBoundSource = LBound(SourceArray)
    lngUboundSource = UBound(SourceArray)
    lngUboundDest = UBound(DestArray)
    lngTemp = lngUboundSource - lngLBoundSource + 1

    lngPos = UBound(DestArray) + 1

    ReDim Preserve DestArray(LBound(DestArray) To UBound(DestArray) + lngTemp)

    For L = lngUboundDest To lngPos Step -1
        DestArray(L + lngTemp) = DestArray(L)
    Next

    lngUboundSource = lngPos + lngTemp - 1

    For L = lngPos To lngUboundSource
        DestArray(L) = SourceArray(L - lngPos)
    Next

    If KillSource = True Then Erase SourceArray

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "arrayMerge: " & Err.Number)
End Sub

Public Function DrawNewLine(myhdc As Long, x1, y1, x2, y2)
On Error GoTo ErrorHandler

    MoveToEx myhdc, x1, y1, ByVal &O0
    LineTo myhdc, x2, y2

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "DrawNewLine: " & Err.Number)
End Function

