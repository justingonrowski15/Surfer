Attribute VB_Name = "modFadeEditor_Common_SetPFLDropIns"
Option Explicit

Public Sub erase_dropInArray_40()
On Error GoTo ErrorHandler
    
    Erase dropInOn
    Erase dropInFlag
    Erase dropInTitle
    Erase dropInMSLenght
    Erase dropInMSPlayLenght
    Erase dropInSoundPath
    Erase dropInOwnerTrack
    Erase dropInSoundPosition
    Erase dropInTopPosition
    Erase dropInIntVolume
    Erase dropInLoopTrack
    Erase dropInLoopDuration
    Erase dropInIsLooped
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "erase_dropInData_40: " & Err.Number & "  " & Erl)
End Sub

Public Function setPFL_dropInArray_40(track As Integer, lastIndex As Integer)
On Error GoTo ErrorHandler
    
    Dim dropInData As String
    Dim dropInLineArray() As String   ' few dropins
    Dim dropInArray() As String ' single dropin
    Dim D As Integer ' index of few dropins
    Dim i As Integer ' index of 40 dropins

    dropInData = Replace$(pfl_dropInData(track), "***DROPIN***", "")
    dropInLineArray = Split(dropInData, "_|_")
    
    i = lastIndex
    
    If (Not dropInLineArray) = True Then
    
    Else

    With frm42FadeEditor
    For D = 0 To UBound(dropInLineArray)
          If Len(Trim$(dropInLineArray(D))) > 0 Then
            dropInArray = Split(dropInLineArray(D), "~")
            If (Not dropInArray) = True Then
            
            Else
                i = i + 1
                dropInOn(i) = 1
                dropInFlag(i) = dropInArray(0)
                dropInTitle(i) = dropInArray(1)
                dropInMSLenght(i) = dropInArray(2)
                dropInMSPlayLenght(i) = dropInArray(3)
                dropInSoundPath(i) = dropInArray(4)
                dropInOwnerTrack(i) = track
                dropInSoundPosition(i) = dropInArray(6)
                dropInTopPosition(i) = dropInArray(7)
                dropInIntVolume(i) = dropInArray(8)
                dropInLoopTrack(i) = dropInArray(9)
                dropInLoopDuration(i) = dropInArray(10)
                dropInIsLooped(i) = dropInArray(11)
                
                If IsControlInArray(.fraDropIn, i) = False Then
                    Load .fraDropIn(i)
                    
                    Load .shaDropInBorder(i)
                    Set .shaDropInBorder(i).Container = .fraDropIn(i)
                    
                    Load .lineSignalPflPosition(i)
                    Set .lineSignalPflPosition(i).Container = .fraDropIn(i)
                    
                    Load .lblSignalTrackName(i)
                    Set .lblSignalTrackName(i).Container = .fraDropIn(i)
                    
                    Load .lblSignalOwner(i)
                    Set .lblSignalOwner(i).Container = .fraDropIn(i)
                    
                    .lblSignalTrackName(i).Caption = "D" & Format(i, "00")
                    .lblSignalOwner(i).Caption = "Tr" & track
                    
                    .lblSignalTrackName(i).Visible = True
                    .lblSignalOwner(i).Visible = True
                    
                    Load .lblLoopSignal(i)
                    Set .lblLoopSignal(i).Container = .fraDropIn(i)
                    
                    If dropInLoopTrack(i) > 0 Then .lblLoopSignal(i).Visible = True
                End If
            End If
          End If
      Next D
    End With
    End If
    
    ' set for a use in next track
    setPFL_dropInArray_40 = i
    
Exit Function
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "setPFL_dropInArray_40: " & Err.Description & "  " & Erl)
End Function

Public Function getDropInListFromPlaylist(dropInData As String) As String
On Error GoTo ErrorHandler
          
    Dim dropInLineArray() As String   ' few dropins
    Dim dropInArray() As String ' single dropin
    Dim D As Integer ' index of few dropins
    Dim dropInString As String
    Dim soundPosition As Long
    
    dropInData = Replace$(dropInData, "***DROPIN***", "")
    dropInLineArray = Split(dropInData, "_|_")
    
    If (Not dropInLineArray) = True Then
    
    Else
        For D = 0 To UBound(dropInLineArray)
            If Len(Trim$(dropInLineArray(D))) > 0 Then
                dropInArray = Split(dropInLineArray(D), "~")
                If (Not dropInArray) = True Then
            
                Else
                    soundPosition = checkLongNumeric(dropInArray(6))
                    
                    dropInString = dropInString & GetShortTime(soundPosition / 1000) & " (" & dropInArray(0) & ") " & Left$(dropInArray(1), 20) & "   "
                End If
            End If
        Next D
    End If
    
    getDropInListFromPlaylist = dropInString

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "getDropInListFromPlaylist: " & Err.Description & "  " & Erl)
End Function

Public Function getDropInTopPosition(Index As Integer)
On Error GoTo ErrorHandler
    
    With frm42FadeEditor
        Select Case Index
            Case 1
                getDropInTopPosition = .jingleTop1
            Case 2
                If defVisibleDropIn > 1 Then
                    getDropInTopPosition = .jingleTop2
                Else
                    getDropInTopPosition = .jingleTop1
                End If
            Case 3
                If defVisibleDropIn = 3 Then
                    getDropInTopPosition = .jingleTop3
                ElseIf defVisibleDropIn = 2 Then
                    getDropInTopPosition = .jingleTop2
                Else
                    getDropInTopPosition = .jingleTop1
                End If
        End Select
    End With

Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "getDropInTopPosition: " & Err.Description & "  " & Erl)
End Function

Public Function createPFL_dropInCommand(track As Integer) As String
On Error GoTo ErrorHandler
    
    Dim dropInCommand As String
    Dim i As Integer
    
    For i = 1 To 40
        
        If dropInOn(i) = 1 Then
            If dropInOwnerTrack(i) = track Then
                dropInCommand = dropInCommand & dropInFlag(i) & "~"
                dropInCommand = dropInCommand & dropInTitle(i) & "~"
                dropInCommand = dropInCommand & dropInMSLenght(i) & "~"
                dropInCommand = dropInCommand & dropInMSPlayLenght(i) & "~"
                dropInCommand = dropInCommand & dropInSoundPath(i) & "~"
                dropInCommand = dropInCommand & track & "~"
                dropInCommand = dropInCommand & dropInSoundPosition(i) & "~"
                dropInCommand = dropInCommand & dropInTopPosition(i) & "~"
                dropInCommand = dropInCommand & dropInIntVolume(i) & "~"
                dropInCommand = dropInCommand & dropInLoopTrack(i) & "~"
                dropInCommand = dropInCommand & dropInLoopDuration(i) & "~"
                dropInCommand = dropInCommand & dropInIsLooped(i) & "_|_"
            End If
        End If
    Next i
    
    If Len(dropInCommand) > 0 Then createPFL_dropInCommand = "***DROPIN***" & dropInCommand
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "createPFL_dropInCommand: " & Err.Description & "  " & Erl)
End Function

Public Function createPFL_dropInCommandInPlaylist(track As Integer) As String
On Error GoTo ErrorHandler
    
    Dim dropInCommand As String
    Dim i As Integer
    
'    dropInCommand = dropInCommand & dropInFlag(i) & "~"
'    dropInCommand = dropInCommand & dropInTitle(i) & "~"
'    dropInCommand = dropInCommand & dropInMSLenght(i) & "~"
'    dropInCommand = dropInCommand & dropInMSPlayLenght(i) & "~"
'    dropInCommand = dropInCommand & dropInSoundPath(i) & "~"
'    dropInCommand = dropInCommand & track & "~"
'    dropInCommand = dropInCommand & dropInSoundPosition(i) & "~"
'    dropInCommand = dropInCommand & dropInTopPosition(i) & "~"
'    dropInCommand = dropInCommand & dropInIntVolume(i) & "~"
'    dropInCommand = dropInCommand & dropInLoopTrack(i) & "~"
'    dropInCommand = dropInCommand & dropInLoopDuration(i) & "~"
'    dropInCommand = dropInCommand & dropInIsLooped(i) & "_|_"
   
    
    If Len(dropInCommand) > 0 Then createPFL_dropInCommandInPlaylist = "***DROPIN***" & dropInCommand
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "createPFL_dropInCommandInPlaylist: " & Err.Description & "  " & Erl)
End Function

Public Sub setPFL_dropInData_forAction(track As Integer)
On Error GoTo ErrorHandler

    Dim i As Integer ' index of 40 dropins
    Dim j As Integer ' index in one track
    Dim C As Integer ' index of duck positions in single track

    ' first index in one track is 0
    j = 0
    
    Select Case track
        Case 1
            PFL_dropIn_Items(1) = 0
            PFL_dropIn_SelItem(1) = 0   ' reset item number too (prevent error in tmrAdmin
            Erase COND_PFL_DropIn1CanStart
            
            Erase PFL_dropIn_FlagArray1()
            Erase PFL_dropIn_TitleArray1()
            Erase PFL_dropIn_MSLenghtArray1
            Erase PFL_dropIn_MSPlayLenghtArray1
            Erase PFL_dropIn_TotalPathArray1
            Erase PFL_dropIn_PositionArray1
            Erase PFL_dropIn_VolumeArray1
            
                        
            For i = 1 To 40
                If dropInOn(i) = 1 Then
                    If dropInOwnerTrack(i) = track Then
                        ReDim Preserve COND_PFL_DropIn1CanStart(j)
                        ReDim Preserve PFL_dropIn_FlagArray1(j)
                        ReDim Preserve PFL_dropIn_TitleArray1(j)
                        ReDim Preserve PFL_dropIn_MSLenghtArray1(j)
                        ReDim Preserve PFL_dropIn_MSPlayLenghtArray1(j)
                        ReDim Preserve PFL_dropIn_TotalPathArray1(j)
                        ReDim Preserve PFL_dropIn_PositionArray1(j)
                        ReDim Preserve PFL_dropIn_VolumeArray1(j)
        
                        PFL_dropIn_FlagArray1(j) = dropInFlag(i)
                        PFL_dropIn_TitleArray1(j) = dropInTitle(i)
                        PFL_dropIn_MSLenghtArray1(j) = dropInMSLenght(i)
                        PFL_dropIn_MSPlayLenghtArray1(j) = dropInMSPlayLenght(i)
                        PFL_dropIn_TotalPathArray1(j) = getTotalPathBySoundPath(dropInFlag(i), dropInSoundPath(i))
                        PFL_dropIn_PositionArray1(j) = dropInSoundPosition(i) / 1000
                        PFL_dropIn_VolumeArray1(j) = SetVolume(dropInIntVolume(i))
                        
                        'If debugMode = True Then WriteLog "pos" & J & ": " & PFL_dropIn_PositionArray1(J)
                        j = j + 1
                    End If
                End If
            Next i
          
        Case 2
            PFL_dropIn_Items(2) = 0
            PFL_dropIn_SelItem(2) = 0
            Erase COND_PFL_DropIn2CanStart
            
            Erase PFL_dropIn_FlagArray2()
            Erase PFL_dropIn_TitleArray2()
            Erase PFL_dropIn_MSLenghtArray2
            Erase PFL_dropIn_MSPlayLenghtArray2
            Erase PFL_dropIn_TotalPathArray2
            Erase PFL_dropIn_PositionArray2
            Erase PFL_dropIn_VolumeArray2
            
            For i = 1 To 40
                If dropInOn(i) = 1 Then
                    If dropInOwnerTrack(i) = track Then
                        ReDim Preserve COND_PFL_DropIn2CanStart(j)
                        ReDim Preserve PFL_dropIn_FlagArray2(j)
                        ReDim Preserve PFL_dropIn_TitleArray2(j)
                        ReDim Preserve PFL_dropIn_MSLenghtArray2(j)
                        ReDim Preserve PFL_dropIn_MSPlayLenghtArray2(j)
                        ReDim Preserve PFL_dropIn_TotalPathArray2(j)
                        ReDim Preserve PFL_dropIn_PositionArray2(j)
                        ReDim Preserve PFL_dropIn_VolumeArray2(j)
        
                        PFL_dropIn_FlagArray2(j) = dropInFlag(i)
                        PFL_dropIn_TitleArray2(j) = dropInTitle(i)
                        PFL_dropIn_MSLenghtArray2(j) = dropInMSLenght(i)
                        PFL_dropIn_MSPlayLenghtArray2(j) = dropInMSPlayLenght(i)
                        PFL_dropIn_TotalPathArray2(j) = getTotalPathBySoundPath(dropInFlag(i), dropInSoundPath(i))
                        PFL_dropIn_PositionArray2(j) = dropInSoundPosition(i) / 1000
                        PFL_dropIn_VolumeArray2(j) = SetVolume(dropInIntVolume(i))
                        
                        'WriteLog "pos" & J & ": " & PFL_dropIn_PositionArray2(J)
                        j = j + 1
                    End If
                End If
            Next i
        
        Case 3
            PFL_dropIn_Items(3) = 0
            PFL_dropIn_SelItem(3) = 0
            Erase COND_PFL_DropIn3CanStart
            
            Erase PFL_dropIn_FlagArray3()
            Erase PFL_dropIn_TitleArray3()
            Erase PFL_dropIn_MSLenghtArray3
            Erase PFL_dropIn_MSPlayLenghtArray3
            Erase PFL_dropIn_TotalPathArray3
            Erase PFL_dropIn_PositionArray3
            Erase PFL_dropIn_VolumeArray3

            For i = 1 To 40
                If dropInOn(i) = 1 Then
                    If dropInOwnerTrack(i) = track Then
                        ReDim Preserve COND_PFL_DropIn3CanStart(j)
                        ReDim Preserve PFL_dropIn_FlagArray3(j)
                        ReDim Preserve PFL_dropIn_TitleArray3(j)
                        ReDim Preserve PFL_dropIn_MSLenghtArray3(j)
                        ReDim Preserve PFL_dropIn_MSPlayLenghtArray3(j)
                        ReDim Preserve PFL_dropIn_TotalPathArray3(j)
                        ReDim Preserve PFL_dropIn_PositionArray3(j)
                        ReDim Preserve PFL_dropIn_VolumeArray3(j)
        
                        PFL_dropIn_FlagArray3(j) = dropInFlag(i)
                        PFL_dropIn_TitleArray3(j) = dropInTitle(i)
                        PFL_dropIn_MSLenghtArray3(j) = dropInMSLenght(i)
                        PFL_dropIn_MSPlayLenghtArray3(j) = dropInMSPlayLenght(i)
                        PFL_dropIn_TotalPathArray3(j) = getTotalPathBySoundPath(dropInFlag(i), dropInSoundPath(i))
                        PFL_dropIn_PositionArray3(j) = dropInSoundPosition(i) / 1000
                        PFL_dropIn_VolumeArray3(j) = SetVolume(dropInIntVolume(i))
                            
                        'If debugMode = True Then WriteLog "pos" & J & ": " & PFL_dropIn_PositionArray3(J)
                        j = j + 1
                    End If
                End If
            Next i
            
    End Select
    PFL_dropIn_Items(track) = j
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setPFL_dropInData: track: " & track & " " & Err.Number & "  " & Erl)
End Sub


'************************************************************************************************************
'*** sort PFL array
'************************************************************************************************************
Public Sub SortPFLArray1_ByPosition()
On Error GoTo ErrorHandler
    
    Dim sorted As Boolean
    Dim X As Integer
    
    Dim tempFlag As String
    Dim tempTitle As String
    Dim tempMSLenght As Long
    Dim tempMSPlayLenght As Long
    Dim tempTotalPath As String
    Dim tempVolume As Integer
    Dim tempPosition As Double
    
    sorted = False
    
    Do While Not sorted
        sorted = True
        For X = 0 To UBound(PFL_dropIn_FlagArray1) - 1
            If PFL_dropIn_PositionArray1(X) > PFL_dropIn_PositionArray1(X + 1) Then
                '
                tempFlag = PFL_dropIn_FlagArray1(X + 1)
                tempTitle = PFL_dropIn_TitleArray1(X + 1)
                tempMSLenght = PFL_dropIn_MSLenghtArray1(X + 1)
                tempMSPlayLenght = PFL_dropIn_MSPlayLenghtArray1(X + 1)
                tempTotalPath = PFL_dropIn_TotalPathArray1(X + 1)
                tempVolume = PFL_dropIn_VolumeArray1(X + 1)
                tempPosition = PFL_dropIn_PositionArray1(X + 1)
                
                '
                PFL_dropIn_FlagArray1(X + 1) = PFL_dropIn_FlagArray1(X)
                PFL_dropIn_TitleArray1(X + 1) = PFL_dropIn_TitleArray1(X)
                PFL_dropIn_MSLenghtArray1(X + 1) = PFL_dropIn_MSLenghtArray1(X)
                PFL_dropIn_MSPlayLenghtArray1(X + 1) = PFL_dropIn_MSPlayLenghtArray1(X)
                PFL_dropIn_TotalPathArray1(X + 1) = PFL_dropIn_TotalPathArray1(X)
                PFL_dropIn_VolumeArray1(X + 1) = PFL_dropIn_VolumeArray1(X)
                PFL_dropIn_PositionArray1(X + 1) = PFL_dropIn_PositionArray1(X)
                
                '
                PFL_dropIn_FlagArray1(X) = tempFlag
                PFL_dropIn_TitleArray1(X) = tempTitle
                PFL_dropIn_MSLenghtArray1(X) = tempMSLenght
                PFL_dropIn_MSPlayLenghtArray1(X) = tempMSPlayLenght
                PFL_dropIn_TotalPathArray1(X) = tempTotalPath
                PFL_dropIn_VolumeArray1(X) = tempVolume
                PFL_dropIn_PositionArray1(X) = tempPosition
                sorted = False
            End If
        Next X
    Loop

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "SortPFLArray1_ByPosition: " & Err.Number & "  " & Erl)
End Sub

Public Sub SortPFLArray2_ByPosition()
On Error GoTo ErrorHandler
    
    Dim sorted As Boolean
    Dim X As Integer
    
    Dim tempFlag As String
    Dim tempTitle As String
    Dim tempMSLenght As Long
    Dim tempMSPlayLenght As Long
    Dim tempTotalPath As String
    Dim tempVolume As Integer
    Dim tempPosition As Double
    
    sorted = False
    
    Do While Not sorted
        sorted = True
        For X = 0 To UBound(PFL_dropIn_FlagArray2) - 1
            If PFL_dropIn_PositionArray2(X) > PFL_dropIn_PositionArray2(X + 1) Then
                '
                tempFlag = PFL_dropIn_FlagArray2(X + 1)
                tempTitle = PFL_dropIn_TitleArray2(X + 1)
                tempMSLenght = PFL_dropIn_MSLenghtArray2(X + 1)
                tempMSPlayLenght = PFL_dropIn_MSPlayLenghtArray2(X + 1)
                tempTotalPath = PFL_dropIn_TotalPathArray2(X + 1)
                tempVolume = PFL_dropIn_VolumeArray2(X + 1)
                tempPosition = PFL_dropIn_PositionArray2(X + 1)
                
                '
                PFL_dropIn_FlagArray2(X + 1) = PFL_dropIn_FlagArray2(X)
                PFL_dropIn_TitleArray2(X + 1) = PFL_dropIn_TitleArray2(X)
                PFL_dropIn_MSLenghtArray2(X + 1) = PFL_dropIn_MSLenghtArray2(X)
                PFL_dropIn_MSPlayLenghtArray2(X + 1) = PFL_dropIn_MSPlayLenghtArray2(X)
                PFL_dropIn_TotalPathArray2(X + 1) = PFL_dropIn_TotalPathArray2(X)
                PFL_dropIn_VolumeArray2(X + 1) = PFL_dropIn_VolumeArray2(X)
                PFL_dropIn_PositionArray2(X + 1) = PFL_dropIn_PositionArray2(X)
                
                '
                PFL_dropIn_FlagArray2(X) = tempFlag
                PFL_dropIn_TitleArray2(X) = tempTitle
                PFL_dropIn_MSLenghtArray2(X) = tempMSLenght
                PFL_dropIn_MSPlayLenghtArray2(X) = tempMSPlayLenght
                PFL_dropIn_TotalPathArray2(X) = tempTotalPath
                PFL_dropIn_VolumeArray2(X) = tempVolume
                PFL_dropIn_PositionArray2(X) = tempPosition
                sorted = False
            End If
        Next X
    Loop

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "SortPFLArray2_ByPosition: " & Err.Number & "  " & Erl)
End Sub

Public Sub SortPFLArray3_ByPosition()
On Error GoTo ErrorHandler
    
    Dim sorted As Boolean
    Dim X As Integer
    
    Dim tempFlag As String
    Dim tempTitle As String
    Dim tempMSLenght As Long
    Dim tempMSPlayLenght As Long
    Dim tempTotalPath As String
    Dim tempVolume As Integer
    Dim tempPosition As Double
    
    sorted = False
    
    Do While Not sorted
        sorted = True
        For X = 0 To UBound(PFL_dropIn_FlagArray3) - 1
            If PFL_dropIn_PositionArray3(X) > PFL_dropIn_PositionArray3(X + 1) Then
                '
                tempFlag = PFL_dropIn_FlagArray3(X + 1)
                tempTitle = PFL_dropIn_TitleArray3(X + 1)
                tempMSLenght = PFL_dropIn_MSLenghtArray3(X + 1)
                tempMSPlayLenght = PFL_dropIn_MSPlayLenghtArray3(X + 1)
                tempTotalPath = PFL_dropIn_TotalPathArray3(X + 1)
                tempVolume = PFL_dropIn_VolumeArray3(X + 1)
                tempPosition = PFL_dropIn_PositionArray3(X + 1)
                
                '
                PFL_dropIn_FlagArray3(X + 1) = PFL_dropIn_FlagArray3(X)
                PFL_dropIn_TitleArray3(X + 1) = PFL_dropIn_TitleArray3(X)
                PFL_dropIn_MSLenghtArray3(X + 1) = PFL_dropIn_MSLenghtArray3(X)
                PFL_dropIn_MSPlayLenghtArray3(X + 1) = PFL_dropIn_MSPlayLenghtArray3(X)
                PFL_dropIn_TotalPathArray3(X + 1) = PFL_dropIn_TotalPathArray3(X)
                PFL_dropIn_VolumeArray3(X + 1) = PFL_dropIn_VolumeArray3(X)
                PFL_dropIn_PositionArray3(X + 1) = PFL_dropIn_PositionArray3(X)
                
                '
                PFL_dropIn_FlagArray3(X) = tempFlag
                PFL_dropIn_TitleArray3(X) = tempTitle
                PFL_dropIn_MSLenghtArray3(X) = tempMSLenght
                PFL_dropIn_MSPlayLenghtArray3(X) = tempMSPlayLenght
                PFL_dropIn_TotalPathArray3(X) = tempTotalPath
                PFL_dropIn_VolumeArray3(X) = tempVolume
                PFL_dropIn_PositionArray3(X) = tempPosition
                sorted = False
            End If
        Next X
    Loop

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "SortPFLArray3_ByPosition: " & Err.Number & "  " & Erl)
End Sub


'******************************************************************************************
'***   ' selPosition is is clickpos in TrackerCommand_TrackerPlay and current position in tmrTracks
'***   ' prevItem = -1 means that it is called from TrackerCommand_TrackerPlay
'******************************************************************************************
Public Sub setPFL_actualDropInDouble(track As Integer, selPosition As Double, prevItem As Integer)
On Error GoTo ErrorHandler
    'Debug.Print "setPFL_actualDropInDouble"
    Dim j As Integer
    
    Select Case track
        Case 1
            For j = 0 To UBound(PFL_dropIn_FlagArray1)
                If PFL_dropIn_PositionArray1(j) >= selPosition Then
                    If j > prevItem Then
                        PFL_dropIn_SelItem(1) = j
                        COND_PFL_DropIn1CanStart(j) = True
                        Exit For
                    End If
                End If
            Next j
        Case 2
            For j = 0 To UBound(PFL_dropIn_FlagArray2)
                'Debug.Print PFL_dropIn_PositionArray2(J) & " >= " & selPosition
                If PFL_dropIn_PositionArray2(j) >= selPosition Then
                    If j > prevItem Then
                        PFL_dropIn_SelItem(2) = j
                        COND_PFL_DropIn2CanStart(j) = True
                        Exit For
                    End If
                End If
            Next j
        Case 3
            For j = 0 To UBound(PFL_dropIn_FlagArray3)
                If PFL_dropIn_PositionArray3(j) >= selPosition Then
                    If j > prevItem Then
                        PFL_dropIn_SelItem(3) = j
                        COND_PFL_DropIn3CanStart(j) = True
                        Exit For
                    End If
                End If
            Next j
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setPFL_actualDropInDouble: " & Err.Number & "  " & Erl)
End Sub

Public Sub setPFL_actualDropInLong(track As Integer, selPosition As Long, prevItem As Integer)
10    On Error GoTo ErrorHandler
          
          Dim j As Integer
          Dim dblPosition As Double
            
          If selPosition < 0 Then selPosition = 0
          DoEvents
            
21        dblPosition = selPosition / 1000
          
30        Select Case track
              Case 1
40                For j = 0 To UBound(PFL_dropIn_FlagArray1)
50                    If PFL_dropIn_PositionArray1(j) >= dblPosition Then
60                        If j > prevItem Then
70                            PFL_dropIn_SelItem(1) = j
80                            COND_PFL_DropIn1CanStart(j) = True
90                            Exit For
100                       End If
110                   End If
120               Next j
130           Case 2
                  
140               If pfl_toldani(track) < 0 Then dblPosition = dblPosition + (pfl_toldani(track) / 1000)
                  For j = 0 To UBound(PFL_dropIn_FlagArray2)
150                   If PFL_dropIn_PositionArray2(j) >= dblPosition Then
160                       If j > prevItem Then
170                           PFL_dropIn_SelItem(2) = j
180                           COND_PFL_DropIn2CanStart(j) = True
190                           Exit For
200                       End If
210                   End If
220               Next j
230           Case 3
                  If pfl_toldani(track) < 0 Then dblPosition = dblPosition + (pfl_toldani(track) / 1000)
240               For j = 0 To UBound(PFL_dropIn_FlagArray3)
250                   If PFL_dropIn_PositionArray3(j) >= dblPosition Then
260                       If j > prevItem Then
270                           PFL_dropIn_SelItem(3) = j
280                           COND_PFL_DropIn3CanStart(j) = True
290                           Exit For
300                       End If
310                   End If
320               Next j
330       End Select
          
340   Exit Sub
ErrorHandler:
350       Call ErrorLogWrite("PLAYER-ERR", "setPFL_actualDropInLong: " & Err.Description & "  " & Erl & " track " & track & " pos: " & selPosition)
End Sub

Public Sub setPFL_immediateDropIn()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim selPosition As Long
    Dim coeffTrackLengthDiv As Double
    
    coeffTrackLengthDiv = trackLengthDiv / 1000
    
    With frm42FadeEditor
        selPosition = .asxCursor.Left - .fraMain.Left
        
        For i = 1 To 40
            If IsControlInArray(.fraDropIn, i) = True Then
                If selPosition > .fraDropIn(i).Left Then
                    If selPosition < .fraDropIn(i).Left + .fraDropIn(i).Width Then
                        ReDim Preserve PFL_Immediate_DropInHandle(PFL_immediate_dropIn_Items)
                        ReDim Preserve PFL_immediate_dropIn_TitleArray(PFL_immediate_dropIn_Items)
                        ReDim Preserve PFL_immediate_dropIn_TotalPathArray(PFL_immediate_dropIn_Items)
                        ReDim Preserve PFL_immediate_dropIn_VolumeArray(PFL_immediate_dropIn_Items)
                        ReDim Preserve PFL_immediate_dropIn_StartCueArray(PFL_immediate_dropIn_Items)
                        
                        PFL_immediate_dropIn_TitleArray(PFL_immediate_dropIn_Items) = dropInTitle(i)
                        PFL_immediate_dropIn_TotalPathArray(PFL_immediate_dropIn_Items) = getTotalPathBySoundPath(dropInFlag(i), dropInSoundPath(i))
                        PFL_immediate_dropIn_VolumeArray(PFL_immediate_dropIn_Items) = SetVolume(dropInIntVolume(i))
                        PFL_immediate_dropIn_StartCueArray(PFL_immediate_dropIn_Items) = (selPosition - .fraDropIn(i).Left) * coeffTrackLengthDiv
                        
                        PFL_immediate_dropIn_Items = PFL_immediate_dropIn_Items + 1
                    End If
                End If
            End If
        Next i
    End With
    
'                          If dblPosition >= PFL_dropIn_PositionArray1(J) Then
'                          If dblPosition < (PFL_dropIn_PositionArray1(J) + PFL_dropIn_MSLenghtArray1(J) / 1000) Then
'                                ReDim Preserve PFL_Immediate_DropInHandle(PFL_immediate_dropIn_Items)
'                                ReDim Preserve PFL_immediate_dropIn_TitleArray(PFL_immediate_dropIn_Items)
'                                ReDim Preserve PFL_immediate_dropIn_TotalPathArray(PFL_immediate_dropIn_Items)
'                                ReDim Preserve PFL_immediate_dropIn_VolumeArray(PFL_immediate_dropIn_Items)
'                                ReDim Preserve PFL_immediate_dropIn_StartCueArray(PFL_immediate_dropIn_Items)
'
'                                PFL_immediate_dropIn_TitleArray(PFL_immediate_dropIn_Items) = PFL_dropIn_TitleArray1(J)
'                                PFL_immediate_dropIn_TotalPathArray(PFL_immediate_dropIn_Items) = PFL_dropIn_TotalPathArray1(J)
'                                PFL_immediate_dropIn_VolumeArray(PFL_immediate_dropIn_Items) = PFL_dropIn_VolumeArray1(J)
'                                PFL_immediate_dropIn_StartCueArray(PFL_immediate_dropIn_Items) = dblPosition - PFL_dropIn_PositionArray1(J)
'
'                                PFL_immediate_dropIn_Items = PFL_immediate_dropIn_Items + 1
'                          End If
'                      End If
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setPFL_immediateDropIn: " & Err.Description & "  " & Erl)
End Sub
