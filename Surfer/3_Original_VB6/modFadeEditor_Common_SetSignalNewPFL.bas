Attribute VB_Name = "modFadeEditor_Common_SetSignalNewPFL"
Option Explicit

Public Sub setPFL_dropInData_inSingleTrack(track As Integer)
On Error GoTo ErrorHandler
    
    
    Dim dropInData As String
    Dim dropInLineArray() As String   ' few dropins
    Dim dropInArray() As String ' single dropin
    Dim D As Byte ' index of few dropins
    Dim I As Byte ' index of 40 dropins
    Dim J As Byte ' index in one track
    
    
    
    Erase PFL_dropIn_FlagArray1()
    Erase PFL_dropIn_FlagArray2()
    Erase PFL_dropIn_FlagArray3()
    
    Erase PFL_dropIn_TitleArray1()
    Erase PFL_dropIn_TitleArray2()
    Erase PFL_dropIn_TitleArray3()
    
    Erase PFL_dropIn_MSLenghtArray1
    Erase PFL_dropIn_MSLenghtArray2
    Erase PFL_dropIn_MSLenghtArray3
    
    Erase PFL_dropIn_MSPlayLenghtArray1
    Erase PFL_dropIn_MSPlayLenghtArray2
    Erase PFL_dropIn_MSPlayLenghtArray3
    
    Erase PFL_dropIn_TotalPathArray1
    Erase PFL_dropIn_TotalPathArray2
    Erase PFL_dropIn_TotalPathArray3
    
    Erase PFL_dropIn_PositionArray1
    Erase PFL_dropIn_PositionArray2
    Erase PFL_dropIn_PositionArray3
    
    Erase PFL_dropIn_VolumeArray1
    Erase PFL_dropIn_VolumeArray2
    Erase PFL_dropIn_VolumeArray3

    
    ' first index in 40 is 1
    I = 1
    
    ' first index in one track is 0
    J = 0
    
    
        dropInData = Replace$(pfl_dropInData(track), "***DROPIN***", "")
        dropInLineArray = Split(dropInData, "_|_")
        
        If (Not dropInLineArray = True) Then
        
        Else
            For D = 0 To UBound(dropInLineArray)
                dropInArray = Split(dropInLineArray(I), "~")
                If (Not dropInArray = True) Then
                
                Else
                    dropInOn(I) = 1
                    dropInFlag(I) = dropInArray(0)
                    dropInTitle(I) = dropInArray(1)
                    dropInMSLenght(I) = dropInArray(2)
                    dropInMSPlayLenght(I) = dropInArray(3)
                    dropInSoundPath(I) = dropInArray(4)
                    dropInOwnerTrack(I) = dropInArray(track)
                    dropInPosition(I) = dropInArray(5)
                    dropInVolume(I) = dropInArray(6)
                    
                    Select Case track
                        Case 1
                            ReDim Preserve PFL_dropIn_FlagArray1(J)
                            ReDim Preserve PFL_dropIn_TitleArray1(J)
                            ReDim Preserve PFL_dropIn_MSLenghtArray1(J)
                            ReDim Preserve PFL_dropIn_MSPlayLenghtArray1(J)
                            ReDim Preserve PFL_dropIn_TotalPathArray1(J)
                            ReDim Preserve PFL_dropIn_PositionArray1(J)
                            ReDim Preserve PFL_dropIn_VolumeArray1(J)
                            
                            PFL_dropIn_FlagArray1(J) = dropInArray(0)
                            PFL_dropIn_TitleArray1(J) = dropInArray(1)
                            PFL_dropIn_MSLenghtArray1(J) = dropInArray(2)
                            PFL_dropIn_MSPlayLenghtArray1(J) = dropInArray(3)
                            PFL_dropIn_TotalPathArray1(J) = getTotalPathBySoundPath(dropInArray(0), dropInArray(4))
                            PFL_dropIn_PositionArray1(J) = dropInArray(5)
                            PFL_dropIn_VolumeArray1(J) = dropInArray(6)
                        Case 2
                            ReDim Preserve PFL_dropIn_FlagArray2(J)
                            ReDim Preserve PFL_dropIn_TitleArray2(J)
                            ReDim Preserve PFL_dropIn_MSLenghtArray2(J)
                            ReDim Preserve PFL_dropIn_MSPlayLenghtArray2(J)
                            ReDim Preserve PFL_dropIn_TotalPathArray2(J)
                            ReDim Preserve PFL_dropIn_PositionArray2(J)
                            ReDim Preserve PFL_dropIn_VolumeArray2(J)
                            
                            PFL_dropIn_FlagArray2(J) = dropInArray(0)
                            PFL_dropIn_TitleArray2(J) = dropInArray(1)
                            PFL_dropIn_MSLenghtArray2(J) = dropInArray(2)
                            PFL_dropIn_MSPlayLenghtArray2(J) = dropInArray(3)
                            PFL_dropIn_TotalPathArray2(J) = getTotalPathBySoundPath(dropInArray(0), dropInArray(4))
                            PFL_dropIn_PositionArray2(J) = dropInArray(5)
                            PFL_dropIn_VolumeArray2(J) = dropInArray(6)
                        Case 3
                            ReDim Preserve PFL_dropIn_FlagArray3(J)
                            ReDim Preserve PFL_dropIn_TitleArray3(J)
                            ReDim Preserve PFL_dropIn_MSLenghtArray3(J)
                            ReDim Preserve PFL_dropIn_MSPlayLenghtArray3(J)
                            ReDim Preserve PFL_dropIn_TotalPathArray3(J)
                            ReDim Preserve PFL_dropIn_PositionArray3(J)
                            ReDim Preserve PFL_dropIn_VolumeArray3(J)
                            
                            PFL_dropIn_FlagArray3(J) = dropInArray(0)
                            PFL_dropIn_TitleArray3(J) = dropInArray(1)
                            PFL_dropIn_MSLenghtArray3(J) = dropInArray(2)
                            PFL_dropIn_MSPlayLenghtArray3(J) = dropInArray(3)
                            PFL_dropIn_TotalPathArray3(J) = getTotalPathBySoundPath(dropInArray(0), dropInArray(4))
                            PFL_dropIn_PositionArray3(J) = dropInArray(5)
                            PFL_dropIn_VolumeArray3(J) = dropInArray(6)
                    End Select
                    
                    
                    I = I + 1
                    J = J + 1
                End If
            Next I
        End If
    Next I

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "setPFL_dropInData: " & Err.Number & "  " & Erl)
End Sub

Public Sub erase_dropInArray_40()
On Error GoTo ErrorHandler
    
    Erase dropInOn
    Erase dropInFlag
    Erase dropInTitle
    Erase dropInMSLenght
    Erase dropInMSPlayLenght
    Erase dropInSoundPath
    Erase dropInOwnerTrack
    Erase dropInPosition
    Erase dropInVolume
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "erase_dropInData_40: " & Err.Number & "  " & Erl)
End Sub

