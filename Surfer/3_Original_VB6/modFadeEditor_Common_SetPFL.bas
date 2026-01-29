Attribute VB_Name = "modFadeEditor_Common_SetPFL"
Option Explicit

Public t_trackLeft(1 To 3) As Long
Public t_trackWidth(1 To 3) As Long

' added 20100311 send mirror command only if tracks changed in fadeeditor
Public tracksChanged As Boolean

Public trackerOn As Boolean

' playlist sound row
Public selSoundRow_First As Integer
Public selSoundRow(1 To 3) As Integer

'************************************************************************************
'*** transfered values
'************************************************************************************
Public pfl_Acts(1 To 3) As Integer

' values to transfer
Public pfl_UNIQID(1 To 3) As String '  added 20110912

Public pfl_flag(1 To 3) As String
Public pfl_mustPlay(1 To 3) As Integer      ' added 20110421 for check deleting must play items
Public pfl_playTitle(1 To 3) As String
Public pfl_playFile(1 To 3) As String

Public pfl_startCue(1 To 3) As Long
Public pfl_newStartCue(1 To 3) As Long
Public pfl_intro(1 To 3) As Long
Public pfl_selStart(1 To 3) As Long
Public pfl_selEnd(1 To 3) As Long
Public pfl_fadeIn(1 To 3) As Long
Public pfl_nextCue(1 To 3) As Long
Public pfl_fadeOutCue(1 To 3) As Long
Public pfl_fadeOut(1 To 3) As Long
Public pfl_length(1 To 3) As Long
Public pfl_playLength(1 To 3) As Long
Public pfl_totalLength(1 To 3) As Long
Public pfl_endCue(1 To 3) As Long

Public pfl_loopStart(1 To 3) As Long
Public pfl_loopEnd(1 To 3) As Long
Public pfl_loopEnabled(1 To 3) As Integer
Public pfl_loopDuration(1 To 3) As Long
Public pfl_loopClicked(1 To 3) As Integer

Public pfl_isTeaser(1 To 3) As Integer

Public pfl_Volume(1 To 3) As Integer   ' translated volume
Public pfl_intVolume(1 To 3) As Integer  'real volume

Public pfl_playStartTime(1 To 3) As String

Public pfl_selSongID(1 To 3) As Long ' used in setLoopsBack for editor

' tracker set mode
Public pfl_modeStart(3) As String
Public pfl_modeEnd(3) As String

Public pfl_setEnd(3) As Integer
Public pfl_setStart(3) As Integer



'clx
Public pfl_isCLX(3) As Integer
Public pfl_clxGroup(1 To 3) As Long         ' added 20110119 for check deleting commercials

Public pfl_clxCompData(1 To 3) As String
Public pfl_clxItemsData(1 To 3) As String

Public pfl_CLXIntVolume(1 To 3) As Integer
Public pfl_CLXVolume(1 To 3) As Integer

Public pfl_underlayIntVolume(1 To 3) As Integer
Public pfl_underlayVolume(1 To 3) As Integer

Public pfl_underlayData(1 To 3) As String

' slide
Public pfl_slideDataX(1 To 3) As String
Public pfl_slideDataY(1 To 3) As String


' dropin
Public pfl_dropInOn(1 To 3) As Integer
Public pfl_dropInData(1 To 3) As String

'*******************************************************************
'*** created runtime
'*******************************************************************
Public pfl_isLooped(1 To 3) As Boolean   ' added 90327 enabling dinamic set of loop values on Play PFL

Public pfl_loopedArea(1 To 3) As Long
Public pfl_loopRest(1 To 3) As Long
Public pfl_toldani(1 To 3) As Long
Public pfl_loopTotalCycles(1 To 3) As Long
Public pfl_loopCycles(1 To 3) As Long


Public pfl_dropInLoopMSLength(1 To 3) As Long

Public pfl_slidePoint1_X() As Long
Public pfl_slidePoint2_X() As Long
Public pfl_slidePoint3_X() As Long

Public pfl_slidePoint1_Y() As Single
Public pfl_slidePoint2_Y() As Single
Public pfl_slidePoint3_Y() As Single

Public pfl_underlayStart(1 To 3) As Long
Public pfl_underlayFadeIn(1 To 3) As Long
Public pfl_underlayEnd(1 To 3) As Long
Public pfl_underlayFadeOut(1 To 3) As Long

Public Function getVolumeInPosition(calledFrom As Integer, slideCommandX As String, slideCommandY As String, selPosition As Long) As Integer
On Error GoTo ErrorHandler
    
    Dim slideArrayX() As String
    Dim slideArrayY() As String
    Dim i As Integer
    Dim positionIndex As Integer
    
    If InStr(1, slideCommandX, "***SLIDE_X***") = 0 Then Exit Function
    
    slideArrayX = Split(Replace$(slideCommandX, "***SLIDE_X***", ""), "~")
    slideArrayY = Split(Replace$(slideCommandY, "***SLIDE_Y***", ""), "~")
     
    positionIndex = -1
    
    'WriteLog "calledFrom: " & calledFrom & " " & selPosition
    
    If (Not slideArrayX) = True Then
    
    Else
        For i = 0 To UBound(slideArrayX)
            
            If i < UBound(slideArrayX) Then
                'If calledFrom = 2 Then WriteLog "" & i & " " & selPosition & " >= " & slideArrayX(i) & " " & selPosition & " <= " & slideArrayX(i + 1)
                If selPosition >= slideArrayX(i) And selPosition <= slideArrayX(i + 1) Then
                    positionIndex = i
                    'If calledFrom = 2 Then WriteLog "found: " & i
                    Exit For
                End If
            Else
            
            End If
        Next i
    End If
    
    If positionIndex > -1 Then
        getVolumeInPosition = slideArrayY(positionIndex)
        'WriteLog "calledFrom: " & calledFrom & " getVolumeInPosition: " & getVolumeInPosition
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "getVolumeInPosition: " & Err.Description & "  " & Erl)
End Function



