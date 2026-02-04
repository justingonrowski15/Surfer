Attribute VB_Name = "modFadeEditor_Common_Underlay"
Option Explicit

Public Function createPFL_UnderlayCommand(track As Integer) As String
On Error GoTo ErrorHandler
    
    Dim underlayCommand As String
    Dim I As Integer
    
    underlayCommand = underlayCommand & pfl_underlayStart(track) & "~"
    underlayCommand = underlayCommand & pfl_underlayFadeIn(track) & "~"
    underlayCommand = underlayCommand & pfl_underlayEnd(track) & "~"
    underlayCommand = underlayCommand & pfl_underlayFadeOut(track)
    
    If Len(underlayCommand) > 0 Then createPFL_UnderlayCommand = "***UNDERLAY***" & underlayCommand
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "createPFL_UnderlayCommand: " & Err.Description & "  " & Erl)
End Function

Public Sub setPFL_UnderlayCommand(track As Integer)
On Error GoTo ErrorHandler
          
    Dim underlayData As String
    Dim underlayArray() As String
    
    underlayData = Replace$(pfl_underlayData(track), "***UNDERLAY***", "")
    underlayArray = Split(underlayData, "~")
    
    If Len(underlayData) = 0 Or (Not underlayArray) = True Then
        pfl_underlayStart(track) = 0 'PFL_CLX_BegLength(track)
        pfl_underlayFadeIn(track) = 0
        pfl_underlayEnd(track) = 0
        pfl_underlayFadeOut(track) = 0
    Else
        pfl_underlayStart(track) = underlayArray(0)
        pfl_underlayFadeIn(track) = underlayArray(1)
        pfl_underlayEnd(track) = underlayArray(2)
        pfl_underlayFadeOut(track) = underlayArray(3)
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setPFL_UnderlayCommand: " & Err.Description & "  " & Erl)
End Sub

Public Sub setTrack_UnderlayArray(track As Integer)
On Error GoTo ErrorHandler
          
    Dim underlayData As String
    Dim underlayArray() As String
    
    underlayData = Replace$(TRACK_Underlay_CommandData(track), "***UNDERLAY***", "")
    underlayArray = Split(underlayData, "~")
    
    If Len(underlayData) = 0 Or (Not underlayArray) = True Then
        TRACK_action_UnderlayStart(track) = CLX_BegLength(track)
        TRACK_action_UnderlayFadeIn(track) = 0
        TRACK_action_UnderlayEnd(track) = TRACK_action_Length(track) - CLX_EndLength(track)
        TRACK_action_UnderlayFadeOut(track) = 0
    Else
        TRACK_action_UnderlayStart(track) = CLX_BegLength(track) + underlayArray(0)
        TRACK_action_UnderlayFadeIn(track) = underlayArray(1)
        TRACK_action_UnderlayEnd(track) = TRACK_action_Length(track) - CLX_EndLength(track) - underlayArray(2)
        TRACK_action_UnderlayFadeOut(track) = underlayArray(3)
    End If
    
    ' correct them
    If TRACK_action_UnderlayStart(track) < 0 Then TRACK_action_UnderlayStart(track) = 0
    If TRACK_action_UnderlayFadeIn(track) < 0 Then TRACK_action_UnderlayFadeIn(track) = 0
    If TRACK_action_UnderlayEnd(track) < 0 Then TRACK_action_UnderlayEnd(track) = 0
    If TRACK_action_UnderlayFadeOut(track) < 0 Then TRACK_action_UnderlayFadeOut(track) = 0
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setTrack_UnderlayArray: " & Err.Description & "  " & Erl)
End Sub

