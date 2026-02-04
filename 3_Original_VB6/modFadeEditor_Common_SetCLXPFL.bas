Attribute VB_Name = "modFadeEditor_Common_SetCLXPFL"
Option Explicit





Public Sub setPFL_CLXposition(track As Integer, position As Long)
On Error GoTo ErrorHandler

    Dim t As Integer
    Dim tempPosition As Long
    Dim tempItem As Integer
   
    ' reset
    PFL_CLX(track) = ""
    PFL_CLX_position(track) = 0
    PFL_CLX_SelItem(track) = 0
   
    ' beginning
    If PFL_CLX_BegLength(track) > 0 Then
        tempPosition = PFL_CLX_BegLength(track)
        
        If position < PFL_CLX_BegLength(track) Then
            PFL_CLX_position(track) = position
            PFL_CLX(track) = "BEG"
            Exit Sub
        End If
    End If
    
    ' items
    If PFL_CLXItems(track) > 0 Then
        
        Select Case track
            Case 1
                For t = 0 To UBound(PFL_CLXlengthArray1)
                    tempPosition = tempPosition + PFL_CLXlengthArray1(t)
                    
                    If position >= tempPosition Then '
                        tempItem = tempItem + 1
                    Else
                        PFL_CLX(track) = t
                        PFL_CLX_position(track) = PFL_CLXlengthArray1(t) - (tempPosition - position)
                        PFL_CLX_SelItem(track) = t
                        Exit Sub
                    End If
                Next t
            Case 2
                For t = 0 To UBound(PFL_CLXlengthArray2)
                    tempPosition = tempPosition + PFL_CLXlengthArray2(t)
                    
                    If position >= tempPosition Then '
                        tempItem = tempItem + 1
                    Else
                        PFL_CLX(track) = t
                        PFL_CLX_position(track) = PFL_CLXlengthArray2(t) - (tempPosition - position)
                        PFL_CLX_SelItem(track) = t
                        Exit Sub
                    End If
                Next t
            Case 3
                For t = 0 To UBound(PFL_CLXlengthArray3)
                    tempPosition = tempPosition + PFL_CLXlengthArray3(t)
                    
                    If position >= tempPosition Then
                        tempItem = tempItem + 1
                    Else
                        PFL_CLX(track) = t
                        PFL_CLX_position(track) = PFL_CLXlengthArray3(t) - (tempPosition - position)
                        PFL_CLX_SelItem(track) = t
                        Exit Sub
                    End If
                Next t
                'd.Print PFL_CLX(track) & "  " & PFL_CLX_position(track)
        End Select
    End If
    
    ' ending
    If PFL_CLX_EndLength(track) > 0 Then
        tempPosition = tempPosition + PFL_CLX_EndLength(track)
        
        If position < tempPosition Then
            PFL_CLX_position(track) = PFL_CLX_EndLength(track) - (tempPosition - position)
            PFL_CLX(track) = "END"
            Exit Sub
        End If
    End If

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "setPFL_CLXposition: " & Err.Number)
End Sub

Public Sub setPFL_UnderlayPosition(track As Integer, position As Long)
On Error GoTo ErrorHandler
    
    Dim underlayLength As Long
    Dim startPos As Long ' represents PFL_CLX_BegLength(track) + pfl_underlayStart(track)
    Dim endPos As Long ' represents pfl_length(track) - PFL_CLX_EndLength(track) - pfl_underlayStart(track)
    Dim where As String
    
    underlayLength = PFL_CLX_UndLength(track)
    
    ' start position of underlay
    If position < underlayLength Then
        PFL_CLX_Underlay_position(track) = position
    ElseIf position > underlayLength Then
        PFL_CLX_Underlay_position(track) = position Mod underlayLength
    Else
        ' equals :)
        PFL_CLX_Underlay_position(track) = 0
    End If
    
    startPos = PFL_CLX_BegLength(track) + pfl_underlayStart(track)
    endPos = (frm42FadeEditor.fraTrack(track).Width * trackLengthDiv) - PFL_CLX_EndLength(track) - pfl_underlayEnd(track)
    
    ' volume and slide of underlay
    If position < startPos Then
        where = "before fadein"
        
        PFL_action_Underlay_Start_Volume(track) = 0
        PFL_action_Underlay_Start_SlideVolumeTo(track) = 0
        PFL_action_Underlay_Start_SlideLength(track) = 0
        
        COND_PFLCLXUnderlayCanFadeIn(track) = True
        COND_PFLCLXUnderlayCanFadeOut(track) = True
    ElseIf position >= startPos And position < (startPos + pfl_underlayFadeIn(track)) Then
        where = "in fadein"
        'pfl_underlayVolume(track): X = (B-A):(pos-A)       ' B-A=pfl_underlayFadeIn(track), pos-A = position -(PFL_CLX_BegLength(track)+pfl_underlayStart(track))
        'pfl_underlayVolume(track): X = pfl_underlayFadeIn(track) : position -(PFL_CLX_BegLength(track)+pfl_underlayStart(track))
        PFL_action_Underlay_Start_Volume(track) = (pfl_underlayVolume(track) * (position - (PFL_CLX_BegLength(track) + pfl_underlayStart(track)))) / pfl_underlayFadeIn(track)
        PFL_action_Underlay_Start_SlideVolumeTo(track) = pfl_underlayVolume(track)
        PFL_action_Underlay_Start_SlideLength(track) = (PFL_CLX_BegLength(track) + pfl_underlayStart(track) + pfl_underlayFadeIn(track)) - position
        
        COND_PFLCLXUnderlayCanFadeIn(track) = False
        COND_PFLCLXUnderlayCanFadeOut(track) = True
    ElseIf position >= (pfl_underlayStart(track) + pfl_underlayFadeIn(track)) And position < endPos Then
        where = "between"
        
        PFL_action_Underlay_Start_Volume(track) = pfl_underlayVolume(track)
        PFL_action_Underlay_Start_SlideVolumeTo(track) = 0
        PFL_action_Underlay_Start_SlideLength(track) = 0
        
        COND_PFLCLXUnderlayCanFadeIn(track) = False
        COND_PFLCLXUnderlayCanFadeOut(track) = True
    ElseIf position >= endPos And position < endPos + pfl_underlayFadeOut(track) Then
        where = "in fadeout"
        'pfl_underlayVolume(track): X = (B-A):(pos-A)
        'pfl_underlayVolume(track): X = pfl_underlayFadeout(track) : position - endPos
        PFL_action_Underlay_Start_Volume(track) = (pfl_underlayVolume(track) * (position - endPos)) / pfl_underlayFadeOut(track)
        PFL_action_Underlay_Start_Volume(track) = pfl_underlayVolume(track) - PFL_action_Underlay_Start_Volume(track) ' correct it with it's inverse
        PFL_action_Underlay_Start_SlideVolumeTo(track) = 0
        PFL_action_Underlay_Start_SlideLength(track) = (endPos + pfl_underlayFadeOut(track)) - position
        
        COND_PFLCLXUnderlayCanFadeIn(track) = False
        COND_PFLCLXUnderlayCanFadeOut(track) = False
    Else
        
        where = "after fadeout"
        PFL_action_Underlay_Start_Volume(track) = 0
        PFL_action_Underlay_Start_SlideVolumeTo(track) = 0
        PFL_action_Underlay_Start_SlideLength(track) = 0
        
        COND_PFLCLXUnderlayCanFadeIn(track) = False
        COND_PFLCLXUnderlayCanFadeOut(track) = False
    End If
    'WriteLog "--- track ---" & track
    'WriteLog where
    'WriteLog "from " & PFL_action_Underlay_Start_Volume(track) & " to " & PFL_action_Underlay_Start_SlideVolumeTo(track) & " during " & PFL_action_Underlay_Start_SlideLength(track)
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "setPFL_UnderlayPosition: " & Err.Number)
End Sub


Public Function setPFL_CLXplayedHandle(track As Integer) As Long
On Error GoTo ErrorHandler
    
    Select Case track
        Case 1
            If IsNumeric(PFL_CLX(1)) Then
                setPFL_CLXplayedHandle = PFLclx1ItemHandle(checkNumeric(PFL_CLX(1)))
            Else
                Select Case PFL_CLX(1)
                    Case "BEG"
                        setPFL_CLXplayedHandle = PFL_ClxBegHandle(1)
                    Case "END"
                        setPFL_CLXplayedHandle = PFL_ClxEndHandle(1)
                    Case "UND"
                        setPFL_CLXplayedHandle = PFL_ClxUndHandle(1)
                End Select
            End If
        Case 2
            If IsNumeric(PFL_CLX(2)) Then
                setPFL_CLXplayedHandle = PFLclx2ItemHandle(checkNumeric(PFL_CLX(2)))
            Else
                Select Case PFL_CLX(2)
                    Case "BEG"
                        setPFL_CLXplayedHandle = PFL_ClxBegHandle(2)
                    Case "END"
                        setPFL_CLXplayedHandle = PFL_ClxEndHandle(2)
                    Case "UND"
                        setPFL_CLXplayedHandle = PFL_ClxUndHandle(2)
                End Select
            End If
        Case 3
            If IsNumeric(PFL_CLX(3)) Then
                setPFL_CLXplayedHandle = PFLclx3ItemHandle(checkNumeric(PFL_CLX(3)))
            Else
                Select Case PFL_CLX(3)
                    Case "BEG"
                        setPFL_CLXplayedHandle = PFL_ClxBegHandle(3)
                    Case "END"
                        setPFL_CLXplayedHandle = PFL_ClxEndHandle(3)
                    Case "UND"
                        setPFL_CLXplayedHandle = PFL_ClxUndHandle(3)
                End Select
            End If
    End Select

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPFL_CLXplayedHandle: " & Err.Number)
End Function

Public Sub setPFL_CLXcompData(track As Integer)
On Error GoTo ErrorHandler

    Dim beginArray()
    Dim underArray()
    Dim endArray()
    
    Dim thisClxCompData As String, clxData As String
    Dim clxBegPattern As String, clxUndPattern As String, clxEndPattern As String
    
    Dim beginningID As Long, underlayID As Long, endingID As Long
    Dim beginLength As Long, underlayLength As Long, endingLength As Long
    
    Dim beginFile As String
    Dim underlayFile As String
    Dim endingFile As String
  
      ' compilation stuffs, topRow
      thisClxCompData = pfl_clxCompData(track) ' by track: .flxPlayFlex.TextMatrix(selRow, 36)
    
  
      clxBegPattern = "\b_CLXBEG_.*?\b_CLXUND_"
      clxUndPattern = "\b_CLXUND_.*?\b_CLXEND_"
      clxEndPattern = "\b_CLXEND_.*?\b_E_"
  
      ' regular expression search from modRobi
      beginArray = FindRegExp(clxBegPattern, thisClxCompData, "_CLXBEG_", "_CLXUND_")
      underArray = FindRegExp(clxUndPattern, thisClxCompData, "_CLXUND_", "_CLXEND_")
      endArray = FindRegExp(clxEndPattern, thisClxCompData, "_CLXEND_", "_E_")
    
    If IsNumeric(beginArray(0)) = False Or IsNumeric(underArray(0)) = False Or IsNumeric(endArray(0)) = False Then
       Call ErrorLogWrite("CATCH-ERR", "PFL CLX DATA: Missing one of ID in compData: " & "BEG (" & beginArray(0) & ") UND (" & underArray(0) & ") END (" & endArray(0) & ") in " & pfl_playStartTime(track) & "  " & pfl_playTitle(track))
       Exit Sub
    End If
    
      beginningID = CLng(beginArray(0))
      underlayID = CLng(underArray(0))
      endingID = CLng(endArray(0))

      If beginningID > 0 Then
          PFL_CLX_BegID(track) = beginningID
          beginFile = GetTotalPath("S", beginningID)
          If sFileExist(beginFile) = True Then
              beginLength = GetSoundMSLength(beginFile)
              If beginLength <= 0 Then
                    beginLength = GetSoundMSLength(beginFile)
                    WriteLog "retrieve length 2nd time beginning of track " & track
              End If
          Else
              beginLength = -1
          End If
      End If

      If underlayID > 0 Then
          PFL_CLX_UndID(track) = underlayID
          underlayFile = GetTotalPath("S", underlayID)
          If sFileExist(underlayFile) = True Then
              underlayLength = GetSoundMSLength(underlayFile)
              If underlayLength <= 0 Then
                    underlayLength = GetSoundMSLength(underlayFile)
                    WriteLog "retrieve length 2nd time underlay of track " & track
              End If
          Else
              underlayLength = -1
          End If
      End If

      If endingID > 0 Then
          PFL_CLX_EndID(track) = endingID
          endingFile = GetTotalPath("S", endingID)
          If sFileExist(endingFile) = True Then
              endingLength = GetSoundMSLength(endingFile)
              If endingLength <= 0 Then
                    endingLength = GetSoundMSLength(endingFile)
                    WriteLog "retrieve length 2nd time ending of track " & track
              End If
          Else
              endingLength = -1
          End If
      End If

      PFL_CLX_BegLength(track) = beginLength
      PFL_CLX_UndLength(track) = underlayLength
      PFL_CLX_EndLength(track) = endingLength

    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("PLAYER-ERR", "setPFL_CLXcompData: " & Err.Number & "  " & Erl)
End Sub

Public Function PFL_CLX_ItemsData(track As Integer) As Long
10    On Error GoTo ErrorHandler

          Dim clxData As String
          Dim flagPattern As String
          Dim titlePattern As String
          Dim pathPattern As String
          Dim lengthPattern As String
          Dim idPattern As String
          Dim trackLength As Long
           
20          clxData = pfl_clxItemsData(track)

30          If clxData = "No" Then
40              PFL_CLXItems(track) = 0
50          Else
                Dim i As Integer
                Dim j As Integer
                Dim K As Integer
                Dim length As Long
                
                ' F - flag, T - title, L - length, I - id
60              flagPattern = "\b_F_.*?\b_T_"
70              titlePattern = "\b_T_.*?\b_L_"
80              lengthPattern = "\b_L_.*?\b_I_"
90              idPattern = "\b_I_.*?\b_P_"
100             pathPattern = "\b_P_.*?\b_E_"
          
110             Select Case track
                    Case 1
120                     PFL_CLXflagArray1 = FindRegExp(flagPattern, clxData, "_F_", "_T_")
130                     PFL_CLXtitleArray1 = FindRegExp(titlePattern, clxData, "_T_", "_L_")
140                     PFL_CLXpathArray1 = FindRegExp(pathPattern, clxData, "_P_", "_E_")
150                     PFL_CLXlengthArray1 = FindRegExp(lengthPattern, clxData, "_L_", "_I_")
                  
160                     PFL_CLXItems(track) = UBound(PFL_CLXlengthArray1) + 1
                  
                        ' set clx handle array
170                     ReDim Preserve PFLclx1ItemHandle(PFL_CLXItems(1) - 1)
                        ' set starttime of individual clx items
180                     ReDim Preserve PFL_CLXStartTimeArray1(PFL_CLXItems(1) - 1)
                                      
190                     length = PFL_CLX_BegLength(1) ' - defNextCLXInTime
          
200                     For i = 0 To PFL_CLXItems(track) - 1
210                         PFL_CLXStartTimeArray1(i) = length
220                         length = length + PFL_CLXlengthArray1(i) - defNextCLXInTime
230                     Next i
                        
240                     trackLength = length + PFL_CLX_EndLength(1)
250                 Case 2
260                   PFL_CLXflagArray2 = FindRegExp(flagPattern, clxData, "_F_", "_T_")
270                     PFL_CLXtitleArray2 = FindRegExp(titlePattern, clxData, "_T_", "_L_")
280                     PFL_CLXpathArray2 = FindRegExp(pathPattern, clxData, "_P_", "_E_")
290                     PFL_CLXlengthArray2 = FindRegExp(lengthPattern, clxData, "_L_", "_I_")
                  
300                     PFL_CLXItems(track) = UBound(PFL_CLXlengthArray2) + 1
                  
                        ' set clx handle array
310                     ReDim Preserve PFLclx2ItemHandle(PFL_CLXItems(2) - 1)
                        ' set starttime of individual clx items
320                     ReDim Preserve PFL_CLXStartTimeArray2(PFL_CLXItems(2) - 1)
330                     length = PFL_CLX_BegLength(2) ' - defNextCLXInTime

340                     For j = 0 To PFL_CLXItems(track) - 1
350                         PFL_CLXStartTimeArray2(j) = length
360                         length = length + PFL_CLXlengthArray2(j) - defNextCLXInTime
370                     Next j
                        
380                     trackLength = length + PFL_CLX_EndLength(2)
390                 Case 3
400                     PFL_CLXflagArray3 = FindRegExp(flagPattern, clxData, "_F_", "_T_")
410                     PFL_CLXtitleArray3 = FindRegExp(titlePattern, clxData, "_T_", "_L_")
420                     PFL_CLXpathArray3 = FindRegExp(pathPattern, clxData, "_P_", "_E_")
430                     PFL_CLXlengthArray3 = FindRegExp(lengthPattern, clxData, "_L_", "_I_")
                  
440                     PFL_CLXItems(track) = UBound(PFL_CLXlengthArray3) + 1
                  
                        ' set clx handle array
450                     ReDim Preserve PFLclx3ItemHandle(PFL_CLXItems(3) - 1)
                        ' set starttime of individual clx items
460                     ReDim Preserve PFL_CLXStartTimeArray3(PFL_CLXItems(3) - 1)
470                     length = PFL_CLX_BegLength(3) ' - defNextCLXInTime
          
480                     For K = 0 To PFL_CLXItems(track) - 1
490                         PFL_CLXStartTimeArray3(K) = length
500                         length = length + PFL_CLXlengthArray3(K) - defNextCLXInTime
510                     Next K
                        
520                     trackLength = length + PFL_CLX_EndLength(3)
530             End Select
540         End If
            
550         PFL_CLX_ItemsData = trackLength

560   Exit Function
ErrorHandler:
570           Call ErrorLogWrite("PLAYER-ERR", "PFL_CLX_ItemsData: " & Err.Number & "  " & Erl)
End Function


