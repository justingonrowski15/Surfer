Attribute VB_Name = "modFadeEditor_Common_SetPFLSlide"
Option Explicit

Public Sub erase_slideArrays(track1 As Boolean, track2 As Boolean, track3 As Boolean)
On Error GoTo ErrorHandler
    
    If track1 = True Then
        Erase pfl_slidePoint1_X
        Erase pfl_slidePoint1_Y
        Erase slidePoints1_X
        Erase slidePoints1_Y
    End If
    
    If track2 = True Then
        Erase pfl_slidePoint2_X
        Erase pfl_slidePoint2_Y
        Erase slidePoints2_X
        Erase slidePoints2_Y
    End If
    
    If track3 = True Then
        Erase pfl_slidePoint3_X
        Erase pfl_slidePoint3_Y
        Erase slidePoints3_X
        Erase slidePoints3_Y
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "erase_slideArrays: " & Err.Number & "  " & Erl)
End Sub


Public Function createPFL_SlideCommandX(track As Integer)
On Error GoTo ErrorHandler
    
    Dim slideCommand As String
    Dim i As Integer
    
    Select Case track
        Case 1
            For i = 0 To UBound(pfl_slidePoint1_X)
                slideCommand = slideCommand & pfl_slidePoint1_X(i) & "~"
            Next i
        Case 2
            For i = 0 To UBound(pfl_slidePoint2_X)
                slideCommand = slideCommand & pfl_slidePoint2_X(i) & "~"
            Next i
        Case 3
            For i = 0 To UBound(pfl_slidePoint3_X)
                slideCommand = slideCommand & pfl_slidePoint3_X(i) & "~"
            Next i
    End Select
    
    If Len(slideCommand) > 0 Then createPFL_SlideCommandX = "***SLIDE_X***" & Left$(slideCommand, Len(slideCommand) - 1)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "createPFL_SlideCommandX: " & Err.Description & "  " & Erl)
End Function

Public Function createPFL_SlideCommandY(track As Integer)
On Error GoTo ErrorHandler
    
    Dim slideCommand As String
    Dim i As Integer
    
    Select Case track
        Case 1
            For i = 0 To UBound(pfl_slidePoint1_Y)
                slideCommand = slideCommand & pfl_slidePoint1_Y(i) & "~"
            Next i
        Case 2
            For i = 0 To UBound(pfl_slidePoint2_Y)
                slideCommand = slideCommand & pfl_slidePoint2_Y(i) & "~"
            Next i
        Case 3
            For i = 0 To UBound(pfl_slidePoint3_Y)
                slideCommand = slideCommand & pfl_slidePoint3_Y(i) & "~"
            Next i
    End Select
    
    If Len(slideCommand) > 0 Then createPFL_SlideCommandY = "***SLIDE_Y***" & Left$(slideCommand, Len(slideCommand) - 1)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "createPFL_SlideCommandY: " & Err.Description & "  " & Erl)
End Function

Public Sub setPFL_SlideArrays(track As Integer)
10    On Error GoTo ErrorHandler
          
          Dim slideDataX As String
          Dim slideArrayX() As String
          Dim slideDataY As String
          Dim slideArrayY() As String
          
          Dim i As Integer ' index of slide points
       
20        slideDataX = Replace$(pfl_slideDataX(track), "***SLIDE_X***", "")
30        slideArrayX = Split(slideDataX, "~")
          
40        slideDataY = Replace$(pfl_slideDataY(track), "***SLIDE_Y***", "")
50        slideArrayY = Split(slideDataY, "~")

          'WriteLog "setPFL_SlideArrays arrived: " & track
          
60        Select Case track
              Case 1
70                If Len(slideDataX) = 0 Or (Not slideArrayX) = True Then
                      ' no slide data, values came from startCue, fadein, newstartcue, fadeout values
80                    ReDim pfl_slidePoint1_X(1)
90                    ReDim pfl_slidePoint1_Y(1)
100                   ReDim slidePoints1_X(1)
110                   ReDim slidePoints1_Y(1)

                      If debugMode = True Then WriteLog "exptc"
120
                      pfl_slidePoint1_X(0) = pfl_startCue(1) + pfl_newStartCue(1) + pfl_fadeIn(1)
130                   pfl_slidePoint1_Y(0) = 0
                      
140                   pfl_slidePoint1_X(1) = pfl_startCue(1) + pfl_length(1) + pfl_toldani(1) - pfl_fadeOutCue(1)
150                   pfl_slidePoint1_Y(1) = 0
160               Else
170                   With frm42FadeEditor
180                       ReDim pfl_slidePoint1_X(UBound(slideArrayX))
190                       ReDim pfl_slidePoint1_Y(UBound(slideArrayX))
200                       ReDim slidePoints1_X(UBound(slideArrayX))
210                       ReDim slidePoints1_Y(UBound(slideArrayX))
                          
220                       For i = 0 To UBound(slideArrayX)
230                           pfl_slidePoint1_X(i) = slideArrayX(i)
240                           pfl_slidePoint1_Y(i) = slideArrayY(i)
250                           If i > 1 Then
260                               If IsControlInArray(.pctSlidePoint1, i) = False Then Load .pctSlidePoint1(i)
270                               .pctSlidePoint1(i).Visible = True
280                               If IsControlInArray(.lnSlide1, i - 1) = False Then Load .lnSlide1(i - 1)
290                               .lnSlide1(i - 1).Visible = True
300                           End If
310                       Next i
320                   End With
330               End If
340           Case 2
350               If Len(slideDataX) = 0 Or (Not slideArrayX) = True Then
                      ' no slide data, values came from startCue, fadein, newstartcue, fadeout values
360                   ReDim pfl_slidePoint2_X(1)
370                   ReDim pfl_slidePoint2_Y(1)
380                   ReDim slidePoints2_X(1)
390                   ReDim slidePoints2_Y(1)

                      If debugMode = True Then WriteLog "exptc"
                     
400                   pfl_slidePoint2_X(0) = pfl_startCue(2) + pfl_newStartCue(2) + pfl_fadeIn(2)
410                   pfl_slidePoint2_Y(0) = 0
                      
420                   pfl_slidePoint2_X(1) = pfl_startCue(2) + pfl_length(2) + pfl_toldani(2) - pfl_fadeOutCue(2)
430                   pfl_slidePoint2_Y(1) = 0
440               Else
450                   With frm42FadeEditor
460                       ReDim pfl_slidePoint2_X(UBound(slideArrayX))
470                       ReDim pfl_slidePoint2_Y(UBound(slideArrayX))
480                       ReDim slidePoints2_X(UBound(slideArrayX))
490                       ReDim slidePoints2_Y(UBound(slideArrayX))
                          
500                       For i = 0 To UBound(slideArrayX)
510                           pfl_slidePoint2_X(i) = slideArrayX(i)
520                           pfl_slidePoint2_Y(i) = slideArrayY(i)
530                           If i > 1 Then
540                               If IsControlInArray(.pctSlidePoint2, i) = False Then Load .pctSlidePoint2(i)
550                               .pctSlidePoint2(i).Visible = True
560                               If IsControlInArray(.lnSlide2, i - 1) = False Then Load .lnSlide2(i - 1)
570                               .lnSlide2(i - 1).Visible = True
580                           End If
590                       Next i
600                   End With
610               End If
620           Case 3
630                If Len(slideDataX) = 0 Or (Not slideArrayX) = True Then
                      ' no slide data, values came from startCue, fadein, newstartcue, fadeout values
640                   ReDim pfl_slidePoint3_X(1)
650                   ReDim pfl_slidePoint3_Y(1)
660                   ReDim slidePoints3_X(1)
670                   ReDim slidePoints3_Y(1)

                      If debugMode = True Then WriteLog "exptc"
                      
680                   pfl_slidePoint3_X(0) = pfl_startCue(3) + pfl_newStartCue(3) + pfl_fadeIn(3)
690                   pfl_slidePoint3_Y(0) = 0
                      
700                   pfl_slidePoint3_X(1) = pfl_startCue(3) + pfl_length(3) + pfl_toldani(3) - pfl_fadeOutCue(3)
710                   pfl_slidePoint3_Y(1) = 0
720               Else
730                   With frm42FadeEditor
740                       ReDim pfl_slidePoint3_X(UBound(slideArrayX))
750                       ReDim pfl_slidePoint3_Y(UBound(slideArrayX))
760                       ReDim slidePoints3_X(UBound(slideArrayX))
770                       ReDim slidePoints3_Y(UBound(slideArrayX))
                          
780                       For i = 0 To UBound(slideArrayX)
790                           pfl_slidePoint3_X(i) = slideArrayX(i)
800                           pfl_slidePoint3_Y(i) = slideArrayY(i)
810                           If i > 1 Then
820                               If IsControlInArray(.pctSlidePoint3, i) = False Then Load .pctSlidePoint3(i)
830                               .pctSlidePoint3(i).Visible = True
840                               If IsControlInArray(.lnSlide3, i - 1) = False Then Load .lnSlide3(i - 1)
850                               .lnSlide3(i - 1).Visible = True
860                           End If
870                       Next i
880                   End With
890               End If
900       End Select
          
910   Exit Sub
ErrorHandler:
920           Call ErrorLogWrite("PLAYER-ERR", "setPFL_SlideArrays: " & Err.Description & "  " & Erl)
End Sub

'*********************************************************************************************************************
'*** PLAY
'*********************************************************************************************************************
Public Sub setPFL_slidePositions(track As Integer)
On Error GoTo ErrorHandler
    
    Dim i As Integer    ' index of slide points
    Dim s As Integer    ' index of slide positions (it is I-1, because 0 as fadein point doesn't count)
    Dim lastIndex As Integer
     
    Select Case track
        Case 1
            Erase PFL_Slide_PositionArray1
            Erase PFL_Slide_ThisVolume1
            Erase PFL_Slide_NextVolume1
            Erase PFL_Slide_Length1
            Erase PFL_Slide_Active1
            Erase COND_PFL_Slide1CanStart
            
            ' redim
            lastIndex = UBound(slidePoints1_X)
            ReDim PFL_Slide_PositionArray1(lastIndex)
            ReDim PFL_Slide_ThisVolume1(lastIndex)
            ReDim PFL_Slide_NextVolume1(lastIndex)
            ReDim PFL_Slide_Length1(lastIndex)
            ReDim PFL_Slide_Active1(lastIndex)
            ReDim COND_PFL_Slide1CanStart(lastIndex)
            
            If debugMode = True Then WriteLog "setPFL_slidePositions"
            
            ' set values
            For i = 0 To lastIndex
                PFL_Slide_PositionArray1(s) = pfl_slidePoint1_X(i) / 1000
                PFL_Slide_ThisVolume1(s) = SetVolumeFromFloat(pfl_intVolume(1) + pfl_slidePoint1_Y(i))
                
                If i < lastIndex Then
                    PFL_Slide_NextVolume1(s) = SetVolumeFromFloat(pfl_intVolume(1) + pfl_slidePoint1_Y(i + 1))
                    If PFL_Slide_NextVolume1(s) <> PFL_Slide_ThisVolume1(s) Then PFL_Slide_Active1(s) = 1
                    PFL_Slide_Length1(s) = pfl_slidePoint1_X(i + 1) - pfl_slidePoint1_X(i)
                Else
                    ' fadeout
                    PFL_Slide_NextVolume1(s) = 0 ' fadeout to 0
                    PFL_Slide_Active1(s) = 1 ' fadeout is allways active
                    PFL_Slide_Length1(s) = pfl_fadeOut(1)
                End If
                
                s = s + 1
            Next i
            
        Case 2
            Erase PFL_Slide_PositionArray2
            Erase PFL_Slide_ThisVolume2
            Erase PFL_Slide_NextVolume2
            Erase PFL_Slide_Length2
            Erase PFL_Slide_Active2
            Erase COND_PFL_Slide2CanStart
            
            ' redim
            lastIndex = UBound(slidePoints2_X)
            ReDim PFL_Slide_PositionArray2(lastIndex)
            ReDim PFL_Slide_ThisVolume2(lastIndex)
            ReDim PFL_Slide_NextVolume2(lastIndex)
            ReDim PFL_Slide_Length2(lastIndex)
            ReDim PFL_Slide_Active2(lastIndex)
            ReDim COND_PFL_Slide2CanStart(lastIndex)
            
            If debugMode = True Then WriteLog "--- setPFL_slidePositions ---"
            
            
            
            ' set values
            For i = 0 To lastIndex
                PFL_Slide_PositionArray2(s) = pfl_slidePoint2_X(i) / 1000
                PFL_Slide_ThisVolume2(s) = SetVolumeFromFloat(pfl_intVolume(2) + pfl_slidePoint2_Y(i))
                
                'WriteLog "" & I & " " & PFL_Slide_PositionArray2(S) & " " & PFL_Slide_ThisVolume2(S)
                
                If i < lastIndex Then
                    PFL_Slide_NextVolume2(s) = SetVolumeFromFloat(pfl_intVolume(2) + pfl_slidePoint2_Y(i + 1))
                    If PFL_Slide_NextVolume2(s) <> PFL_Slide_ThisVolume2(s) Then PFL_Slide_Active2(s) = 1
                    PFL_Slide_Length2(s) = pfl_slidePoint2_X(i + 1) - pfl_slidePoint2_X(i)
                Else
                    ' fadeout
                    PFL_Slide_NextVolume2(s) = 0 ' fadeout to 0
                    PFL_Slide_Active2(s) = 1 ' fadeout is allways active
                    PFL_Slide_Length2(s) = pfl_fadeOut(2)
                End If
                
                s = s + 1
            Next i
        Case 3
            Erase PFL_Slide_PositionArray3
            Erase PFL_Slide_ThisVolume3
            Erase PFL_Slide_NextVolume3
            Erase PFL_Slide_Length3
            Erase PFL_Slide_Active3
            Erase COND_PFL_Slide3CanStart
            
            ' redim
            lastIndex = UBound(slidePoints3_X)
            ReDim PFL_Slide_PositionArray3(lastIndex)
            ReDim PFL_Slide_ThisVolume3(lastIndex)
            ReDim PFL_Slide_NextVolume3(lastIndex)
            ReDim PFL_Slide_Length3(lastIndex)
            ReDim PFL_Slide_Active3(lastIndex)
            ReDim COND_PFL_Slide3CanStart(lastIndex)
            
            If debugMode = True Then WriteLog "setPFL_slidePositions"
            
            ' set values
            For i = 0 To lastIndex
                PFL_Slide_PositionArray3(s) = pfl_slidePoint3_X(i) / 1000
                PFL_Slide_ThisVolume3(s) = SetVolumeFromFloat(pfl_intVolume(3) + pfl_slidePoint3_Y(i))
                
                If i < lastIndex Then
                    PFL_Slide_NextVolume3(s) = SetVolumeFromFloat(pfl_intVolume(3) + pfl_slidePoint3_Y(i + 1))
                    If PFL_Slide_NextVolume3(s) <> PFL_Slide_ThisVolume3(s) Then PFL_Slide_Active3(s) = 1
                    PFL_Slide_Length3(s) = pfl_slidePoint3_X(i + 1) - pfl_slidePoint3_X(i)
                Else
                    ' fadeout
                    PFL_Slide_NextVolume3(s) = 0 ' fadeout to 0
                    PFL_Slide_Active3(s) = 1 ' fadeout is allways active
                    PFL_Slide_Length3(s) = pfl_fadeOut(3)
                End If
                
                s = s + 1
            Next i
    End Select
    
    PFL_Slide_Items(track) = s
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER-ERR", "setPFL_slidePositions: " & Err.Description & "  " & Erl)
End Sub

Public Sub setPFL_actualVolumeAndSlideLong(track As Integer, selPosition As Long)
10    On Error GoTo ErrorHandler
          
          Dim dblPosition As Double
          Dim lngPositionLengthFromPreviousSlidePoint As Long  ' position length between two slide points (length from previous slide point)
          Dim lngDistanceBetweenTwoSlidePoints As Long
          Dim lastIndex As Integer
          Dim i As Integer
          Dim where As String
          
20        dblPosition = selPosition / 1000
              
          'If track = 2 Then WriteLog "_____________ " & vbNewLine & "position is " & selPosition & " fadein is " & pfl_fadeIn(2)
          
30        Select Case track
              Case 1
40                lastIndex = UBound(slidePoints1_X)
                  
50                PFL_action_Start_SlideLength(1) = 0
                  
                  ' before startCue
60                If dblPosition <= ((pfl_startCue(1) + pfl_newStartCue(1)) / 1000) Then
70                    where = "before"
                      ' if there is a fadein, start volume is 0
80                    If pfl_fadeIn(1) > 0 Then
90                        PFL_action_Start_Volume(1) = 0
100                       PFL_action_Start_SlideVolumeTo(1) = PFL_Slide_ThisVolume1(0) ' right after start, track will slide to volume of first slide point
110                       PFL_action_Start_SlideLength(1) = pfl_fadeIn(1) ' slide duration
                      ' else start with initial volume
120                   Else
130                       PFL_action_Start_Volume(1) = SetVolume(pfl_intVolume(1) + pfl_slidePoint1_Y(0)) ' if clicked before startcue of track, track will start with initial volume - first volume
140                       PFL_action_Start_SlideLength(1) = 0   ' there will be no slide right after start
150                   End If
                      
160                   PFL_Slide_SelPosition(1) = 0    ' start slide from first index
170                   COND_PFL_Slide1CanStart(0) = True   ' enable first index
                      
                  ' after startcue, before newstartcue and fadein
180               ElseIf dblPosition < PFL_Slide_PositionArray1(0) Then
190                   where = "fadein"
200                   lngPositionLengthFromPreviousSlidePoint = selPosition - (pfl_startCue(1) + pfl_newStartCue(1))
210                   lngDistanceBetweenTwoSlidePoints = pfl_fadeIn(1)
220                   PFL_action_Start_Volume(1) = 0 + ((PFL_Slide_ThisVolume1(i) - 0) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
230                   PFL_action_Start_SlideVolumeTo(1) = PFL_Slide_ThisVolume1(0)    ' right after start, track will slide to volume of first slide point
240                   PFL_action_Start_SlideLength(1) = (pfl_startCue(1) + pfl_newStartCue(1) + pfl_fadeIn(1)) - selPosition ' same as (PFL_Slide_PositionArray1(0) - dblPosition) * 1000
                      
250                   PFL_Slide_SelPosition(1) = 0    ' start slide from first index
260                   COND_PFL_Slide1CanStart(0) = True   ' enable first index
                  ' after fadeout
270               ElseIf dblPosition >= PFL_Slide_PositionArray1(lastIndex) Then
280                   where = "fadeout"
290                   lngPositionLengthFromPreviousSlidePoint = (selPosition - (PFL_Slide_PositionArray1(lastIndex) * 1000))
300                   lngDistanceBetweenTwoSlidePoints = pfl_fadeOut(1)
                      If lngDistanceBetweenTwoSlidePoints = 0 Then lngDistanceBetweenTwoSlidePoints = 1
                      ' startvolume is between PFL_Slide_ThisVolume2(lastIndex) and 0
                      ' X = Vol(1) + ((Vol(2)-Vol(1)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
310                   PFL_action_Start_Volume(1) = PFL_Slide_ThisVolume1(lastIndex) + ((0 - PFL_Slide_ThisVolume1(lastIndex)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
320                   PFL_action_Start_SlideVolumeTo(1) = 0 ' slide to 0
330                   PFL_action_Start_SlideLength(1) = pfl_fadeOut(1) - lngPositionLengthFromPreviousSlidePoint
340                   PFL_Slide_Items(1) = 0  ' disable slide in timer, because fadeout will start immediatelly at start
                  ' inside two slidepoints
350               Else
360                   where = "inside"
370                   For i = 1 To lastIndex '- 1
380                       If dblPosition <= PFL_Slide_PositionArray1(i) Then
                              i = i - 1
390                           lngPositionLengthFromPreviousSlidePoint = selPosition - (PFL_Slide_PositionArray1(i) * 1000)
400                           lngDistanceBetweenTwoSlidePoints = PFL_Slide_Length1(i)
410                           Exit For
420                       End If
430                   Next i
                      If lngDistanceBetweenTwoSlidePoints = 0 Then lngDistanceBetweenTwoSlidePoints = 1
                      ' X = Vol(1) + ((Vol(2)-Vol(1)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
440                   PFL_action_Start_Volume(1) = PFL_Slide_ThisVolume1(i) + ((PFL_Slide_NextVolume1(i) - PFL_Slide_ThisVolume1(i)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
450                   PFL_action_Start_SlideVolumeTo(1) = PFL_Slide_NextVolume1(i)
460                   PFL_action_Start_SlideLength(1) = PFL_Slide_Length1(i)
470                   PFL_Slide_SelPosition(1) = i + 1    ' slide will start in next index
480                   COND_PFL_Slide1CanStart(i + 1) = True   ' enable next index
490               End If
500           Case 2
510               lastIndex = UBound(slidePoints2_X)

520               PFL_action_Start_SlideLength(2) = 0
                  If pfl_toldani(track) < 0 Then dblPosition = dblPosition + (pfl_toldani(track) / 1000)
                  'WriteLog "pos " & dblPosition
                  ' before startCue
530               If dblPosition <= ((pfl_startCue(2) + pfl_newStartCue(2)) / 1000) Then
540                   where = "before"
                      ' if there is a fadein, start volume is 0
550                   If pfl_fadeIn(2) > 0 Then
560                       PFL_action_Start_Volume(2) = 0
570                       PFL_action_Start_SlideVolumeTo(2) = PFL_Slide_ThisVolume2(0) ' right after start, track will slide to volume of first slide point
580                       PFL_action_Start_SlideLength(2) = pfl_fadeIn(2) ' slide duration
                      ' else start with initial volume
590                   Else
600                       PFL_action_Start_Volume(2) = SetVolume(pfl_intVolume(2) + pfl_slidePoint2_Y(0)) ' if clicked before startcue of track, track will start with initial volume
610                       PFL_action_Start_SlideLength(2) = 0   ' there will be no slide right after start
620                   End If
                      
630                   PFL_Slide_SelPosition(2) = 0    ' start slide from first index
640                   COND_PFL_Slide2CanStart(0) = True   ' enable first index
                      
                  ' after startcue, before newstartcue and fadein
650               ElseIf dblPosition < PFL_Slide_PositionArray2(0) Then
660                   where = "fadein"
670                   lngPositionLengthFromPreviousSlidePoint = selPosition - (pfl_startCue(2) + pfl_newStartCue(2))
680                   lngDistanceBetweenTwoSlidePoints = pfl_fadeIn(2)
690                   PFL_action_Start_Volume(2) = 0 + ((PFL_Slide_ThisVolume2(i) - 0) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
700                   PFL_action_Start_SlideVolumeTo(2) = PFL_Slide_ThisVolume2(0)    ' right after start, track will slide to volume of first slide point
710                   PFL_action_Start_SlideLength(2) = (pfl_startCue(2) + pfl_newStartCue(2) + pfl_fadeIn(2)) - selPosition ' same as (PFL_Slide_PositionArray2(0) - dblPosition) * 1000
                      
720                   PFL_Slide_SelPosition(2) = 0    ' start slide from first index
730                   COND_PFL_Slide2CanStart(0) = True   ' enable first index
                  ' after fadeout
740               ElseIf dblPosition >= PFL_Slide_PositionArray2(lastIndex) Then
750                   where = "fadeout"
760                   lngPositionLengthFromPreviousSlidePoint = (selPosition - (PFL_Slide_PositionArray2(lastIndex) * 1000))
770                   lngDistanceBetweenTwoSlidePoints = pfl_fadeOut(2)
                      If lngDistanceBetweenTwoSlidePoints = 0 Then lngDistanceBetweenTwoSlidePoints = 1
                      ' startvolume is between PFL_Slide_ThisVolume2(lastIndex) and 0
                      ' X = Vol(1) + ((Vol(2)-Vol(1)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
780                   PFL_action_Start_Volume(2) = PFL_Slide_ThisVolume2(lastIndex) + ((0 - PFL_Slide_ThisVolume2(lastIndex)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
790                   PFL_action_Start_SlideVolumeTo(2) = 0 ' slide to 0
800                   PFL_action_Start_SlideLength(2) = pfl_fadeOut(2) - lngPositionLengthFromPreviousSlidePoint
810                   PFL_Slide_Items(2) = 0  ' disable slide in timer, because fadeout will start immediatelly at start
                  ' inside two slidepoints
820               Else
830                   where = "inside"
840                   For i = 1 To lastIndex '- 1
850                       If dblPosition <= PFL_Slide_PositionArray2(i) Then
                              'WriteLog "" & dblPosition & " " & PFL_Slide_PositionArray2(I)
                              i = i - 1
860                           lngPositionLengthFromPreviousSlidePoint = selPosition - (PFL_Slide_PositionArray2(i) * 1000)
870                           lngDistanceBetweenTwoSlidePoints = PFL_Slide_Length2(i)
880                           Exit For
890                       End If
900                   Next i
                      If lngDistanceBetweenTwoSlidePoints = 0 Then lngDistanceBetweenTwoSlidePoints = 1
                      'WriteLog "" & PFL_Slide_ThisVolume2(I) & "+((" & PFL_Slide_NextVolume2(I) & " - " & PFL_Slide_ThisVolume2(I) & ") * (" & lngPositionLengthFromPreviousSlidePoint & " / " & lngDistanceBetweenTwoSlidePoints & "))"
                      ' X = Vol(1) + ((Vol(2)-Vol(1)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
910                   PFL_action_Start_Volume(2) = PFL_Slide_ThisVolume2(i) + ((PFL_Slide_NextVolume2(i) - PFL_Slide_ThisVolume2(i)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
920                   PFL_action_Start_SlideVolumeTo(2) = PFL_Slide_NextVolume2(i)
930                   PFL_action_Start_SlideLength(2) = PFL_Slide_Length2(i)
940                   PFL_Slide_SelPosition(2) = i + 1    ' slide will start in next index
950                   COND_PFL_Slide2CanStart(i + 1) = True   ' enable next index
960               End If
970           Case 3
980               lastIndex = UBound(slidePoints3_X)
                  
990               PFL_action_Start_SlideLength(3) = 0
                  If pfl_toldani(track) < 0 Then dblPosition = dblPosition + (pfl_toldani(track) / 1000)
                  
                  ' before startCue
1000              If dblPosition <= ((pfl_startCue(3) + pfl_newStartCue(3)) / 1000) Then
1010                  where = "before"
                      ' if there is a fadein, start volume is 0
1020                  If pfl_fadeIn(3) > 0 Then
1030                      PFL_action_Start_Volume(3) = 0
1040                      PFL_action_Start_SlideVolumeTo(3) = PFL_Slide_ThisVolume3(0) ' right after start, track will slide to volume of first slide point
1050                      PFL_action_Start_SlideLength(3) = pfl_fadeIn(3) ' slide duration
                      ' else start with initial volume
1060                  Else
1070                      PFL_action_Start_Volume(3) = SetVolume(pfl_intVolume(3) + pfl_slidePoint3_Y(0))  ' if clicked before startcue of track, track will start with initial volume
1080                      PFL_action_Start_SlideLength(3) = 0   ' there will be no slide right after start
1090                  End If
                      
1100                  PFL_Slide_SelPosition(3) = 0    ' start slide from first index
1110                  COND_PFL_Slide3CanStart(0) = True   ' enable first index
                      
                  ' after startcue, before newstartcue and fadein
1120              ElseIf dblPosition < PFL_Slide_PositionArray3(0) Then
1130                  where = "fadein"
1140                  lngPositionLengthFromPreviousSlidePoint = selPosition - (pfl_startCue(3) + pfl_newStartCue(3))
1150                  lngDistanceBetweenTwoSlidePoints = pfl_fadeIn(3)
                      If lngDistanceBetweenTwoSlidePoints = 0 Then lngDistanceBetweenTwoSlidePoints = 1
1160                  PFL_action_Start_Volume(3) = 0 + ((PFL_Slide_ThisVolume3(i) - 0) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
1170                  PFL_action_Start_SlideVolumeTo(3) = PFL_Slide_ThisVolume3(0)    ' right after start, track will slide to volume of first slide point
1180                  PFL_action_Start_SlideLength(3) = (pfl_startCue(3) + pfl_newStartCue(3) + pfl_fadeIn(3)) - selPosition ' same as (PFL_Slide_PositionArray3(0) - dblPosition) * 1000
                      
1190                  PFL_Slide_SelPosition(3) = 0    ' start slide from first index
1200                  COND_PFL_Slide3CanStart(0) = True   ' enable first index
                  ' after fadeout
1210              ElseIf dblPosition >= PFL_Slide_PositionArray3(lastIndex) Then
1220                  where = "fadeout"
1230                  lngPositionLengthFromPreviousSlidePoint = (selPosition - (PFL_Slide_PositionArray3(lastIndex) * 1000))
1240                  lngDistanceBetweenTwoSlidePoints = pfl_fadeOut(3)
                      If lngDistanceBetweenTwoSlidePoints = 0 Then lngDistanceBetweenTwoSlidePoints = 1
                      ' startvolume is between PFL_Slide_ThisVolume2(lastIndex) and 0
                      ' X = Vol(1) + ((Vol(2)-Vol(1)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
1250                  PFL_action_Start_Volume(3) = PFL_Slide_ThisVolume3(lastIndex) + ((0 - PFL_Slide_ThisVolume3(lastIndex)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
1260                  PFL_action_Start_SlideVolumeTo(3) = 0 ' slide to 0
1270                  PFL_action_Start_SlideLength(3) = pfl_fadeOut(3) - lngPositionLengthFromPreviousSlidePoint
1280                  PFL_Slide_Items(3) = 0  ' disable slide in timer, because fadeout will start immediatelly at start
                  ' inside two slidepoints
1290              Else
1300                  where = "inside"
1310                  For i = 1 To lastIndex ' - 1
                          If dblPosition <= PFL_Slide_PositionArray3(i) Then
                              i = i - 1
1330                          lngPositionLengthFromPreviousSlidePoint = selPosition - (PFL_Slide_PositionArray3(i) * 1000)
1340                          lngDistanceBetweenTwoSlidePoints = PFL_Slide_Length3(i)
1350                          Exit For
1360                      End If
1370                  Next i

                      If lngDistanceBetweenTwoSlidePoints = 0 Then lngDistanceBetweenTwoSlidePoints = 1
                      ' X = Vol(1) + ((Vol(2)-Vol(1)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
1380                  PFL_action_Start_Volume(3) = PFL_Slide_ThisVolume3(i) + ((PFL_Slide_NextVolume3(i) - PFL_Slide_ThisVolume3(i)) * (lngPositionLengthFromPreviousSlidePoint / lngDistanceBetweenTwoSlidePoints))
1390                  PFL_action_Start_SlideVolumeTo(3) = PFL_Slide_NextVolume3(i)
1400                  PFL_action_Start_SlideLength(3) = PFL_Slide_Length3(i)
1410                  PFL_Slide_SelPosition(3) = i + 1    ' slide will start in next index
1420                  COND_PFL_Slide3CanStart(i + 1) = True   ' enable next index
1430              End If
1440      End Select

          'If track = 2 Then WriteLog "" & PFL_action_Start_Volume(2)
          
1450  Exit Sub
ErrorHandler:
1460      Call ErrorLogWrite("PLAYER-ERR", "setPFL_actualVolumeAndSlideLong: " & Err.Description & "  " & Erl)
End Sub

