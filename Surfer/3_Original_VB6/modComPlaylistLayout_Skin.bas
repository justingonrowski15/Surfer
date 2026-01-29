Attribute VB_Name = "modComPlaylistLayout_Skin"
Option Explicit

Public Const PLAYLIST_ITEMS_MAX As Integer = 12



Public Sub createPlaylistElements()
On Error GoTo ErrorHandler
 
    Dim i As Integer
    
    
    With frm42Player
        .imgPlaylistMainBackgroundRightSide.ZOrder 1
        If .lblSoundRowTime1.UBound > 0 Then Exit Sub
        
        For i = 1 To PLAYLIST_ITEMS_MAX
            Load .imgPlaylistItem(i)
            Set .imgPlaylistItem(i).Container = .cntPlaylistContainer
            .imgPlaylistItem(i).Visible = True
            .imgPlaylistItem(i).ZOrder 0
        
        
            Load .imgSoundRowColor(i)
            Set .imgSoundRowColor(i).Container = .cntPlaylistContainer
            .imgSoundRowColor(i).Visible = True
            .imgSoundRowColor(i).ZOrder 0
            
            Load .imgSoundIsMissing(i)
            Set .imgSoundIsMissing(i).Container = .cntPlaylistContainer
            .imgSoundIsMissing(i).Visible = True
            .imgSoundIsMissing(i).ZOrder 0
            
            Load .lblSoundRowPlayOut(i)
            Set .lblSoundRowPlayOut(i).Container = .cntPlaylistContainer
            .lblSoundRowPlayOut(i).Visible = True
            .lblSoundRowPlayOut(i).ZOrder 0

            Load .imgSoundRowColorMini(i)
            Set .imgSoundRowColorMini(i).Container = .cntPlaylistContainer
            .imgSoundRowColorMini(i).Visible = True
            .imgSoundRowColorMini(i).ZOrder 0
            
    
            Load .imgStartMode(i)
            Set .imgStartMode(i).Container = .cntPlaylistContainer
            .imgStartMode(i).Visible = True
.imgStartMode(i).ZOrder 0


            Load .lblSoundRowTime1(i)
            Set .lblSoundRowTime1(i).Container = .cntPlaylistContainer
            .lblSoundRowTime1(i).Visible = True
.lblSoundRowTime1(i).ZOrder 0

            Load .lblSoundRowTime2(i)
            Set .lblSoundRowTime2(i).Container = .cntPlaylistContainer
            .lblSoundRowTime2(i).Visible = True
.lblSoundRowTime2(i).ZOrder 0

            Load .imgSoundRowFlag(i)
            Set .imgSoundRowFlag(i).Container = .cntPlaylistContainer
            .imgSoundRowFlag(i).Visible = True
.imgSoundRowFlag(i).ZOrder 0
            
            Load .lblSoundRowPerformer(i)
            Set .lblSoundRowPerformer(i).Container = .cntPlaylistContainer
            .lblSoundRowPerformer(i).Visible = True
.lblSoundRowPerformer(i).ZOrder 0
            
            Load .lblSoundRowTitle(i)
            Set .lblSoundRowTitle(i).Container = .cntPlaylistContainer
            .lblSoundRowTitle(i).Visible = True
.lblSoundRowTitle(i).ZOrder 0

            Load .lblSoundRowVersion(i)
            Set .lblSoundRowVersion(i).Container = .cntPlaylistContainer
            .lblSoundRowVersion(i).Visible = True
 .lblSoundRowVersion(i).ZOrder 0
 
            Load .lblSoundRowShortInfo(i)
            Set .lblSoundRowShortInfo(i).Container = .cntPlaylistContainer
            .lblSoundRowShortInfo(i).Visible = True
 .lblSoundRowShortInfo(i).ZOrder 0
 
            Load .lblSoundRowDevice(i)
            Set .lblSoundRowDevice(i).Container = .cntPlaylistContainer
            .lblSoundRowDevice(i).Visible = True
.lblSoundRowDevice(i).ZOrder 0

            Load .lblTotalTime(i)
            Set .lblTotalTime(i).Container = .cntPlaylistContainer
            .lblTotalTime(i).Visible = True
.lblTotalTime(i).ZOrder 0

            Load .lblPlayTime(i)
            Set .lblPlayTime(i).Container = .cntPlaylistContainer
            .lblPlayTime(i).Visible = True
.lblPlayTime(i).ZOrder 0

            Load .imgSoundRowInfo(i)
            Set .imgSoundRowInfo(i).Container = .cntPlaylistContainer
            .imgSoundRowInfo(i).Visible = True
.imgSoundRowInfo(i).ZOrder 0
           

  
  Load .lblSoundRowCopy(i)
  Set .lblSoundRowCopy(i).Container = .cntPlaylistContainer
  .lblSoundRowCopy(i).Visible = True
  .lblSoundRowCopy(i).ZOrder 0
  
  Load .imgTeaser(i)
  Set .imgTeaser(i).Container = .cntPlaylistContainer
  .imgTeaser(i).Visible = True
  .imgTeaser(i).ZOrder 0
        
        
        Load .imgSoundRowWarning(i)
         Set .imgSoundRowWarning(i).Container = .cntPlaylistContainer
            .imgSoundRowWarning(i).Visible = True
.imgSoundRowWarning(i).ZOrder 0

            Load .imgSwitchOut(i)
            Set .imgSwitchOut(i).Container = .cntPlaylistContainer
            .imgSwitchOut(i).Visible = True
.imgSwitchOut(i).ZOrder 0

            Load .imgSoundRowLoop(i)
            Set .imgSoundRowLoop(i).Container = .cntPlaylistContainer
            .imgSoundRowLoop(i).Visible = True
 .imgSoundRowLoop(i).ZOrder 0

            Load .imgClockStartAutoPilot(i)
            Set .imgClockStartAutoPilot(i).Container = .cntPlaylistContainer
            .imgClockStartAutoPilot(i).Visible = True
 .imgClockStartAutoPilot(i).ZOrder 0
            
            .imgHourOptions(0).Caption = UCase(sysCaptions_player_expression(29))
            Load .imgHourOptions(i)
            Set .imgHourOptions(i).Container = .cntPlaylistContainer
            .imgHourOptions(i).Visible = True
'.imgHourOptions(i).ZOrder 0
            
            .imgRefresh(0).Caption = UCase(sysCaptions_common_expression(75))
            Load .imgRefresh(i)
            Set .imgRefresh(i).Container = .cntPlaylistContainer
            .imgRefresh(i).Visible = True
 '.imgRefresh(i).ZOrder 0
 
 Load .lblCue(i)
            Set .lblCue(i).Container = .cntPlaylistContainer
            .lblCue(i).Visible = True
 .lblCue(i).ZOrder 0
 
Load .lblCueTime(i)
            Set .lblCueTime(i).Container = .cntPlaylistContainer
            .lblCueTime(i).Visible = True
 .lblCueTime(i).ZOrder 0
 
Load .lblClx(i)
            Set .lblClx(i).Container = .cntPlaylistContainer
            .lblClx(i).Visible = True
 .lblClx(i).ZOrder 0
 
 Load .lblClxSmall(i)
            Set .lblClxSmall(i).Container = .cntPlaylistContainer
            .lblClxSmall(i).Visible = True
 .lblClxSmall(i).ZOrder 0
 
Load .lblCLXItems(i)
            Set .lblCLXItems(i).Container = .cntPlaylistContainer
            .lblCLXItems(i).Visible = True
 .lblCLXItems(i).ZOrder 0

 
 Load .imgSoundRowInfoOther(i)
 Set .imgSoundRowInfoOther(i).Container = .cntPlaylistContainer
            .imgSoundRowInfoOther(i).Visible = True
 .imgSoundRowInfoOther(i).ZOrder 0
 
Load .imgSoundRowSignal(i)
Set .imgSoundRowSignal(i).Container = .cntPlaylistContainer
            .imgSoundRowSignal(i).Visible = True
 .imgSoundRowSignal(i).ZOrder 0
 
Load .imgSoundRowMixMode(i)
 Set .imgSoundRowMixMode(i).Container = .cntPlaylistContainer
            .imgSoundRowMixMode(i).Visible = True
 .imgSoundRowMixMode(i).ZOrder 0
 
Load .imgSoundRowTA(i)
Set .imgSoundRowTA(i).Container = .cntPlaylistContainer
            .imgSoundRowTA(i).Visible = True
 .imgSoundRowTA(i).ZOrder 0
 
Load .imgSoundRowREC(i)
Set .imgSoundRowREC(i).Container = .cntPlaylistContainer
            .imgSoundRowREC(i).Visible = True
 .imgSoundRowREC(i).ZOrder 0
 
Load .imgSoundRowSWITCH(i)
Set .imgSoundRowSWITCH(i).Container = .cntPlaylistContainer
            .imgSoundRowSWITCH(i).Visible = True
 .imgSoundRowSWITCH(i).ZOrder 0

 
        Next i
      
      

    End With


Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "createPlaylistElements: " & Err.Description & " " & Erl & " index: " & i)
End Sub

Public Sub setPlaylistLayoutPositions(ByVal toSetHeight As Boolean)
On Error GoTo ErrorHandler
    
    Dim i As Single
    
    Dim elementRowSize As Single
    
    Dim startPositionTop As Integer
    Dim positionTop As Integer
    Dim selRowPositionTop As Integer
    Dim coeff As Single
    
    Dim playlistHeight As Integer
    Dim playlistWidth As Single
    
    Dim playlistFont As Integer
    
    
    startPositionTop = 10 '24
    elementRowSize = 60 * coeffHeight
    positionTop = elementRowSize + 2  ' = 42
    
    With frm42Player
        'WriteLog "setPlaylistLayoutPositions " & toSetHeight
        
        For i = 0 To PLAYLIST_ITEMS_MAX
          DoEvents
            
            If defMultiInUse = True Then
                selRowPositionTop = (i * positionTop) + startPositionTop
                .lblCLXItems(i).top = selRowPositionTop + 24
            End If
            
            ' set height only if necessary (by simple resize don't)
            If toSetHeight = True Then
                '*****************************************************************
                ' main element heigths
                '*****************************************************************
                .imgSoundRowFlag(i).Height = elementRowSize
                
                ' top positions
                selRowPositionTop = (i * positionTop) + startPositionTop
                
                .imgPlaylistItem(i).top = selRowPositionTop - 1
                .imgSoundRowColor(i).top = selRowPositionTop
                .lblSoundRowPlayOut(i).top = selRowPositionTop
                .imgSoundIsMissing(i).top = selRowPositionTop + 4
                
                .imgStartMode(i).top = selRowPositionTop
                .imgSoundRowFlag(i).top = selRowPositionTop
                
                .lblSoundRowTime1(i).top = selRowPositionTop + 10
                .lblSoundRowTime2(i).top = selRowPositionTop + 34
                                
                
                .lblSoundRowShortInfo(i).top = selRowPositionTop + 22
                .lblSoundRowDevice(i).top = selRowPositionTop + 22
                
                
                
                .imgSoundRowWarning(i).top = selRowPositionTop + 16
                .imgSwitchOut(i).top = .imgSoundRowWarning(i).top
               
                .lblSoundRowCopy(i).top = .imgSoundRowWarning(i).top
                
                
                .lblTotalTime(i).top = selRowPositionTop + 8
                .lblPlayTime(i).top = selRowPositionTop + 32
                
                .imgClockStartAutoPilot(i).top = selRowPositionTop + 4 * coeffHeight
                .imgClockStartAutoPilot(i).ZOrder 0
                
                .lblCue(i).top = selRowPositionTop + 14
                .lblClx(i).top = selRowPositionTop + 6
                
                
                
                .lblCueTime(i).top = selRowPositionTop + 36
                .lblCLXItems(i).top = selRowPositionTop + 24
                
                
                .imgTeaser(i).top = selRowPositionTop + 4 * coeffHeight
                
                .imgHourOptions(i).top = selRowPositionTop + 18
                .imgRefresh(i).top = .imgHourOptions(i).top
                
                
                
                
                .imgSoundRowInfo(i).top = selRowPositionTop + 28
                .imgSoundRowInfoOther(i).top = .imgSoundRowInfo(i).top
                .imgSoundRowSignal(i).top = .imgSoundRowInfo(i).top
                
                .imgSoundRowLoop(i).top = selRowPositionTop + 2
                .imgSoundRowMixMode(i).top = .imgSoundRowInfo(i).top
                
                .lblClxSmall(i).top = .imgSoundRowLoop(i).top
                
                .imgSoundRowTA(i).top = selRowPositionTop + 2
                .imgSoundRowREC(i).top = selRowPositionTop + 20
                .imgSoundRowSWITCH(i).top = selRowPositionTop + 38
                
                .imgSoundRowColorMini(i).top = selRowPositionTop + 18
               
                
                playlistHeight = playlistHeight + positionTop
            End If
            
            '*****************************************************************
            ' main element left positions
            '*****************************************************************
            ' width positions (depends on multi)
            .imgSoundRowColor(i).Width = 17
            .imgSoundRowFlag(i).Width = 64
            '.imgSoundIsMissing(i).Width = 34
            .imgPlaylistItem(i).Width = .cntPlaylistContainer.Width - 70 '.imgPlaylistMainBackground.Width - 60
            
            If i = 0 Then playlistWidth = .imgPlaylistItem(i).Left + .imgPlaylistItem(i).Width
            
            
            .imgPlaylistItem(i).Left = 20
            
            .imgSoundRowColor(i).Left = 36
            .lblSoundRowPlayOut(i).Left = 230
            .imgStartMode(i).Left = 60
            .imgSoundIsMissing(i).Left = 22
            
            .lblSoundRowTime1(i).Left = 84
            .lblSoundRowTime2(i).Left = 84
            
            .imgSoundRowFlag(i).Left = 164
            
            .lblSoundRowPerformer(i).Left = 250
            .lblSoundRowTitle(i).Left = 250
                           
            .lblSoundRowDevice(i).Left = .imgSoundRowWarning(i).Left - (.lblSoundRowDevice(i).Width + 10)
            
            .imgSoundRowWarning(i).Left = playlistWidth - 310
            .imgSwitchOut(i).Left = .imgSoundRowWarning(i).Left
            .imgSwitchOut(i).ZOrder 0
            
            .imgClockStartAutoPilot(i).Left = .imgSoundRowWarning(i).Left
            .lblSoundRowCopy(i).Left = .imgSoundRowWarning(i).Left - (.lblSoundRowCopy(i).Width + 2)
            .lblSoundRowCopy(i).ZOrder 0
            
            .lblTotalTime(i).Left = playlistWidth - 290
            .lblPlayTime(i).Left = .lblTotalTime(i).Left
            
            .lblCue(i).Left = playlistWidth - 210
            .lblClx(i).Left = .lblCue(i).Left
            
            .lblCueTime(i).Left = .lblCue(i).Left
            .lblCLXItems(i).Left = .lblCue(i).Left + 10
            
            .imgRefresh(i).Left = .lblCue(i).Left - 4
            .imgTeaser(i).Left = .imgRefresh(i).Left
            .imgHourOptions(i).Left = .imgRefresh(i).Left '.imgClockStartAutoPilot(i).Left + .imgClockStartAutoPilot(i).Width + 14
            '.imgHourOptions(i).ZOrder 0
            
            
            .imgSoundRowInfoOther(i).Left = playlistWidth - 180
            .imgSoundRowInfo(i).Left = playlistWidth - 150
             
            .imgSoundRowLoop(i).ZOrder 0
            
            
            .imgSoundRowSignal(i).Left = playlistWidth - 120
            .imgSoundRowMixMode(i).Left = playlistWidth - 104
            .imgSoundRowLoop(i).Left = .imgSoundRowMixMode(i).Left
            .imgSoundRowMixMode(i).ZOrder 0
            .lblClxSmall(i).Left = .imgSoundRowLoop(i).Left
            
            .imgSoundRowTA(i).Left = playlistWidth - 70
            .imgSoundRowREC(i).Left = .imgSoundRowTA(i).Left
            .imgSoundRowSWITCH(i).Left = .imgSoundRowTA(i).Left
            
            .imgSoundRowColorMini(i).Left = playlistWidth - 30
            .imgSoundRowColorMini(i).ZOrder 0
        Next i
        
        .lblPlaylistMove.Left = .imgSoundRowFlag(0).Left '143
        
        If toSetHeight = True Then .lblPlaylistMove.Height = playlistHeight
        
        If defMultiEnabled = 0 Then
            If .Width > 11010 Then
                .lblPlaylistMove.Width = .imgSoundRowWarning(0).Left - .lblPlaylistMove.Left        '!!! on normal width!!!
            Else
               .lblPlaylistMove.Width = .lblCue(0).Left - .lblPlaylistMove.Left       '!!! on small width!!!
            End If
        Else
             .lblPlaylistMove.Width = .lblSoundRowCopy(0).Left - .lblPlaylistMove.Left
        End If
        
        .lblPlaylistMove.ZOrder 0
        .lblPlaylistMove.BackStyle = 0
        
        .lnNextPlayed.x1 = 8
        .lnNextPlayed.x2 = playlistWidth
        
        If toSetHeight = True Then .shaAddItemPlace.Height = positionTop
        .shaAddItemPlace.Left = .imgPlaylistItem(0).Left
        .shaAddItemPlace.Width = .imgPlaylistItem(0).Left + .imgPlaylistItem(0).Width - 19
        .shaAddItemPlace.BorderColor = vbYellow
        .shaAddItemPlace.BackColor = vbYellow
        
        .shaDragPlace.Left = .imgPlaylistItem(0).Left
        .shaDragPlace.Width = .imgPlaylistItem(0).Width
      
        .asxButtonsContainer.top = .imgPlaylistItem(0).top
        .asxButtonsContainer.Left = .imgPlaylistItem(0).Left + .imgPlaylistItem(0).Width + 4
    End With
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPlaylistLayoutPositions: " & Err.Description & " " & Erl)
End Sub

Public Sub setPlaylistLayout_MultiChannel()
10    On Error GoTo ErrorHandler
          
          Dim i As Single
                             
20        With frm42Player
              If .cntPlaylistContainer.Width - 38 <= 0 Then Exit Sub
30            For i = 0 To PLAYLIST_ITEMS_MAX

                  '*****************************************************************
                  ' main element left positions
                  '*****************************************************************
                  ' width positions (depends on multi)
40                .imgSoundRowColor(i).Width = 8
50                .imgPlaylistItem(i).Width = .cntPlaylistContainer.Width - 38
60                .imgSoundRowFlag(i).Width = 8
                  '.imgSoundIsMissing(i).Width = 25
                  
70                .imgSoundRowColor(i).Left = 30
80                .imgStartMode(i).Left = 42
90                .imgSoundIsMissing(i).Left = 22
                  
100               .lblSoundRowTime1(i).Left = 60
110               .lblSoundRowTime2(i).Left = 60
                  
120               .imgSoundRowFlag(i).Left = 132
                  
130               .lblSoundRowPerformer(i).Left = 150
140               .lblSoundRowTitle(i).Left = 150
                  
                  
                  
150               .lblTotalTime(i).Left = .imgPlaylistItem(i).Width - 82
160               .lblPlayTime(i).Left = .lblTotalTime(i).Left

                  
                  
170               .lblSoundRowCopy(i).Left = .lblTotalTime(i).Left - 18
180               .lblSoundRowCopy(i).ZOrder 0
190               .imgSwitchOut(i).Left = .lblSoundRowCopy(i).Left
200               .imgSoundRowWarning(i).Left = .lblSoundRowCopy(i).Left
                  
210               .imgSoundRowMixMode(i).Left = .lblTotalTime(i).Left + .lblTotalTime(i).Width
220               .imgClockStartAutoPilot(i).Left = .lblTotalTime(i).Left
                  
230               .lblClx(i).Left = .imgSoundRowMixMode(i).Left
240               .lblCLXItems(i).Left = .imgSoundRowMixMode(i).Left
                  
          
                  
250               .lblClxSmall(i).top = .imgSoundRowLoop(i).top
260               .lblCLXItems(i).top = .lblClxSmall(i).top
                  
                  ' not visible
270               .imgHourOptions(i).Left = .imgClockStartAutoPilot(i).Left + .imgClockStartAutoPilot(i).Width + 200
280           Next i
              
290           .lblPlaylistMove.Left = .imgSoundRowFlag(0).Left
300           If defMultiEnabled = 0 Then
310               .lblPlaylistMove.Width = .imgSoundRowWarning(0).Left - .lblPlaylistMove.Left
320           Else
330               .lblPlaylistMove.Width = .lblSoundRowCopy(0).Left - .lblPlaylistMove.Left
340           End If
350           .lblPlaylistMove.ZOrder 0
360           .lblPlaylistMove.BackStyle = 0
              
370           .shaAddItemPlace.Left = .imgPlaylistItem(0).Left
380           .shaAddItemPlace.Width = .imgPlaylistItem(0).Left + .imgPlaylistItem(0).Width - 19
390           .shaAddItemPlace.BorderColor = vbYellow
400           .shaAddItemPlace.BackColor = vbYellow
              
410           .shaDragPlace.Left = .imgPlaylistItem(0).Left
420           .shaDragPlace.Width = .imgPlaylistItem(0).Width
430       End With
          
440   Exit Sub
ErrorHandler:
450       Call ErrorLogWrite("ERR", "setPlaylistLayout_MultiChannel: " & Err.Description & " " & Erl)
End Sub



Public Sub clearPlaylistTitles()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim performerFontSize As Integer
    Dim titleFontSize As Integer
            
    With frm42Player
    
        For i = 0 To PLAYLIST_ITEMS_MAX
            .imgSoundRowLoop(i).BorderStyle = 0: .imgSoundRowSignal(i).BorderStyle = 0: .imgSoundRowInfo(i).BorderStyle = 0: .imgSoundRowInfoOther(i).BorderStyle = 0: .imgSoundRowMixMode(i).BorderStyle = 0
            .imgTeaser(i).Left = .lblCLXItems(i).Left
            .imgTeaser(i).top = .imgSoundRowInfo(i).top
            .lblSoundRowTime1(i).Caption = ""
            .lblSoundRowTime2(i).Caption = ""
            .lblTotalTime(i).Caption = ""
            .lblPlayTime(i).Caption = ""
            
            .lblSoundRowPerformer(i).Caption = ""
            .lblSoundRowTitle(i).Caption = ""
            .lblClx(i).Visible = False
            .lblCLXItems(i).Visible = False
            .lblClxSmall(i).Visible = False
            .lblCue(i).Visible = False
            .lblCueTime(i).Visible = False
            .imgTeaser(i).Visible = False
            .imgRefresh(i).Visible = False
        Next i
    End With
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "clearPlaylistTitles: " & Err.Description & " " & Erl)
End Sub




