Attribute VB_Name = "modComPlaylistLayout"
Option Explicit

Public coeffHeight As Single

Public playlistHeightMin As Long ' playlist height in normal mode
Public playlistHeightMax As Long ' playlist height in extended mode

' soundbrowser with fadeeditor
Public browserContainerWidthMin As Long
Public browserContainerHeightMin As Long


Public flexGridMaxHeight As Integer

Public switchOutTop As Long
Public switchOutWidth As Long
Public switchOutHeight As Long
Public switchOutLeft As Long

Public multiChannelMode As Boolean
Public multiChannelWidth As Long



' a szep zold szin '&H0080FF80&
' timeleft halvany sarga '&H00C0FFFF&
' version regi narancsos'&H000080FF&
'&H0080FF80&

Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Const SM_CYCAPTION = 4
Private Const SM_CYBORDER = 6
Private Const SM_CXFRAME = 32
Private Const SM_CYFRAME = 33

Public defNonClientHeight As Single
Public defNonClinetWidth As Single

Public Function NonClientHeight() As Single
On Error GoTo ErrorHandler
    
    Dim FrameH As Single
    Dim CaptionH As Single
    Dim BorderH As Single
    
    FrameH = GetSystemMetrics(SM_CYFRAME)     ' Total height, Top + Bottom
    CaptionH = GetSystemMetrics(SM_CYCAPTION)
    BorderH = GetSystemMetrics(SM_CYBORDER)   ' Border around Client area
    NonClientHeight = FrameH + CaptionH + (BorderH * 2)
   
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "NonClientHeight: " & Err.Description & " " & Erl)
End Function

Public Function NonClientWidth() As Single
On Error GoTo ErrorHandler
    
    Dim FrameH As Single
    Dim CaptionH As Single
    Dim BorderH As Single
    
    'FrameH = GetSystemMetrics(SM_CYFRAME)     ' Total height, Top + Bottom
    'CaptionH = GetSystemMetrics(SM_CYCAPTION)
    BorderH = GetSystemMetrics(SM_CYBORDER)   ' Border around Client area
    NonClientWidth = (BorderH * 2)
   
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "NonClientWidth: " & Err.Description & " " & Erl)
End Function

Public Sub scalePicture(selPictureBox As PictureBox)
On Error GoTo ErrorHandler
    
    With selPictureBox
        .ScaleMode = 3
        .AutoRedraw = True
        .PaintPicture .Picture, 0, 0, .ScaleWidth, .ScaleHeight, 0, 0, .Picture.Width / 26.46, .Picture.Height / 26.46
        .AutoRedraw = False
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "scalePicture: " & Err.Description & " " & Erl)
End Sub

'Public Sub scalePicture2(selPictureBox As PictureBox)
'On Error GoTo ErrorHandler
'
'    With selPictureBox
'        .ScaleMode = 3
'        .AutoRedraw = True
'        .PaintPicture .Picture, 0, 0, .ScaleWidth, .ScaleHeight, 0, 0, .Picture.Width / 40, .Picture.Height / 40
'        .AutoRedraw = False
'    End With
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "scalePicture2: " & Err.Description & " " & Erl)
'End Sub

Public Function setPlaylistCorrectTop(callerIS As String, fontValue As Integer) As Integer
On Error GoTo ErrorHandler
    
    Select Case fontValue
        Case 8
            setPlaylistCorrectTop = 22
        Case 9
            setPlaylistCorrectTop = 22
        Case 10
            setPlaylistCorrectTop = 22
        Case 11
            setPlaylistCorrectTop = 20
        Case 12
            setPlaylistCorrectTop = 21
        Case 13
            setPlaylistCorrectTop = 22
        
        Case 14
            setPlaylistCorrectTop = 18
        Case 15
            setPlaylistCorrectTop = 18
        
        Case 16
            setPlaylistCorrectTop = 18
        
        Case 17
            setPlaylistCorrectTop = 16
        Case 18
            setPlaylistCorrectTop = 15
        Case 19
            setPlaylistCorrectTop = 14
        Case 20
            setPlaylistCorrectTop = 14
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPlaylistCorrectTop: " & Err.Description & " " & Erl)
End Function


Public Sub setPlaylistCorrectTopTwoLines(callerIS As String, fontValue As Integer)
On Error GoTo ErrorHandler
    
    Select Case fontValue
        Case 8
            defPlaylistCorrectTopPerformer_Songs = 12
            defPlaylistCorrectTop_Songs = 30
            defPlaylistCorrectTop_Version = 28
            
        Case 9
            defPlaylistCorrectTopPerformer_Songs = 12
            defPlaylistCorrectTop_Songs = 30
            defPlaylistCorrectTop_Version = 28
            
        Case 10
            defPlaylistCorrectTopPerformer_Songs = 11
            defPlaylistCorrectTop_Songs = 30
            defPlaylistCorrectTop_Version = 29
            
        Case 11
            defPlaylistCorrectTopPerformer_Songs = 9
            defPlaylistCorrectTop_Songs = 31
            defPlaylistCorrectTop_Version = 31
            
        Case 12
            defPlaylistCorrectTopPerformer_Songs = 8
            defPlaylistCorrectTop_Songs = 31
            defPlaylistCorrectTop_Version = 31
            
        Case 13
            defPlaylistCorrectTopPerformer_Songs = 8
            defPlaylistCorrectTop_Songs = 30
            defPlaylistCorrectTop_Version = 30
            
        Case 14
            defPlaylistCorrectTopPerformer_Songs = 7
            defPlaylistCorrectTop_Songs = 30
            defPlaylistCorrectTop_Version = 33
            
        Case 15
            defPlaylistCorrectTopPerformer_Songs = 5
            defPlaylistCorrectTop_Songs = 30
            defPlaylistCorrectTop_Version = 33
            
        Case 16
            defPlaylistCorrectTopPerformer_Songs = 4
            defPlaylistCorrectTop_Songs = 30
            defPlaylistCorrectTop_Version = 34
            
        Case 17
            defPlaylistCorrectTopPerformer_Songs = 2
            defPlaylistCorrectTop_Songs = 29
            defPlaylistCorrectTop_Version = 34
            
        Case 18
            defPlaylistCorrectTopPerformer_Songs = 1
            defPlaylistCorrectTop_Songs = 29
            defPlaylistCorrectTop_Version = 34
            
        Case 19
            defPlaylistCorrectTopPerformer_Songs = 0
            defPlaylistCorrectTop_Songs = 28
            defPlaylistCorrectTop_Version = 35
            
        Case 20
            defPlaylistCorrectTopPerformer_Songs = -1
            defPlaylistCorrectTop_Songs = 26
            defPlaylistCorrectTop_Version = 34
            
    End Select
    
    'defPlaylistCorrectTop_Songs=
    'defPlaylistCorrectTopPerformer_Songs=
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPlaylistCorrectTopTwoLines: " & Err.Description & " " & Erl)
End Sub

'*****************************************************************************************************
'*****************************************************************************************************
'*** AT START
'*****************************************************************************************************
'*****************************************************************************************************
Public Sub clearComponentsAtStart()
On Error GoTo ErrorHandler
    
    With frm42Player
        .cntOnAirCircle.BorderStyle = 0
        
        .lblElapsedDisplay.Caption = "" ' it has value during play
        .lblRemainDisplay.Visible = False   ' visible when track starts
        
        .lblDevice(1).Visible = False
        .lblDevice(2).Visible = False
        .lblDevice(3).Visible = False
        
        .lblInTrack(1).Caption = ""
        .lblInTrack(2).Caption = ""
        .lblInTrack(3).Caption = ""
        
        .lblTrack(1).Caption = ""
        .lblTrack(2).Caption = ""
        .lblTrack(3).Caption = ""
        
        .lblTrack(4).Caption = ""
        .lblTrack(5).Caption = ""
        .lblTrack(6).Caption = ""
          
        .lblTrackVersion(1).Caption = ""
        .lblTrackVersion(2).Caption = ""
        .lblTrackVersion(3).Caption = ""
        
        .lblTrackDropin(1).Caption = ""
        .lblTrackDropin(2).Caption = ""
        .lblTrackDropin(3).Caption = ""
        
        .lblTimeLeft(1).Caption = ""
        .lblTimeLeft(2).Caption = ""
        .lblTimeLeft(3).Caption = ""
        
        .lblTimeRight(1).Caption = ""
        .lblTimeRight(2).Caption = ""
        .lblTimeRight(3).Caption = ""
        
        .lblTrackInNext.Caption = ""
        
        Set .btnTrackCommands(0).Picture = .imlPlayButtonsMiddle.ListImages(14).Picture  ' Play A
        Set .btnTrackCommands(1).Picture = .imlPlayButtonsMiddle.ListImages(16).Picture  ' Play B
        Set .btnTrackCommands(2).Picture = .imlPlayButtonsMiddle.ListImages(2).Picture  ' xPlay
        Set .btnTrackCommands(3).Picture = .imlPlayButtonsMiddle.ListImages(3).Picture  ' stop
        
            
        Set .btnTrackCommands(4).Picture = .imlPlayButtonsMiddle.ListImages(7).Picture    ' unlocked white
            
        Set .btnTrackCommands(5).Picture = .imlPlayButtonsMiddle.ListImages(19).Picture    ' loop1
        Set .btnTrackCommands(6).Picture = .imlPlayButtonsMiddle.ListImages(19).Picture    ' loop2
        Set .btnTrackCommands(7).Picture = .imlPlayButtonsMiddle.ListImages(19).Picture    ' loop3
            
        Set .btnTrackCommands(8).Picture = .imlPlayButtonsMiddle.ListImages(18).Picture    ' clx1
        Set .btnTrackCommands(9).Picture = .imlPlayButtonsMiddle.ListImages(18).Picture    ' clx2
        Set .btnTrackCommands(10).Picture = .imlPlayButtonsMiddle.ListImages(18).Picture    ' clx3
       
        
        .btnTrackCommands(5).Visible = False
        .btnTrackCommands(6).Visible = False
        .btnTrackCommands(7).Visible = False
        
        .btnTrackCommands(8).Visible = False
        .btnTrackCommands(9).Visible = False
        .btnTrackCommands(10).Visible = False
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "clearComponentsAtStart: " & Err.Description & " " & Erl)
End Sub

Public Sub setPlaylistLayoutMainFrames(selScreenWidth As Long, selScreenHeight As Long)
On Error GoTo ErrorHandler
    
    Dim coeffLeft As Double
    Dim coeffRight As Double
    Dim coeffTopHeight As Double
    Dim coeffPlaylistHeight As Double
    
    Dim leftWidth As Long
    Dim rightWidth As Long
    
    Dim topHeight As Long
    Dim playlistHeight As Long
    Dim playlistHeightTEMP As Long
    
    Dim playlistHeightBoth As Long
    
    Dim i As Integer ' dynamically count height of playlist by soundrows
    Dim elementRowSize As Single
    Dim startPositionTop As Integer
    Dim positionTop As Integer
    
    ' left width
    ' 1280:921 = 100:X
    ' X = (921*100) / 1280
    ' X = 71.953125
    coeffLeft = 71.953125
    
    ' right width
    ' 1280:353 = 100:X
    ' X = (353*100) / 1280
    ' X = 27.578125
    coeffRight = 27.578125
       
    leftWidth = (selScreenWidth * coeffLeft) / 100 ' 921
    rightWidth = (selScreenWidth * coeffRight) / 100 ' 353
    
   
    
    ' top height
    ' 1024:169 = 100:X
    ' X = (169*100) / 1024
    ' X = 16.50390625
    coeffTopHeight = 16.50390625
    topHeight = 162 '168 '(selScreenHeight * coeffTopHeight) / 100 '169
    
    ' playlist height
    ' 1024:421 = 100:X
    ' X = (421*100) / 1024
    ' X = 41.11328125
    
    ' 1024:470 = 100:X
    ' X = (470*100) / 1024
    ' X = 45.8984375
    
    If selScreenHeight >= 1024 Then
        coeffPlaylistHeight = 45.8984375
    Else
        coeffPlaylistHeight = 41.11328125
    End If
    
    playlistHeightTEMP = (selScreenHeight * coeffPlaylistHeight) / 100 '294     ' ideal for later use
    
    startPositionTop = 1
    elementRowSize = 40 * coeffHeight
    positionTop = elementRowSize + 2  ' = 42
    
'    ' calculate playlist min
    For i = 0 To PLAYLIST_ITEMS_MAX
        playlistHeight = playlistHeight + positionTop
'        If playlistHeight > playlistHeightTEMP Then
'            soundRowsCountMin = i - 1
'            soundRowsCount = soundRowsCountMin   ' set for a later use
'            Exit For
'        End If
    Next i
         playlistHeightMax = playlistHeight
        playlistHeightMin = playlistHeightMax
    
    With frm42Player
    
    
        .cntOnairContainer.Height = topHeight
        .cntTopClockContainer.Height = topHeight
        .cntPlaylistContainer.Height = playlistHeightMax
        .cntTopContainer.Height = selScreenHeight - (.pctCaptionBar.Height + _
                                                      .cntOnairContainer.Height + _
                                                      .cntButtonContainer_Main.Height)
        
        
    End With
      
    With frm42Player
        'Debug.Print "case 5"
        
        .pctCaptionBar.Width = scrWidth
        .cntOnairContainer.Width = leftWidth
        .cntPlaylistContainer.Width = leftWidth
        .fraPlaylistBottom.Width = leftWidth
        
        
        ' timeline
        setTimelineLayout
        
        ' multiChannel components are visible
        showOrHideSomeMultiElements (True)
        
        .btnDayOfHours.Left = (leftWidth * Screen.TwipsPerPixelX) - .btnDayOfHours.Width
        
        .cntTopClockContainer.Width = rightWidth
        .cntTopContainer.Width = rightWidth
        .cntOptionsContainer.Width = rightWidth
        .imgOptionsContainer.Width = rightWidth - 20
        
        
        .cntOnairContainer.Left = 0: 'fix
        .cntPlaylistContainer.Left = 0 'fix
        
        .cntTopClockContainer.Left = leftWidth ' + 3 ' is 924 by 1280*1024
        .cntTopContainer.Left = leftWidth ' + 3
        .cntOptionsContainer.Left = leftWidth ' + 3
        
        .cntOnairContainer.top = .pctCaptionBar.Height
        .cntTopClockContainer.top = .pctCaptionBar.Height
        .asxDayButtonsContainer.top = topHeight + .pctCaptionBar.Height
        .cntPlaylistContainer.top = topHeight + .pctCaptionBar.Height + 45 '  height of timeline container 46-1 'is 196 by 1280*1024
        .cntTopContainer.top = topHeight + .pctCaptionBar.Height
        
        .fraPlaylistBottom.Left = 0
        
        .asxIntro.Left = (.cntPlaylistContainer.Width / 2) - (.asxIntro.Width / 2)
        .asxIntro.top = (.cntPlaylistContainer.Height / 2) - (.asxIntro.Height / 2)
        
        .pctQuestionPlayer.Left = (.cntPlaylistContainer.Width / 2) - (.pctQuestionPlayer.Width / 2)
        .pctQuestionPlayer.top = .cntPlaylistContainer.top + (.cntPlaylistContainer.Height / 2) - (.pctQuestionPlayer.Height / 2)
         
        
        'set components to top
        .txtSongIcon.ZOrder 0
        
        switchOutTop = .cntOptionsContainer.top
        switchOutWidth = .cntOptionsContainer.Width
        switchOutHeight = .cntOptionsContainer.Height
        switchOutLeft = .cntOptionsContainer.Left
    End With
        
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPlaylistLayloutMainFrames: " & Err.Description & " " & Erl)
End Sub

Public Sub setComponentsLayoutAtStart()
On Error GoTo ErrorHandler
    
      
    With frm42Player
        .imgClockBackground.Width = .cntTopClockContainer.Width - 20
       
         '*************************************************************************************
        '*** PLAY BUTTONS
        '*************************************************************************************
        
        .btnTrackCommands(0).BorderStyle = 0
        .btnTrackCommands(1).BorderStyle = 0
        .btnTrackCommands(2).BorderStyle = 0
        .btnTrackCommands(3).BorderStyle = 0
        .btnTrackCommands(4).BorderStyle = 0
        
        .btnTrackCommands(5).BorderStyle = 0
        .btnTrackCommands(6).BorderStyle = 0
        .btnTrackCommands(7).BorderStyle = 0
        
        .btnTrackCommands(8).BorderStyle = 0
        .btnTrackCommands(9).BorderStyle = 0
        .btnTrackCommands(10).BorderStyle = 0

        scalePicture .pctFixSettings
        
        
        ' if palyer already loaded, if size changed (example: multi player mode) show real modes!!!
        If playerIsLoaded = True Then Call .setLockedPicture(playerIsLocked, playerIsInManualJumpEmptyCLXMode)
        
        '*************************************************************************************
        '*** TOP ON AIR CONTROLS
        '*************************************************************************************
        Set .pctElapsedInfo.Picture = .imlOtherBackgrounds.ListImages(1).Picture
        Set .pctRemainInfo.Picture = .imlOtherBackgrounds.ListImages(1).Picture
        
        
        .pctLogo(0).Left = .imgOnairWindow.Left + .imgOnairWindow.Width - 114
   
        .pctLogo(1).top = .pctLogo(0).top: .pctLogo(2).top = .pctLogo(0).top
        .pctLogo(1).Width = .pctLogo(0).Width: .pctLogo(2).Width = .pctLogo(0).Width
        .pctLogo(1).Height = .pctLogo(0).Height: .pctLogo(2).Height = .pctLogo(0).Height
        .pctLogo(1).Left = .pctLogo(0).Left: .pctLogo(2).Left = .pctLogo(0).Left
        
        If .pctLogo(0).Picture.handle > 0 Then Call scalePicture(.pctLogo(0))
        If .pctLogo(1).Picture.handle > 0 Then Call scalePicture(.pctLogo(1))
        
        .shaLogo.Width = .pctLogo(0).Width + 3
        .shaLogo.Height = .shaLogo.Width
        .shaLogo.top = .pctLogo(0).top - 1
        .shaLogo.Left = .pctLogo(0).Left - 1
            
        .lblTrack(1).BackStyle = 0
        .lblTrack(2).BackStyle = 0
        .lblTrack(3).BackStyle = 0
        .lblTrack(4).BackStyle = 0
        .lblTrack(5).BackStyle = 0
        .lblTrack(6).BackStyle = 0
        
        .lblTrack(1).Height = 40
        .lblTrack(2).Height = 40
        .lblTrack(3).Height = 40
        
        .lblTime1(2).BackStyle = 0
        .lblTime2(2).BackStyle = 0
        .lblTime3(2).BackStyle = 0
        
        .lblTime1(2).Caption = ""
        .lblTime2(2).Caption = ""
        .lblTime3(2).Caption = ""
        
        .lblInTrack(1).BackStyle = 0
        .lblInTrack(2).BackStyle = 0
        .lblInTrack(3).BackStyle = 0
        
        .lblTrack(1).BackStyle = 0
        .lblTrack(2).BackStyle = 0
        .lblTrack(3).BackStyle = 0
        
        .lblTrack(4).BackStyle = 0
        .lblTrack(5).BackStyle = 0
        .lblTrack(6).BackStyle = 0
         
        .lblTrackVersion(1).BackStyle = 0
        .lblTrackVersion(2).BackStyle = 0
        .lblTrackVersion(3).BackStyle = 0
        
        .lblTimeLeft(1).BorderStyle = 0
        .lblTimeLeft(2).BorderStyle = 0
        .lblTimeLeft(3).BorderStyle = 0
        
        .lblTimeRight(1).BorderStyle = 0
        .lblTimeRight(2).BorderStyle = 0
        .lblTimeRight(3).BorderStyle = 0
        
        .pctLoopIs(4).Visible = False
        .pctLoopIs(5).Visible = False
        .pctLoopIs(6).Visible = False
          
        .lblTrackInNext.BackStyle = 0
        
        .cntPlaylistContainer.ZOrder 0
        .txtSongIcon.ZOrder 0
        
        .lblPlaylistMove.top = .imgPlaylistItem(0).top
        
        .lnNextPlayed.y1 = .imgPlaylistItem(1).top + .imgPlaylistItem(1).Height + 1
        .lnNextPlayed.y2 = .lnNextPlayed.y1

    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setComponentsLayoutAtStart: " & Err.Description & " " & Erl)
End Sub

Public Sub setRightComponentsLayoutPositions_AtStart()
On Error GoTo ErrorHandler
    
    With frm42Player

        .cntButtonContainer_Top.Width = .cntTopContainer.Width
        
        Call scalePicture(.cntButtonContainer_Top)
        
        .imgTabSelect(0).top = 0
        .imgTabSelect(1).top = .imgTabSelect(0).top
        .imgTabSelect(3).top = .imgTabSelect(0).top
        .imgTabSelect(4).top = .imgTabSelect(0).top
        .imgTabSelect(5).top = .imgTabSelect(0).top
        .imgTabSelect(8).top = .imgTabSelect(0).top
        
        .lblTabSelect(0).top = 14
        .lblTabSelect(1).top = .lblTabSelect(0).top
        .lblTabSelect(3).top = .lblTabSelect(0).top
        .lblTabSelect(4).top = .lblTabSelect(0).top
        .lblTabSelect(5).top = .lblTabSelect(0).top
        .lblTabSelect(8).top = .lblTabSelect(0).top
        

        .cntTopContainer_Mixette.Width = .cntTopContainer.Width
        .cntTopContainer_CLX.Width = .cntTopContainer.Width
        .cntTopContainer_LogEvents.Width = .cntTopContainer.Width
        .cntTopContainer_Text.Width = .cntTopContainer.Width
        .cntTopContainer_SwitchOut.Width = .cntTopContainer.Width
        .cntTopContainer_ReserveSongs.Width = .cntTopContainer.Width
        .cntTopContainer_Playlist.Width = .cntTopContainer.Width
        
        .cntTopContainer_Mixette.Left = 0
        .cntTopContainer_CLX.Left = 0
        .cntTopContainer_LogEvents.Left = 0
        .cntTopContainer_Text.Left = 0
        .cntTopContainer_SwitchOut.Left = 0
        .cntTopContainer_ReserveSongs.Left = 0
        .cntTopContainer_Playlist.Left = 0
        
        .cntTopContainer_Mixette.top = 52
        .cntTopContainer_CLX.top = 52
        .cntTopContainer_LogEvents.top = 52
        .cntTopContainer_Text.top = 52
        .cntTopContainer_SwitchOut.top = 52
        .cntTopContainer_ReserveSongs.top = 52
        .cntTopContainer_Playlist.top = 52
        
        ' mixette knobs
        .cntOptionsContainer_Mixette.top = 0
        .cntOptionsContainer_Mixette.BackColor = &H404040    '&H80000010
        
        ' playlist
        .imgPlaylistBackground.top = 0
        .imgPlaylistBackground.Left = 0
        
        .flxPlayFlex.Left = 0
        .flxPlayFlex.top = 6
        
        ' log
        .imgLogBackground.Left = 0
        .imgLogBackground.top = 8
        
        .txtSocketEvents.Left = 17
        .txtSocketEvents.top = 16
        
        
        ' reserve songs
        .imgReserveSongBackground.Left = 0
        .imgReserveSongBackground.top = 0
        
        .flxPlaylistReserve.top = 10
        .flxPlaylistReserve.Left = 4
         
         ' text
        .cntTopContainer_Text.BackColor = vbBlack
        .rtfTextInfo.Left = 4
        
        ' switchout
        '.cntTopContainer_SwitchOut.BackColor = vbBlack
        .imgSwitchOutBackground.Left = 0
        .imgSwitchOutBackground.top = 0
        .flxSwitchOut.top = 10
        .flxSwitchOut.Left = 4
  
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setRightComponentsLayoutPositions_AtStart: " & Err.Description & " " & Erl)
End Sub


'*******************************************************************************************************
'*******************************************************************************************************
'*** during resize
'*******************************************************************************************************
'*******************************************************************************************************

Public Sub setLayoutOnResize_Normal()
On Error GoTo ErrorHandler
    
    Dim playerHeight As Single
    Dim playerWidth As Single
    
    Dim playlistHeightVisible As Single
    Dim playlistWidthVisible As Single
    
    Dim topButtonFontSize As Integer
    
    With frm42Player
        
        
        If .WindowState <> 2 Then
             If .Width / Screen.TwipsPerPixelX < 1024 Then .Width = 1024 * Screen.TwipsPerPixelX
             If .Height / Screen.TwipsPerPixelY < 425 Then .Height = 425 * Screen.TwipsPerPixelY

             If .Width / Screen.TwipsPerPixelX > 1920 Then .Width = 1920 * Screen.TwipsPerPixelX
             If .Height / Screen.TwipsPerPixelY > 1080 Then .Height = 1080 * Screen.TwipsPerPixelY
            
            'If defMultiInUse = True Then scrWidth = scrWidth - (1000 / Screen.TwipsPerPixelX)
        End If
        
        
        playerHeight = (.Height - defNonClientHeight) / Screen.TwipsPerPixelY
        playerWidth = (.Width - defNonClinetWidth) / Screen.TwipsPerPixelX
        
        
        .cntPlaylistContainer.Height = playerHeight
        
          
        ' main buttons
        With .cntButtonContainer_Main
            .top = playerHeight - (.Height + 6)
            .ZOrder 0
        End With
        
       .pctCaptionBar.Width = playerWidth
       
        ' container with refresh, load playlist, settings and so on
        .cntOptionsContainer.top = .cntButtonContainer_Main.top - (.cntOptionsContainer.Height - 20)
        
        
        '.cntTopContainer.Width = rightWidth
        .cntOptionsContainer.Width = .cntTopContainer.Width
        .imgOptionsContainer.Width = .cntTopContainer.Width - 20
        .btnCancelSettings.Left = (.imgOptionsContainer.Left + .imgOptionsContainer.Width) - (.btnCancelSettings.Width + 20)
        
        playlistHeightVisible = playerHeight - (.cntTopContainer.top + .cntButtonContainer_Main.Height)
        setTopContainerElementsWidth playerWidth
        setOptionsComponentsLayoutPositions
        
        
        playlistWidthVisible = playerWidth - (.cntTopContainer.Width)
        
        .cntButtonContainer_Main.Left = playlistWidthVisible
        
        
        .cntPlaylistContainer.Width = playlistWidthVisible - 10
        .imgPlaylistMainBackgroundRightSide.Left = playlistWidthVisible - (.imgPlaylistMainBackgroundRightSide.Width) + 8
          
        .cntOnairContainer.Width = playlistWidthVisible
        .lblTrackInNext.Width = playlistWidthVisible
        
        
        ' timeline
        .asxDayButtonsContainer.Width = playlistWidthVisible
        .imgTimelineBackground.Width = playlistWidthVisible - 16
        setTimelineLayout
        
        ' multiChannel components are visible
        showOrHideSomeMultiElements (True)
        
        .asxIntro.Left = 50 + (.cntPlaylistContainer.Width / 2) - (.asxIntro.Width / 2)
        .asxIntro.top = (playlistHeightVisible / 2) - (.asxIntro.Height / 2)
        .asxIntro.ZOrder 0
        
        .pctQuestionPlayer.Left = (.cntPlaylistContainer.Width / 2) - (.pctQuestionPlayer.Width / 2)
        .pctQuestionPlayer.top = .cntPlaylistContainer.top + (playlistHeightVisible / 2) - (.pctQuestionPlayer.Height / 2)
        .pctQuestionPlayer.ZOrder 0
        
        .lblPlaylistMove.ZOrder 0
        
        ' black holder with station name
        With .fraPlaylistBottom
            .Left = 0
            .top = frm42Player.cntButtonContainer_Main.top
            .Width = frm42Player.cntPlaylistContainer.Width
            .ZOrder 0
        End With
        
        '.btnEditorMode(2).Left = (.fraPlaylistBottom.Width * Screen.TwipsPerPixelX) - (.btnEditorMode(2).Width + 100)
        '.btnEditorMode(1).Left = .btnEditorMode(2).Left - (.btnEditorMode(1).Width + 100)
        
        .lblRadioInPlaylist.Left = (.fraPlaylistBottom.Width * Screen.TwipsPerPixelX) - (.lblRadioInPlaylist.Width + 100)
         
        
        setTopControlElements playerWidth
        
        ' onair
        setOnAirContainerElements_Normal
        setOnAirContainerElements_Both
        
        .cntButtonContainer_Top.Width = .cntTopContainer.Width
        
        If .lblSwitchOutEdition.Visible = False Then
            .imgTabSelect(0).Width = (.cntButtonContainer_Top.Width / 5) - 4
        Else
            .imgTabSelect(0).Width = (.cntButtonContainer_Top.Width / 6) - 4
        End If
        
        .imgTabSelect(1).Width = .imgTabSelect(0).Width
        .imgTabSelect(3).Width = .imgTabSelect(0).Width
        .imgTabSelect(4).Width = .imgTabSelect(0).Width
        .imgTabSelect(5).Width = .imgTabSelect(0).Width
        .imgTabSelect(8).Width = .imgTabSelect(0).Width
        
        .imgTabSelect(0).Left = 0
        .imgTabSelect(1).Left = .imgTabSelect(0).Left + .imgTabSelect(0).Width + 2
        .imgTabSelect(3).Left = .imgTabSelect(1).Left + .imgTabSelect(1).Width + 2
        
        If .lblSwitchOutEdition.Visible = False Then
            .imgTabSelect(4).Visible = False
            .lblTabSelect(4).Visible = False
            .imgTabSelect(5).Left = .imgTabSelect(3).Left + .imgTabSelect(3).Width + 2
            .imgTabSelect(8).Left = .imgTabSelect(5).Left + .imgTabSelect(5).Width + 2
        Else
            .imgTabSelect(4).Visible = True
            .lblTabSelect(4).Visible = True
            .imgTabSelect(4).Left = .imgTabSelect(3).Left + .imgTabSelect(3).Width + 2
            .imgTabSelect(5).Left = .imgTabSelect(4).Left + .imgTabSelect(4).Width + 2
            .imgTabSelect(8).Left = .imgTabSelect(5).Left + .imgTabSelect(5).Width + 2
        End If
        
        .lblTabSelect(0).Left = .imgTabSelect(0).Left
        .lblTabSelect(1).Left = .imgTabSelect(1).Left
        .lblTabSelect(3).Left = .imgTabSelect(3).Left
        .lblTabSelect(4).Left = .imgTabSelect(4).Left
        .lblTabSelect(5).Left = .imgTabSelect(5).Left
        .lblTabSelect(8).Left = .imgTabSelect(8).Left
        
        .lblTabSelect(0).Width = .imgTabSelect(0).Width
        .lblTabSelect(1).Width = .imgTabSelect(1).Width
        .lblTabSelect(3).Width = .imgTabSelect(3).Width
        .lblTabSelect(4).Width = .imgTabSelect(4).Width
        .lblTabSelect(5).Width = .imgTabSelect(5).Width
        .lblTabSelect(8).Width = .imgTabSelect(8).Width
        
        Select Case .lblTabSelect(0).Width
            Case Is < 50
                topButtonFontSize = 8
            Case Is < 60
                topButtonFontSize = 9
            Case Is < 70
                topButtonFontSize = 10
            Case Else
                topButtonFontSize = 12
        End Select
        
        .lblTabSelect(0).Font.Size = topButtonFontSize
        .lblTabSelect(1).Font.Size = topButtonFontSize
        .lblTabSelect(3).Font.Size = topButtonFontSize
        .lblTabSelect(4).Font.Size = topButtonFontSize
        .lblTabSelect(5).Font.Size = topButtonFontSize
        .lblTabSelect(8).Font.Size = topButtonFontSize
        
        
        .cntTopContainer_Mixette.Width = .cntTopContainer.Width
        .cntTopContainer_CLX.Width = .cntTopContainer.Width
        .cntTopContainer_LogEvents.Width = .cntTopContainer.Width
        .cntTopContainer_Text.Width = .cntTopContainer.Width
        .cntTopContainer_SwitchOut.Width = .cntTopContainer.Width
        .cntTopContainer_ReserveSongs.Width = .cntTopContainer.Width
        .cntTopContainer_Playlist.Width = .cntTopContainer.Width
        
       
        ' text, playlist, clx and so on
        .cntTopContainer.Height = playerHeight - (.cntTopContainer.top + .cntButtonContainer_Main.Height)
        .cntTopContainer_CLX.Height = .cntTopContainer.Height - .cntButtonContainer_Top.Height
        .cntTopContainer_SwitchOut.Height = .cntTopContainer_CLX.Height
        .cntTopContainer_LogEvents.Height = .cntTopContainer_CLX.Height
        .cntTopContainer_Mixette.Height = .cntTopContainer_CLX.Height
        .cntTopContainer_Playlist.Height = .cntTopContainer_CLX.Height
        .cntTopContainer_ReserveSongs.Height = .cntTopContainer_CLX.Height
        .cntTopContainer_Text.Height = .cntTopContainer_CLX.Height - 20
        
        ' playlist
        .imgPlaylistBackground.Width = .cntTopContainer_Playlist.Width - 10
        .imgPlaylistBackground.Height = .cntTopContainer_Playlist.Height - 20
        .flxPlayFlex.Height = .cntTopContainer_Playlist.Height - 34
        flexGridMaxHeight = .flxPlayFlex.Height
        .flxPlayFlex.Width = .cntTopContainer.Width - 14
        resizePlaylist
        
        ' log
        .imgLogBackground.Width = .cntTopContainer_LogEvents.Width - 10
        .imgLogBackground.Height = .cntTopContainer_LogEvents.Height - 20
        .txtSocketEvents.Height = .cntTopContainer_Playlist.Height - 34
        .txtSocketEvents.Width = .cntTopContainer.Width - 34
        
        .btnHookOnAir.Left = .txtSocketEvents.Left + .txtSocketEvents.Width - (.btnHookOnAir.Width + 30)
        .btnHookOnAir.top = .txtSocketEvents.top + 10
        
        
        ' mixette knobs
        .cntOptionsContainer_Mixette.Width = .cntTopContainer_Mixette.Width * Screen.TwipsPerPixelX
        .cntOptionsContainer_Mixette.Height = .cntTopContainer.Height * Screen.TwipsPerPixelY
        
        setMixerComponentsLayout
        
        ' next holder
        .cntNextHolder.top = 70 + (.cntOptionsContainer_Mixette_Background.top + .cntOptionsContainer_Mixette_Background.Height) / Screen.TwipsPerPixelY
        .cntNextHolder.Width = .cntOptionsContainer_Mixette.Width
        
        If .cntTopContainer_Mixette.Height - (.cntNextHolder.top) > 10 Then
            .cntNextHolder.Height = .cntTopContainer_Mixette.Height - (.cntNextHolder.top)
        End If
                
        .lblNextDisplay.Width = .cntNextHolder.Width - 40
        .lblNextDisplay.Height = 100
        .lblNextFIX.Width = .cntNextHolder.Width
        .lblNextFIX.top = 85
        .lblNextDisplay.FontSize = 11
        .lblNextFIX.FontSize = 11
        
        ' reserve songs
        .imgReserveSongBackground.Width = .cntTopContainer_ReserveSongs.Width - 10
        .imgReserveSongBackground.Height = .cntTopContainer_ReserveSongs.Height - 20
        
        .flxPlaylistReserve.Height = .cntTopContainer_ReserveSongs.Height - 34
        .flxPlaylistReserve.Width = .cntTopContainer.Width - 20
        resizeReserveSongs
        
        ' switchout
        .imgSwitchOutBackground.Width = .imgReserveSongBackground.Width
        .imgSwitchOutBackground.Height = .imgReserveSongBackground.Height
        .flxSwitchOut.Height = .flxPlaylistReserve.Height - 40
        .flxSwitchOut.Width = .cntTopContainer.Width - 14
        .cmdSWFillSlaveWithLengths.Left = .flxSwitchOut.Left + .flxSwitchOut.Width - (.cmdSWFillSlaveWithLengths.Width + 10)
        .cmdSWFillSlaveWithLengths.top = .flxSwitchOut.top + .flxSwitchOut.Height + 10
        resizeSwitchOut
        
        
        ' text
        .rtfTextInfo.Height = .cntTopContainer_Playlist.Height - 30
        .rtfTextInfo.Width = .cntTopContainer.Width - 14
        
        
        ' clx
        .cntTopContainer_CLX_Buttons.top = .flxPlaylistReserve.Height - .cntTopContainer_CLX_Buttons.Height
        .flxCLXItems.Height = .cntTopContainer_CLX_Buttons.top
        .flxCLXItems.Width = .cntTopContainer.Width - 14
        
        .cntTopContainer_CLX_Buttons.Width = .cntTopContainer.Width
        .btnTopDisplay(3).Left = .cntTopContainer_CLX_Buttons.Width - 180
        .btnTopDisplay(2).Left = .cntTopContainer_CLX_Buttons.Width - 94
        
        setPlaylistLayoutPositions False
       
    End With
    
    restoreVisibleElements
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLayoutOnResize_Normal: " & Err.Description & " " & Erl)
End Sub

Private Sub setTopContainerElementsWidth(ByVal playerWidth As Long)
On Error GoTo ErrorHandler
    
    Dim coeffLeft As Double
    Dim coeffRight As Double
    Dim leftWidth As Single
    Dim rightWidth As Single
    
    Dim coeffTopHourWidth_MainHour As Double
    Dim coeffTopHourLeft_MainHour As Double
    Dim coeffTopHourHeight_MainHour As Double
    Dim coeffTopHourTop_MainHour As Double
    
    Dim coeffTopHourWidth_TimeCount As Double
    Dim coeffTopHourHeight_TimeCount As Double
    
    Dim coeffPlayButtonTop As Double
    Dim coeffPlayButtonWidth As Double
    Dim coeffPlayButtonHeight As Double
    Dim coeffPlayButtonSpace As Single
    
    Dim coeffLogoTop As Double
    Dim coeffLogoHeight As Double
    Dim coeffLogoLeft As Double
    
    Dim coeffSliderTop As Double
    Dim coeffSliderHeight As Double
    Dim coeffSliderWidth As Double
    Dim coeffSliderLeft As Double
    
    Dim coeffTrackFlagTop As Double
    Dim coeffTrackTitleWidth As Double
    Dim coeffTrackTitleTop As Double
    Dim coeffTrackVersionTop As Double
    
    Dim coeffTimeLeftTop As Double
    Dim coeffTimeLeftWidth As Double
    Dim coeffTimeRightTop As Double
    
    Dim coeffTimeClickTop As Double
    
    Dim coeffRemainTimeTop As Double
    
    ' nem fer ki a gomb
    Dim buttonTweekTop As Integer           ' default is 100
    Dim buttonTweekHeight As Integer
    Dim buttonTweekDistance As Integer      ' default is 100
    
    Dim i As Integer
    
    coeffLeft = 71.953125
    coeffRight = 27.578125
    
    leftWidth = (playerWidth * coeffLeft) / 100
    rightWidth = (playerWidth * coeffRight) / 100
    
    If rightWidth < 246 Then rightWidth = 246
    
    With frm42Player
  
  .cntTopClockContainer.Width = rightWidth
  .cntTopContainer.Width = rightWidth
  .cntOptionsContainer.Width = rightWidth
    
  
  
  .cntTopClockContainer.Left = playerWidth - rightWidth
  .cntTopContainer.Left = .cntTopClockContainer.Left
  .cntOptionsContainer.Left = .cntTopClockContainer.Left
  
  .imgClockBackground.Width = .cntTopClockContainer.Width - 20
  
  
  coeffTopHourWidth_MainHour = 58.356940509915
  coeffTopHourLeft_MainHour = 36.260623229461
  coeffTopHourHeight_MainHour = 34.3195266272189
  coeffTopHourTop_MainHour = 10.6508875739645
  coeffTopHourWidth_TimeCount = 28.89518413597
  coeffTopHourHeight_TimeCount = 10.64 '508875739644
  coeffPlayButtonTop = 56.8047337278106
  
  'coeffPlayButtonWidth = 18.1303116147308
  coeffPlayButtonWidth = 17.5
  
  coeffPlayButtonHeight = 37.8698224852071
  coeffPlayButtonSpace = 1.699716713881

  .pctTimeCounter.Width = 100
  
  If playerWidth > 1100 Then
      .lblTime.Left = .imgClockBackground.Left + .imgClockBackground.Width - (.lblTime.Width + 10)
  Else
      .lblTime.Left = .imgClockBackground.Left + .imgClockBackground.Width - .lblTime.Width + 10
  End If
        
        '*************************************************************************************
        '*** PLAY BUTTONS
        '*************************************************************************************
        buttonTweekDistance = 100
        buttonTweekTop = 100
        buttonTweekHeight = 100

'
        .btnTrackCommands(0).top = 60 'Int((.cntTopClockContainer.Height * coeffPlayButtonTop) / buttonTweekTop)
        .btnTrackCommands(1).top = .btnTrackCommands(0).top
        .btnTrackCommands(2).top = .btnTrackCommands(0).top
        .btnTrackCommands(3).top = .btnTrackCommands(0).top
        .btnTrackCommands(4).top = .btnTrackCommands(0).top
        
        .btnTrackCommands(5).top = .btnTrackCommands(0).top
        .btnTrackCommands(6).top = .btnTrackCommands(0).top
        .btnTrackCommands(7).top = .btnTrackCommands(0).top
        .btnTrackCommands(8).top = .btnTrackCommands(0).top
        .btnTrackCommands(9).top = .btnTrackCommands(0).top
        .btnTrackCommands(10).top = .btnTrackCommands(0).top



        .btnTrackCommands(0).Height = 88
        .btnTrackCommands(1).Height = .btnTrackCommands(0).Height
        .btnTrackCommands(2).Height = .btnTrackCommands(0).Height
        .btnTrackCommands(3).Height = .btnTrackCommands(0).Height
        .btnTrackCommands(4).Height = .btnTrackCommands(0).Height
        
        .btnTrackCommands(5).Height = .btnTrackCommands(0).Height
        .btnTrackCommands(6).Height = .btnTrackCommands(0).Height
        .btnTrackCommands(7).Height = .btnTrackCommands(0).Height
        
        .btnTrackCommands(8).Height = .btnTrackCommands(0).Height
        .btnTrackCommands(9).Height = .btnTrackCommands(0).Height
        .btnTrackCommands(10).Height = .btnTrackCommands(0).Height
          
        .btnTrackCommands(0).Width = (.imgClockBackground.Width / 5) - 12
        .btnTrackCommands(1).Width = .btnTrackCommands(0).Width
        .btnTrackCommands(2).Width = .btnTrackCommands(0).Width
        .btnTrackCommands(3).Width = .btnTrackCommands(0).Width
        .btnTrackCommands(4).Width = .btnTrackCommands(0).Width
        
        .btnTrackCommands(5).Width = .btnTrackCommands(0).Width
        .btnTrackCommands(6).Width = .btnTrackCommands(0).Width
        .btnTrackCommands(7).Width = .btnTrackCommands(0).Width
        
        .btnTrackCommands(8).Width = .btnTrackCommands(0).Width
        .btnTrackCommands(9).Width = .btnTrackCommands(0).Width
        .btnTrackCommands(10).Width = .btnTrackCommands(0).Width
'
        .btnTrackCommands(0).Left = 16
        .btnTrackCommands(1).Left = .btnTrackCommands(0).Left + .btnTrackCommands(0).Width + (.cntTopClockContainer.Width * coeffPlayButtonSpace / buttonTweekDistance)
        .btnTrackCommands(2).Left = .btnTrackCommands(1).Left + .btnTrackCommands(1).Width + (.cntTopClockContainer.Width * coeffPlayButtonSpace / buttonTweekDistance)
        .btnTrackCommands(3).Left = .btnTrackCommands(2).Left + .btnTrackCommands(2).Width + (.cntTopClockContainer.Width * coeffPlayButtonSpace / buttonTweekDistance)
        .btnTrackCommands(4).Left = .btnTrackCommands(3).Left + .btnTrackCommands(3).Width + (.cntTopClockContainer.Width * coeffPlayButtonSpace / buttonTweekDistance)
        
        ' loop buttons
        If .btnTrackCommands(5).Visible = True Then
            If playDevice(1) = 1 Then
                .btnTrackCommands(5).Left = .btnTrackCommands(0).Left
            Else
                .btnTrackCommands(5).Left = .btnTrackCommands(1).Left
            End If
        End If
        
        If .btnTrackCommands(6).Visible = True Then
            If playDevice(2) = 1 Then
                .btnTrackCommands(6).Left = .btnTrackCommands(0).Left
            Else
                .btnTrackCommands(6).Left = .btnTrackCommands(1).Left
            End If
        End If
        
        If .btnTrackCommands(7).Visible = True Then
            If playDevice(3) = 1 Then
                .btnTrackCommands(7).Left = .btnTrackCommands(0).Left
            Else
                .btnTrackCommands(7).Left = .btnTrackCommands(1).Left
            End If
        End If
        
        ' clx buttons
        If .btnTrackCommands(8).Visible = True Then
            If playDevice(1) = 1 Then
                .btnTrackCommands(8).Left = .btnTrackCommands(0).Left
            Else
                .btnTrackCommands(8).Left = .btnTrackCommands(1).Left
            End If
        End If
        
        If .btnTrackCommands(9).Visible = True Then
            If playDevice(2) = 1 Then
                .btnTrackCommands(9).Left = .btnTrackCommands(0).Left
            Else
                .btnTrackCommands(9).Left = .btnTrackCommands(1).Left
            End If
        End If
        
        If .btnTrackCommands(10).Visible = True Then
            If playDevice(3) = 1 Then
                .btnTrackCommands(10).Left = .btnTrackCommands(0).Left
            Else
                .btnTrackCommands(10).Left = .btnTrackCommands(1).Left
            End If
        End If
        
     End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setTopContainerElementsWidth: " & Err.Description & " " & Erl)
End Sub

Public Sub setTopControlElements(ByVal playerWidth As Long)
On Error GoTo ErrorHandler
    
    With frm42Player

        .pctCaptionBar.Width = playerWidth
'        '*************************************************************************************
'        '*** TOP CONTROL BUTTONS
'        '*************************************************************************************
        .btnWindow(0).Left = .pctCaptionBar.Width - 100
        .btnWindow(1).Left = .btnWindow(0).Left + .btnWindow(0).Width + 3
        .btnWindow(2).Left = .btnWindow(1).Left + .btnWindow(1).Width + 4


        .imgOnairPlayer.Left = .pctCaptionBar.Width - 200
        .imgEditorPlayer.Left = .imgOnairPlayer.Left
        .imgOnlineEditorPlayer.Left = .imgOnairPlayer.Left
        
        If multiChannelMode = False Then
            .btnWideModeSB_FE_Visible.Left = .imgOnairPlayer.Left - (.btnWideModeSB_FE_Visible.Width + 20)
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setTopControlElements: " & Err.Description & " " & Erl)
End Sub

Public Sub setOnAirContainerElements_Normal()
On Error GoTo ErrorHandler
    
    Dim coeffLogoLeft As Double
    Dim coeffSliderTop As Double
    
    Dim fontSizeTime As Integer
    Dim fontSizeDevice As Integer
    Dim widthSizeDevice As Integer
    
    Dim fontSizePerformer As Integer
    Dim fontSizeTitle As Integer
    Dim fontSizeVersion As Integer

    coeffLogoLeft = 3.58306188925081
    coeffSliderTop = 49.7041420118343
    
    With frm42Player
        .imgOnairWindow.Width = .cntOnairContainer.Width - 36
        .imgOnairWindowRightSide.Width = 173
        .imgOnairWindowRightSide.Left = .cntOnairContainer.Width - (.imgOnairWindowRightSide.Width + 10)
        
        '*************************************************************************************
        '*** TOP ON AIR CONTROLS
        '*************************************************************************************
        .lblPlaylistRadioInfo.Left = 328
        
        .pctLogo(0).Left = .imgOnairWindow.Left + .imgOnairWindow.Width - 106
   
        .pctLogo(1).top = .pctLogo(0).top: .pctLogo(2).top = .pctLogo(0).top
        .pctLogo(1).Width = .pctLogo(0).Width: .pctLogo(2).Width = .pctLogo(0).Width
        .pctLogo(1).Height = .pctLogo(0).Height: .pctLogo(2).Height = .pctLogo(0).Height
        .pctLogo(1).Left = .pctLogo(0).Left: .pctLogo(2).Left = .pctLogo(0).Left
        
        If .pctLogo(0).Picture.handle > 0 Then Call scalePicture(.pctLogo(0))
        If .pctLogo(1).Picture.handle > 0 Then Call scalePicture(.pctLogo(1))
        
        .shaLogo.Width = .pctLogo(0).Width + 3
        .shaLogo.Height = .shaLogo.Width
        .shaLogo.top = .pctLogo(0).top - 1
        .shaLogo.Left = .pctLogo(0).Left - 1
        
        ' track name
        .lblBigInfo(0).top = (.cntOnairContainer.Height * coeffSliderTop) / 100
        .lblBigInfo(0).Left = .pctLogo(0).Left - (40 + ((.cntOnairContainer.Width * coeffLogoLeft) / 200)) ' half of logo right distance :-)
        .lblBigInfo(0).Width = 40
        
        ' track labels
        .imgDividers(0).Left = 162
        
        
        ' device
        
        .lblDevice(1).top = .lblTrack(1).top + 3
        
        ' display time
        '******************************************************************************
        'WriteLog "cntOnairContainer.Width: " & .cntOnairContainer.Width
        
        Select Case .cntOnairContainer.Width
            Case Is > 1100
                .imgDividers(1).Left = .cntOnairContainer.Width - 450
                .imgDividers(2).Left = .cntOnairContainer.Width - 290
                
                fontSizePerformer = 22
                fontSizeTitle = 18
                fontSizeVersion = 14
                
                widthSizeDevice = 28
                fontSizeDevice = 18
                
                fontSizeTime = 28
            Case Is > 900
                .imgDividers(1).Left = .cntOnairContainer.Width - 415
                .imgDividers(2).Left = .cntOnairContainer.Width - 275
                
                fontSizePerformer = 20
                fontSizeTitle = 16
                fontSizeVersion = 13
                
                widthSizeDevice = 24
                fontSizeDevice = 16
                
                fontSizeTime = 26
            Case Is > 800
                .imgDividers(1).Left = .cntOnairContainer.Width - 380
                .imgDividers(2).Left = .cntOnairContainer.Width - 255
                
                fontSizePerformer = 18
                fontSizeTitle = 14
                fontSizeVersion = 12
                
                widthSizeDevice = 24
                fontSizeDevice = 16
                
                fontSizeTime = 22
            Case Else
                .imgDividers(1).Left = .cntOnairContainer.Width - 360
                .imgDividers(2).Left = .cntOnairContainer.Width - 250
                
                fontSizePerformer = 16
                fontSizeTitle = 13
                fontSizeVersion = 11
                
                widthSizeDevice = 20
                fontSizeDevice = 12
                
                fontSizeTime = 20
        End Select
        
        If .lblTimeLeft(1).Font.Size <> fontSizeTime Then
            .lblTimeLeft(1).Font.Size = fontSizeTime
            .lblTimeLeft(2).Font.Size = fontSizeTime
            .lblTimeLeft(3).Font.Size = fontSizeTime
            
            .lblTimeRight(1).Font.Size = fontSizeTime
            .lblTimeRight(2).Font.Size = fontSizeTime
            .lblTimeRight(3).Font.Size = fontSizeTime
            
            .lblDevice(1).Width = widthSizeDevice: .lblDevice(1).Height = widthSizeDevice
            .lblDevice(2).Width = widthSizeDevice: .lblDevice(2).Height = widthSizeDevice
            .lblDevice(3).Width = widthSizeDevice: .lblDevice(3).Height = widthSizeDevice
            
            .lblDevice(1).Font.Size = fontSizeDevice
            .lblDevice(2).Font.Size = fontSizeDevice
            .lblDevice(3).Font.Size = fontSizeDevice
            
            .lblTrack(1).Font.Size = fontSizePerformer
            .lblTrack(2).Font.Size = fontSizePerformer
            .lblTrack(3).Font.Size = fontSizePerformer
            .lblTrack(1).Height = fontSizePerformer * 1.7
            .lblTrack(2).Height = .lblTrack(1).Height
            .lblTrack(3).Height = .lblTrack(1).Height
            
            .lblTrack(4).Font.Size = fontSizeTitle
            .lblTrack(5).Font.Size = fontSizeTitle
            .lblTrack(6).Font.Size = fontSizeTitle
            .lblTrack(4).Height = fontSizeTitle * 1.7
            .lblTrack(5).Height = .lblTrack(4).Height
            .lblTrack(6).Height = .lblTrack(4).Height
            
            .lblTrackVersion(1).Font.Size = fontSizeVersion
            .lblTrackVersion(2).Font.Size = fontSizeVersion
            .lblTrackVersion(3).Font.Size = fontSizeVersion
            .lblTrackVersion(1).Height = fontSizeVersion * 1.7
            .lblTrackVersion(2).Height = .lblTrackVersion(1).Height
            .lblTrackVersion(3).Height = .lblTrackVersion(1).Height
            
            .lblTime1(2).Font.Size = fontSizeVersion
            .lblTime2(2).Font.Size = fontSizeVersion
            .lblTime3(2).Font.Size = fontSizeVersion
            '.lblTime1(2).Height = fontSizeVersion * 1.7
            '.lblTime2(2).Height = .lblTime1(2).Height
            '.lblTime3(2).Height = .lblTime1(2).Height
            
            .lblInTrack(1).Font.Size = fontSizeVersion
            .lblInTrack(2).Font.Size = fontSizeVersion
            .lblInTrack(3).Font.Size = fontSizeVersion
            .lblInTrack(1).Height = fontSizeVersion * 1.7
            .lblInTrack(2).Height = .lblInTrack(1).Height
            .lblInTrack(3).Height = .lblInTrack(1).Height
        End If
        
        .lblDevice(1).Left = .imgDividers(0).Left + .imgDividers(0).Width + 1
        .lblTrack(1).Left = .lblDevice(1).Left + .lblDevice(1).Width + 3
        
        .pctElapsedInfo.Left = .imgDividers(1).Left + .imgDividers(1).Width + 1
        .pctRemainInfo.Left = .imgDividers(2).Left + .imgDividers(2).Width + 1
        
        ' different size and position in normal (not multi) mode
        .pctElapsedInfo.Width = .imgDividers(2).Left - .pctElapsedInfo.Left
        .pctRemainInfo.Width = .pctLogo(0).Left - (.pctRemainInfo.Left + 2)
        
         
        .pctElapsedInfo.Height = 80
        .pctRemainInfo.Height = 80
        
        .pctElapsedInfo.top = 16
        .pctRemainInfo.top = 16
        
        .lblTimeLeft(1).top = 40
        .lblTimeLeft(2).top = .lblTimeLeft(1).top
        .lblTimeLeft(3).top = .lblTimeLeft(1).top
        
        .lblTimeRight(1).top = 40
        .lblTimeRight(2).top = .lblTimeRight(1).top
        .lblTimeRight(3).top = .lblTimeRight(1).top
        
        
        ' elapsed time
        .lblTimeLeft(1).Left = .lblElapsedDisplay.Left
        
        ' remain time
        .lblTimeRight(1).Left = .lblRemainDisplay.Left
        
         ' track 1,2,3 width
        .lblTrack(1).Width = .imgDividers(1).Left - .lblTrack(1).Left
        .lblNetRadio.Left = .lblDevice(1).Left
        .lblNetRadio.Width = .lblTrack(1).Width

        
        
        '******************************************************************************
      
        ' system buttons
        .btnNetwork(13).Left = .imgOnairWindow.Left + .imgOnairWindow.Width - 30
        .btnNetwork(12).Left = .btnNetwork(13).Left - 35
        .btnNetwork(11).Left = .btnNetwork(12).Left - 35
        .btnNetwork(14).Left = .btnNetwork(11).Left - 35
        .btnNetwork(10).Left = .btnNetwork(14).Left - 35
        .btnNetwork(15).Left = .btnNetwork(10).Left - 35
                                
        .lblLocalMode.Left = .imgDividers(0).Left + 4
        .lblLocalMode.top = .cntOnairContainer.top + 28  '(.cntOnairContainer.Height / 2) - (.lblLocalMode.Height / 2)
        .lblLocalMode.Width = 257
                                
    End With

    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setOnAirContainerElements_Normal: " & Err.Description & " " & Erl)
End Sub

Private Function setLabelHeightBySize(labelSize As Single)
On Error GoTo ErrorHandler
    
    'setLabelHeightBySize = labelsize*
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLabelHeightBySize: " & Err.Description & " " & Erl)
End Function

Public Sub setOnAirContainerElements_Both()
On Error GoTo ErrorHandler
    
    With frm42Player
        ' track 1,2,3
        .lblTrack(2).Left = .lblTrack(1).Left
        .lblTrack(3).Left = .lblTrack(1).Left
        .lblTrack(2).top = .lblTrack(1).top
        .lblTrack(3).top = .lblTrack(1).top
        
        ' device
        .lblDevice(2).Left = .lblDevice(1).Left
        .lblDevice(3).Left = .lblDevice(1).Left
        .lblDevice(2).top = .lblDevice(1).top
        .lblDevice(3).top = .lblDevice(1).top
        
        ' elapsed time
        .lblTimeLeft(2).Left = .lblTimeLeft(1).Left
        .lblTimeLeft(3).Left = .lblTimeLeft(1).Left
        .lblTimeLeft(2).top = .lblTimeLeft(1).top
        .lblTimeLeft(3).top = .lblTimeLeft(1).top
        
        ' remain time
        .lblTimeRight(2).Left = .lblTimeRight(1).Left
        .lblTimeRight(3).Left = .lblTimeRight(1).Left
        .lblTimeRight(2).top = .lblTimeRight(1).top
        .lblTimeRight(3).top = .lblTimeRight(1).top
        
        ' track performer 1,2,3 width
        .lblTrack(2).Width = .lblTrack(1).Width
        .lblTrack(3).Width = .lblTrack(1).Width
        
        ' track title
        .lblTrack(4).Left = .lblTrack(1).Left
        .lblTrack(5).Left = .lblTrack(1).Left
        .lblTrack(6).Left = .lblTrack(1).Left
        
        .lblTrack(4).Width = .lblTrack(1).Width
        .lblTrack(5).Width = .lblTrack(1).Width
        .lblTrack(6).Width = .lblTrack(1).Width
        
        ' version
        .lblTrackVersion(1).Left = .lblTrack(1).Left
        .lblTrackVersion(2).Left = .lblTrack(1).Left
        .lblTrackVersion(3).Left = .lblTrack(1).Left
        
        .lblTrackVersion(1).Width = .lblTrack(1).Width
        .lblTrackVersion(2).Width = .lblTrack(1).Width
        .lblTrackVersion(3).Width = .lblTrack(1).Width
        
        ' dropin
        .lblTrackDropin(1).Left = .lblTrackVersion(1).Left
        .lblTrackDropin(2).Left = .lblTrackDropin(1).Left
        .lblTrackDropin(3).Left = .lblTrackDropin(1).Left
        
        .lblTrackDropin(1).Width = .lblTrackVersion(1).Width
        .lblTrackDropin(2).Width = .lblTrackDropin(1).Width
        .lblTrackDropin(3).Width = .lblTrackDropin(1).Width
        
        ' dropin time, clx itemcount
        .lblTime1(2).Left = .lblTrack(1).Left
        .lblTime2(2).Left = .lblTime1(2).Left
        .lblTime3(2).Left = .lblTime1(2).Left
        
        .lblTime1(2).top = .lblTrackVersion(1).top
        .lblTime2(2).top = .lblTime1(2).top
        .lblTime3(2).top = .lblTime1(2).top
        
        ' clx, dropin title
        ' clx, signal title
        .lblInTrack(1).Left = .lblTime1(2).Left + .lblTime1(2).Width + 4
        .lblInTrack(2).Left = .lblInTrack(1).Left
        .lblInTrack(3).Left = .lblInTrack(1).Left
        
        .lblInTrack(1).top = .lblTrackVersion(1).top
        .lblInTrack(2).top = .lblInTrack(1).top
        .lblInTrack(3).top = .lblInTrack(1).top
        
        '.lblPlaylistRadioInfo.Caption = .lblTime1(2).Caption & " " & .lblTime2(2).Caption & " " & .lblTime3(2).Caption
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setOnAirContainerElements_Both: " & Err.Description & " " & Erl)
End Sub


Public Sub setTimelineLayout()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim oneDayButtonWidth As Single
    
    With frm42Player
        
        .asxDayButtonsContainer_Today.Visible = True
        
        .asxDayButtonsContainer_Today.Width = .asxDayButtonsContainer.Width - 24 - 20
        .asxDayButtonsContainer_Tomorrow.Width = .asxDayButtonsContainer_Today.Width
        
        .btnDayOfHours.Left = .asxDayButtonsContainer_Today.Left + .asxDayButtonsContainer_Today.Width
        
        .asxDayButtonsContainer_Today.top = .imgTimelineBackground.top
        .asxDayButtonsContainer_Tomorrow.top = .imgTimelineBackground.top
        
        .asxDayButtonsContainer_Today.Height = .imgTimelineBackground.Height
        .asxDayButtonsContainer_Tomorrow.Height = .imgTimelineBackground.Height
        
        
        .asxDayButtonsContainer_Today.Left = 12
        .asxDayButtonsContainer_Tomorrow.Left = 12
        
        oneDayButtonWidth = (.asxDayButtonsContainer_Today.Width * Screen.TwipsPerPixelX) / 24     ' 60 is first buttons offset on left size
        .btnGotoToHourToday(0).Left = 60
        .btnGotoToHourTomorrow(0).Left = 60

        For i = 0 To 23
            .btnGotoToHourToday(i).Width = oneDayButtonWidth
            .btnGotoToHourTomorrow(i).Width = oneDayButtonWidth
            .btnGotoToHourToday(i).Font.name = "Arial"
            .btnGotoToHourTomorrow(i).Font.name = "Arial"
            .btnGotoToHourToday(i).Font.Size = 8
            .btnGotoToHourTomorrow(i).Font.Size = 8
            
            If i > 0 Then
                .btnGotoToHourToday(i).Left = .btnGotoToHourToday(i - 1).Left + oneDayButtonWidth
                .btnGotoToHourTomorrow(i).Left = .btnGotoToHourToday(i).Left
            End If
        Next i
       
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setTimelineLayout: " & Err.Description & " " & Erl)
End Sub

Public Sub setPlaylistTimeColor(setMode As String)
On Error GoTo ErrorHandler

    Dim foreColor As Long
    Dim i As Integer
    
    If setMode = "real" Then
        foreColor = &HFFFF00
    Else
        foreColor = &HFFFFFF
    End If
    
    With frm42Player
        For i = 0 To PLAYLIST_ITEMS_MAX
            .lblSoundRowTime1(i).foreColor = foreColor
        Next i
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPlaylistTimeColor: " & Err.Description & " " & Erl)
End Sub

Private Function setPlayStartTimeNowFontSize(selHeight As Integer)
On Error GoTo ErrorHandler
    
    If selHeight <= 10 Then
        setPlayStartTimeNowFontSize = 7
    ElseIf selHeight <= 12 Then
        setPlayStartTimeNowFontSize = 8
    ElseIf selHeight <= 14 Then
        setPlayStartTimeNowFontSize = 9
    ElseIf selHeight <= 20 Then
        setPlayStartTimeNowFontSize = 10
    ElseIf selHeight <= 24 Then
        setPlayStartTimeNowFontSize = 11
    ElseIf selHeight <= 30 Then
        setPlayStartTimeNowFontSize = 12
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPlayStartTimeNowFontSize: " & Err.Description & " " & Erl)
End Function




Public Sub highlightThisPlayButton(Index As Integer)
On Error GoTo ErrorHandler
    
    With frm42Player
        '.shaPlayButtons(Index).Visible = True
        '.shaPlayButtons(Index).BorderColor = &HFFFF80
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "highlightThisPlayButton: " & Err.Description & " " & Erl)
End Sub

Public Sub setThisPlayButtonActual(actionIs As String, device As Integer, calledFrom As String)
On Error GoTo ErrorHandler
    
    'actionIs: "play", "stop-all", "stop-this", "idle"
    'If device = 2 Then WriteLog "2!!! setThisPlayButtonActual: " & actionIs & " " & calledFrom
    
    'If actionIs = "stop-this" Then WriteLog "setThisPlayButtonActual " & actionIs & " device: " & device & " " & calledFrom
    
    ' inactive:
    '.imlPlayButtons.ListImages(1).Picture    ' play
    '.imlPlayButtons.ListImages(2).Picture    ' xplay
    '.imlPlayButtons.ListImages(3).Picture    ' stop
    
    
    ' active:
    '.imlPlayButtons.ListImages(10).Picture    ' play
    '.imlPlayButtons.ListImages(11).Picture    ' xplay
    '.imlPlayButtons.ListImages(12).Picture    ' stop
    
    ' buttons:
    '.btnTrackCommands(0) ' Play A
    '.btnTrackCommands(1) ' Play B
    '.btnTrackCommands(2) ' xPlay
    '.btnTrackCommands(3) ' stop
              
    
    With frm42Player
        Select Case actionIs
            
            Case "play"
                If device = 1 Then
                    If .btnTrackCommands(0).Tag <> "on" Then
                        Set .btnTrackCommands(0).Picture = .imlPlayButtonsMiddle.ListImages(15).Picture ' play A
                        .btnTrackCommands(0).Refresh
                        .btnTrackCommands(0).Tag = "on"
                    End If
                Else
                    If .btnTrackCommands(1).Tag <> "on" Then
                        Set .btnTrackCommands(1).Picture = .imlPlayButtonsMiddle.ListImages(17).Picture ' play B
                        .btnTrackCommands(1).Refresh
                        .btnTrackCommands(1).Tag = "on"
                    End If
                End If
            
            Case "stop-all", "idle"
                If .btnTrackCommands(0).Tag <> "off" Then
                    Set .btnTrackCommands(0).Picture = .imlPlayButtonsMiddle.ListImages(14).Picture      ' play A
                    .btnTrackCommands(0).Tag = "off"
                    .btnTrackCommands(0).Refresh
                    
                    processSendSerialOutputByDevice "stop", 1, "setThisPlayButtonActual"
                End If
                
                If .btnTrackCommands(1).Tag <> "off" Then
                    Set .btnTrackCommands(1).Picture = .imlPlayButtonsMiddle.ListImages(16).Picture      ' play B
                    .btnTrackCommands(1).Tag = "off"
                    .btnTrackCommands(1).Refresh
                    
                    processSendSerialOutputByDevice "stop", 2, "setThisPlayButtonActual"
                End If
                
                'processSendSerialOutputByDevice "stop", 0, "setThisPlayButtonActual"
            
            Case "stop-this"
                'WriteLog "stop-this: " & calledFrom
                ' stop only if these cases:
                ' is not in idle (in idle already stoped)
                ' used different devices A/B
                'If playerIsInIdleMode = False Then
                    If device = 1 Then
                        If .btnTrackCommands(0).Tag <> "off" Then
                            Set .btnTrackCommands(0).Picture = .imlPlayButtonsMiddle.ListImages(14).Picture
                            .btnTrackCommands(0).Tag = "off"
                            .btnTrackCommands(0).Refresh
                            
                            Select Case calledFrom
                                Case "clearTrack1", "clearTrack2", "clearTrack3"
                                    If blnAllowFadeEditorStop = True Then
                                        blnAllowFadeEditorStop = False  'reset
                                        processSendSerialOutputByDevice "stop", 1, "setThisPlayButtonActual"
                                    End If
                                Case Else
                                    processSendSerialOutputByDevice "stop", 1, "setThisPlayButtonActual"
                            End Select
                        End If
                    Else
                        If .btnTrackCommands(1).Tag <> "off" Then
                            Set .btnTrackCommands(1).Picture = .imlPlayButtonsMiddle.ListImages(16).Picture
                            .btnTrackCommands(1).Tag = "off"
                            .btnTrackCommands(1).Refresh
                            
                            Select Case calledFrom
                                Case "clearTrack1", "clearTrack2", "clearTrack3"
                                    If blnAllowFadeEditorStop = True Then
                                        blnAllowFadeEditorStop = False  'reset
                                        processSendSerialOutputByDevice "stop", 2, "setThisPlayButtonActual"
                                    End If
                                Case Else
                                    processSendSerialOutputByDevice "stop", 2, "setThisPlayButtonActual"
                            End Select
                        End If
                    End If
                'End If
        End Select
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setThisPlayButtonActual: " & Err.Description & " " & Erl)
End Sub


Public Sub setOptionsComponentsLayoutPositions()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim mainButtonWidth As Integer
    Dim blankButtonWidth As Integer
    
    With frm42Player
        
        ' main buttons
        .cntButtonContainer_Main.Left = .cntOptionsContainer.Left
        .cntButtonContainer_Main.Width = .cntOptionsContainer.Width
    
         .imgMainButoonsHolder.Left = (.cntButtonContainer_Main.Width / 2) - (.imgMainButoonsHolder.Width / 2)
        
         .cmdMainButton(1).Left = .imgMainButoonsHolder.Left + 15
         .cmdMainButton(2).Left = .cmdMainButton(1).Left + .cmdMainButton(1).Width + 15
         .cmdMainButton(3).Left = .cmdMainButton(2).Left + .cmdMainButton(2).Width + 15
         .cmdMainButton(5).Left = .cmdMainButton(3).Left + .cmdMainButton(3).Width + 15
         .cmdMainButton(4).Left = .cmdMainButton(5).Left + .cmdMainButton(5).Width + 15
         .cmdMainButton(6).Left = .cmdMainButton(4).Left + .cmdMainButton(4).Width + 15
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setOptionsComponentsLayoutPositions: " & Err.Description & " " & Erl)
    Resume Next
End Sub

Public Sub setMixerComponentsLayout_AtStart()
On Error GoTo ErrorHandler
    
    Dim componentTop As Integer
    
    With frm42Player
        .imgMixerWindow.Left = 0
        .imgMixerWindow.top = 0
        
        .asxTrackMixer(1).top = 200
        
        componentTop = .asxTrackMixer(1).top + 360
        
        .asxLedHolder(1).top = componentTop
        .asxLedHolder(4).top = componentTop
        .asxLedHolder(2).top = componentTop
        .asxLedHolder(5).top = componentTop
        .asxLedHolder(3).top = componentTop
        .asxLedHolder(6).top = componentTop
        .asxLedHolder(7).top = componentTop
        .asxLedHolder(10).top = componentTop
        
        .LevelMeterTrack_L(1).top = 10
        .LevelMeterTrack_R(1).top = 10
        .LevelMeterTrack_L(4).top = 10
        .LevelMeterTrack_R(4).top = 10
        .LevelMeterTrack_L(2).top = 10
        .LevelMeterTrack_R(2).top = 10
        .LevelMeterTrack_L(5).top = 10
        .LevelMeterTrack_R(5).top = 10
        .LevelMeterTrack_L(3).top = 10
        .LevelMeterTrack_R(3).top = 10
        .LevelMeterTrack_L(6).top = 10
        .LevelMeterTrack_R(6).top = 10
        .LevelMeterTrack_L(7).top = 10
        .LevelMeterTrack_R(7).top = 10
        .LevelMeterTrack_L(10).top = 10
        .LevelMeterTrack_R(10).top = 10
        
        .LevelMeterTrack_L(1).HiColor = &HFF&
        .LevelMeterTrack_R(1).HiColor = &HFF&
        .LevelMeterTrack_L(4).HiColor = &HFF&
        .LevelMeterTrack_R(4).HiColor = &HFF&
        .LevelMeterTrack_L(2).HiColor = &HFF&
        .LevelMeterTrack_R(2).HiColor = &HFF&
        .LevelMeterTrack_L(5).HiColor = &HFF&
        .LevelMeterTrack_R(5).HiColor = &HFF&
        .LevelMeterTrack_L(3).HiColor = &HFF&
        .LevelMeterTrack_R(3).HiColor = &HFF&
        .LevelMeterTrack_L(6).HiColor = &HFF&
        .LevelMeterTrack_R(6).HiColor = &HFF&
        .LevelMeterTrack_L(7).HiColor = &HFF&
        .LevelMeterTrack_R(7).HiColor = &HFF&
        .LevelMeterTrack_L(10).HiColor = &HFF&
        .LevelMeterTrack_R(10).HiColor = &HFF&
        
        .LevelMeterTrack_L(1).MidColor = &HFFFF&
        .LevelMeterTrack_R(1).MidColor = &HFFFF&
        .LevelMeterTrack_L(4).MidColor = &HFFFF&
        .LevelMeterTrack_R(4).MidColor = &HFFFF&
        .LevelMeterTrack_L(2).MidColor = &HFFFF&
        .LevelMeterTrack_R(2).MidColor = &HFFFF&
        .LevelMeterTrack_L(5).MidColor = &HFFFF&
        .LevelMeterTrack_R(5).MidColor = &HFFFF&
        .LevelMeterTrack_L(3).MidColor = &HFFFF&
        .LevelMeterTrack_R(3).MidColor = &HFFFF&
        .LevelMeterTrack_L(6).MidColor = &HFFFF&
        .LevelMeterTrack_R(6).MidColor = &HFFFF&
        .LevelMeterTrack_L(7).MidColor = &HFFFF&
        .LevelMeterTrack_R(7).MidColor = &HFFFF&
        .LevelMeterTrack_L(10).MidColor = &HFFFF&
        .LevelMeterTrack_R(10).MidColor = &HFFFF&
        
        .LevelMeterTrack_L(1).LowColor = &HFF00&
        .LevelMeterTrack_R(1).LowColor = &HFF00&
        .LevelMeterTrack_L(4).LowColor = &HFF00&
        .LevelMeterTrack_R(4).LowColor = &HFF00&
        .LevelMeterTrack_L(2).LowColor = &HFF00&
        .LevelMeterTrack_R(2).LowColor = &HFF00&
        .LevelMeterTrack_L(5).LowColor = &HFF00&
        .LevelMeterTrack_R(5).LowColor = &HFF00&
        .LevelMeterTrack_L(3).LowColor = &HFF00&
        .LevelMeterTrack_R(3).LowColor = &HFF00&
        .LevelMeterTrack_L(6).LowColor = &HFF00&
        .LevelMeterTrack_R(6).LowColor = &HFF00&
        .LevelMeterTrack_L(7).LowColor = &HFF00&
        .LevelMeterTrack_R(7).LowColor = &HFF00&
        .LevelMeterTrack_L(10).LowColor = &HFF00&
        .LevelMeterTrack_R(10).LowColor = &HFF00&
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMixerComponentsLayout_AtStart: " & Err.Description & " " & Erl)
End Sub

Public Sub setMixerComponentsLayout()
On Error GoTo ErrorHandler
    
    Dim componentTop As Integer
    Dim mainComponentHeight As Integer
    Dim coeffMainComponentWidth As Double
    Dim mainComponentWidth As Integer
    Dim coeffButtonLeftDistance As Double
    Dim buttonLeftDistance As Integer
    Dim previousLeft As Integer
   
    
    '5295:620 = 100:X
    ' X = 11.709159584513692162417374881964
    coeffButtonLeftDistance = 11.7091595845137
    
    '5295:4760 = 100:X
    'X = 4760*100/5295
    'X = 89.707271010387157695939565627951
    coeffMainComponentWidth = 89.7072710103872
    
         
    With frm42Player
        ' buton top
        
        .asxTrackMixer(4).top = .asxTrackMixer(1).top
        .asxTrackMixer(2).top = .asxTrackMixer(1).top
        .asxTrackMixer(5).top = .asxTrackMixer(1).top
        .asxTrackMixer(3).top = .asxTrackMixer(1).top
        .asxTrackMixer(6).top = .asxTrackMixer(1).top
        .asxTrackMixer(7).top = .asxTrackMixer(1).top
        .asxTrackMixer(10).top = .asxTrackMixer(1).top
        
        
        
        
        componentTop = .asxTrackMixer(1).top + 360
        mainComponentHeight = .cntOptionsContainer_Mixette.Height - 2040 '* coeffSliderHeight) / 100
        If mainComponentHeight > 3000 Then mainComponentHeight = 3000
        If mainComponentHeight <= 500 Then mainComponentHeight = 500
          
        .pctSliderHolder.top = componentTop
        .pctSliderHolder.Height = mainComponentHeight
        
        
        .imgMixerWindow.Width = .cntOptionsContainer_Mixette.Width - 200
        .imgMixerWindow.Height = mainComponentHeight + 1400 ' .cntOptionsContainer_Mixette.Height - 100
        
        mainComponentWidth = (.cntOptionsContainer_Mixette.Width * coeffMainComponentWidth) / 100
        
        .cntOptionsContainer_Mixette_Background.top = .pctSliderHolder.top
        .cntOptionsContainer_Mixette_Background.Height = mainComponentHeight
        .cntOptionsContainer_Mixette_Background.Width = mainComponentWidth
        
        Call scalePicture(.cntOptionsContainer_Mixette_Background)
        
        .asxLedHolder(1).Height = mainComponentHeight
        .asxLedHolder(4).Height = mainComponentHeight
        .asxLedHolder(2).Height = mainComponentHeight
        .asxLedHolder(5).Height = mainComponentHeight
        .asxLedHolder(3).Height = mainComponentHeight
        .asxLedHolder(6).Height = mainComponentHeight
        .asxLedHolder(7).Height = mainComponentHeight
        .asxLedHolder(10).Height = mainComponentHeight
        
        .LevelMeterTrack_L(1).Height = mainComponentHeight - 45
        .LevelMeterTrack_R(1).Height = mainComponentHeight - 45
        .LevelMeterTrack_L(4).Height = mainComponentHeight - 45
        .LevelMeterTrack_R(4).Height = mainComponentHeight - 45
        .LevelMeterTrack_L(2).Height = mainComponentHeight - 45
        .LevelMeterTrack_R(2).Height = mainComponentHeight - 45
        .LevelMeterTrack_L(5).Height = mainComponentHeight - 45
        .LevelMeterTrack_R(5).Height = mainComponentHeight - 45
        .LevelMeterTrack_L(3).Height = mainComponentHeight - 45
        .LevelMeterTrack_R(3).Height = mainComponentHeight - 45
        .LevelMeterTrack_L(6).Height = mainComponentHeight - 45
        .LevelMeterTrack_R(6).Height = mainComponentHeight - 45
        .LevelMeterTrack_L(7).Height = mainComponentHeight - 45
        .LevelMeterTrack_R(7).Height = mainComponentHeight - 45
        .LevelMeterTrack_L(10).Height = mainComponentHeight - 45
        .LevelMeterTrack_R(10).Height = mainComponentHeight - 45
        
        
        
        buttonLeftDistance = (.cntOptionsContainer_Mixette.Width * coeffButtonLeftDistance) / 100
         
        ' track 1
        .pctKnob(1).Left = 240
        .asxLedHolder(1).Left = .pctKnob(1).Left + .pctKnob(1).Width + 40
        
        .asxTrackMixerVolume(1).top = .pctSliderHolder.top + .pctSliderHolder.Height + 120
        .asxMixerLockButton(1).top = .asxTrackMixerVolume(1).top + 340
        .asxMixerChangeButton(1).top = .asxMixerLockButton(1).top + 340
        
        .asxTrackMixer(1).Width = (.asxLedHolder(1).Left + .asxLedHolder(1).Width) - .pctKnob(1).Left
        .asxTrackMixerVolume(1).Width = .asxTrackMixer(1).Width
        .asxMixerLockButton(1).Width = .asxTrackMixer(1).Width
        .asxMixerChangeButton(1).Width = .asxTrackMixer(1).Width
        
        ' sig/clx 1
        .pctKnob(4).Left = .pctKnob(1).Left + buttonLeftDistance
        .asxLedHolder(4).Left = .pctKnob(4).Left + .pctKnob(4).Width + 40
        
        previousLeft = .asxTrackMixer(1).Left
        .asxTrackMixer(4).Left = previousLeft + buttonLeftDistance
        .asxTrackMixerVolume(4).Left = .asxTrackMixer(4).Left
        .asxMixerLockButton(4).Left = .asxTrackMixer(4).Left
        .asxMixerChangeButton(4).Left = .asxTrackMixer(4).Left
        
        .asxTrackMixerVolume(4).top = .asxTrackMixerVolume(1).top
        .asxMixerLockButton(4).top = .asxMixerLockButton(1).top
        .asxMixerChangeButton(4).top = .asxMixerChangeButton(1).top
        
        .asxTrackMixer(4).Width = (.asxLedHolder(4).Left + .asxLedHolder(4).Width) - .pctKnob(4).Left
        .asxTrackMixerVolume(4).Width = .asxTrackMixer(4).Width
        .asxMixerLockButton(4).Width = .asxTrackMixer(4).Width
        .asxMixerChangeButton(4).Width = .asxTrackMixer(4).Width
        
        ' track2
        .pctKnob(2).Left = .pctKnob(4).Left + buttonLeftDistance
        .asxLedHolder(2).Left = .pctKnob(2).Left + .pctKnob(2).Width + 40
        
        previousLeft = .asxTrackMixer(4).Left
        .asxTrackMixer(2).Left = previousLeft + buttonLeftDistance
        .asxTrackMixerVolume(2).Left = .asxTrackMixer(2).Left
        .asxMixerLockButton(2).Left = .asxTrackMixer(2).Left
        .asxMixerChangeButton(2).Left = .asxTrackMixer(2).Left
        
        .asxTrackMixerVolume(2).top = .asxTrackMixerVolume(1).top
        .asxMixerLockButton(2).top = .asxMixerLockButton(1).top
        .asxMixerChangeButton(2).top = .asxMixerChangeButton(1).top
        
        .asxTrackMixer(2).Width = (.asxLedHolder(2).Left + .asxLedHolder(2).Width) - .pctKnob(2).Left
        .asxTrackMixerVolume(2).Width = .asxTrackMixer(2).Width
        .asxMixerLockButton(2).Width = .asxTrackMixer(2).Width
        .asxMixerChangeButton(2).Width = .asxTrackMixer(2).Width
        
        ' sig/clx 2
        .pctKnob(5).Left = .pctKnob(2).Left + buttonLeftDistance
        .asxLedHolder(5).Left = .pctKnob(5).Left + .pctKnob(5).Width + 40
        
        previousLeft = .asxTrackMixer(2).Left
        .asxTrackMixer(5).Left = previousLeft + buttonLeftDistance
        .asxTrackMixerVolume(5).Left = .asxTrackMixer(5).Left
        .asxMixerLockButton(5).Left = .asxTrackMixer(5).Left
        .asxMixerChangeButton(5).Left = .asxTrackMixer(5).Left
        
        .asxTrackMixerVolume(5).top = .asxTrackMixerVolume(1).top
        .asxMixerLockButton(5).top = .asxMixerLockButton(1).top
        .asxMixerChangeButton(5).top = .asxMixerChangeButton(1).top
        
        .asxTrackMixer(5).Width = (.asxLedHolder(5).Left + .asxLedHolder(5).Width) - .pctKnob(5).Left
        .asxTrackMixerVolume(5).Width = .asxTrackMixer(5).Width
        .asxMixerLockButton(5).Width = .asxTrackMixer(5).Width
        .asxMixerChangeButton(5).Width = .asxTrackMixer(5).Width
        
        ' track 3
        .pctKnob(3).Left = .pctKnob(5).Left + buttonLeftDistance
        .asxLedHolder(3).Left = .pctKnob(3).Left + .pctKnob(3).Width + 40
        
        previousLeft = .asxTrackMixer(5).Left
        .asxTrackMixer(3).Left = previousLeft + buttonLeftDistance
        .asxTrackMixerVolume(3).Left = .asxTrackMixer(3).Left
        .asxMixerLockButton(3).Left = .asxTrackMixer(3).Left
        .asxMixerChangeButton(3).Left = .asxTrackMixer(3).Left
        
        .asxTrackMixerVolume(3).top = .asxTrackMixerVolume(1).top
        .asxMixerLockButton(3).top = .asxMixerLockButton(1).top
        .asxMixerChangeButton(3).top = .asxMixerChangeButton(1).top
        
        .asxTrackMixer(3).Width = (.asxLedHolder(3).Left + .asxLedHolder(3).Width) - .pctKnob(3).Left
        .asxTrackMixerVolume(3).Width = .asxTrackMixer(3).Width
        .asxMixerLockButton(3).Width = .asxTrackMixer(3).Width
        .asxMixerChangeButton(3).Width = .asxTrackMixer(3).Width
        
        ' sig/clx 3
        .pctKnob(6).Left = .pctKnob(3).Left + buttonLeftDistance
        .asxLedHolder(6).Left = .pctKnob(6).Left + .pctKnob(6).Width + 40
        
        previousLeft = .asxTrackMixer(3).Left
        .asxTrackMixer(6).Left = previousLeft + buttonLeftDistance
        .asxTrackMixerVolume(6).Left = .asxTrackMixer(6).Left
        .asxMixerLockButton(6).Left = .asxTrackMixer(6).Left
        .asxMixerChangeButton(6).Left = .asxTrackMixer(6).Left
        
        .asxTrackMixerVolume(6).top = .asxTrackMixerVolume(1).top
        .asxMixerLockButton(6).top = .asxMixerLockButton(1).top
        .asxMixerChangeButton(6).top = .asxMixerChangeButton(1).top
        
        .asxTrackMixer(6).Width = (.asxLedHolder(6).Left + .asxLedHolder(6).Width) - .pctKnob(6).Left
        .asxTrackMixerVolume(6).Width = .asxTrackMixer(6).Width
        .asxMixerLockButton(6).Width = .asxTrackMixer(6).Width
        .asxMixerChangeButton(6).Width = .asxTrackMixer(6).Width
        
        ' underlay
        .pctKnob(7).Left = .pctKnob(6).Left + buttonLeftDistance
        .asxLedHolder(7).Left = .pctKnob(7).Left + .pctKnob(7).Width + 40
        
        previousLeft = .asxTrackMixer(6).Left
        .asxTrackMixer(7).Left = previousLeft + buttonLeftDistance
        .asxTrackMixerVolume(7).Left = .asxTrackMixer(7).Left
        .asxMixerLockButton(7).Left = .asxTrackMixer(7).Left
        
        .asxTrackMixerVolume(7).top = .asxTrackMixerVolume(1).top
        .asxMixerLockButton(7).top = .asxMixerLockButton(1).top
        
        .asxTrackMixer(7).Width = (.asxLedHolder(7).Left + .asxLedHolder(7).Width) - .pctKnob(7).Left
        .asxTrackMixerVolume(7).Width = .asxTrackMixer(7).Width
        .asxMixerLockButton(7).Width = .asxTrackMixer(7).Width
        
        ' jingle
        .pctKnob(10).Left = .pctKnob(7).Left + buttonLeftDistance
        .asxLedHolder(10).Left = .pctKnob(10).Left + .pctKnob(10).Width + 40
        
        previousLeft = .asxTrackMixer(7).Left
        .asxTrackMixer(10).Left = previousLeft + buttonLeftDistance
        .asxTrackMixerVolume(10).Left = .asxTrackMixer(10).Left
        .asxMixerLockButton(10).Left = .asxTrackMixer(10).Left
        
        .asxTrackMixerVolume(10).top = .asxTrackMixerVolume(1).top
        .asxMixerLockButton(10).top = .asxMixerLockButton(1).top
        
        .asxTrackMixer(10).Width = (.asxLedHolder(10).Left + .asxLedHolder(10).Width) - .pctKnob(10).Left
        .asxTrackMixerVolume(10).Width = .asxTrackMixer(10).Width
        .asxMixerLockButton(10).Width = .asxTrackMixer(10).Width
        

        Call .initSlider
        
        ' trick
        If playerIsInIdleMode = True Then
            Call .setSliderPosition(1, 50)
            Call .setSliderPosition(2, 50)
            Call .setSliderPosition(3, 50)
            Call .setSliderPosition(4, 50)
            Call .setSliderPosition(5, 50)
            Call .setSliderPosition(6, 50)
            Call .setSliderPosition(7, 50)
            Call .setSliderPosition(10, 50)
        End If
        
        
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMixerComponentsLayout: " & Err.Description & " " & Erl)
    Resume Next
End Sub

Public Sub setBottomComponentsLayoutPositions()
On Error GoTo ErrorHandler
    
    With frm42Player
        '.lblBigInfo(7).Left = .staMainFormInfos.Width - (.lblBigInfo(7).Width + 20)
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setBottomComponentsLayoutPositions: " & Err.Description & " " & Erl)
End Sub

