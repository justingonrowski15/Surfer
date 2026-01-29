Attribute VB_Name = "modComDB_MetaData_Categorization_Layout"
Option Explicit

Public heightPlaceGrouping As Single
Public heightPlaceGroupingFifth As Single

Public receiverIsRised As String
Public toShowSongRestData As Boolean


Public fontSizeWidthCoeff As Double

Public recordSortCol As Integer
Public recordSortWay As String

Public catSortCol As Integer
Public catSortWay As String

Public stySortCol As Integer
Public stySortWay As String

Public temSortCol As Integer
Public temSortWay As String

Public lanSortCol As Integer
Public lanSortWay As String

Public topRecRow As Long
Public selRecRow As Long
Public prevRecRow As Long

Public prevJingleRow As Long

Public controlPressed_Categorization As Boolean

Public Sub setMetaDataCategorizationOnStart()
On Error GoTo ErrorHandler
    
    'Exit Sub
    
    With frm42MetaData.frmEmbedCategorization
        '************
        '*** songs
        '************
        .pctCategorization(0).backColor = &H80000005
        
        ' receiver
        .fraCategoryReceiverLeft.Left = 20
        .fraStyleReceiverLeft.Left = 20
        .fraTempoReceiverLeft.Left = 20
        .fraLanguageReceiverLeft.Left = 20
        .fraFitReceiver.Left = 20
        
        .fraCategoryReceiverLeft.backColor = &H80000005
        .fraStyleReceiverLeft.backColor = &H80000005
        .fraTempoReceiverLeft.backColor = &H80000005
        .fraLanguageReceiverLeft.backColor = &H80000005
        .fraFitReceiver.backColor = &H80000005
        .fraFitReceiverInside.backColor = &H80000005
        
        .lblGrouping(6).backColor = &H80000005
        .lblGrouping(4).backColor = &H80000005
        .lblGrouping(7).backColor = &H80000005
        
        ' middle
        .fraCategoryReceiverMiddle.backColor = &H80000005
        .fraStyleReceiverMiddle.backColor = &H80000005
        .fraTempoReceiverMiddle.backColor = &H80000005
        .fraLanguageReceiverMiddle.backColor = &H80000005
        .fraActReceiverMiddle.backColor = &H80000005
        
        .asxSourceCategory.Caption = "-"
        .asxSourceStyle.Caption = "-"
        .asxSourceTempo.Caption = "-"
        .asxSourceLanguage.Caption = "-"
        .asxSourceFit.Caption = "-"
        .asxSourceAct.Caption = "-"
        .asxSourceInList.Caption = "-"
        
        .lblGrouping(0).backColor = &H80000005
        .lblGrouping(1).backColor = &H80000005
        .lblGrouping(2).backColor = &H80000005
        .lblGrouping(3).backColor = &H80000005
        
        .lblSourceCategoryID.Visible = False
        .lblSourceStyleID.Visible = False
        .lblSourceTempoID.Visible = False
        .lblSourceLanguageID.Visible = False
        .lblSourceFitID.Visible = False
        .lblSourceActID.Visible = False
        .lblSourceInListID.Visible = False
        
        ' right
        .fraSongSender.backColor = &H80000005
        .lblSongCount.backColor = vbWhite
        
        '************
        '*** jingles
        '************
        .pctCategorization(1).backColor = &H80000005
        .fraJingleSender.backColor = vbWhite
        
        .lblJingleCount.backColor = vbWhite
        .fraJingleGroupReceiver.backColor = vbWhite
        
        .fraSourceJingleInAutomaticSelection.backColor = vbWhite
        .fraSourceJingleInAutomaticSelectionInside.backColor = vbWhite
        .lblGrouping(5).backColor = vbWhite
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataCategorizationOnStart: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub resizeCategorizationInMetadata(ByVal callerForm As Form)
10    On Error GoTo ErrorHandler

60            With callerForm
70                If frm42MetaData.pctForm(11).Visible = True Then
                      frm42MetaData.pctForm(11).Visible = False
80                    .width = frm42MetaData.pctForm(11).ScaleWidth ' * Screen.TwipsPerPixelX
90                    .height = frm42MetaData.pctForm(11).ScaleHeight ' * Screen.TwipsPerPixelY
100                   .Move 0, 0 ' trick don't let child form dissapear
                      frm42MetaData.pctForm(11).Visible = True
110               End If
120           End With
          
140   Exit Sub
ErrorHandler:
    frm42MetaData.pctForm(11).Visible = True
150       Call ErrorLogWrite("ERR", "resizeCategorizationInMetadata: " & Err.Description & " " & Erl)
End Sub

Public Sub recordFlexInitSelector()
On Error GoTo ErrorHandler
    Dim lCol As Integer
    
    With frm42MetaData.frmEmbedCategorization.flxRecordsSender 'frm42NetCategorization.flxRecordsSender
        .Clear
        .Rows = 2
        .Cols = 11
        
        .FixedRows = 1
        .FixedCols = 0
        
        ' Column headings.
        .TextMatrix(0, 0) = sysCaptions_common_browser(1)
        .TextMatrix(0, 1) = sysCaptions_common_browser(2)
        .TextMatrix(0, 2) = sysCaptions_common_browser(5)
        
        For lCol = 0 To .Cols - 1
            .ColWidth(lCol) = 0
        Next lCol
        
        resizeRecordFlex
        
    End With

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector recordFlexInitSelector " & Err.Number & "  " & Err.Description)
End Sub


Public Sub setMetaDataCategorizationLayout_Songs(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox)
On Error GoTo ErrorHandler
    
    
    With pctHolder
        .width = formWidth
        .height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    With frm42MetaData.frmEmbedCategorization
        ' HEIGHT
        .fraSongSender.height = formHeight - 140
        .flxRecordsSender.height = (.fraSongSender.height * Screen.TwipsPerPixelY) - 510
        
        ' WIDTH
        .fraSongSender.width = (formWidth * 60) / 100
        .fraSongSender.Left = formWidth - (.fraSongSender.width + 20)
        .flxRecordsSender.width = (.fraSongSender.width * Screen.TwipsPerPixelX) - 160
        .txtSongSearchInLine.width = .flxRecordsSender.width
        
        .fraCategoryReceiverLeft.width = formWidth - (.fraSongSender.width + .fraCategoryReceiverMiddle.width + 60)
        .fraStyleReceiverLeft.width = .fraCategoryReceiverLeft.width
        .fraTempoReceiverLeft.width = .fraCategoryReceiverLeft.width
        .fraLanguageReceiverLeft.width = .fraCategoryReceiverLeft.width
        .fraFitReceiver.width = .fraCategoryReceiverLeft.width
        
        
        .fraCategoryReceiverMiddle.Left = .fraCategoryReceiverLeft.Left + .fraCategoryReceiverLeft.width + 10
        .fraStyleReceiverMiddle.Left = .fraCategoryReceiverMiddle.Left
        .fraTempoReceiverMiddle.Left = .fraCategoryReceiverMiddle.Left
        .fraLanguageReceiverMiddle.Left = .fraCategoryReceiverMiddle.Left
        .fraActReceiverMiddle.Left = .fraCategoryReceiverMiddle.Left
        
        ' category
        .btnRaiseCategoryReceiver.Left = (.fraCategoryReceiverLeft.width * Screen.TwipsPerPixelX) - 340
        .btnCountCategoryReceiver.Left = .btnRaiseCategoryReceiver.Left
        .btnSourceIsCategory.Left = .btnRaiseCategoryReceiver.Left
        
        .btnRaiseStyleReceiver.Left = .btnRaiseCategoryReceiver.Left
        .btnCountStyleReceiver.Left = .btnRaiseCategoryReceiver.Left
        .btnSourceIsStyle.Left = .btnRaiseCategoryReceiver.Left
        
        .btnRaiseTempoReceiver.Left = .btnRaiseCategoryReceiver.Left
        .btnCountTempoReceiver.Left = .btnRaiseCategoryReceiver.Left
        .btnSourceIsTempo.Left = .btnRaiseCategoryReceiver.Left
        
        .btnRaiseLanguageReceiver.Left = .btnRaiseCategoryReceiver.Left
        .btnCountLanguageReceiver.Left = .btnRaiseCategoryReceiver.Left
        .btnSourceIsLanguage.Left = .btnRaiseCategoryReceiver.Left
        
        .fraFitReceiverInside.Left = .btnRaiseCategoryReceiver.Left - .fraFitReceiverInside.width
        .btnSourceIsFit.Left = .btnRaiseCategoryReceiver.Left
        .btnSourceIsAct.Left = .btnRaiseCategoryReceiver.Left
        .btnSourceIsInList.Left = .btnRaiseCategoryReceiver.Left
        
        .flxCategoryReceiver.width = .btnRaiseCategoryReceiver.Left - 100
        .flxStyleReceiver.width = .flxCategoryReceiver.width
        .flxTempoReceiver.width = .flxCategoryReceiver.width
        .flxLanguageReceiver.width = .flxCategoryReceiver.width
        
        
'        .flxRecordsSender.Left = 10
'        .flxRecordsSender.Width = .fraSongSender.Width - 160
'        .txtSongSearchInLine.Width = .flxRecordsSender.Width - .btnOpenSongInPlaylistEditor.Width - 100
'        .shaSongflxGrid.Left = 0
'
'        .asxInfoPanel_Songs.Width = .flxRecordsSender.Width
'
'        .asxDragInfo_Songs.Width = .flxRecordsSender.Width - .asxDrag_Songs.Width - 100
'
'        .lblShowInfo_Songs.Width = .asxInfoPanel_Songs.Width - 240
'
'        .btnOpenSongInPlaylistEditor.Left = .flxRecordsSender.Width - .btnOpenSongInPlaylistEditor.Width
'
'        .btnDeselect_Songs.Left = .asxInfoPanel_Songs.Left + .asxInfoPanel_Songs.Width - .btnDeselect_Songs.Width
'        .btnSelectAllInList_Songs.Left = .btnDeselect_Songs.Left - .btnSelectAllInList_Songs.Width - 30
'
'        .btnDeleteAll.Left = .btnSelectAllInList_Songs.Left - .btnDeleteAll.Width - 30
'        .btnDeleteSongsFromHit.Left = .btnDeleteAll.Left - .btnDeleteSongsFromHit.Width - 30
'
'        .asxDrag_Songs.Left = .asxInfoPanel_Songs.Left
'
'
        If .flxRecordsSender.width > 7000 Then
            toShowSongRestData = True
        Else
            toShowSongRestData = False
        End If

        resizeRecordFlex


        resizeMetaDataGroupingReceiverHeights formHeight
        
    
        ' common
        
        .flxCategoryReceiver.height = (.fraCategoryReceiverLeft.height * Screen.TwipsPerPixelY) - 140
        .flxStyleReceiver.height = (.fraStyleReceiverLeft.height * Screen.TwipsPerPixelY) - 140
        .flxTempoReceiver.height = (.fraTempoReceiverLeft.height * Screen.TwipsPerPixelY) - 140
        .flxLanguageReceiver.height = (.fraLanguageReceiverLeft.height * Screen.TwipsPerPixelY) - 140
        
        .fraCategoryReceiverLeft.top = .fraSongSender.top
        .fraStyleReceiverLeft.top = .fraCategoryReceiverLeft.top + heightPlaceGroupingFifth
        .fraTempoReceiverLeft.top = .fraStyleReceiverLeft.top + heightPlaceGroupingFifth
        .fraLanguageReceiverLeft.top = .fraTempoReceiverLeft.top + heightPlaceGroupingFifth
        .fraFitReceiver.top = .fraLanguageReceiverLeft.top + heightPlaceGroupingFifth
        
        .lblSongCount.top = .fraSongSender.top + .fraSongSender.height + 10
        .lblSongCount.Left = .fraSongSender.Left
        
        .btnSelectAllInList_Songs.top = .lblSongCount.top
        .btnDeselect_Songs.top = .btnSelectAllInList_Songs.top
        .btnDeleteSongsFromHit.top = .btnSelectAllInList_Songs.top
        .btnDeleteAll.top = .btnSelectAllInList_Songs.top
        
        .lblShowInfo_Songs.Left = .fraSongSender.Left
        .lblShowInfo_Songs.top = .btnSelectAllInList_Songs.top + .btnSelectAllInList_Songs.height + 10
        .lblShowInfo_Songs.width = .fraSongSender.width
        
        .fraCategoryReceiverMiddle.top = .fraCategoryReceiverLeft.top
        .fraStyleReceiverMiddle.top = .fraStyleReceiverLeft.top
        .fraTempoReceiverMiddle.top = .fraTempoReceiverLeft.top
        .fraLanguageReceiverMiddle.top = .fraLanguageReceiverLeft.top
        .fraActReceiverMiddle.top = .fraFitReceiver.top
    
        resizeCategorizationGrid_Category
        resizeCategorizationGrid_Style
        resizeCategorizationGrid_Tempo
        resizeCategorizationGrid_Language
            
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataCategorizationLayout_Songs: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub resizeMetaDataGroupingReceiverHeights(formHeight As Single)
On Error GoTo ErrorHandler
    
    With frm42MetaData.frmEmbedCategorization
        heightPlaceGrouping = formHeight
        heightPlaceGroupingFifth = (heightPlaceGrouping / 5) - 10
        
        Select Case receiverIsRised
            Case "category"
                .fraCategoryReceiverLeft.height = heightPlaceGrouping - 30
                
                If .btnRaiseCategoryReceiver.SystemGraphic <> sbbsScrollUp Then .btnRaiseCategoryReceiver.SystemGraphic = sbbsScrollUp
                If .btnRaiseStyleReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseStyleReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseTempoReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseTempoReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseLanguageReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseLanguageReceiver.SystemGraphic = sbbsScrollDown
                
            Case "style"
                .fraCategoryReceiverLeft.height = heightPlaceGroupingFifth
                .fraStyleReceiverLeft.height = heightPlaceGrouping - heightPlaceGroupingFifth - 30
                
                If .btnRaiseCategoryReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseCategoryReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseStyleReceiver.SystemGraphic <> sbbsScrollUp Then .btnRaiseStyleReceiver.SystemGraphic = sbbsScrollUp
                If .btnRaiseTempoReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseTempoReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseLanguageReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseLanguageReceiver.SystemGraphic = sbbsScrollDown
                
            Case "tempo"
                .fraCategoryReceiverLeft.height = heightPlaceGroupingFifth
                .fraStyleReceiverLeft.height = heightPlaceGroupingFifth
                .fraTempoReceiverLeft.height = heightPlaceGrouping - (2 * heightPlaceGroupingFifth) - 30
                
                If .btnRaiseCategoryReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseCategoryReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseStyleReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseStyleReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseTempoReceiver.SystemGraphic <> sbbsScrollUp Then .btnRaiseTempoReceiver.SystemGraphic = sbbsScrollUp
                If .btnRaiseLanguageReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseLanguageReceiver.SystemGraphic = sbbsScrollDown
            
            Case "language"
                .fraCategoryReceiverLeft.height = heightPlaceGroupingFifth
                .fraStyleReceiverLeft.height = heightPlaceGroupingFifth
                .fraTempoReceiverLeft.height = heightPlaceGroupingFifth
                .fraLanguageReceiverLeft.height = heightPlaceGrouping - (3 * heightPlaceGroupingFifth) - 30
                
                If .btnRaiseCategoryReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseCategoryReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseStyleReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseStyleReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseTempoReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseTempoReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseLanguageReceiver.SystemGraphic <> sbbsScrollUp Then .btnRaiseLanguageReceiver.SystemGraphic = sbbsScrollUp
            
            Case Else
                .fraCategoryReceiverLeft.height = heightPlaceGroupingFifth
                .fraStyleReceiverLeft.height = heightPlaceGroupingFifth
                .fraTempoReceiverLeft.height = heightPlaceGroupingFifth
                .fraLanguageReceiverLeft.height = heightPlaceGroupingFifth
                
                If .btnRaiseCategoryReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseCategoryReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseStyleReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseStyleReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseTempoReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseTempoReceiver.SystemGraphic = sbbsScrollDown
                If .btnRaiseLanguageReceiver.SystemGraphic <> sbbsScrollDown Then .btnRaiseLanguageReceiver.SystemGraphic = sbbsScrollDown
        End Select
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGroupingReceiverHeights: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub resizeRecordFlex()
On Error GoTo ErrorHandler

    Dim flexWidthMain As Long
    Dim flexWidthRest As Long

    With frm42MetaData.frmEmbedCategorization.flxRecordsSender
        If toShowSongRestData = True Then
            
            .ColWidth(2) = 600 * fontSizeWidthCoeff  ' length
            .ColWidth(19) = 600 * fontSizeWidthCoeff ' year
            
            flexWidthMain = (.width - (.ColWidth(2) + .ColWidth(19) + 260)) * 0.6  ' length + scrollbar + year
            flexWidthRest = (.width - (.ColWidth(2) + .ColWidth(19) + 260)) * 0.4  ' length + scrollbar + year
            
            .ColWidth(0) = flexWidthMain / 2
            .ColWidth(1) = flexWidthMain / 2
            
            .ColWidth(39) = flexWidthRest / 2
            .ColWidth(40) = flexWidthRest / 2
        Else
            .ColWidth(2) = 600 * fontSizeWidthCoeff  ' length
            .ColWidth(19) = 600 * fontSizeWidthCoeff ' year
            
            flexWidthMain = .width - (.ColWidth(2) + 260) ' length and scrollbar
            flexWidthRest = 0
            
            .ColWidth(0) = flexWidthMain / 2
            .ColWidth(1) = flexWidthMain / 2
            .ColWidth(39) = flexWidthRest
            .ColWidth(40) = flexWidthRest
        End If
    End With

Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector resizeRecordFlex " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataCategorizationLayout_Jingles(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox)
On Error GoTo ErrorHandler
    
    
    With pctHolder
        .width = formWidth
        .height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    With frm42MetaData.frmEmbedCategorization
        ' HEIGHT
        .fraJingleSender.height = formHeight - 140
        .flxJinglesSender.height = (.fraJingleSender.height * Screen.TwipsPerPixelY) - 510
      
        ' WIDTH
        .fraJingleSender.width = (formWidth * 60) / 100
        .fraJingleSender.Left = formWidth - (.fraJingleSender.width + 20)
        .flxJinglesSender.width = (.fraJingleSender.width * Screen.TwipsPerPixelX) '- 160
        .txtJingleSearchInLine.width = .flxJinglesSender.width
        
        .fraJingleGroupReceiver.width = formWidth - (.fraJingleSender.width + 60)
        .btnCountJingleGroupReceiver.Left = (.fraJingleGroupReceiver.width * Screen.TwipsPerPixelX) - 340
        .btnSourceIsJingleGroup.Left = .btnCountJingleGroupReceiver.Left
        .flxJingleGroupReceiver.width = .btnCountJingleGroupReceiver.Left - 100
        
        .fraJingleGroupReceiver.height = .fraJingleSender.height
        .flxJingleGroupReceiver.height = (.fraJingleGroupReceiver.height * Screen.TwipsPerPixelY) - 140
        
        .lblJingleCount.top = .fraJingleSender.top + .fraJingleSender.height + 10
        .lblJingleCount.Left = .fraJingleSender.Left
        
        .btnDeleteJinglesFromGroup.top = .lblJingleCount.top
        .btnSelectAllInList_Jingles.top = .btnDeleteJinglesFromGroup.top
        .btnDeselect_Jingles.top = .btnDeleteJinglesFromGroup.top
        
        .lblShowInfo_Jingles.Left = .fraJingleSender.Left
        .lblShowInfo_Jingles.top = .btnSelectAllInList_Jingles.top + .btnSelectAllInList_Jingles.height + 10
        .lblShowInfo_Jingles.width = .fraJingleSender.width
        
        resizeCategorizationGrid_Jingles
        resizeJinglesFlex
        
        ' bottom in automatic
        .fraSourceJingleInAutomaticSelection.width = .fraJingleGroupReceiver.width
        .fraSourceJingleInAutomaticSelection.top = .fraJingleGroupReceiver.top + .fraJingleGroupReceiver.height
        .btnSourceIsAutomaticSelection.Left = .btnCountJingleGroupReceiver.Left
        .fraSourceJingleInAutomaticSelectionInside.Left = .btnSourceIsAutomaticSelection.Left - .fraSourceJingleInAutomaticSelectionInside.width
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataCategorizationLayout_Jingles: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

'*******************************************************************************************************************
'*******************************************************************************************************************
'**** SONGS
'*******************************************************************************************************************
'*******************************************************************************************************************


Public Sub SelectorFlexInit()
On Error GoTo ErrorHandler

    Dim lCol As Integer
    Dim maxWidth As Single
    
    With frm42MetaData.frmEmbedCategorization
         maxWidth = .pctCategoryHolder.width * Screen.TwipsPerPixelX
        
        ' selector
        With .flxSelectorCategory
           
            .width = maxWidth
            .Clear
            .Rows = 2
            .Cols = 11
            
            .FixedRows = 1
            .FixedCols = 0
            
            ' Column headings.
            .TextMatrix(0, 1) = sysCaptions_common_metadata(70)
            
            .ColWidth(0) = 300
            .ColWidth(2) = 700
            .ColWidth(1) = .width - (.ColWidth(0) + .ColWidth(2) + 300)
            .ColWidth(3) = 0
            
            For lCol = 4 To .Cols - 1
                .ColWidth(lCol) = 0
            Next lCol
            
        End With
        
        With .flxSelectorStyle
            .width = maxWidth
            .Clear
            .Rows = 2
            .Cols = 11
            
            .FixedRows = 1
            .FixedCols = 0
            
            ' Column headings.
            .TextMatrix(0, 1) = sysCaptions_common_metadata(76)
            
            .ColWidth(0) = 0
            .ColWidth(2) = 700
            .ColWidth(1) = .width - (.ColWidth(2) + 300)
            .ColWidth(3) = 0
            
            
            For lCol = 4 To .Cols - 1
                .ColWidth(lCol) = 0
            Next lCol
        End With
        
        With .flxSelectorTempo
            .width = maxWidth
            .Clear
            .Rows = 2
            .Cols = 11
            
            .FixedRows = 1
            .FixedCols = 0
            
            ' Column headings.
            .TextMatrix(0, 1) = sysCaptions_common_metadata(128)
            
            .ColWidth(0) = 0
            .ColWidth(2) = 700
            .ColWidth(1) = .width - (.ColWidth(2) + 300)
            .ColWidth(3) = 0
            
            
            For lCol = 4 To .Cols - 1
                .ColWidth(lCol) = 0
            Next lCol
        End With
        
        With .flxSelectorLanguage
            .width = maxWidth
            .Clear
            .Rows = 2
            .Cols = 11
            
            .FixedRows = 1
            .FixedCols = 0
            
            ' Column headings.
            .TextMatrix(0, 1) = sysCaptions_common_metadata(77)
            
            .ColWidth(0) = 0
            .ColWidth(1) = .width - 800
            .ColWidth(2) = 700
            .ColWidth(1) = .width - (.ColWidth(2) + 300)
            .ColWidth(3) = 0
            
            
            For lCol = 4 To .Cols - 1
                .ColWidth(lCol) = 0
            Next lCol
        End With
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "categorization SelectorFlexInit: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub CategorizationReceiverFlexInit()
On Error GoTo ErrorHandler

    Dim lCol As Integer
    
    With frm42MetaData.frmEmbedCategorization
        ' receivers
        With .flxCategoryReceiver
            .Clear
            .Rows = 2
            .Cols = 11
            
            .FixedRows = 1
            .FixedCols = 0
            
            ' Column headings.
            .TextMatrix(0, 1) = sysCaptions_common_metadata(70)
            
            .ColWidth(0) = 300
            .ColWidth(1) = 2340
            .ColWidth(2) = 700
            .ColWidth(3) = 0
            
            For lCol = 4 To .Cols - 1
                .ColWidth(lCol) = 0
            Next lCol
        End With
        
        With .flxStyleReceiver
            .Clear
            .Rows = 2
            .Cols = 11
            
            .FixedRows = 1
            .FixedCols = 0
            
            ' Column headings.
            .TextMatrix(0, 1) = sysCaptions_common_metadata(76)
            
            .ColWidth(0) = 0
            .ColWidth(1) = 2640
            .ColWidth(2) = 700
            .ColWidth(3) = 0
            
            
            For lCol = 4 To .Cols - 1
                .ColWidth(lCol) = 0
            Next lCol
        End With
        
        With .flxTempoReceiver
            .Clear
            .Rows = 2
            .Cols = 11
            
            .FixedRows = 1
            .FixedCols = 0
            
            ' Column headings.
            .TextMatrix(0, 1) = sysCaptions_common_metadata(128)
            
            .ColWidth(0) = 0
            .ColWidth(1) = 2640
            .ColWidth(2) = 700
            .ColWidth(3) = 0
            
            For lCol = 4 To .Cols - 1
                .ColWidth(lCol) = 0
            Next lCol
        End With
        
        With .flxLanguageReceiver
            .Clear
            .Rows = 2
            .Cols = 11
            
            .FixedRows = 1
            .FixedCols = 0
            
            ' Column headings.
            .TextMatrix(0, 1) = sysCaptions_common_metadata(77)
            
            .ColWidth(0) = 0
            .ColWidth(1) = 2640
            .ColWidth(2) = 700
            .ColWidth(3) = 0
            
            For lCol = 4 To .Cols - 1
                .ColWidth(lCol) = 0
            Next lCol
        End With
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "categorization CategorizationReceiverFlexInit: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub resizeCategorizationGrid_Category()
On Error GoTo ErrorHandler
    
    With frm42MetaData.frmEmbedCategorization
        With .flxCategoryReceiver
            .ColWidth(1) = .width - (.ColWidth(0) + .ColWidth(2) + 260)
        End With
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Category: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub resizeCategorizationGrid_Style()
On Error GoTo ErrorHandler
    
    With frm42MetaData.frmEmbedCategorization
        With .flxStyleReceiver
            .ColWidth(1) = .width - (.ColWidth(2) + 260)
        End With
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Style: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub resizeCategorizationGrid_Tempo()
On Error GoTo ErrorHandler
    
    With frm42MetaData.frmEmbedCategorization
        With .flxTempoReceiver
            .ColWidth(1) = .width - (.ColWidth(2) + 260)
        End With
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Tempo: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub resizeCategorizationGrid_Language()
On Error GoTo ErrorHandler
    
    With frm42MetaData.frmEmbedCategorization
        With .flxLanguageReceiver
            .ColWidth(1) = .width - (.ColWidth(2) + 260)
        End With
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Language: " & Err.Number & "  " & Err.Description)
End Sub

'*******************************************************************************************************************
'*******************************************************************************************************************
'**** JINGLES
'*******************************************************************************************************************
'*******************************************************************************************************************
Public Sub jingleCategoryFlexInit_Categorization()
On Error GoTo ErrorHandler
    
    Dim maxWidth As Single
    
    With frm42MetaData.frmEmbedCategorization
        With .flxJingleGroupReceiver
            .Clear
            .Rows = 2
            .Cols = 8
            
            .FixedRows = 1
            .FixedCols = 0
            
            .TextMatrix(0, 0) = ""                                          ' ID
            .TextMatrix(0, 1) = sysCaptions_common_metadata(72)             ' title
            .TextMatrix(0, 4) = sysCaptions_selector_expression(18)
            
            .ColWidth(0) = 0
            .ColWidth(1) = 3900 '4060
            .ColWidth(2) = 0
            .ColWidth(3) = 0
            .ColWidth(4) = 700 '540
            .ColWidth(5) = 0
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            
        End With
    
        maxWidth = .pctCategoryHolder.width * Screen.TwipsPerPixelX
        
        With .flxSelectorJingle
            .width = maxWidth
            .Clear
            .Rows = 2
            .Cols = 8
            
            .FixedRows = 1
            .FixedCols = 0
            
            .TextMatrix(0, 0) = ""
            .TextMatrix(0, 1) = sysCaptions_common_metadata(72) '"Szignál - csoport"
            .TextMatrix(0, 4) = sysCaptions_selector_expression(18)
            
            .ColWidth(0) = 0
            .ColWidth(2) = 0
            .ColWidth(3) = 0
            .ColWidth(4) = 540
            .ColWidth(5) = 0
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            .ColWidth(1) = maxWidth - (.ColWidth(4) + 260)

            
        End With
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "jingleCategoryFlexInit_Categorization: " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Sub resizeCategorizationGrid_Jingles()
On Error GoTo ErrorHandler
    
    With frm42MetaData.frmEmbedCategorization
        With .flxJingleGroupReceiver
            .ColWidth(1) = .width - (.ColWidth(4) + 260)
        End With
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeCategorizationGrid_Jingles: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub jingleFlexInitCategorization()
On Error GoTo ErrorHandler

    Dim lCol As Integer
    
    With frm42MetaData.frmEmbedCategorization.flxJinglesSender
        .Clear
        .Rows = 2
        .Cols = 21
        
        .FixedRows = 1
        .FixedCols = 0
        
        ' Column headings.
        .TextMatrix(0, 0) = sysCaptions_common_browser(22)
        .TextMatrix(0, 1) = sysCaptions_common_browser(5)
       
        
        For lCol = 0 To .Cols - 1
            .ColWidth(lCol) = 0
        Next lCol
        
        'resizeJingleFlex
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "jingleFlexInitCategorization: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub resizeJinglesFlex()
10    On Error GoTo ErrorHandler

20        With frm42MetaData.frmEmbedCategorization.flxJinglesSender
30            .ColWidth(1) = 600 * fontSizeWidthCoeff
40            .ColWidth(13) = 1300 * fontSizeWidthCoeff
50            .ColWidth(18) = 1000 * fontSizeWidthCoeff
              
                  
60            .ColWidth(0) = .width - (.ColWidth(1) + .ColWidth(13) + .ColWidth(18) + 260)
70        End With
          
80    Exit Sub
ErrorHandler:
90        Call ErrorLogWrite("ERR", "resizeJinglesFlex: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub JingleSetHeaderSender()
    With frm42MetaData.frmEmbedCategorization.flxJinglesSender
        .TextMatrix(0, 0) = sysCaptions_common_browser(22)
        .TextMatrix(0, 1) = sysCaptions_common_browser(5)
        .TextMatrix(0, 13) = sysCaptions_common_metadata(219)
        .TextMatrix(0, 18) = "extID"
        
    End With
End Sub
