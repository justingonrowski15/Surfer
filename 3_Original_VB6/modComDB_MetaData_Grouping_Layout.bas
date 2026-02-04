Attribute VB_Name = "modComDB_MetaData_Grouping_Layout"
Option Explicit

Public Sub resizeGroupingInMetadata(ByVal callerForm As Form)
10    On Error GoTo ErrorHandler

60            With callerForm
                  'Debug.Print "arrived"
70                If frm42MetaData.pctForm(8).Visible = True Then
                      frm42MetaData.pctForm(8).Visible = False
80                    .Width = frm42MetaData.pctForm(8).ScaleWidth ' * Screen.TwipsPerPixelX
90                    .Height = frm42MetaData.pctForm(8).ScaleHeight ' * Screen.TwipsPerPixelY
100                   .Move 0, 0 ' trick don't let child form dissapear
                      frm42MetaData.pctForm(8).Visible = True
110               End If
120           End With
          
140   Exit Sub
ErrorHandler:
    frm42MetaData.pctForm(8).Visible = True
150       Call ErrorLogWrite("ERR", "resizeGroupingInMetadata: " & Err.Description & " " & Erl)
End Sub

Public Sub setMetaDataGroupingLayout_SongCategory(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox, ByVal gridGroups As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    
    With pctHolder
        .Width = formWidth
        .Height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    gridGroups.Width = formWidth * Screen.TwipsPerPixelX - 800
    gridGroups.Height = formHeight * Screen.TwipsPerPixelX - 1600
    
    resizeMetaDataGroupFlex_SongCategory gridGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_SongCategory: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataGroupingLayout_JingleGroups(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox, ByVal gridGroups As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    
    With pctHolder
        .Width = formWidth
        .Height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    gridGroups.Width = formWidth * Screen.TwipsPerPixelX - 800
    gridGroups.Height = formHeight * Screen.TwipsPerPixelX - 1600
    
    resizeMetaDataGroupFlex_JingleGroups gridGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_JingleGroups: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataGroupingLayout_ClxGroups(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox, ByVal gridGroups As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    
    With pctHolder
        .Width = formWidth
        .Height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    gridGroups.Width = formWidth * Screen.TwipsPerPixelX - 800
    gridGroups.Height = formHeight * Screen.TwipsPerPixelX - 1600
    
    resizeMetaDataGroupFlex_ClxGroups gridGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_ClxGroups: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataGroupingLayout_VoiceGroups(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox, ByVal gridGroups As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    
    With pctHolder
        .Width = formWidth
        .Height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    gridGroups.Width = formWidth * Screen.TwipsPerPixelX - 800
    gridGroups.Height = formHeight * Screen.TwipsPerPixelX - 1600
    
    resizeMetaDataGroupFlex_VoiceGroups gridGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_VoiceGroups: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataGroupingLayout_NewsGroups(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox)
On Error GoTo ErrorHandler
    
    
    With pctHolder
        .Width = formWidth
        .Height = formHeight
        .Move 0, 0, formWidth, formHeight
        
        
    End With
     
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_NewsGroups: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataGroupingLayout_SongsTrash(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox, ByVal gridGroups As MSHFlexGrid, btn As asxPowerButton)
On Error GoTo ErrorHandler
    
    With pctHolder
        .Width = formWidth
        .Height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    gridGroups.Width = formWidth * Screen.TwipsPerPixelX - 1000
    gridGroups.Height = formHeight * Screen.TwipsPerPixelX - 1600
    
    btn.Left = gridGroups.Left + gridGroups.Width - btn.Width
    
    resizeMetaDataGroupFlex_SongsTrash gridGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_SongsTrash: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataGroupingLayout_JinglesTrash(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox, ByVal gridGroups As MSHFlexGrid, btn As asxPowerButton)
On Error GoTo ErrorHandler
    
    With pctHolder
        .Width = formWidth
        .Height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    gridGroups.Width = formWidth * Screen.TwipsPerPixelX - 1000
    gridGroups.Height = formHeight * Screen.TwipsPerPixelX - 1600
    
    btn.Left = gridGroups.Left + gridGroups.Width - btn.Width
    
    resizeMetaDataGroupFlex_JinglesTrash gridGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_JinglesTrash: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataGroupingLayout_ClxTrash(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox, ByVal gridGroups As MSHFlexGrid, btn As asxPowerButton)
On Error GoTo ErrorHandler
    
    With pctHolder
        .Width = formWidth
        .Height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    gridGroups.Width = formWidth * Screen.TwipsPerPixelX - 1000
    gridGroups.Height = formHeight * Screen.TwipsPerPixelX - 1600
    
    btn.Left = gridGroups.Left + gridGroups.Width - btn.Width
    
    resizeMetaDataGroupFlex_ClxTrash gridGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_ClxTrash: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setMetaDataGroupingLayout_VoiceTrash(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox, ByVal gridGroups As MSHFlexGrid, btn As asxPowerButton)
On Error GoTo ErrorHandler
    
    With pctHolder
        .Width = formWidth
        .Height = formHeight
        .Move 0, 0, formWidth, formHeight
    End With
    
    gridGroups.Width = formWidth * Screen.TwipsPerPixelX - 1000
    gridGroups.Height = formHeight * Screen.TwipsPerPixelX - 1600
    
    btn.Left = gridGroups.Left + gridGroups.Width - btn.Width
    
    resizeMetaDataGroupFlex_VoiceTrash gridGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataGroupingLayout_VoiceTrash: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub resizeMetaDataGroupFlex_SongCategory(grid As MSHFlexGrid)
On Error GoTo ErrorHandler

    With grid
        .ColWidth(0) = 0 'ID
        
        .ColWidth(1) = 0
        .ColWidth(2) = 600 ' color display
        
        .ColWidth(4) = 2000 '   short title
        
        .ColWidth(5) = 0    ' short info value 0/1 in defSongCategoryElse02
        .ColWidth(6) = 1200 ' short info display
        
        .ColWidth(7) = 0    '
        .ColWidth(8) = 2000 ' max freq display
        
        .ColWidth(9) = 0    '
        .ColWidth(10) = 2000 ' performer max freq display
        
        .ColWidth(11) = 0    '
        .ColWidth(12) = 2000 ' hour difference display
        
        .ColWidth(13) = 0 'OwnRadio ID
        
        If defCompactSongsEnabled = 0 Then
            .ColWidth(15) = 0
        Else
            .ColWidth(15) = 1400
        End If
                          
        .ColWidth(3) = (.Width - (.ColWidth(2) + .ColWidth(4) + .ColWidth(6) + .ColWidth(8) + .ColWidth(10) + .ColWidth(12) + .ColWidth(15) + 260)) / 2 ' title
        
        .ColWidth(14) = .ColWidth(3)
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGroupFlex_SongCategory: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub resizeMetaDataGroupFlex_JingleGroups(grid As MSHFlexGrid)
On Error GoTo ErrorHandler

    With grid
        .ColWidth(0) = 0 'ID
        .ColWidth(2) = 0 'GroupsOrder
        .ColWidth(3) = 0 'OwnRadio ID
        .ColWidth(4) = 4000 'OwnRadio display
        If defCompactJinglesEnabled = 0 Then
            .ColWidth(5) = 0
        Else
            .ColWidth(5) = 1600
        End If
        
        .ColWidth(1) = .Width - (.ColWidth(4) + .ColWidth(5) + 290) ' title
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGroupFlex_JingleGroups: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub resizeMetaDataGroupFlex_ClxGroups(grid As MSHFlexGrid)
On Error GoTo ErrorHandler

    With grid
        .ColWidth(0) = 0 'ID
        .ColWidth(2) = 0 'GroupsOrder
        .ColWidth(3) = 0 'OwnRadio ID
        .ColWidth(4) = 4000 'OwnRadio display
        .ColWidth(5) = 0    ' picture type ID
        .ColWidth(6) = 2000 ' picture display
        
        .ColWidth(1) = (.Width - (.ColWidth(4) + .ColWidth(6) + 260)) / 2 ' title
        .ColWidth(7) = .ColWidth(1) 'rds
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGroupFlex_ClxGroups: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub resizeMetaDataGroupFlex_VoiceGroups(grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim widthOfOtherColums As Single
    
    With grid
        .ColWidth(0) = 0 'ID
        .ColWidth(2) = 0 'GroupsOrder
        .ColWidth(3) = 0 'OwnRadio ID
        .ColWidth(4) = 2000 'OwnRadio display
        .ColWidth(5) = 800 ' nr of voices in group
        .ColWidth(6) = 2000 ' total lenght of voices in group
        
        .ColWidth(7) = 0 'MinQuota ID
        .ColWidth(8) = 1400 'MinQuota display
        .ColWidth(9) = 0 'MaxQuota ID
        .ColWidth(10) = 1400 'MaxQuota display
        .ColWidth(11) = 0 'NotifyIsOn ID
        .ColWidth(12) = 1200 'NotifyIsOn display
        .ColWidth(13) = 0 'NotifyRecipientUser ID
        .ColWidth(15) = 0 ' mark problem
        
        widthOfOtherColums = 7660 '2000 + 800 + 1400 + 1400 + 1200 + 260
        
        .ColWidth(1) = (.Width - widthOfOtherColums) / 2 ' title
        .ColWidth(14) = .ColWidth(1)            ' NotifyRecipientUser display
        
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGroupFlex_VoiceGroups: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub resizeMetaDataGroupFlex_SongsTrash(grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim widthOfOtherColums As Single
    
    With grid
        .ColWidth(0) = 0 'ID
        .ColWidth(1) = 1000 ' display ID
        .ColWidth(3) = 1000 ' display length
        .ColWidth(4) = 0    ' mslength
        .ColWidth(5) = 2600 ' RecordModifyDate
        .ColWidth(6) = 2000 ' RecordModifyComputer
        
        .ColWidth(9) = 0    ' FirstDay
        .ColWidth(10) = 0    ' LastDay
        .ColWidth(11) = 0    ' DayOfDeletion
        
        .ColWidth(12) = 0   ' search
        .ColWidth(13) = 0   ' selected
        
        widthOfOtherColums = 6860 '1000 + 1000 + 2000 + 2000 + 2000 + 260
        
        .ColWidth(2) = (.Width - widthOfOtherColums) / 3 ' title
        .ColWidth(7) = .ColWidth(2)
        .ColWidth(8) = .ColWidth(2)
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGroupFlex_SongsTrash: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub resizeMetaDataGroupFlex_JinglesTrash(grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim widthOfOtherColums As Single
    
    With grid
        .ColWidth(0) = 0 'ID
        .ColWidth(1) = 1000 ' display ID
        .ColWidth(3) = 1000 ' display length
        .ColWidth(4) = 0    ' mslength
        .ColWidth(5) = 2600 ' RecordModifyDate
        .ColWidth(6) = 2000 ' RecordModifyComputer
        
        .ColWidth(9) = 0    ' FirstDay
        .ColWidth(10) = 0    ' LastDay
        .ColWidth(11) = 0    ' DayOfDeletion
        
        .ColWidth(12) = 0   ' search
        .ColWidth(13) = 0   ' selected
        
        widthOfOtherColums = 6860 '1000 + 1000 + 2000 + 2000 + 2000 + 260
        
        .ColWidth(2) = (.Width - widthOfOtherColums) / 3 ' title
        .ColWidth(7) = .ColWidth(2)
        .ColWidth(8) = .ColWidth(2)
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGroupFlex_JinglesTrash: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub resizeMetaDataGroupFlex_ClxTrash(grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim widthOfOtherColums As Single
    Dim titleWidth As Single
    
    With grid
        .ColWidth(0) = 0 'ID
        .ColWidth(1) = 1000 ' display ID
        
        .ColWidth(3) = 0
        .ColWidth(4) = 0
        .ColWidth(5) = 0
        .ColWidth(6) = 0
        .ColWidth(7) = 0
        .ColWidth(8) = 2600 'Date
        .ColWidth(9) = 2000 'Gep
        .ColWidth(12) = 0
        .ColWidth(14) = 0
        .ColWidth(15) = 0
        
        widthOfOtherColums = 5600 + 260
        
        titleWidth = (.Width - widthOfOtherColums) / 4
        .ColWidth(2) = titleWidth
        
        .ColWidth(9) = titleWidth
        .ColWidth(10) = titleWidth
        .ColWidth(11) = titleWidth
        .ColWidth(13) = titleWidth
    End With
    
    '0 ID
        '1 display ID
        '2 title
        '3 beginning
        '4 underlay
        '5 breaking
        '6 ending
        '7 delinfo
        '8 del display_def_03_RecordModifyDate & " AS sysTorolve        '9
        '9 del display_def_03_RecordModifyComputer & " AS sysHely" _
        '10 del display_def_03_RecordModifyMode & " AS sysMod" _
        '11 del display_def_03_RecordModifyUser & " AS sysFelhasznalo" _
        '12 groupid
        '13 group display
        '14 srch
        '15 sele

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGroupFlex_ClxTrash: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub resizeMetaDataGroupFlex_VoiceTrash(grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim widthOfOtherColums As Single
    
    With grid
        .ColWidth(0) = 0 'ID
        .ColWidth(1) = 1000 ' display ID
        .ColWidth(3) = 1000 ' display length
        .ColWidth(4) = 0    ' mslength
        .ColWidth(5) = 2600 ' RecordModifyDate
        .ColWidth(6) = 2000 ' RecordModifyComputer
        
        .ColWidth(9) = 0    ' FirstDay
        .ColWidth(10) = 0    ' LastDay
        .ColWidth(11) = 0    ' DayOfDeletion
        
        .ColWidth(12) = 0   ' search
        .ColWidth(13) = 0 '1000   ' selected
        
        widthOfOtherColums = 6860 ' + 1000
        
        .ColWidth(2) = (.Width - widthOfOtherColums) / 3 ' title
        .ColWidth(7) = .ColWidth(2)
        .ColWidth(8) = .ColWidth(2)
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "resizeMetaDataGroupFlex_VoiceTrash: " & " " & Err.Number & " " & Err.Description & " " & Erl)
End Sub

Public Sub highlightThisPlainFlexRowMarkDifferentRadio(grid As MSFlexGrid, selRow As Integer, RadioCol As Integer, startRow As Long, startCol As Integer, canHighlight As Boolean)
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    
    With grid
        ' first clear all
        .Redraw = False
        .Col = startCol
        .Row = startRow
        .ColSel = .Cols - 1
        .RowSel = .Rows - 1
        .FillStyle = flexFillRepeat
        .CellBackColor = .backColor
        .CellForeColor = .ForeColor
        
        ' color opened
        For lRow = startRow To .Rows - 1
            If canHighlight = True Then
                If lRow = selRow And .TextMatrix(lRow, RadioCol) <> "R" Then
                    .Col = startCol
                    .Row = lRow
                    .ColSel = .Cols - 1
                   
                    .CellBackColor = &H808080
                    .CellForeColor = .ForeColorSel
                End If
            End If
             
            If .TextMatrix(lRow, RadioCol) = "R" Then
                .Col = startCol
                .Row = lRow
                .ColSel = .Cols - 1
               
                .CellBackColor = &H808000               'White 'vbBlack '&HC0C0C0
            End If
        Next lRow
        
        .Redraw = True
    End With
    
    'highlightPreviousCategoryItem selRow
    
    DoEvents
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "highlightThisPlainFlexRowMarkDifferentRadio: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub highlightThisRow(grid As MSHFlexGrid, selRow As Long, IDCol As Integer, IDValue As Long, startRow As Long, startCol As Integer)
10    On Error GoTo ErrorHandler
          
          Dim ID As Long
          
          Dim lRow As Long
          Dim thisID As Long
          Dim colsMinus1Value As Integer
          
20        With grid
            If .name <> "flxSongCategory" Then
                colsMinus1Value = .Cols - 1
            Else
                colsMinus1Value = .Cols - 1
            End If
              
30            '.Redraw = False
40            .Col = startCol
50            .Row = startRow
60            .ColSel = colsMinus1Value '.Cols - 1
70            .RowSel = .Rows - 1
80            .FillStyle = flexFillRepeat
90            .CellBackColor = .backColor
100           .CellForeColor = .ForeColor
              
              ' if not called from  openAdOrder
110           If selRow <> -1 Then
120               ID = checkLongNumeric(.TextMatrix(selRow, IDCol))
                  
                  ' if no ID, do not highlight
130               If ID = 0 Then
140                   .Redraw = True
150                   Exit Sub
160               End If
                  
                  ' color selected
170               .Col = startCol
180               .Row = selRow
                  
190               .ColSel = colsMinus1Value '.Cols - 1
                  '.RowSel = selRow
200               .CellBackColor = .BackColorSel
210               .CellForeColor = vbBlack
220           End If
              
              ' color opened
230           For lRow = startRow To .Rows - 1
240               thisID = checkNumeric(.TextMatrix(lRow, IDCol))

250               If thisID = IDValue Then
260                   .Col = startCol
270                   .Row = lRow

280                   .ColSel = colsMinus1Value '.Cols - 1
                      '.RowSel = lRow
290                   .CellBackColor = &H808080
300                   .CellForeColor = .ForeColorSel
310               End If
320           Next lRow
              
330           '.Redraw = True
              
340       End With
          
350   Exit Sub
ErrorHandler:
360       grid.Redraw = True
370       Call ErrorLogWrite("ERR", "highlightThisRow: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub highlightThisTrashRow(grid As MSHFlexGrid, selRow As Long, IDCol As Integer, IDValue As Long, _
                                startRow As Long, startCol As Integer, isSelectedCol As Integer)
On Error GoTo ErrorHandler
    
    Dim ID As Long
    
    Dim lRow As Long
    Dim thisID As Long
    Dim colsMinus1Value As Integer
    'Debug.Print "highlightThisTrashRow"
    
    With grid
      If .name <> "flxSongCategory" Then
          colsMinus1Value = .Cols - 1
      Else
          colsMinus1Value = .Cols - 1
      End If
        
        '.Redraw = False
        .Col = startCol
        .Row = startRow
        .ColSel = colsMinus1Value '.Cols - 1
        .RowSel = .Rows - 1
        .FillStyle = flexFillRepeat
        .CellBackColor = .backColor
        .CellForeColor = .ForeColor
        
        ' if not called from  openAdOrder
        If selRow <> -1 Then
            ID = checkLongNumeric(.TextMatrix(selRow, IDCol))
            
            ' if no ID, do not highlight
            If ID = 0 Then
                .Redraw = True
                Exit Sub
            End If
            
            ' color selected
            .Col = startCol
            .Row = selRow
            
            .ColSel = colsMinus1Value '.Cols - 1
            '.RowSel = selRow
            .CellBackColor = .BackColorSel
            .CellForeColor = vbBlack
        End If
        
        ' color opened
        For lRow = startRow To .Rows - 1
            thisID = checkNumeric(.TextMatrix(lRow, IDCol))

            If thisID = IDValue Then
                .Col = startCol
                .Row = lRow

                .ColSel = colsMinus1Value '.Cols - 1
                '.RowSel = lRow
                .CellBackColor = &H808080
                .CellForeColor = .ForeColorSel
            Else
                If .TextMatrix(lRow, isSelectedCol) = "X" Then
                    .Col = startCol
                    .Row = lRow

                    .ColSel = colsMinus1Value '.Cols - 1
                    .CellBackColor = vbGreen
                    .CellForeColor = .ForeColorSel
               End If
            End If
        Next lRow
        
        '.Redraw = True
        
    End With
    
Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "highlightThisTrashRow: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub
