Attribute VB_Name = "modComDB_MetaData_Grouping"
Option Explicit

Public groupingRadioIs(0 To 5) As Integer
Public trashManagementRadioIs(0 To 5) As Integer


Public voiceGroupItemsCountArray() As Long
Public voiceGroupItemsLengthArray() As Long

Public Sub formatSongCategory_Grouping(ByVal grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim thisID As Long
    
    With grid
        .Redraw = False
        .TextMatrix(0, 1) = ""  ' color ID
        .TextMatrix(0, 2) = sysCaptions_common_expression(96) ' color display
        
        .TextMatrix(0, 3) = sysCaptions_common_metadata(71)    ' title
        .TextMatrix(0, 4) = sysCaptions_common_expression(24) '"Rövidítés (max 4)"
        
        .TextMatrix(0, 5) = ""  ' shortinfo = defSongCategoryElse02
        .TextMatrix(0, 6) = sysCaptions_common_expression(25) '"Rövid infóban"  ' shortinfo display yes/no
        
        .TextMatrix(0, 7) = ""                  '
        .TextMatrix(0, 8) = sysCaptions_selector_expression(13) ' Dal max. gyakoriság display
        
        .TextMatrix(0, 9) = ""                  '
        .TextMatrix(0, 10) = sysCaptions_selector_expression(14) ' Elõadó max. gyako. display
        
        .TextMatrix(0, 11) = ""                  '
        .TextMatrix(0, 12) = sysCaptions_selector_expression(15) ' Eltérés a tegnapitól display
        
        .TextMatrix(0, 13) = ""  '  radioID              '
        .TextMatrix(0, 14) = sysCaptions_common_metadata(69) ' "Rádió"
        .TextMatrix(0, 15) = sysCaptions_common_metadata(278) '"Kompaktálás"
        
        For lRow = 1 To .Rows - 1
            ' 1, 2
            ' color
            If checkLongNumeric(.TextMatrix(lRow, 1)) > 0 Then
                .Col = 2
                .Row = lRow
                .CellBackColor = .TextMatrix(lRow, 1)
            End If
            .TextMatrix(lRow, 2) = ""
            
            ' 3 is title
            
            ' 4 is short title
            
            ' 5, 6
            ' shortinfo in playlist
            If checkLongNumeric(.TextMatrix(lRow, 5)) = 0 Then
                .TextMatrix(lRow, 6) = sysCaptions_common_expression(11) '"Nem"
            Else
                .TextMatrix(lRow, 6) = sysCaptions_common_expression(10) '"Igen"
            End If
            
            ' max freq
            .TextMatrix(lRow, 8) = GetTimeWithDay(.TextMatrix(lRow, 7)) 'OLD: getMaxFreqByMins(.TextMatrix(lRow, 7))
            
            ' performer max freq
            .TextMatrix(lRow, 10) = GetTimeWithDay(.TextMatrix(lRow, 9)) 'OLD: getMaxFreqByMins(.TextMatrix(lRow, 9))
            
            ' hour difference
            .TextMatrix(lRow, 12) = GetTimeWithDay(.TextMatrix(lRow, 11)) 'OLD: getMaxFreqByMins(.TextMatrix(lRow, 11))
            
            ' radio
            thisID = checkLongNumeric(.TextMatrix(lRow, 0))
            If thisID > 0 Then
                .TextMatrix(lRow, 14) = getThisRadioTitleWithAllRadio(.TextMatrix(lRow, 13))
            End If
            
            If thisID > 0 Then
                ' compacting group (1 to 4)
                Select Case thisID
                    Case defCompactSongGroup(1)
                        .TextMatrix(lRow, 15) = GetThisLangText(sysCaptions_common_expression(26), "1") '"1. csoport"
                    Case defCompactSongGroup(2)
                        .TextMatrix(lRow, 15) = GetThisLangText(sysCaptions_common_expression(26), "2") '"2. csoport"
                    Case defCompactSongGroup(3)
                        .TextMatrix(lRow, 15) = GetThisLangText(sysCaptions_common_expression(26), "3") '"3. csoport"
                    Case defCompactSongGroup(4)
                        .TextMatrix(lRow, 15) = GetThisLangText(sysCaptions_common_expression(26), "4") '"4. csoport"
                    Case Else
                        .TextMatrix(lRow, 15) = ""
                End Select
            End If
        Next lRow
        .Redraw = True
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "formatSongCategory_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub formatJingleGroup_Grouping(ByVal grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim thisID As Long
    
    With grid
        .Redraw = False
        .TextMatrix(0, 1) = sysCaptions_common_metadata(72)
        .TextMatrix(0, 4) = sysCaptions_common_metadata(69) '"Rádió"
        .TextMatrix(0, 5) = sysCaptions_common_metadata(278) '"Kompaktálás"
        
        For lRow = 1 To .Rows - 1
            thisID = checkLongNumeric(.TextMatrix(lRow, 0))
            If thisID > 0 Then
                ' owner radio
                .TextMatrix(lRow, 4) = getThisRadioTitleWithAllRadio(.TextMatrix(lRow, 3))
                
                ' compacting group (1 to 4)
                Select Case thisID
                    Case defCompactJingleGroup(1)
                        .TextMatrix(lRow, 5) = GetThisLangText(sysCaptions_common_expression(26), "1") '"1. csoport"
                    Case defCompactJingleGroup(2)
                        .TextMatrix(lRow, 5) = GetThisLangText(sysCaptions_common_expression(26), "2") '"2. csoport"
                    Case defCompactJingleGroup(3)
                        .TextMatrix(lRow, 5) = GetThisLangText(sysCaptions_common_expression(26), "3") '"3. csoport"
                    Case defCompactJingleGroup(4)
                        .TextMatrix(lRow, 5) = GetThisLangText(sysCaptions_common_expression(26), "4") '"4. csoport"
                    Case Else
                        .TextMatrix(lRow, 5) = ""
                End Select
            End If
        Next lRow
        .Redraw = True
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "formatJingleGroup_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub formatClxGroup_Grouping(ByVal grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim thisID As Long
    
    With grid
        .Redraw = False
        .TextMatrix(0, 1) = sysCaptions_common_metadata(73) '"CLX kategória"
        .TextMatrix(0, 4) = sysCaptions_common_metadata(69) '"Rádió"
        .TextMatrix(0, 6) = sysCaptions_common_expression(27) '"Típus"
        .TextMatrix(0, 7) = sysCaptions_common_expression(28) '"RDS szöveg"
        
        For lRow = 1 To .Rows - 1
            thisID = checkLongNumeric(.TextMatrix(lRow, 0))
            If thisID > 0 Then
                .TextMatrix(lRow, 4) = getThisRadioTitleWithAllRadio(.TextMatrix(lRow, 3))
                .TextMatrix(lRow, 6) = getClxTypeDisplayByString(.TextMatrix(lRow, 5))
            End If
        Next lRow
        .Redraw = True
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "formatClxGroup_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub formatVoiceGroup_Grouping(ByVal grid As MSHFlexGrid)
10    On Error GoTo ErrorHandler
          
          Dim lRow As Integer
           
          Dim thisID As Long
          Dim thisLength As Long
          
          Dim thisMinQuota As Long
          Dim thisMaxQuota As Long
          Dim thisLengthInMins As Long
          
          Dim thisUserID As Long
          
          Dim thisToNotify As Integer
          
20        With grid
              If .Cols < 15 Then .Cols = 15
30            .Redraw = False
40            .TextMatrix(0, 1) = sysCaptions_common_metadata(74) '"Voice kategória"
50            .TextMatrix(0, 4) = sysCaptions_common_metadata(69) '"Rádió"
60            .TextMatrix(0, 5) = sysCaptions_common_metadata(245) ' "Darab"
70            .TextMatrix(0, 6) = sysCaptions_common_browser(5) '"Hossz"
80            .TextMatrix(0, 8) = sysCaptions_common_metadata(246) ' "Min.méret"
90            .TextMatrix(0, 10) = sysCaptions_common_metadata(247) ' "Max. méret"
100           .TextMatrix(0, 12) = sysCaptions_common_metadata(248) ' "Értesítés"
110           .TextMatrix(0, 14) = sysCaptions_common_metadata(249) ' "Értesítendõ munkatárs"
              
120           For lRow = 1 To .Rows - 1
130               thisID = checkLongNumeric(.TextMatrix(lRow, 0))
140                   If thisID > 0 Then
                      
                      ' display radio
150                   .TextMatrix(lRow, 4) = getThisRadioTitleWithAllRadio(.TextMatrix(lRow, 3))
                      
                      ' number of voices in group
160                   .TextMatrix(lRow, 5) = getAvailableElementLong(voiceGroupItemsCountArray, thisID)
                      
                      ' length of voice in group
170                   thisLength = getAvailableElementLong(voiceGroupItemsLengthArray, thisID)
180                   .TextMatrix(lRow, 6) = GetTimeOwnFormatted_ShorterDesc(thisLength)
                      
190                   thisMinQuota = checkLongNumeric(.TextMatrix(lRow, 7))
200                   thisMaxQuota = checkLongNumeric(.TextMatrix(lRow, 9))
                      
210                   thisLengthInMins = thisLength / 60000
                      
220                   thisToNotify = checkNumeric(.TextMatrix(lRow, 11))
                        
                      ' display min. and max quota
230                   .TextMatrix(lRow, 8) = GetThisLangText(sysCaptions_common_expression(156), "" & thisMinQuota)    'thisMinQuota & " perc"
240                   .TextMatrix(lRow, 10) = GetThisLangText(sysCaptions_common_expression(156), "" & thisMinQuota)   'thisMaxQuota & " perc"
                      
250                   thisUserID = checkLongNumeric(.TextMatrix(lRow, 13))
                      
260                   .TextMatrix(lRow, 15) = ""
                      
270                   If thisToNotify <> 0 Then
                          ' note if less than min quota
280                       If thisLengthInMins < thisMinQuota Then
290                           .Row = lRow
300                           .Col = 6
310                           .CellBackColor = &H80FF& ' orange
                              
320                           .TextMatrix(lRow, 15) = "L"
330                       End If
                          
                          ' note if more than max quota
340                       If thisLengthInMins > thisMaxQuota Then
350                           .Row = lRow
360                           .Col = 6
370                           .CellBackColor = vbRed
                              
380                           .TextMatrix(lRow, 15) = "M"
390                       End If
400                   End If
                      
                      
410                   If thisToNotify <> 0 Then
420                       .TextMatrix(lRow, 12) = sysCaptions_common_expression(10)
430                   Else
440                       .TextMatrix(lRow, 12) = sysCaptions_common_expression(11)
450                   End If
                      
460                   If thisUserID > 0 Then
470                       .TextMatrix(lRow, 14) = getThisUser(thisUserID)
480                   Else
490                       .TextMatrix(lRow, 14) = ""
500                   End If
510               End If
520           Next lRow
530           .Redraw = True
540       End With
          
ExitFromSub:
550       Exit Sub
ErrorHandler:
560       grid.Redraw = True
570       Call ErrorLogWrite("ERR", "formatVoiceGroup_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
580       Resume ExitFromSub
End Sub

Public Sub formatSongsTrash_Grouping(ByVal grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim thisID As Long
    
    Dim thisLength As Long
    
    With grid
        .Redraw = False
        .TextMatrix(0, 2) = getTitleWithFirstLetterUcaption(sysCaptions_common_metadata(26))   '"Dal"
        .Row = 0
        .Col = 5
        .CellAlignment = flexAlignLeftCenter
        .Col = 8
        .CellAlignment = flexAlignLeftCenter
        
        .TextMatrix(0, 3) = "Hossz"
        .TextMatrix(0, 5) = "Törölve"
        .TextMatrix(0, 6) = "Törlés helye"
        .TextMatrix(0, 7) = sysCaptions_common_metadata(252) ' "Törlés módja"
        .TextMatrix(0, 8) = "Felhasználó"
        
        
'        ' if no record
'        If .TextMatrix(0, 0) = "" Then
'            .Redraw = True
'            Exit Sub
'        End If
'
        For lRow = 1 To .Rows - 1
            thisID = checkLongNumeric(.TextMatrix(lRow, 0))
            If thisID > 0 Then
                .Row = lRow
                thisLength = checkLongNumeric(.TextMatrix(lRow, 4))
                .TextMatrix(lRow, 3) = GetShortTime(thisLength / 1000)
                .Col = 5
                .CellAlignment = flexAlignLeftCenter
                .TextMatrix(lRow, 5) = UnixToNormal(.TextMatrix(lRow, 5))
                .Col = 8
                .CellAlignment = flexAlignLeftCenter
                .TextMatrix(lRow, 8) = getThisUser(.TextMatrix(lRow, 8))
            End If
        Next lRow
        .Redraw = True
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "formatSongsTrash_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub formatJinglesTrash_Grouping(ByVal grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim thisID As Long
    
    Dim thisLength As Long
    
    With grid
        .Redraw = False
        
        
        .TextMatrix(0, 2) = sysCaptions_common_metadata(27)
        .TextMatrix(0, 3) = "Hossz"
        .TextMatrix(0, 5) = "Törölve"
        .TextMatrix(0, 6) = "Törlés helye"
        .TextMatrix(0, 7) = sysCaptions_common_metadata(252) '"Törlés módja"
        .TextMatrix(0, 8) = "Felhasználó"
        
        .Row = 0
        .Col = 5
        .CellAlignment = flexAlignLeftCenter
        .Col = 8
        .CellAlignment = flexAlignLeftCenter
        
'        ' if no record
'        If .TextMatrix(0, 0) = "" Then
'            .Redraw = True
'            Exit Sub
'        End If
        
        For lRow = 1 To .Rows - 1
            thisID = checkLongNumeric(.TextMatrix(lRow, 0))
            If thisID > 0 Then
                .Row = lRow
                thisLength = checkLongNumeric(.TextMatrix(lRow, 4))
                .TextMatrix(lRow, 3) = GetShortTime(thisLength / 1000)
                .Col = 5
                .CellAlignment = flexAlignLeftCenter
                .TextMatrix(lRow, 5) = UnixToNormal(.TextMatrix(lRow, 5))
                .Col = 8
                .CellAlignment = flexAlignLeftCenter
                .TextMatrix(lRow, 8) = getThisUser(.TextMatrix(lRow, 8))
            End If
        Next lRow
        .Redraw = True
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "formatjinglesTrash_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub formatclxTrash_Grouping(ByVal grid As MSHFlexGrid)
10    On Error GoTo ErrorHandler
          
          Dim lRow As Integer
          Dim thisID As Long
          
          Dim thisDelInfo As String
          Dim thisDelInfoArray() As String
          'Dim thisDelInfo As String
          
20        With grid
30            .Redraw = False
40            .TextMatrix(0, 2) = sysCaptions_common_metadata(28)

              .TextMatrix(0, 8) = "Törölve"
              .TextMatrix(0, 9) = "Törlés helye"
              .TextMatrix(0, 10) = "Törlés módja"
              .TextMatrix(0, 11) = "Felhasználó"
              .TextMatrix(0, 13) = "Kategória"



50            .Row = 0
              '.col = 5
              '.CellAlignment = flexAlignLeftCenter
              '.col = 8
              '.CellAlignment = flexAlignLeftCenter
              
              '.TextMatrix(0, 7) = sysCaptions_common_metadata(252) '"Törlés módja"
              
              ' if no record
60            If .TextMatrix(0, 0) = "" Then
70                .Redraw = True
80                Exit Sub
90            End If
              
100           For lRow = 1 To .Rows - 1
110               thisID = checkLongNumeric(.TextMatrix(lRow, 0))
                  
120               If thisID > 0 Then
130                   .Row = lRow
140                   thisDelInfo = Trim$(.TextMatrix(lRow, 7))
150                   If Len(thisDelInfo) > 0 Then
160                       thisDelInfoArray = Split(thisDelInfo, "|")
170                       .TextMatrix(lRow, 8) = UnixToNormal(checkLongNumeric(thisDelInfoArray(1)))
180                       If UBound(thisDelInfoArray) > 3 Then
190                           .TextMatrix(lRow, 9) = thisDelInfoArray(4)
200                       Else
210                           .TextMatrix(lRow, 9) = ""
220                       End If
230                       .TextMatrix(lRow, 10) = getThisUser(checkLongNumeric(thisDelInfoArray(2)))
240                       .TextMatrix(lRow, 11) = thisDelInfoArray(3)
250                   Else
260                       .TextMatrix(lRow, 8) = ""
270                       .TextMatrix(lRow, 9) = ""
280                       .TextMatrix(lRow, 10) = ""
290                       .TextMatrix(lRow, 11) = ""
300                   End If
                      
310                   .TextMatrix(lRow, 13) = getAvailableElementString(clxGroupArray, checkLongNumeric(.TextMatrix(lRow, 12)))
      '                thisLength = checkLongNumeric(.TextMatrix(lRow, 4))
      '                .TextMatrix(lRow, 3) = GetShortTime(thisLength / 1000)
      '                .col = 5
      '                .CellAlignment = flexAlignLeftCenter
      '                .TextMatrix(lRow, 5) = UnixToNormal(.TextMatrix(lRow, 5))
      '                .col = 8
      '                .CellAlignment = flexAlignLeftCenter
      '                .TextMatrix(lRow, 8) = getThisUser(.TextMatrix(lRow, 8))
320               End If
330           Next lRow
340           .Redraw = True
              
              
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
              '15 sel
              
350       End With
          
ExitFromSub:
360       Exit Sub
ErrorHandler:
370       grid.Redraw = True
380       Call ErrorLogWrite("ERR", "formatclxTrash_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
390       Resume ExitFromSub
End Sub


Public Sub formatVoicesTrash_Grouping(ByVal grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim thisID As Long
    
    Dim thisLength As Long
    Dim todayDay As String
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    With grid
        .Redraw = False
        .TextMatrix(0, 2) = sysCaptions_common_metadata(84) '"Hanganyag"
        .TextMatrix(0, 3) = "Hossz"
        .TextMatrix(0, 5) = "Törölve"
        .TextMatrix(0, 6) = "Törlés helye"
        .TextMatrix(0, 7) = sysCaptions_common_metadata(252) '"Törlés módja"
        .TextMatrix(0, 8) = "Felhasználó"
        
        .Row = 0
        .Col = 5
        .CellAlignment = flexAlignLeftCenter
        .Col = 8
        .CellAlignment = flexAlignLeftCenter
        
       
        
'        ' if no record
'        If .TextMatrix(0, 0) = "" Then
'            .Redraw = True
'            Exit Sub
'        End If
        
        For lRow = 1 To .Rows - 1
            thisID = checkLongNumeric(.TextMatrix(lRow, 0))
            If thisID > 0 Then
                .Row = lRow
                thisLength = checkLongNumeric(.TextMatrix(lRow, 4))
                .TextMatrix(lRow, 3) = GetShortTime(thisLength / 1000)
                .Col = 5
                .CellAlignment = flexAlignLeftCenter
                .TextMatrix(lRow, 5) = UnixToNormal(.TextMatrix(lRow, 5))
                .Col = 8
                .CellAlignment = flexAlignLeftCenter
                .TextMatrix(lRow, 8) = getThisUser(.TextMatrix(lRow, 8))
                'formatStatusColorVoices grid, lRow, 0, .Cols - 1, todayDay, checkLongNumeric(.TextMatrix(lRow, 9)), checkLongNumeric(.TextMatrix(lRow, 10)), checkLongNumeric(.TextMatrix(lRow, 11)), .TextMatrix(lRow, 12), .TextMatrix(lRow, 13)
            End If
        Next lRow
        .Redraw = True
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "formatVoicesTrash_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Function findNewestRecordInGrid(grid As MSHFlexGrid) As Integer
On Error GoTo ErrorHandler
    
    Dim lRow As Integer
    Dim maxRow As Integer
    
    Dim thisID As Long
    Dim maxID As Long
    
    
    With grid
        .Redraw = False
            For lRow = 1 To .Rows - 1
                thisID = checkLongNumeric(.TextMatrix(lRow, 0))
                
                If thisID > maxID Then
                    maxID = thisID
                    maxRow = lRow
                End If
            Next lRow
        .Redraw = True
    End With
    
    findNewestRecordInGrid = maxRow
    
ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "findNewestRecordInGrid: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromFunction
End Function

Private Function getMaxFreqByMins(selMins As Long) As String
On Error GoTo ErrorHandler
    
    Select Case selMins
        Case 3600
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "1")
        Case 7200
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "2")
        Case 10800
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "3")
        Case 14400
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "4")
        Case 18000
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "5")
        Case 21600
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "6")
        Case 25200
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "7")
        Case 28800
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "8")
        Case 32400
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "9")
        Case 36000
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "10")
        Case 39600
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "11")
        Case 43200
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "12")
        Case 57600
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "16")
        Case 72000
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "20")
        Case 86400
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "24")
        Case 108600
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "30")
        Case 129600
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "36")
        Case 172800
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "48")
        Case 216000
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "60")
        Case 259200
            getMaxFreqByMins = GetThisLangText(sysCaptions_common_expression(165), "72")
    End Select
    
ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getMaxFreqByMins: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromFunction
End Function

Public Function getClxTypeValueLongByString(ByVal selValueString As String) As Long
On Error GoTo ErrorHandler

    Select Case selValueString
        Case "news"
            getClxTypeValueLongByString = 1
        Case "commertials"
            getClxTypeValueLongByString = 2
        Case Else
            getClxTypeValueLongByString = 0
    End Select

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getClxTypeValueLongByString: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromFunction
End Function

Public Function setClxTypeValueStringByLong(selValueLong As Long) As String
On Error GoTo ErrorHandler

    Select Case selValueLong
        Case 1
            setClxTypeValueStringByLong = "news"
        Case 2
            setClxTypeValueStringByLong = "commertials"
        Case Else
            setClxTypeValueStringByLong = "-"
    End Select

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setClxTypeValueStringByLong: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromFunction
End Function

Public Function getClxTypeDisplayByString(ByVal selValueString As String) As String
On Error GoTo ErrorHandler

    Select Case selValueString
        Case "news"
            getClxTypeDisplayByString = "Hírblokk"
        Case "commertials"
            getClxTypeDisplayByString = "Reklámblokk"
        Case Else
            getClxTypeDisplayByString = "Általános"
    End Select

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getClxTypeDisplayByString: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromFunction
End Function

'*********************************************************************************************************************************
'***    compacting
'*********************************************************************************************************************************

