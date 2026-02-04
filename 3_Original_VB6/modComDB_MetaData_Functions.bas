Attribute VB_Name = "modComDB_MetaData_Functions"
Option Explicit

Public Const colorSelectedItem As Long = &HC0FFC0    '&H8000000F

Public Function setDatabaseTextField(inputText As String, limitLength As Integer) As String
On Error GoTo ErrorHandler
    
    Dim resultText As String
    
    resultText = Replace(inputText, "'", "chr(39)")
    resultText = Replace(resultText, "|", " ")
    resultText = Replace(resultText, ";", " ")
    resultText = Replace(resultText, "~", " ")
    resultText = Replace(resultText, "+", " ")
    resultText = Trim(resultText)
    
    If limitLength > 0 Then resultText = Left$(resultText, limitLength)
    
    If Len(resultText) > 0 Then
        resultText = resultText
    Else
        resultText = " " & resultText
    End If
    
    setDatabaseTextField = resultText
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setDatabaseTextField: " & Err.Number & "  " & Err.Description)
End Function

Public Function setDatabaseTextFieldNews(inputText As String, limitLength As Integer) As String
On Error GoTo ErrorHandler
    
    Dim resultText As String
    
    resultText = Replace(inputText, "'", "chr(39)")
    resultText = Replace(resultText, "|", " ")
    resultText = Replace(resultText, "~", " ")
    resultText = Replace(resultText, "+", " ")
    resultText = Trim(resultText)
    
    If limitLength > 0 Then resultText = Left$(resultText, limitLength)
    
    If Len(resultText) > 0 Then
        resultText = resultText
    Else
        resultText = " " & resultText
    End If
    
    setDatabaseTextFieldNews = resultText
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setDatabaseTextFieldNews: " & Err.Number & "  " & Err.Description)
End Function

Public Function setDatabaseTextFieldNews_ExceptPlus(inputText As String, limitLength As Integer) As String
On Error GoTo ErrorHandler
    
    Dim resultText As String
    
    resultText = Replace(inputText, "'", "chr(39)")
    resultText = Replace(resultText, "|", " ")
    resultText = Replace(resultText, "~", " ")
    resultText = Trim(resultText)
    
    If limitLength > 0 Then resultText = Left$(resultText, limitLength)
    
    If Len(resultText) > 0 Then
        resultText = resultText
    Else
        resultText = " " & resultText
    End If
    
    setDatabaseTextFieldNews_ExceptPlus = resultText
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setDatabaseTextFieldNews_ExceptPlus: " & Err.Number & "  " & Err.Description)
End Function

Public Function setDatabaseTextField_DoNotReplaceSystemChars(inputText As String) As String
On Error GoTo ErrorHandler
    
    Dim resultText As String
    
    resultText = Replace(inputText, "'", "chr(39)")
    resultText = Trim(resultText)
    
    If Len(resultText) > 0 Then
        resultText = resultText
    Else
        resultText = " " & resultText
    End If
    
    setDatabaseTextField_DoNotReplaceSystemChars = resultText
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setDatabaseTextField_DoNotReplaceSystemChars: " & Err.Number & "  " & Err.Description)
End Function

Public Function setDatabaseTextFieldSingleLine(inputText As String) As String
On Error GoTo ErrorHandler
    
    Dim resultText As String
    
    resultText = Replace$(inputText, "'", "chr(39)")
    resultText = Trim$(resultText)
    resultText = Replace$(resultText, vbNewLine, "")
    
    If Len(resultText) > 0 Then
        resultText = resultText
    Else
        resultText = " " & resultText
    End If
    
    setDatabaseTextFieldSingleLine = resultText
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setDatabaseTextFieldSingleLine: " & Err.Number & "  " & Err.Description)
End Function

Public Function setDatabaseTextFieldSingleLineDisplay(inputText As String) As String
On Error GoTo ErrorHandler
    
    Dim resultText As String
    
    resultText = Replace$(inputText, "chr(39)", "'")
    resultText = Trim$(resultText)
    resultText = Replace$(resultText, vbNewLine, "")
    
    If Len(resultText) > 0 Then
        resultText = resultText
    Else
        resultText = " " & resultText
    End If
    
    setDatabaseTextFieldSingleLineDisplay = resultText
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setDatabaseTextFieldSingleLineDisplay: " & Err.Number & "  " & Err.Description)
End Function

Public Function setDatabaseTextFieldDisplay(inputText As String) As String
On Error GoTo ErrorHandler
    
    Dim resultText As String
    
    resultText = Replace(inputText, "chr(39)", "'")
    resultText = Trim(resultText)
    
    If Len(resultText) > 0 Then
        resultText = resultText
    Else
        resultText = " " & resultText
    End If
    
    setDatabaseTextFieldDisplay = resultText
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setDatabaseTextFieldDisplay: " & Err.Number & "  " & Err.Description)
End Function

Public Function getYesNoValueInverse(ByVal selIntValue As Integer) As String
On Error GoTo ErrorHandler
    
    If selIntValue = 0 Then
        getYesNoValueInverse = sysCaptions_common_expression(10)
    Else
        getYesNoValueInverse = sysCaptions_common_expression(11)
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getYesNoValueInverse: " & Err.Number & "  " & Err.Description)
End Function

Public Function showNormalTimeFromUnixTime_OnlyDate(selUnixTime As Long) As String
On Error GoTo ErrorHandler
    
    If selUnixTime > 0 Then
        showNormalTimeFromUnixTime_OnlyDate = FormatDateTime(UnixToNormal(selUnixTime), vbShortDate)
    Else
        showNormalTimeFromUnixTime_OnlyDate = ""
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "showNormalTimeFromUnixTime_OnlyDate: " & Err.Number & "  " & Err.Description)
End Function

Public Function showNormalTimeFromUnixTime_DateAndTime(selUnixTime As Long) As String
On Error GoTo ErrorHandler
    
    If selUnixTime > 0 Then
        showNormalTimeFromUnixTime_DateAndTime = UnixToNormal(selUnixTime)
    Else
        showNormalTimeFromUnixTime_DateAndTime = ""
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "showNormalTimeFromUnixTime_DateAndTime: " & Err.Number & "  " & Err.Description)
End Function

Public Function getSoundStatusColor(todayDay As String, firstDay As String, lastDay As String, deleteDay As String) As Long
On Error GoTo ErrorHandler
    
    
    If todayDay < firstDay Then
        'sarga: meg nem
        getSoundStatusColor = vbYellow
    ElseIf todayDay >= firstDay And todayDay <= lastDay Then
        'feher: mehet
        getSoundStatusColor = &HFF00&    'vbWhite
    Else
        If todayDay < deleteDay Then
            'narancs: mar nem
            getSoundStatusColor = &H80FF&
        Else
            ' piros: torolheto
            getSoundStatusColor = vbRed
        End If
    End If
    
    'fehér:     mehet
    'piros: törölhetõ
    'sárga: még nem adásba
    'már nem narancs

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getSoundStatusColor: " & Err.Number & "  " & Err.Description)
End Function

Public Sub formatStatusColorVoices(grid As MSHFlexGrid, selRow As Long, startCol As Integer, maxCol As Integer, todayDay As String, firstDay As Long, lastDay As Long, deleteDay As Long, searched As String, selected As String)
On Error GoTo ErrorHandler
    
    Dim firstDayString As String
    Dim lastDayString As String
    Dim deleteDayString As String
    Dim validityColor As Long
    
    firstDayString = UnixToNormal_Day_WithPoint(firstDay)
    lastDayString = UnixToNormal_Day_WithPoint(lastDay)
    deleteDayString = UnixToNormal_Day_WithPoint(deleteDay)
    
    validityColor = getSoundStatusColor(todayDay, firstDayString, lastDayString, deleteDayString)
'    If selRow = 1 Then
'        Debug.Print todayDay & " " & firstDayString & " " & lastDayString & " " & deleteDayString
'    End I
    
    With grid
        If selRow > .Rows - 1 Then Exit Sub
        .row = selRow
        .col = startCol: .ColSel = maxCol
        
        If selected <> "X" Then
            .CellForeColor = validityColor
            'If validityColor <> vbRed Then
                .CellBackColor = sSourceUnSelectedBgColor
            'Else
               ' .CellBackColor = vbBlack
            'End If
        Else
            .CellForeColor = vbBlack
            .CellBackColor = colorSelectedItem
        End If
'        If selRow > .Rows - 1 Then Exit Sub
'        .Row = selRow
'        .Col = startCol: .ColSel = maxCol
'        If selected <> "X" Then
'            .CellBackColor = validityColor
'        Else
'            .CellBackColor = colorSelectedItem
'        End If
'        .CellForeColor = vbBlack
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "formatStatusColorVoices: " & Err.Number & "  " & Err.Description & " " & Erl)
    grid.Redraw = True
End Sub

Public Sub formatStatusColorNonVoices(grid As MSHFlexGrid, selRow As Long, startCol As Integer, maxCol As Integer, todayDay As String, firstDay As Long, lastDay As Long, deleteDay As Long, searched As String, selected As String)
On Error GoTo ErrorHandler
    
    Dim firstDayString As String
    Dim lastDayString As String
    Dim deleteDayString As String
    Dim validityColor As Long
    
    firstDayString = UnixToNormal_Day_WithPoint(firstDay)
    lastDayString = UnixToNormal_Day_WithPoint(lastDay)
    deleteDayString = UnixToNormal_Day_WithPoint(deleteDay)
    
    validityColor = getSoundStatusColor(todayDay, firstDayString, lastDayString, deleteDayString)
    
    With grid
        If selRow > .Rows - 1 Then Exit Sub
        .row = selRow
        .col = startCol: .ColSel = maxCol
        
        If selected <> "X" Then
            .CellForeColor = validityColor
            'If validityColor <> vbRed Then
                .CellBackColor = sSourceUnSelectedBgColor
            'Else
                '.CellBackColor = vbBlack
            'End If
        Else
            .CellForeColor = vbBlack
            .CellBackColor = colorSelectedItem
        End If
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "formatStatusColorNonVoices: " & Err.Number & "  " & Err.Description & " " & Erl)
    grid.Redraw = True
End Sub

Public Sub colorSSourceVoicesRecEditor(selGrid As MSHFlexGrid, prevRow As Long, nowRow As Long, startCol As Integer, maxCol As Integer)
On Error GoTo ErrorHandler
    
    Dim todayDay As String
    Dim firstDay As String
    Dim lastDay As String
    Dim deleteDay As String
    Dim validityColor As Long
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    With selGrid
        If prevRow > 0 Then
            formatStatusColorVoices selGrid, prevRow, 0, 3, todayDay, checkLongNumeric(.TextMatrix(prevRow, 5)), checkLongNumeric(.TextMatrix(prevRow, 6)), checkLongNumeric(.TextMatrix(prevRow, 7)), "", ""
        End If
        
        If .TextMatrix(nowRow, 13) <> "X" Then
            .row = nowRow: .col = startCol: .ColSel = maxCol: .CellBackColor = vbBlack: .CellForeColor = vbWhite
        Else
            .row = nowRow: .col = startCol: .ColSel = maxCol: .CellBackColor = colorSelectedItem: .CellForeColor = vbWhite
        End If
    End With

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "colorSSourceVoicesRecEditor: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub

Public Sub colorSSourceVoicesPlayer(selGrid As MSHFlexGrid, prevRow As Long, nowRow As Long, startCol As Integer, maxCol As Integer)
On Error GoTo ErrorHandler
    
    Dim todayDay As String
    Dim firstDay As String
    Dim lastDay As String
    Dim deleteDay As String
    Dim validityColor As Long
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    With selGrid
        If prevRow > 0 And prevRow < .Rows Then
            formatStatusColorVoices selGrid, prevRow, 0, maxCol, todayDay, .TextMatrix(prevRow, 9), .TextMatrix(prevRow, 10), .TextMatrix(prevRow, 11), .TextMatrix(prevRow, 12), .TextMatrix(prevRow, 13)
        End If

        .row = nowRow: .col = startCol: .ColSel = maxCol: .CellBackColor = sSourceSelectedBgColor: .CellForeColor = vbWhite
    End With

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "colorSSourceVoicesPlayer: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Public Sub colorSSourceSongsPlayer(selGrid As MSHFlexGrid, prevRow As Long, nowRow As Long, startCol As Integer, maxCol As Integer)
On Error GoTo ErrorHandler
    
    Dim todayDay As String
    Dim firstDay As String
    Dim lastDay As String
    Dim deleteDay As String
    Dim validityColor As Long
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    With selGrid '58, 59, 60, 48, 5z
        If prevRow > 0 And prevRow < .Rows Then
            formatStatusColorNonVoices selGrid, prevRow, 0, maxCol, todayDay, .TextMatrix(prevRow, 58), .TextMatrix(prevRow, 59), .TextMatrix(prevRow, 60), .TextMatrix(prevRow, 48), .TextMatrix(prevRow, 57)
        End If
       
        .row = nowRow: .col = startCol: .ColSel = maxCol: .CellBackColor = sSourceSelectedBgColor: .CellForeColor = vbWhite
    End With

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "colorSSourceSongsPlayer: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Public Sub colorSSourceJinglesPlayer(selGrid As MSHFlexGrid, prevRow As Long, nowRow As Long, startCol As Integer, maxCol As Integer)
On Error GoTo ErrorHandler
    
    Dim todayDay As String
    Dim firstDay As String
    Dim lastDay As String
    Dim deleteDay As String
    Dim validityColor As Long
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    With selGrid '12, 13, 14, 17, 18
        If prevRow > 0 And prevRow < .Rows Then
            formatStatusColorNonVoices selGrid, prevRow, 0, maxCol, todayDay, .TextMatrix(prevRow, 12), .TextMatrix(prevRow, 13), .TextMatrix(prevRow, 14), .TextMatrix(prevRow, 17), .TextMatrix(prevRow, 18)
        End If
       
        .row = nowRow: .col = startCol: .ColSel = maxCol: .CellBackColor = sSourceSelectedBgColor: .CellForeColor = vbWhite
    End With

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "colorSSourceJinglesPlayer: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Public Sub colorSSourceCLXPlayer(selGrid As MSHFlexGrid, prevRow As Long, nowRow As Long, startCol As Integer, maxCol As Integer)
On Error GoTo ErrorHandler
    
    Dim todayDay As String
    Dim firstDay As String
    Dim lastDay As String
    Dim deleteDay As String
    Dim validityColor As Long
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    With selGrid '24, 25, 26, 27, 28
        If prevRow > 0 And prevRow < .Rows Then
            formatStatusColorNonVoices selGrid, prevRow, 0, maxCol, todayDay, .TextMatrix(prevRow, 24), .TextMatrix(prevRow, 25), .TextMatrix(prevRow, 26), .TextMatrix(prevRow, 27), .TextMatrix(prevRow, 28)
        End If
       
        .row = nowRow: .col = startCol: .ColSel = maxCol: .CellBackColor = sSourceSelectedBgColor: .CellForeColor = vbWhite
    End With

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "colorSSourceCLXPlayer: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ErrorExiting
End Sub

Public Sub colorSSourceVoicesSimpleCLX(selGrid As MSHFlexGrid, prevRow As Long, nowRow As Long, startCol As Integer, maxCol As Integer)
On Error GoTo ErrorHandler
    
    Dim todayDay As String
    Dim firstDay As String
    Dim lastDay As String
    Dim deleteDay As String
    Dim validityColor As Long
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    With selGrid
        If prevRow > 0 Then
            formatStatusColorVoices selGrid, prevRow, 0, 4, todayDay, checkLongNumeric(.TextMatrix(prevRow, 5)), checkLongNumeric(.TextMatrix(prevRow, 6)), checkLongNumeric(.TextMatrix(prevRow, 7)), "", ""
        End If

        .row = nowRow: .col = startCol: .ColSel = maxCol: .CellBackColor = vbBlack: .CellForeColor = vbWhite
    End With

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "colorSSourceVoicesSimpleCLX: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub

Public Sub colorSSourceVoicesPlaylistEditor(selGrid As MSHFlexGrid, prevRow As Long, nowRow As Long, startCol As Integer, maxCol As Integer)
On Error GoTo ErrorHandler
    
    Dim todayDay As String
    Dim firstDay As String
    Dim lastDay As String
    Dim deleteDay As String
    Dim validityColor As Long
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    With selGrid
        If prevRow > 0 Then
            formatStatusColorVoices selGrid, prevRow, 0, 4, todayDay, checkLongNumeric(.TextMatrix(prevRow, 8)), checkLongNumeric(.TextMatrix(prevRow, 9)), checkLongNumeric(.TextMatrix(prevRow, 10)), "", ""
        End If

        .row = nowRow: .col = startCol: .ColSel = maxCol: .CellBackColor = vbBlack: .CellForeColor = vbWhite
    End With

ErrorExiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "colorSSourceVoicesPlaylistEditor: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Sub



Function UnixToNormal_Day_WithPoint(dVar As Long) As String
On Error Resume Next
    
   Dim UnixDate As Long
   Dim VBDate As Date
   Dim timeZone As Long
   
   timeZone = 2  'your timezone (taking in consideration daylight savings)
   UnixDate = dVar + 3600 * timeZone
   VBDate = DateAdd("s", UnixDate, #1/1/1970#)
   UnixToNormal_Day_WithPoint = Format$(VBDate, "yyyy.mm.dd.")
   
End Function
