Option Strict Off
Option Explicit On
Module modComDB_MetaData_Special_Songs
	
    '	Public filterColorEmpty As Integer
    '	Public filterColorFilled As Integer

    '	Public filterButtonClicked As Short


    '	Public Sub setFilterFillColors()
    '		On Error GoTo ErrorHandler

    '		filterColorEmpty = &HFF00
    '		filterColorFilled = &HFF

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "setFilterFillColors: " & Err.Number)
    '	End Sub

    '	Public Sub initDayFilterGrid(ByRef callerIS As String)
    '		On Error GoTo ErrorHandler

    '		Dim lRow As Short
    '		Dim lCol As Short
    '		Dim wDayName As String

    '		With frm42MetaData
    '			With .flxDayFilter
    '				.Redraw = False
    '				.Width = VB6.TwipsToPixelsX(3400)
    '				.Height = VB6.TwipsToPixelsY(5300)

    '				.Clear()
    '                .set_Cols(8)
    '				.Rows = 25
    '                .set_ColWidth(0, 440)
    '				.set_RowHeight(0, 220)


    '				For lRow = 1 To 24
    '					.set_TextMatrix(lRow, 0, VB6.Format(lRow - 1, "00") & " ")
    '					.set_RowHeight(lRow, 210)

    '					For lCol = 1 To 7
    '						.Row = lRow
    '						.Col = lCol
    '						.CellBackColor = System.Drawing.ColorTranslator.FromOle(&HFF00)
    '					Next lCol
    '				Next lRow

    '				For lCol = 1 To 7
    '                    .set_ColWidth(lCol, 420)
    '					'UPGRADE_WARNING: Couldn't resolve default property of object GetShortDayNameNormal(). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '					wDayName = GetShortDayNameNormal(lCol)
    '					If Len(wDayName) = 1 Then wDayName = " " & wDayName
    '					.set_TextMatrix(0, lCol, wDayName)
    '				Next lCol
    '				.Redraw = True
    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		frm42MetaData.flxDayFilter.Redraw = True
    '		Call ErrorLogWrite("ERR", "initDayFilterGrid: " & Err.Number)
    '	End Sub

    '	Public Sub showSoundFilterCommand(ByRef filterCommand As String)
    '		On Error GoTo ErrorHandler

    '		Dim lRow As Short
    '		Dim lCol As Short

    '		Dim thisFilterCommand As String
    '		Dim fIndex As Short
    '		Dim fValue As String

    '		Dim tempstring As String

    '		thisFilterCommand = Trim(filterCommand)

    '		With frm42MetaData.flxDayFilter
    '			.Redraw = False
    '			For lRow = 1 To 24
    '				For lCol = 1 To 7
    '					.Row = lRow
    '					.Col = lCol

    '					fIndex = fIndex + 1
    '					fValue = Mid(thisFilterCommand, fIndex, 1)
    '					tempstring = tempstring & fValue

    '					Select Case fValue
    '						Case "0"
    '							.CellBackColor = System.Drawing.ColorTranslator.FromOle(filterColorEmpty)
    '						Case "1"
    '							.CellBackColor = System.Drawing.ColorTranslator.FromOle(filterColorFilled)
    '					End Select
    '				Next lCol
    '			Next lRow

    '			For lRow = 1 To 24
    '				For lCol = 1 To 7
    '					.Row = lRow
    '					.Col = lCol

    '					fIndex = fIndex + 1
    '					fValue = Mid(thisFilterCommand, fIndex, 1)
    '					tempstring = tempstring & fValue

    '					Select Case fValue
    '						Case "0"
    '							.CellBackColor = System.Drawing.ColorTranslator.FromOle(filterColorEmpty)
    '						Case "1"
    '							.CellBackColor = System.Drawing.ColorTranslator.FromOle(filterColorFilled)
    '					End Select
    '				Next lCol
    '			Next lRow
    '			.Redraw = True
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "showSoundFilterCommand: " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Function createSoundFilterCommand() As String
    '		On Error GoTo ErrorHandler

    '		Dim filterCommand As String
    '		Dim lRow As Short
    '		Dim lCol As Short
    '		Dim anyFiltered As Boolean

    '		With frm42MetaData.flxDayFilter
    '			.Redraw = False
    '			For lRow = 1 To 24
    '				For lCol = 1 To 7
    '					.Row = lRow
    '					.Col = lCol

    '					If System.Drawing.ColorTranslator.ToOle(.CellBackColor) = filterColorEmpty Then
    '						filterCommand = filterCommand & "0"
    '					Else
    '						filterCommand = filterCommand & "1"
    '						If anyFiltered = False Then anyFiltered = True
    '					End If
    '				Next lCol
    '			Next lRow
    '			.Redraw = True
    '		End With

    '		filterCommand = Trim(filterCommand)
    '		' write in database only if anything filtered
    '		If anyFiltered = True Then
    '			createSoundFilterCommand = filterCommand
    '		Else
    '			createSoundFilterCommand = " "
    '		End If

    '		'    If callerIS = "song" Then
    '		'        Call executeQuery_Main("UPDATE " & defTblSong & " SET " & defSongFilterCommand & " = '" & filterCommand & "' WHERE " & defSongID & " = " & selID)
    '		'    ElseIf callerIS = "signal" Then
    '		'        Call executeQuery_Main("UPDATE " & defTblSignal & " SET " & defSignalFilterCommand & " = '" & filterCommand & "' WHERE " & defSignalID & " = " & selID)
    '		'    End If

    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "createSoundFilterCommand: " & Err.Number)
    '	End Function

    '	Public Function getNextSongID() As Integer
    '		On Error GoTo ErrorHandler

    '		Dim rs As ADODB.Recordset

    '		' check frm42netdatabase.conSQLsongs
    '		If checkSQLDatabase("songs") = False Then
    '			'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '			Exit Function
    '		End If

    '		rs = New ADODB.Recordset
    '		rs.Open("SELECT max(" & def_00_DataID & ") FROM " & defTblSong, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)

    '		getNextSongID = rs.Fields(0).Value + 1

    '		rs.close()
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "getNextSongID: " & Err.Number & "  " & Err.Description)
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '		CloseConnection("songs", False)
    '	End Function
End Module