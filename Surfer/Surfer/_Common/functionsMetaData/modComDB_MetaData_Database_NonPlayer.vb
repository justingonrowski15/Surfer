Option Strict Off
Option Explicit On
Module modComDB_MetaData_Database_NonPlayer
	
    '	Public Function checkExistMent_DataCBO(ByRef cbo As AxMSDataListLib.AxDataCombo, ByRef titleField As String, ByRef text As String) As Boolean
    '		On Error GoTo ErrorHandler

    '		'UPGRADE_NOTE: Text was upgraded to CtlText. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '		cbo.CtlText = text

    '		If cbo.MatchedWithList = True Then
    '			checkExistMent_DataCBO = True
    '		Else
    '			checkExistMent_DataCBO = False
    '		End If

    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "checkExistMent_DataCBO: " & Err.Number & "  " & Err.Description)
    '		checkExistMent_DataCBO = False
    '	End Function

    '	Public Sub fillDataCombo_Songs(ByRef cbo As AxMSDataListLib.AxDataCombo, ByRef query As String, ByRef caller As String)
    '		On Error GoTo ErrorHandler

    '		Dim rs As ADODB.Recordset

    '		' check frm42NETDatabase.conSQLSongs
    '		If checkSQLDatabase("songs") = False Then
    '			'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '			Exit Sub
    '		End If

    '		rs = New ADODB.Recordset
    '		rs.CursorLocation = ADODB.CursorLocationEnum.adUseClient
    '		rs.Open(query, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)
    '		'UPGRADE_NOTE: Object rs.ActiveConnection may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs.ActiveConnection = Nothing

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rs.RecordCount > 0 Then
    '				rs.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rs
    '				.RowSource = rs
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Songs: " & Err.Number & "  " & Err.Description & " " & caller)
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '		CloseConnection("songs", False)
    '	End Sub

    '	Public Sub fillDataCombo_Structure(ByRef cbo As AxMSDataListLib.AxDataCombo, ByRef query As String, ByRef caller As String)
    '		On Error GoTo ErrorHandler

    '		Dim rs As ADODB.Recordset

    '		' check frm42NETDatabase.conSQLStructures
    '		If checkSQLDatabase("structure") = False Then
    '			'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '			Exit Sub
    '		End If

    '		rs = New ADODB.Recordset
    '		rs.CursorLocation = ADODB.CursorLocationEnum.adUseClient
    '		rs.Open(query, frm42NETDatabase.conSQLStructures, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)
    '		'UPGRADE_NOTE: Object rs.ActiveConnection may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs.ActiveConnection = Nothing

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rs.RecordCount > 0 Then
    '				rs.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rs
    '				.RowSource = rs
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Structure: " & Err.Number & "  " & Err.Description & " " & caller)
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '		CloseConnection("structure", False)
    '	End Sub

    '	Public Sub fillDataCombo_News(ByRef cbo As AxMSDataListLib.AxDataCombo, ByRef query As String, ByRef caller As String)
    '		On Error GoTo ErrorHandler

    '		Dim rs As ADODB.Recordset

    '		' check frm42NETDatabase.conSQLnews
    '		If checkSQLDatabase("news") = False Then
    '			'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '			Exit Sub
    '		End If

    '		rs = New ADODB.Recordset
    '		rs.CursorLocation = ADODB.CursorLocationEnum.adUseClient
    '		rs.Open(query, frm42NETDatabase.conSQLNews, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)
    '		'UPGRADE_NOTE: Object rs.ActiveConnection may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs.ActiveConnection = Nothing

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rs.RecordCount > 0 Then
    '				rs.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rs
    '				.RowSource = rs
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_News: " & Err.Number & "  " & Err.Description & " " & caller)
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '		CloseConnection("news", False)
    '	End Sub

    '	Public Sub fillDataCombo_Structure_OwnerRadio(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short
    '		Dim thisRadio As String

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 60)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			If radioArray_VIS(0) = True Then
    '				.AddNew()
    '				.Fields("IDF").Value = 0
    '				.Fields("TIF").Value = sysCaptions_common_browser(30) '"Minden állomáson"
    '			End If

    '			For i = LBound(radioTitleArray) To UBound(radioTitleArray)
    '				thisRadio = getAvailableElementString(radioTitleArray, CInt(i))

    '				If i > 0 Then
    '					If Len(thisRadio) > 0 And getAvailableElementBoolean(radioArray_VIS, CInt(i)) = True Then
    '						.AddNew()
    '						.Fields("IDF").Value = i
    '						.Fields("TIF").Value = thisRadio
    '					End If
    '				End If
    '			Next i

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Structure_OwnerRadio: " & Err.Number & "  " & Err.Description & " " & Erl())
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Structure_OwnerRadioWithoutAll(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '10: On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Integer
    '		Dim thisRadio As String

    '20: With rsTemp
    '30: .Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '40: .Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 60)
    '50: .CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '60: .LockType = ADODB.LockTypeEnum.adLockOptimistic
    '70: .Open()

    '80: For i = LBound(radioTitleArray) To UBound(radioTitleArray)
    '90: thisRadio = getAvailableElementString(radioTitleArray, CInt(i))

    '100: If i > 0 Then
    '110: If Len(thisRadio) > 0 And getAvailableElementBoolean(radioArray_VIS, i) = True Then
    '120: .AddNew()
    '130: .Fields("IDF").Value = i
    '140: .Fields("TIF").Value = thisRadio
    '150: End If
    '160: End If
    '170: Next i

    '180: .Update()
    '190: End With

    '200: With cbo
    '			' unbind the current sources
    '210: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '220: 'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '230: If rsTemp.RecordCount > 0 Then
    '240: rsTemp.MoveFirst()
    '250: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '260: .RowSource = rsTemp
    '270: .ListField = "TIF"
    '280: .BoundColumn = "IDF"
    '290: End If

    '300: .ReFill()
    '310: 'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '320: End With

    '330: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '340: Exit Sub
    'ErrorHandler: 
    '350: Call ErrorLogWrite("ERR", "fillDataCombo_Structure_OwnerRadioWithoutAll: " & Err.Number & "  " & Err.Description & " " & Erl())
    '360: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_CompactingGroups(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 10)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = sysCaptions_common_expression(18) '"Törlés"

    '			.AddNew()
    '			.Fields("IDF").Value = 1
    '			.Fields("TIF").Value = GetThisLangText(sysCaptions_common_expression(26), "1") '"1. csoport"

    '			.AddNew()
    '			.Fields("IDF").Value = 2
    '			.Fields("TIF").Value = GetThisLangText(sysCaptions_common_expression(26), "2") '2. csoport"

    '			.AddNew()
    '			.Fields("IDF").Value = 3
    '			.Fields("TIF").Value = GetThisLangText(sysCaptions_common_expression(26), "3") '"3. csoport"

    '			.AddNew()
    '			.Fields("IDF").Value = 4
    '			.Fields("TIF").Value = GetThisLangText(sysCaptions_common_expression(26), "4") '"4. csoport"

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_CompactingGroups: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Songs_CollabMode(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 10)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = ""

    '			.AddNew()
    '			.Fields("IDF").Value = 1
    '			.Fields("TIF").Value = "&"

    '			.AddNew()
    '			.Fields("IDF").Value = 2
    '			.Fields("TIF").Value = "and"

    '			.AddNew()
    '			.Fields("IDF").Value = 3
    '			.Fields("TIF").Value = "with"

    '			.AddNew()
    '			.Fields("IDF").Value = 4
    '			.Fields("TIF").Value = "feat."

    '			.AddNew()
    '			.Fields("IDF").Value = 5
    '			.Fields("TIF").Value = "vs."

    '			.AddNew()
    '			.Fields("IDF").Value = 6
    '			.Fields("TIF").Value = "pres."

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Songs_CollabMode: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Genres(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_expression(6), 20) ' nincs adat

    '			.AddNew()
    '			.Fields("IDF").Value = 1
    '			.Fields("TIF").Value = "Blues"

    '			.AddNew()
    '			.Fields("IDF").Value = 2
    '			.Fields("TIF").Value = "Classical"

    '			.AddNew()
    '			.Fields("IDF").Value = 3
    '			.Fields("TIF").Value = "Country"

    '			.AddNew()
    '			.Fields("IDF").Value = 4
    '			.Fields("TIF").Value = "Electro/Dance"

    '			.AddNew()
    '			.Fields("IDF").Value = 5
    '			.Fields("TIF").Value = "Electronica"

    '			.AddNew()
    '			.Fields("IDF").Value = 6
    '			.Fields("TIF").Value = "Jazz"

    '			.AddNew()
    '			.Fields("IDF").Value = 7
    '			.Fields("TIF").Value = "Latin"

    '			.AddNew()
    '			.Fields("IDF").Value = 8
    '			.Fields("TIF").Value = "Metal"

    '			.AddNew()
    '			.Fields("IDF").Value = 9
    '			.Fields("TIF").Value = "Mulatós"

    '			.AddNew()
    '			.Fields("IDF").Value = 10
    '			.Fields("TIF").Value = "Pop"

    '			.AddNew()
    '			.Fields("IDF").Value = 11
    '			.Fields("TIF").Value = "RAndB"

    '			.AddNew()
    '			.Fields("IDF").Value = 12
    '			.Fields("TIF").Value = "Rap"

    '			.AddNew()
    '			.Fields("IDF").Value = 13
    '			.Fields("TIF").Value = "Reggae"

    '			.AddNew()
    '			.Fields("IDF").Value = 14
    '			.Fields("TIF").Value = "Rock"

    '			.AddNew()
    '			.Fields("IDF").Value = 15
    '			.Fields("TIF").Value = "Soul"

    '			.AddNew()
    '			.Fields("IDF").Value = 16
    '			.Fields("TIF").Value = "Soundtrack"

    '			.AddNew()
    '			.Fields("IDF").Value = 17
    '			.Fields("TIF").Value = "World"

    '			.AddNew()
    '			.Fields("IDF").Value = 18
    '			.Fields("TIF").Value = "NMMH - 18"

    '			.AddNew()
    '			.Fields("IDF").Value = 19
    '			.Fields("TIF").Value = "NMMH - 19"

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Genres: " & Err.Number & "  " & Err.Description)
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Ages(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = Left(sysCaptions_common_expression(6), 20) ' nincs adat

    '			.AddNew()
    '			.Fields("IDF").Value = 1
    '			.Fields("TIF").Value = Left(sysCaptions_common_metadata(152), 20) '"Korhatár nélkül"

    '			.AddNew()
    '			.Fields("IDF").Value = 2
    '			.Fields("TIF").Value = "6"

    '			.AddNew()
    '			.Fields("IDF").Value = 3
    '			.Fields("TIF").Value = "12"

    '			.AddNew()
    '			.Fields("IDF").Value = 4
    '			.Fields("TIF").Value = "16"

    '			.AddNew()
    '			.Fields("IDF").Value = 5
    '			.Fields("TIF").Value = "18"

    '			.AddNew()
    '			.Fields("IDF").Value = 6
    '			.Fields("TIF").Value = Left(sysCaptions_common_metadata(153), 20) '"Nem közzétehetõ"

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Ages: " & Err.Number & "  " & Err.Description)
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_PublicService(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = "" & sysCaptions_common_expression(6) ' nincs adat

    '			.AddNew()
    '			.Fields("IDF").Value = 1
    '			.Fields("TIF").Value = "T"

    '			.AddNew()
    '			.Fields("IDF").Value = 2
    '			.Fields("TIF").Value = "H"

    '			.AddNew()
    '			.Fields("IDF").Value = 3
    '			.Fields("TIF").Value = "F"

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_PublicService: " & Err.Number & "  " & Err.Description)
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_ProgramType(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_expression(6), 20) ' nincs adat

    '			.AddNew()
    '			.Fields("IDF").Value = 1
    '			.Fields("TIF").Value = "A"

    '			.AddNew()
    '			.Fields("IDF").Value = 2
    '			.Fields("TIF").Value = "B"

    '			.AddNew()
    '			.Fields("IDF").Value = 3
    '			.Fields("TIF").Value = "C"

    '			.AddNew()
    '			.Fields("IDF").Value = 4
    '			.Fields("TIF").Value = "D"

    '			.AddNew()
    '			.Fields("IDF").Value = 5
    '			.Fields("TIF").Value = "E"

    '			.AddNew()
    '			.Fields("IDF").Value = 6
    '			.Fields("TIF").Value = "F"

    '			.AddNew()
    '			.Fields("IDF").Value = 7
    '			.Fields("TIF").Value = "G"

    '			.AddNew()
    '			.Fields("IDF").Value = 8
    '			.Fields("TIF").Value = "H"

    '			.AddNew()
    '			.Fields("IDF").Value = 9
    '			.Fields("TIF").Value = "I"

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_ProgramType: " & Err.Number & "  " & Err.Description)
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_ProgramTypeForCLX(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_expression(157), 20) ' Nincs definiálva

    '			.AddNew()
    '			.Fields("IDF").Value = 1
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(30), 20) ' Reklám

    '			.AddNew()
    '			.Fields("IDF").Value = 2
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_expression(158), 20) ' Mûsorszám

    '			.AddNew()
    '			.Fields("IDF").Value = 3
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_expression(159), 20) ' TCR

    '			.AddNew()
    '			.Fields("IDF").Value = 4
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_expression(160), 20) ' Közérdekû-közlemény

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_ProgramTypeForCLX: " & Err.Number & "  " & Err.Description)
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub


    '	Public Sub fillDataCombo_Songs_PerformerRole(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(0), 20)

    '			.AddNew()
    '			.Fields("IDF").Value = 1
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(1), 20)

    '			.AddNew()
    '			.Fields("IDF").Value = 2
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(2), 20)

    '			.AddNew()
    '			.Fields("IDF").Value = 3
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(3), 20)

    '			.AddNew()
    '			.Fields("IDF").Value = 4
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(4), 20)

    '			.AddNew()
    '			.Fields("IDF").Value = 5
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(5), 20)

    '			.AddNew()
    '			.Fields("IDF").Value = 6
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(6), 20) '"Acapella"

    '			.AddNew()
    '			.Fields("IDF").Value = 7
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(7), 20) '"Vegyeskar"

    '			.AddNew()
    '			.Fields("IDF").Value = 8
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(8), 20) '"Zongora"



    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Songs_PerformerRole: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Songs_HighCat(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '10: On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '20: With rsTemp
    '30: .Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '40: .Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '50: .CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '60: .LockType = ADODB.LockTypeEnum.adLockOptimistic
    '70: .Open()

    '80: .AddNew()
    '90: .Fields("IDF").Value = 0
    '100: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(132), 20) '"Nincs kiemelve"

    '110: .AddNew()
    '120: .Fields("IDF").Value = 1
    '130: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(133), 20) '"Kiemelt 1"

    '140: .AddNew()
    '150: .Fields("IDF").Value = 2
    '160: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(134), 20) '"Kiemelt 2"

    '170: .AddNew()
    '180: .Fields("IDF").Value = 3
    '190: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(135), 20) '"Kiemelt 3"



    '200: .Update()
    '210: End With

    '220: With cbo
    '			' unbind the current sources
    '230: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '240: 'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '250: If rsTemp.RecordCount > 0 Then
    '260: rsTemp.MoveFirst()
    '270: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '280: .RowSource = rsTemp
    '290: .ListField = "TIF"
    '300: .BoundColumn = "IDF"
    '310: End If

    '320: .ReFill()
    '330: 'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '340: End With

    '350: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '360: Exit Sub
    'ErrorHandler: 
    '370: Call ErrorLogWrite("ERR", "fillDataCombo_Songs_HighCat: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '380: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Songs_StartingMode(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '10: On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '20: With rsTemp
    '30: .Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '40: .Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '50: .CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '60: .LockType = ADODB.LockTypeEnum.adLockOptimistic
    '70: .Open()

    '80: .AddNew()
    '90: .Fields("IDF").Value = 0
    '100: .Fields("TIF").Value = "" & Left(sysCaptions_common_expression(6), 20)

    '110: .AddNew()
    '120: .Fields("IDF").Value = 1
    '130: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(136), 20) '"Indul"

    '140: .AddNew()
    '150: .Fields("IDF").Value = 2
    '160: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(137), 20) '"Nem indul"

    '170: .AddNew()
    '180: .Fields("IDF").Value = 3
    '190: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(138), 20) '"Beúszik"

    '200: .Update()
    '210: End With

    '220: With cbo
    '			' unbind the current sources
    '230: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '240: 'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '250: If rsTemp.RecordCount > 0 Then
    '260: rsTemp.MoveFirst()
    '270: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '280: .RowSource = rsTemp
    '290: .ListField = "TIF"
    '300: .BoundColumn = "IDF"
    '310: End If

    '320: .ReFill()
    '330: 'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '340: End With

    '350: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '360: Exit Sub
    'ErrorHandler: 
    '370: Call ErrorLogWrite("ERR", "fillDataCombo_Songs_StartingMode: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '380: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Songs_endingMode(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '10: On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '20: With rsTemp
    '30: .Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '40: .Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '50: .CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '60: .LockType = ADODB.LockTypeEnum.adLockOptimistic
    '70: .Open()

    '80: .AddNew()
    '90: .Fields("IDF").Value = 0
    '100: .Fields("TIF").Value = "" & Left(sysCaptions_common_expression(6), 20)

    '110: .AddNew()
    '120: .Fields("IDF").Value = 1
    '130: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(139), 20) '"Lezár"

    '140: .AddNew()
    '150: .Fields("IDF").Value = 2
    '160: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(140), 20) '"Úszik"

    '170: .AddNew()
    '180: .Fields("IDF").Value = 3
    '190: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(141), 20) '"Úszva zár"

    '200: .Update()
    '210: End With

    '220: With cbo
    '			' unbind the current sources
    '230: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '240: 'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '250: If rsTemp.RecordCount > 0 Then
    '260: rsTemp.MoveFirst()
    '270: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '280: .RowSource = rsTemp
    '290: .ListField = "TIF"
    '300: .BoundColumn = "IDF"
    '310: End If

    '320: .ReFill()
    '330: 'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '340: End With

    '350: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '360: Exit Sub
    'ErrorHandler: 
    '370: Call ErrorLogWrite("ERR", "fillDataCombo_Songs_endingMode: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '380: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Songs_Fit(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '10: On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '20: With rsTemp
    '30: .Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '40: .Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '50: .CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '60: .LockType = ADODB.LockTypeEnum.adLockOptimistic
    '70: .Open()

    '80: .AddNew()
    '90: .Fields("IDF").Value = 0
    '100: .Fields("TIF").Value = "" & Left(sysCaptions_common_expression(6), 20)

    '110: For i = 1 To 10
    '120: .AddNew()
    '130: .Fields("IDF").Value = i
    '140: .Fields("TIF").Value = Trim(Str(i))
    '150: Next i

    '160: .Update()
    '170: End With

    '180: With cbo
    '			' unbind the current sources
    '190: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '200: 'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '210: If rsTemp.RecordCount > 0 Then
    '220: rsTemp.MoveFirst()
    '230: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '240: .RowSource = rsTemp
    '250: .ListField = "TIF"
    '260: .BoundColumn = "IDF"
    '270: End If

    '280: .ReFill()
    '290: 'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '300: End With

    '310: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '320: Exit Sub
    'ErrorHandler: 
    '330: Call ErrorLogWrite("ERR", "fillDataCombo_Songs_Fit: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '340: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Structure_ClxType(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '10: On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '20: With rsTemp
    '30: .Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '40: .Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '50: .CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '60: .LockType = ADODB.LockTypeEnum.adLockOptimistic
    '70: .Open()

    '80: .AddNew()
    '90: .Fields("IDF").Value = 0
    '100: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(142), 20) '"Általános"

    '110: .AddNew()
    '120: .Fields("IDF").Value = 1
    '130: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(143), 20) '"Hírblokk"

    '140: .AddNew()
    '150: .Fields("IDF").Value = 2
    '160: .Fields("TIF").Value = "" & Left(sysCaptions_common_metadata(144), 20) '"Reklámblokk"

    '170: .Update()
    '180: End With

    '190: With cbo
    '			' unbind the current sources
    '200: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '210: 'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '220: If rsTemp.RecordCount > 0 Then
    '230: rsTemp.MoveFirst()
    '240: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '250: .RowSource = rsTemp
    '260: .ListField = "TIF"
    '270: .BoundColumn = "IDF"
    '280: End If

    '290: .ReFill()
    '300: 'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '310: End With

    '320: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '330: Exit Sub

    'ErrorHandler: 
    '		'A többlépéses mûvelet hibát okozott. akkor van, ha az adVarChar hossza kisebb, mint a beírandó hossza
    '340: Call ErrorLogWrite("ERR", "fillDataCombo_Structure_ClxType: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '350: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub



    '	Public Sub fillDataCombo_Songs_MaxFreq(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = "-"

    '			.AddNew()
    '			.Fields("IDF").Value = 3600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "1")

    '			.AddNew()
    '			.Fields("IDF").Value = 7200
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "2")

    '			.AddNew()
    '			.Fields("IDF").Value = 10800
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "3")

    '			.AddNew()
    '			.Fields("IDF").Value = 14400
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "4")

    '			.AddNew()
    '			.Fields("IDF").Value = 18000
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "5")

    '			.AddNew()
    '			.Fields("IDF").Value = 21600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "6")

    '			.AddNew()
    '			.Fields("IDF").Value = 25200
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "7")

    '			.AddNew()
    '			.Fields("IDF").Value = 28800
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "8")

    '			.AddNew()
    '			.Fields("IDF").Value = 32400
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "9")

    '			.AddNew()
    '			.Fields("IDF").Value = 36000
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "10")

    '			.AddNew()
    '			.Fields("IDF").Value = 39600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "11")

    '			.AddNew()
    '			.Fields("IDF").Value = 43200
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "12")

    '			.AddNew()
    '			.Fields("IDF").Value = 57600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "16")

    '			.AddNew()
    '			.Fields("IDF").Value = 72000
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "20")

    '			.AddNew()
    '			.Fields("IDF").Value = 86400
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "24")

    '			.AddNew()
    '			.Fields("IDF").Value = 108600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "30")

    '			.AddNew()
    '			.Fields("IDF").Value = 129600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "36")

    '			.AddNew()
    '			.Fields("IDF").Value = 172800
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "48")

    '			.AddNew()
    '			.Fields("IDF").Value = 216000
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "60")

    '			.AddNew()
    '			.Fields("IDF").Value = 259200
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "72")



    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Songs_MaxFreq: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '	End Sub

    '	Public Sub fillDataCombo_Songs_MaxFreqPerformer(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = "-"

    '			.AddNew()
    '			.Fields("IDF").Value = 3600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "1")

    '			.AddNew()
    '			.Fields("IDF").Value = 7200
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "2")

    '			.AddNew()
    '			.Fields("IDF").Value = 10800
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "3")

    '			.AddNew()
    '			.Fields("IDF").Value = 14400
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "4")

    '			.AddNew()
    '			.Fields("IDF").Value = 18000
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "5")

    '			.AddNew()
    '			.Fields("IDF").Value = 21600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "6")

    '			.AddNew()
    '			.Fields("IDF").Value = 25200
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "7")

    '			.AddNew()
    '			.Fields("IDF").Value = 28800
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "8")

    '			.AddNew()
    '			.Fields("IDF").Value = 32400
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "9")

    '			.AddNew()
    '			.Fields("IDF").Value = 36000
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "10")

    '			.AddNew()
    '			.Fields("IDF").Value = 39600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "11")

    '			.AddNew()
    '			.Fields("IDF").Value = 43200
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "12")

    '			.AddNew()
    '			.Fields("IDF").Value = 57600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "16")

    '			.AddNew()
    '			.Fields("IDF").Value = 72000
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "20")

    '			.AddNew()
    '			.Fields("IDF").Value = 86400
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "24")

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Songs_MaxFreqPerformer: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '	End Sub

    '	Public Sub fillDataCombo_Songs_HourDiff(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = "-"

    '			.AddNew()
    '			.Fields("IDF").Value = 3600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "1")

    '			.AddNew()
    '			.Fields("IDF").Value = 7200
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "2")

    '			.AddNew()
    '			.Fields("IDF").Value = 10800
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "3")

    '			.AddNew()
    '			.Fields("IDF").Value = 14400
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "4")

    '			.AddNew()
    '			.Fields("IDF").Value = 18000
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "5")

    '			.AddNew()
    '			.Fields("IDF").Value = 21600
    '			.Fields("TIF").Value = "" & GetThisLangText(sysCaptions_common_expression(165), "6")

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Songs_HourDiff: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '	End Sub


    '	Public Sub fillDataCombo_Structure_YesNo(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '		On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '		With rsTemp
    '			.Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '			.Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 20)
    '			.CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '			.LockType = ADODB.LockTypeEnum.adLockOptimistic
    '			.Open()

    '			.AddNew()
    '			.Fields("IDF").Value = 0
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_expression(11), 20) ' nem

    '			.AddNew()
    '			.Fields("IDF").Value = 1
    '			.Fields("TIF").Value = "" & Left(sysCaptions_common_expression(10), 20) ' igen

    '			.Update()
    '		End With

    '		With cbo
    '			' unbind the current sources
    '			'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '			'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '			If rsTemp.RecordCount > 0 Then
    '				rsTemp.MoveFirst()
    '				'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '				.RowSource = rsTemp
    '				.ListField = "TIF"
    '				.BoundColumn = "IDF"
    '			End If

    '			.ReFill()
    '			'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '		End With

    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "fillDataCombo_Structure_YesNo: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '		'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Structure_UserEnabledOrNot(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '10: On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short

    '20: With rsTemp
    '30: .Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '40: .Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 30)
    '50: .CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '60: .LockType = ADODB.LockTypeEnum.adLockOptimistic
    '70: .Open()

    '80: .AddNew()
    '90: .Fields("IDF").Value = 0
    '100: .Fields("TIF").Value = sysCaptions_common_expression(153) '"Tiltott felhasználó"

    '110: .AddNew()
    '120: .Fields("IDF").Value = 1
    '130: .Fields("TIF").Value = sysCaptions_common_expression(154) '"Engedélyezett felhasználó"

    '140: .Update()
    '150: End With

    '160: With cbo
    '			' unbind the current sources
    '170: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '180: 'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '190: If rsTemp.RecordCount > 0 Then
    '200: rsTemp.MoveFirst()
    '210: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '220: .RowSource = rsTemp
    '230: .ListField = "TIF"
    '240: .BoundColumn = "IDF"
    '250: End If

    '260: .ReFill()
    '270: 'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '280: End With

    '290: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '300: Exit Sub
    'ErrorHandler: 
    '310: Call ErrorLogWrite("ERR", "fillDataCombo_Structure_UserEnabledOrNot: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & cbo.Name)
    '320: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	Public Sub fillDataCombo_Structure_Users(ByRef cbo As AxMSDataListLib.AxDataCombo)
    '10: On Error GoTo ErrorHandler

    '		' Creates a disconnected recordset on the fly
    '		Dim rsTemp As New ADODB.Recordset
    '		Dim i As Short
    '		Dim thisUser As String

    '		Dim tmpUserArray() As String

    '20: With rsTemp
    '30: .Fields.Append("IDF", ADODB.DataTypeEnum.adInteger, 1)
    '40: .Fields.Append("TIF", ADODB.DataTypeEnum.adVarChar, 80)
    '50: .CursorType = ADODB.CursorTypeEnum.adOpenKeyset
    '60: .LockType = ADODB.LockTypeEnum.adLockOptimistic
    '70: .Open()

    '80: .AddNew()
    '90: .Fields("IDF").Value = 0
    '100: .Fields("TIF").Value = Left(sysCaptions_common_metadata(239), 80) '"Nincs beállítva"

    '110: tmpUserArray = VB6.CopyArray(userArray)

    '120: For i = LBound(tmpUserArray) To UBound(tmpUserArray)
    '130: thisUser = getAvailableElementString(tmpUserArray, CInt(i))
    '140: If i > 0 Then
    '150: If Len(thisUser) > 0 Then
    '160: .AddNew()
    '170: .Fields("IDF").Value = i
    '180: .Fields("TIF").Value = thisUser
    '190: End If
    '200: End If
    '210: Next i

    '220: .Update()
    '230: End With

    '240: With cbo
    '			' unbind the current sources
    '250: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '			'UPGRADE_NOTE: Object cbo.DataSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.DataSource = Nothing
    '260: 'UPGRADE_NOTE: Object cbo.RowSource may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			.RowSource = Nothing

    '270: If rsTemp.RecordCount > 0 Then
    '280: rsTemp.MoveFirst()
    '290: 'UPGRADE_ISSUE: VBControlExtender property cbo.DataSource is not supported at runtime. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="74E732F3-CAD8-417B-8BC9-C205714BB4A7"'
    '				.DataSource = rsTemp
    '300: .RowSource = rsTemp
    '310: .ListField = "TIF"
    '320: .BoundColumn = "IDF"
    '330: End If

    '340: .ReFill()
    '350: 'UPGRADE_NOTE: Refresh was upgraded to CtlRefresh. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '			.CtlRefresh()
    '360: End With

    '370: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing

    '380: Exit Sub
    'ErrorHandler: 
    '390: Call ErrorLogWrite("ERR", "fillDataCombo_Structure_Users: " & Err.Number & "  " & Err.Description)
    '400: 'UPGRADE_NOTE: Object rsTemp may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rsTemp = Nothing
    '	End Sub

    '	'"SELECT " & defUserTableID & " AS IDF, " & defUserName & " AS TIF FROM " & defUserTable & " ORDER BY " & defUserName & " ASC", "user name"
End Module