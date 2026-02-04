Option Strict Off
Option Explicit On
Module modComDB_MetaData_Categorization_Database
	
    '	Public Sub createPermissionsForSelector()
    '		On Error GoTo ErrorHandler

    '		If defApplicationName <> "AdminTools" Then addTasksToPermissions_06_MusicScheduler()
    '		'UPGRADE_WARNING: Couldn't resolve default property of object getThisJobID(). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		openThisUserPermissionThisApp(getThisJobID("MusicScheduler")) ' create array: tempPermissionCommandThisApp_All and tempPermissionCommandMam_All

    '		' application
    '		createBiggestPermissionArrayForThisAppication(permission_code_06_MusicScheduler) 'create array: permissionCommandThisApp

    '		setPermissionBooleanValues_06_MusicScheduler() ' create boolean values (PERM_APP_04_sur_browser) from permissionCommandThisApp


    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Selector createPermissionsForSelector: " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Sub fillReceiver(ByRef fillWhat As String)
    '		On Error GoTo ErrorHandler

    '		With frm42MetaData.frmEmbedCategorization
    '			Select Case fillWhat
    '				Case "category"
    '					' selector
    '					SelectorFlexInit()
    '					'UPGRADE_ISSUE: Control flxSelectorCategory could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					Call setCategoryFlexRecordsetGrouping(Query_Select_Table_Category_All, .flxSelectorCategory)

    '					' categorization
    '					CategorizationReceiverFlexInit()
    '					'UPGRADE_ISSUE: Control flxCategoryReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					Call setCategoryFlexRecordsetGrouping(Query_Select_Table_Category_All, .flxCategoryReceiver)
    '				Case "style"
    '					'UPGRADE_ISSUE: Control flxSelectorStyle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					Call setStyleFlexRecordset("clocks style", Query_Select_Table_Style_All, .flxSelectorStyle)
    '					'UPGRADE_ISSUE: Control flxStyleReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					Call setStyleFlexRecordset("grouping style", Query_Select_Table_Style_All, .flxStyleReceiver)
    '				Case "tempo"
    '					'UPGRADE_ISSUE: Control flxSelectorTempo could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					Call setStyleFlexRecordset("clocks tempo", Query_Select_Table_Tempo_All, .flxSelectorTempo)
    '					'UPGRADE_ISSUE: Control flxTempoReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					Call setStyleFlexRecordset("grouping tempo", Query_Select_Table_Tempo_All, .flxTempoReceiver)
    '				Case "language"
    '					'UPGRADE_ISSUE: Control flxSelectorLanguage could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					Call setStyleFlexRecordset("clocks language", Query_Select_Table_Language_All, .flxSelectorLanguage)
    '					'UPGRADE_ISSUE: Control flxLanguageReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					Call setStyleFlexRecordset("grouping language", Query_Select_Table_Language_All, .flxLanguageReceiver)

    '				Case "jingles"
    '					jingleCategoryFlexInit_Categorization()
    '					'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					DataGetJingleCategoryCategorization(.flxJingleGroupReceiver)
    '					JingleGroupSetHeaderSelector()

    '					'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					With .flxJingleGroupReceiver
    '						'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '						.AddItem(0, 1)
    '						'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '						.TextMatrix(1, 1) = sysCaptions_common_browser(35)
    '						'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '						.TextMatrix(1, 2) = 0
    '						'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '						.TextMatrix(1, 3) = 0
    '						'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '						.TextMatrix(1, 4) = ""
    '					End With

    '					'UPGRADE_ISSUE: Control cboSetJingleInAutomatic could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					fillDataCombo_Structure_YesNo(.cboSetJingleInAutomatic)

    '					'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					DataGetJingleCategoryCategorization(.flxSelectorJingle)
    '					JingleSetHeaderSelector()

    '			End Select
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Selector fillReceiver: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub


    '	'*******************************************************************************************************************
    '	'*******************************************************************************************************************
    '	'**** SONGS
    '	'*******************************************************************************************************************
    '	'*******************************************************************************************************************


    '	' select from main table: Category
    '	Public Function Query_Select_Table_Category_All() As Object

    '		Dim query As String
    '		query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS HE, " & defMetaDataForeignKeyTable_Title & " AS TIF, " & defSongCategoryMaxFreq & " AS cnt, " & defSongCategoryMaxFreqPerformer & " AS fkprc, " & defSongCategoryHourDifference & " AS fkHighCat, " & defSongCategoryColor & " AS Szín, " & defSongCategoryShortTitle & " AS fkRov, " & defMetaDataForeignKeyTable_ID & " AS IDF" & " FROM " & defTblMetaDataSongCategory & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"

    '		'If metaDataRadioOwnerIsMain > 0 Then query = query & " WHERE " & defMetaDataForeignKeyTable_RadioID & " = " & metaDataRadioOwnerIsMain & " OR " & defMetaDataForeignKeyTable_RadioID & " = 0"
    '		query = query & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC"

    '		'UPGRADE_WARNING: Couldn't resolve default property of object Query_Select_Table_Category_All. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		Query_Select_Table_Category_All = query

    '	End Function

    '	Public Function Query_Select_Table_Style_All() As Object
    '		Dim query As String


    '		query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF, " & defMetaDataForeignKeyTable_Title & " AS cnt, " & defMetaDataForeignKeyTable_Title & " AS prc" & " FROM " & defTblMetaDataSongStyle ' |
    '		'UPGRADE_WARNING: Couldn't resolve default property of object Query_Select_Table_Style_All. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		Query_Select_Table_Style_All = query

    '	End Function

    '	Public Function Query_Select_Table_Tempo_All() As Object
    '		Dim query As String


    '		query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF, " & defMetaDataForeignKeyTable_Title & " AS cnt, " & defMetaDataForeignKeyTable_Title & " AS prc" & " FROM " & defTblMetaDataSongTempo ' |
    '		'UPGRADE_WARNING: Couldn't resolve default property of object Query_Select_Table_Tempo_All. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		Query_Select_Table_Tempo_All = query
    '	End Function

    '	Public Function Query_Select_Table_Language_All() As Object

    '		Dim query As String

    '		query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF" & ", " & defMetaDataForeignKeyTable_Title & " AS TIF, " & defMetaDataForeignKeyTable_Title & " AS fkcnt, " & defMetaDataForeignKeyTable_Title & " AS fkprc" & " FROM " & defTblMetaDataLanguage

    '		'UPGRADE_WARNING: Couldn't resolve default property of object Query_Select_Table_Language_All. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		Query_Select_Table_Language_All = query
    '	End Function



    '	Public Function setCategoryFlexRecordsetGrouping(ByRef query As String, ByRef grid As AxMSHierarchicalFlexGridLib.AxMSHFlexGrid) As ADODB.Recordset
    '		On Error GoTo ErrorHandler

    '		Dim lRow As Integer
    '		Dim selColor As Integer
    '		Dim rs As ADODB.Recordset

    '		' check frm42NETDatabase.conSQLSongs
    '		If checkSQLDatabase("songs") = False Then
    '			'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '			Exit Function
    '		End If



    '		rs = New ADODB.Recordset

    '		rs.Open(query, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)
    '		'getRecordset = rs


    '		With grid
    '			.Redraw = False
    '			If rs.RecordCount > 0 Then
    '				.DataSource = rs
    '			Else
    '				.Clear()
    '				.Rows = 1
    '			End If

    '			.AddItem("", 1)
    '			.set_TextMatrix(1, 1, sysCaptions_common_metadata(257) & "1") 'defSongHighCategory1
    '			.set_TextMatrix(1, 7, "h1")

    '			.AddItem("", 2)
    '			.set_TextMatrix(2, 1, sysCaptions_common_metadata(257) & "2") 'defSongHighCategory2
    '			.set_TextMatrix(2, 7, "h2")

    '			.AddItem("", 3)
    '			.set_TextMatrix(3, 1, sysCaptions_common_metadata(257) & "3") 'defSongHighCategory3
    '			.set_TextMatrix(3, 7, "h3")

    '			.AddItem("", 4)
    '			.set_TextMatrix(4, 1, sysCaptions_common_browser(35))
    '			.set_TextMatrix(4, 7, "r")

    '			.set_TextMatrix(0, 0, "")
    '			If .get_Cols() > 1 Then .set_TextMatrix(0, 2, sysCaptions_selector_expression(18))
    '			If .get_Cols() > 2 Then .set_TextMatrix(0, 3, "%")

    '			' hit1
    '			.row = 1
    '			.col = 0
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(defHighCatH1Color)

    '			.col = 1
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(&HE0E0E0)

    '			.col = 2
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(&HE0E0E0)

    '			' hit2
    '			.row = 2
    '			.col = 0
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(defHighCatH2Color)

    '			.col = 1
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(&HE0E0E0)

    '			.col = 2
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(&HE0E0E0)

    '			' hit3
    '			.row = 3
    '			.col = 0
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(defHighCatH3Color)

    '			.col = 1
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(&HE0E0E0)

    '			.col = 2
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(&HE0E0E0)

    '			' reserve
    '			.row = 4
    '			.col = 0
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(defReserveCatColor)

    '			.col = 1
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(&HE0E0E0)

    '			.col = 2
    '			.CellBackColor = System.Drawing.ColorTranslator.FromOle(&HE0E0E0)


    '			For lRow = 5 To .Rows - 1
    '				.set_TextMatrix(lRow, 0, "")
    '				If .get_Cols() > 1 Then .set_TextMatrix(lRow, 2, 0)
    '				If .get_Cols() > 2 Then .set_TextMatrix(lRow, 3, 0)

    '				.col = 0
    '				.row = lRow
    '				selColor = checkLongNumeric(.get_TextMatrix(lRow, 5))
    '				If selColor > 0 Then .CellBackColor = System.Drawing.ColorTranslator.FromOle(selColor)


    '			Next lRow

    '			.Redraw = True
    '		End With

    '		rs.close()
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '		Exit Function
    'ErrorHandler: 
    '		grid.Redraw = True
    '		Call ErrorLogWrite("ERR", "Selector setCategoryFlexRecordsetGrouping: " & Err.Number & "  " & Err.Description)
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '	End Function

    '	Public Function setStyleFlexRecordset(ByRef caller As String, ByRef query As String, ByRef grid As AxMSHierarchicalFlexGridLib.AxMSHFlexGrid) As ADODB.Recordset
    '10: On Error GoTo ErrorHandler

    '		Dim lRow As Integer
    '		Dim rs As ADODB.Recordset

    '		' check frm42NETDatabase.conSQLSongs
    '20: If checkSQLDatabase("songs") = False Then
    '30: 'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '40: Exit Function
    '50: End If

    '60: rs = New ADODB.Recordset

    '70: rs.Open(query, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)

    '80: With grid
    '90: If rs.RecordCount > 0 Then
    '100: .DataSource = rs
    '110: Else
    '120: .Clear()
    '130: .Rows = 1
    '140: End If

    '150: If .get_Cols() > 1 Then .set_TextMatrix(0, 2, sysCaptions_selector_expression(18))
    '160: If .get_Cols() > 2 Then .set_TextMatrix(0, 3, "%")

    '170: For lRow = 1 To .Rows - 1
    '180: If .get_Cols() > 1 Then .set_TextMatrix(lRow, 2, 0)
    '190: If .get_Cols() > 2 Then .set_TextMatrix(lRow, 3, 0)
    '200: Next lRow
    '210: End With

    '220: rs.close()
    '230: 'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '240: Exit Function
    'ErrorHandler: 
    '250: Call ErrorLogWrite("ERR", "Selector setStyleFlexRecordset: " & Err.Number & "  " & Err.Description & " " & Erl() & " " & caller)
    '260: 'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '	End Function


    '	'***********************************************************************************************
    '	'*** DATA GET SONG
    '	'***********************************************************************************************
    '	Public Sub DataGetSong_Categorization(ByRef records As String, ByRef searchQuery As String)
    '10: On Error GoTo ErrorHandler

    '		Dim lCol As Short
    '		Dim sRow As Integer


    '20: With frm42NetCategorization
    '30: If records = "ALL" Then
    '40: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				'UPGRADE_WARNING: Couldn't resolve default property of object songFlxSearchedQuery_Categorization(). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '				Call setFlexRecordset_Main("DataGetSong_Categorization", songFlxSearchedQuery_Categorization(""), frm42MetaData.frmEmbedCategorization.flxRecordsSender)
    '50: ElseIf records = "THIS" Then 
    '60: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				'UPGRADE_WARNING: Couldn't resolve default property of object songFlxSearchedQuery_Categorization(). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '				Call setFlexRecordset_Main("DataGetSong_Categorization", songFlxSearchedQuery_Categorization(searchQuery), frm42MetaData.frmEmbedCategorization.flxRecordsSender)
    '70: End If

    '			'.btnOpenSongInPlaylistEditor.Enabled = False

    '			'.lblDragSelectedItems_Songs.Caption = ""
    '			'.lblDragSelectedItems_Songs.backColor = &H8000000F

    '80: SongsSetHeader()

    '90: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With frm42MetaData.frmEmbedCategorization.flxRecordsSender
    '100: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Redraw = False

    '110: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For lCol = 3 To .Cols - 1
    '120: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.ColWidth(lCol) = 0
    '130: Next lCol

    '140: frm42NetCategorization.btnDeleteAll.Visible = False

    '				'If .Rows > 1 Then
    '150: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				If .Rows > 1 And checkLongNumeric(.TextMatrix(1, 4)) > 0 Then
    '					'frm42NetCategorization.asxInfoPanel_Songs.Visible = True
    '					'frm42NetCategorization.btnDeleteAll.Visible = True
    '160: 'UPGRADE_ISSUE: Control btnSelectAllInList_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If PERM_APP_06_mus_songs = True Then frm42MetaData.frmEmbedCategorization.btnSelectAllInList_Songs.Visible = True
    '170: 'UPGRADE_ISSUE: Control btnDeselect_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If PERM_APP_06_mus_songs = True Then frm42MetaData.frmEmbedCategorization.btnDeselect_Songs.Visible = True
    '180: Else
    '					'UPGRADE_ISSUE: Control lblSongCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					frm42MetaData.frmEmbedCategorization.lblSongCount = sysCaptions_common_warning(34)
    '					'UPGRADE_ISSUE: Control btnDeleteAll could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					frm42MetaData.frmEmbedCategorization.btnDeleteAll.Visible = False
    '					'                frm42NetCategorization.asxInfoPanel_Songs.Visible = False
    '190: 'UPGRADE_ISSUE: Control btnSelectAllInList_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If PERM_APP_06_mus_songs = True Then frm42MetaData.frmEmbedCategorization.btnSelectAllInList_Songs.Visible = False
    '200: 'UPGRADE_ISSUE: Control btnDeselect_Songs could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If PERM_APP_06_mus_songs = True Then frm42MetaData.frmEmbedCategorization.btnDeselect_Songs.Visible = False

    '210: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.Visible = True
    '220: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.Redraw = True
    '230: Exit Sub
    '240: End If

    '250: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For sRow = 1 To .Rows - 1
    '260: System.Windows.Forms.Application.DoEvents()
    '270: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.TextMatrix(sRow, 0) = Replace(.TextMatrix(sRow, 0), "chr(39)", "'")
    '280: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.TextMatrix(sRow, 1) = Replace(.TextMatrix(sRow, 1), "chr(39)", "'")
    '290: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.TextMatrix(sRow, 2) = GetShortTime(checkLongNumeric(.TextMatrix(sRow, 14)) / 1000)
    '300: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.TextMatrix(sRow, 39) = Replace(.TextMatrix(sRow, 39), "chr(39)", "'")
    '310: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.TextMatrix(sRow, 40) = Replace(.TextMatrix(sRow, 40), "chr(39)", "'")
    '320: Next sRow

    '330: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				If .Rows > 1 Then

    '340: 'UPGRADE_ISSUE: Control txtSongSearchInLine could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					frm42MetaData.frmEmbedCategorization.txtSongSearchInLine.Visible = True
    '350: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.Visible = True
    '					'UPGRADE_ISSUE: Control lblSongCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					frm42MetaData.frmEmbedCategorization.lblSongCount = GetThisLangText(sysCaptions_common_metadata(258), "" & .Rows - 1) 'sysDisplay_selector_grouping(20) & .Rows - 1 & " " & sysDisplay_selector_grouping(21)
    '360: End If
    '370: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Redraw = True
    '380: End With
    '390: End With

    '400: Exit Sub
    'ErrorHandler: 
    '410: 'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		frm42MetaData.frmEmbedCategorization.flxRecordsSender.Redraw = True
    '420: Call ErrorLogWrite("ERR", "Selector DataGetSong_Categorization: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub





    '	Private Sub SongsSetHeader()
    '		On Error GoTo ErrorHandler

    '		'recordFlexInitSelector

    '		'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		With frm42MetaData.frmEmbedCategorization.flxRecordsSender
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 0) = sysCaptions_common_browser(1)
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 1) = sysCaptions_common_browser(2)
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 2) = sysCaptions_common_browser(5)
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 19) = sysCaptions_common_browser(11)

    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 39) = sysCaptions_common_browser(3)
    '			'UPGRADE_ISSUE: Control flxRecordsSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 40) = sysCaptions_common_browser(4)
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Selector SongsSetHeader " & Err.Number & "  " & Err.Description)
    '	End Sub

    '	Public Function songFlxSearchedQuery_Categorization(ByRef searchString As String) As Object
    '		On Error GoTo ErrorHandler

    '		Dim query As String

    '		query = "select " & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_Title & " AS TIF " & ", " & defTblSong & "." & def_00_Title & " AS fk2" & ", " & defTblSong & "." & def_00_Title & " AS fk3" & ", " & defTblSong & "." & def_00_ID & ", " & defTblSong & "." & def_00_DataID & ", " & defTblSong & "." & def_00_Perf1ID & ", " & defTblSong & "." & def_00_Perf2ID & ", " & defTblSong & "." & def_07_StartCue & ", " & defTblSong & "." & def_07_Intro1 & ", " & defTblSong & "." & def_07_Intro2 & ", " & defTblSong & "." & def_07_Intro3 & ", " & defTblSong & "." & def_07_FadeCue & ", " & defTblSong & "." & def_07_NextCue & ", " & defTblSong & "." & def_07_EndCue & ", " & defTblSong & "." & def_00_MSLength & ", " & defTblSong & "." & def_03_RecordDate & ", " & defTblSong & "." & def_03_RecordUser & ", " & defTblSong & "." & def_03_RecordModifyUser & ", " & defTblSong & "." & def_07_PrimCat & ", " & defTblSong & "." & def_00_Year & " AS fky, " & defTblSong & "." & def_00_Language & ", " & defTblSong & "." & def_07_NoPlay & ", " & defTblSong & "." & def_07_Style & ", " & defTblSong & "." & def_07_Tempo & ", " & defTblSong & "." & def_07_StartTempo & ", " & defTblSong & "." & def_07_EndTempo & ", " & defTblSong & "." & def_07_OpeningMode & ", " & defTblSong & "." & def_07_ClosingMode & ", " & defTblSong & "." & def_07_Fit & ", " & defTblSong & "." & def_07_Bpm & ", " & defTblSong & "." & def_00_Media & ", " & defTblSong & "." & def_00_Publisher & ", " & defTblSong & "." & def_00_Author1 & ", " & defTblSong & "." & def_00_Author2 & ", " & defTblSong & "." & def_00_Author3 & ", " & defTblSong & "." & def_00_Volume & ", " & defTblSong & "." & def_07_HighCat & ", " & defTblSong & "." & def_07_NoPlay & ", " & defTblSong & "." & def_07_NotInList & ", " & defTblSong & "." & def_00_Version & " AS fkVers, " & defTblSong & "." & def_01_ShortInfo & " AS Info" & ", " & defTblSong & "." & def_00_Title & " AS fakeselection " & ", " & defTblSong & "." & def_00_Title & " AS fakeselection2 " & " From " & defTblSong & ", " & defTblMetaDataPerformer & " Where " & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_ID & " = " & defTblSong & "." & def_00_Perf1ID & " AND " & def_00_DataID & " > 0 " & " " & searchString

    '		If InStr(1, query, "NonCategorized") > 0 Then
    '			query = Replace(query, "NonCategorized", "")
    '			query = query & CreateInQuery_SongsNonCategorized
    '			'Debug.Print "case0"
    '		ElseIf InStr(1, query, "md_07_PrimCat =") = 0 Then 
    '			query = query & CreateInQuery_Songs
    '			'Debug.Print "case1"
    '		End If

    '		query = query & " ORDER BY " & defTblSong & "." & def_00_ID & " DESC"

    '		'UPGRADE_WARNING: Couldn't resolve default property of object songFlxSearchedQuery_Categorization. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		songFlxSearchedQuery_Categorization = query

    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Selector songFlxSearchedQuery_Categorization " & Err.Number & "  " & Err.Description)
    '	End Function


    '	'*******************************************************************************************************************
    '	'*******************************************************************************************************************
    '	'**** JINGLES
    '	'*******************************************************************************************************************
    '	'*******************************************************************************************************************
    '	Public Function jingleGroupQuery_Categorization() As Object
    '		Dim query As String
    '		query = "select " & defSignalGroupsID & ", " & defSignalGroupsTitle & " AS TIF" & ", " & defSignalGroupsOrder & ", " & defSignalGroupsOwnRadio & ", " & defSignalGroupsTitle & " AS cnt" & " From " & defTblSignalGroups & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0" & " ORDER BY " & defSignalGroupsTitle & " ASC"
    '		'& " ORDER BY " & defSignalGroupsOrder & " ASC"
    '		'UPGRADE_WARNING: Couldn't resolve default property of object jingleGroupQuery_Categorization. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		jingleGroupQuery_Categorization = query
    '	End Function

    '	Public Function jinglesQuery_Categorization(ByRef selQuery As String) As Object
    '		Dim query As String
    '		query = "select " & def_00_Title & " AS TIF, " & def_00_Title & " As fkLength, " & def_00_MSLength & ", " & def_00_ID & " AS sID, " & def_07_NextCue & ", " & def_07_FadeCue & ", " & def_00_Volume & ", " & def_03_DataCreationDate & ", " & def_03_DataModifyDate & ", " & def_03_DataCreationUser & ", " & def_03_DataModifyUser & ", " & def_00_Volume & " as fkVol1, " & def_00_Volume & " as fkVol2, " & def_00_Title & " as fkTtl, " & def_07_InAutomatic & ", " & def_07_StartTempo & ", " & def_07_EndTempo & ", " & def_00_RadioID & ", " & def_00_ExtID & ", " & def_00_Title & " AS kfts, " & def_00_Title & " AS fakeselection " & " From " & defTblJingle & " WHERE " & def_00_ID & " > 0"

    '		'UPGRADE_WARNING: Couldn't resolve default property of object jinglesQuery_Categorization. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		jinglesQuery_Categorization = query

    '	End Function

    '	Public Function jinglesInGroupQuery_Categorization(ByRef groupID As Integer, ByRef inAutomatic As Short, ByRef selRadio As Short) As Object
    '		Dim query As String
    '		query = "select " & def_00_Title & " AS TIF, " & def_00_Title & " As fkLength, " & def_00_MSLength & ", " & def_00_ID & " AS sID, " & def_07_NextCue & ", " & def_07_FadeCue & ", " & def_00_Volume & ", " & def_03_DataCreationDate & ", " & def_03_DataModifyDate & ", " & def_03_DataCreationUser & ", " & def_03_DataModifyUser & ", " & def_00_Volume & " as fkVol1, " & def_00_Volume & " as fkVol2, " & def_00_Title & " as fkTtl, " & def_07_InAutomatic & " as realInAutomatic, " & def_07_StartTempo & ", " & def_07_EndTempo & ", " & def_00_RadioID & ", " & def_00_ExtID & ", " & def_00_Title & " AS kfts, " & def_00_Title & " AS fkInAutomatic " & " From " & defTblJingle & " WHERE " & def_00_ID & " > 0"

    '		' 13 in Automatic display
    '		' 14 in Automatic
    '		' 18 extID



    '		'Debug.Print query
    '		'UPGRADE_WARNING: Couldn't resolve default property of object jinglesInGroupQuery_Categorization. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		jinglesInGroupQuery_Categorization = query

    '	End Function

    '	Public Function jinglesNotInGroupQuery_Categorization(ByRef inAutomatic As Short, ByRef selRadio As Short) As Object
    '		Dim query As String
    '		query = "SELECT " & def_00_Title & " AS TIF" & ", " & def_00_Title & " AS fklen" & ", " & def_00_MSLength & ", " & def_00_ID & " AS sID" & ", " & def_07_NextCue & ", " & def_07_FadeCue & ", " & def_00_Volume & ", " & def_03_RecordDate & ", " & def_03_RecordModifyDate & ", " & def_03_RecordUser & ", " & def_03_RecordModifyUser & ", " & def_00_Volume & " as fkVol1" & ", " & def_00_Volume & " as fkVol2" & ", " & def_00_Title & " as fkTitle" & ", " & def_07_InAutomatic & ", " & def_07_StartTempo & ", " & def_07_EndTempo & ", " & def_00_RadioID & ", " & def_00_ExtID & " AS extID" & ", " & def_00_Title & " AS fks" & ", " & def_00_Title & " AS fakeselection " & " FROM " & defTblJingle & " WHERE " & def_00_ID & " > 0"


    '		query = query & " AND " & def_00_JingleGroup & " NOT IN (" & QUERY_JingleGroups & ")"

    '		If inAutomatic > -1 Then query = query & " AND " & def_07_InAutomatic & " = " & inAutomatic
    '		If selRadio > -1 Then query = query & " AND " & def_00_RadioID & " = " & selRadio
    '		query = query & " Order By " & def_00_ID & " DESC"

    '		'Debug.Print query
    '		'UPGRADE_WARNING: Couldn't resolve default property of object jinglesNotInGroupQuery_Categorization. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		jinglesNotInGroupQuery_Categorization = query

    '	End Function

    '	Public Function QUERY_JingleGroups() As String
    '		On Error GoTo ErrorHandler

    '		Dim rs As ADODB.Recordset
    '		Dim resultString As String


    '		' check frm42NETDatabase.conSQLStructures
    '		If checkSQLDatabase("structure") = False Then
    '			'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '			Exit Function
    '		End If

    '		rs = New ADODB.Recordset
    '		rs.Open("SELECT " & defSignalGroupsID & " FROM " & defTblSignalGroups, frm42NETDatabase.conSQLStructures, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)

    '		If Not rs.EOF Then rs.MoveFirst()
    '		Do While Not rs.EOF
    '			resultString = resultString & "" & rs.Fields(0).Value & ", "
    '			rs.MoveNext()
    '		Loop 

    '		resultString = Trim(resultString)
    '		If Right(resultString, 1) = "," Then resultString = Left(resultString, Len(resultString) - 1)

    '		QUERY_JingleGroups = resultString

    '		rs.close()
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '		Exit Function
    'ErrorHandler: 
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '		Call ErrorLogWrite("ERR", "Selector QUERY_JingleGroups: " & Err.Number & "  " & Err.Description)
    '	End Function

    '	Public Sub DataGetJingleCategoryCategorization(ByRef grid As AxMSHierarchicalFlexGridLib.AxMSHFlexGrid)
    '		On Error GoTo ErrorHandler

    '		Dim sRow As Integer

    '		Call setFlexRecordset_Structures("DataGetJingleCategoryCategorization", jingleGroupQuery_Categorization, grid)

    '		With grid
    '			For sRow = 1 To .Rows - 1
    '				System.Windows.Forms.Application.DoEvents()
    '				.set_TextMatrix(sRow, 4, "") ' clear group count
    '			Next sRow
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "DataGetJingleCategoryCategorization: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub JingleGroupSetHeaderSelector()
    '		On Error GoTo ErrorHandler

    '		'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		With frm42MetaData.frmEmbedCategorization.flxJingleGroupReceiver
    '			'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 1) = sysCaptions_common_metadata(72) '"Szignál - csoport"
    '			'UPGRADE_ISSUE: Control flxJingleGroupReceiver could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 4) = sysCaptions_selector_expression(18)
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "JingleGroupSetHeaderSelector: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub JingleSetHeaderSelector()
    '		On Error GoTo ErrorHandler

    '		'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		With frm42MetaData.frmEmbedCategorization.flxSelectorJingle
    '			'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 1) = sysCaptions_common_browser(22)
    '			'UPGRADE_ISSUE: Control flxSelectorJingle could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			.TextMatrix(0, 4) = sysCaptions_selector_expression(18)
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "JingleSetHeaderSelector: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub

    '	Public Sub DataGetJingles_Categorization(ByRef selQuery As String)
    '		On Error GoTo ErrorHandler

    '		Dim sRow As Integer
    '		Dim selJingleGroup As Integer

    '		With frm42MetaData.frmEmbedCategorization

    '			jingleFlexInitCategorization()
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			'UPGRADE_WARNING: Couldn't resolve default property of object jinglesQuery_Categorization(). Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '			setFlexRecordset_Main("DataGetJingles_Categorization", jinglesQuery_Categorization(selQuery), .flxJinglesSender)
    '			JingleSetHeaderSender()

    '			'50            If selJingleGroup = 0 Then
    '			'60                Call setFlexRecordset_Main("DataGetJingles_Categorization", jinglesNotInGroupQuery_Categorization(checkLongNumeric(.lblSourceJingleAutoSelection.Caption), _
    '			''                                                                  checkLongNumeric(.lblSourceJingleRadio.Caption)), .flxJinglesSender)
    '			'70            Else
    '			'80                Call setFlexRecordset_Main("DataGetJingles_Categorization", jinglesInGroupQuery_Categorization(checkLongNumeric(.lblSourceJingleGroupID.Caption), _
    '			''                                                                  checkLongNumeric(.lblSourceJingleAutoSelection.Caption), _
    '			''                                                                  checkLongNumeric(.lblSourceJingleRadio.Caption)), .flxJinglesSender)
    '			'90            End If


    '			'
    '			'170
    '			'
    '			'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '			With .flxJinglesSender

    '				'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Redraw = False
    '				'210               If .Rows > 1 And checkLongNumeric(.TextMatrix(1, 3)) > 0 Then
    '				'220                   frm42MetaData.frmEmbedCategorization.lblInfoPanel_Jingles.Visible = True
    '				'230                   If PERM_APP_06_mus_jingles = True Then frm42MetaData.frmEmbedCategorization.btnSelectAllInList_Jingles.Visible = True
    '				'240                   If PERM_APP_06_mus_jingles = True Then frm42MetaData.frmEmbedCategorization.btnDeselect_Jingles.Visible = True
    '				'250               Else
    '				'260                   frm42MetaData.frmEmbedCategorization.lblJingleCount = sysCaptions_common_warning(35)
    '				'270                   frm42MetaData.frmEmbedCategorization.lblInfoPanel_Jingles.Visible = False
    '				'280                   frm42MetaData.frmEmbedCategorization.btnSelectAllInList_Jingles.Visible = False
    '				'290                   frm42MetaData.frmEmbedCategorization.btnDeselect_Jingles.Visible = False
    '				'300                     .Redraw = True
    '				'310                     Exit Sub
    '				'320               End If
    '				'
    '				'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				For sRow = 1 To .Rows - 1
    '					System.Windows.Forms.Application.DoEvents()
    '					'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.TextMatrix(sRow, 0) = Replace(.TextMatrix(sRow, 0), "chr(39)", "'")
    '					'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.TextMatrix(sRow, 1) = GetShortTime(.TextMatrix(sRow, 2) / 1000)

    '					'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					If .TextMatrix(sRow, 14) = 1 Then
    '						'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '						.TextMatrix(sRow, 13) = sysCaptions_common_expression(10)
    '					Else
    '						'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '						.TextMatrix(sRow, 13) = sysCaptions_common_expression(11)
    '					End If
    '				Next sRow

    '				'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.col = 0
    '				'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.row = .Rows - 1

    '				'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				If .Rows > 1 Then
    '					'UPGRADE_ISSUE: Control txtJingleSearchInLine could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					frm42MetaData.frmEmbedCategorization.txtJingleSearchInLine.Visible = True
    '					'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					.Visible = True
    '					'UPGRADE_ISSUE: Control lblJingleCount could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '					frm42MetaData.frmEmbedCategorization.lblJingleCount = GetThisLangText(sysCaptions_common_metadata(259), "" & .Rows - 1) 'sysDisplay_selector_grouping(20) & .Rows - 1 & " " & LCase(sysCaptions_common_browser(22))
    '				End If
    '				'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '				.Redraw = True
    '			End With
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		'UPGRADE_ISSUE: Control flxJinglesSender could not be resolved because it was within the generic namespace Form. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="084D22AD-ECB1-400F-B4C7-418ECEC5E36E"'
    '		frm42MetaData.frmEmbedCategorization.flxJinglesSender.Redraw = True
    '		Call ErrorLogWrite("ERR", "Selector DataGetJingles_Categorization: " & Err.Number & "  " & Err.Description & " " & Erl())
    '	End Sub
End Module