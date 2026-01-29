Option Strict Off
Option Explicit On
Module modComDB_MetaData_Database_Actions
	
	
    '	'************************************************************************************************************
    '	'************************************************************************************************************
    '	'*** INSERT RECORD
    '	'************************************************************************************************************
    '	'************************************************************************************************************
    '	Public Function AddNewVoiceToDatabase(ByRef title As String, ByRef length As Integer, ByRef groupID As Integer, ByRef validFrom As Integer, ByRef validTo As Integer) As Integer
    '		On Error GoTo ErrorHandler

    'ErrorExiting: 
    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "AddNewVoiceToDatabase: " & Err.Number & "  " & Err.Description & Erl())
    '		Resume ErrorExiting
    '	End Function

    '	Public Function AddNewMetaDataSongData(ByVal callerIS As String, ByVal selTable As String, ByVal selIDField As String, ByVal selTitleField As String, ByVal newValue As String) As Integer
    '10: On Error GoTo ErrorHandler

    '		Dim recordID As Integer
    '		Dim rs As ADODB.Recordset

    '		' check frm42NETDatabase.conSQLSongs
    '20: If checkSQLDatabase("songs") = False Then
    '30: 'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '40: Exit Function
    '50: End If

    '60: rs = New ADODB.Recordset
    '70: rs.CursorLocation = ADODB.CursorLocationEnum.adUseServer

    '80: rs.Open(selTable, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '90: rs.AddNew()
    '100: rs.Fields(selTitleField).Value = setDatabaseTextFieldNews(newValue, 0)

    '		' explicit things !!!
    '		' performer
    '110: Select Case selTable
    '			Case defTblMetaDataPerformer
    '120: rs.Fields(defSongPerfSelected).Value = 0
    '130: rs.Fields(defSongPerfOntheAir).Value = 0
    '140: rs.Fields(defSongPerfOntheAirTime).Value = 0

    '150: rs.Fields(defSongPerfWebID).Value = 0
    '160: rs.Fields(defSongPerfElse01).Value = 0
    '170: rs.Fields(defSongPerfElse02).Value = 0
    '180: rs.Fields(defSongPerfGroup).Value = 0
    '190: rs.Fields(defMetaDataForeignKeyTable_SourceIS).Value = 0



    '200: Case defTblMetaDataPerformerGroup
    '210: rs.Fields("else01").Value = 0
    '220: rs.Fields("else02").Value = 0
    '230: rs.Fields("else03").Value = " "
    '240: rs.Fields("else04").Value = " "
    '250: rs.Fields("comment").Value = " "
    '260: rs.Fields(defMetaDataForeignKeyTable_SourceIS).Value = 0

    '270: Case defTblMetaDataAuthor
    '280: rs.Fields(defSongAuthWebID).Value = 0
    '290: rs.Fields(defSongAuthElse01).Value = 0
    '300: rs.Fields(defSongAuthElse02).Value = 0
    '310: rs.Fields(defMetaDataForeignKeyTable_SourceIS).Value = 0

    '320: Case defTblMetaDataSongCategory
    '330: rs.Fields(defSongCategoryMaxFreq).Value = 0
    '340: rs.Fields(defSongCategoryMaxFreqPerformer).Value = 0
    '350: rs.Fields(defSongCategoryHourDifference).Value = 0
    '360: rs.Fields(defSongCategoryColor).Value = 0
    '370: rs.Fields(defSongCategoryElse02).Value = 0
    '380: rs.Fields(defSongCategoryMaxnum).Value = 0

    '390: rs.Fields(defMetaDataForeignKeyTable_Deleted).Value = 0
    '400: rs.Fields(defMetaDataForeignKeyTable_DeletedUser).Value = 0
    '410: rs.Fields(defMetaDataForeignKeyTable_DeletedComputer).Value = ""
    '420: rs.Fields(defMetaDataForeignKeyTable_DeletedInfo).Value = ""

    '430: rs.Fields(defMetaDataForeignKeyTable_SourceIS).Value = 0

    '440: Case defTblMetaDataMedia
    '450: rs.Fields(defSongMediaTableType).Value = 0
    '460: rs.Fields(defSongMediaPerformer1).Value = 0
    '470: rs.Fields(defSongMediaPerformer2).Value = 0
    '480: rs.Fields(defSongMediaYear).Value = 0
    '490: rs.Fields(defSongMediaPublisher).Value = 0
    '500: rs.Fields(defSongMediaWebID).Value = 0
    '510: rs.Fields(defSongMediaElse01).Value = 0
    '520: rs.Fields(defSongMediaElse02).Value = 0
    '530: rs.Fields(defMetaDataForeignKeyTable_SourceIS).Value = 0

    '540: Case defTblMetaDataPublisher
    '550: rs.Fields(defSongPublWebID).Value = 0
    '560: rs.Fields(defSongPublElse01).Value = 0
    '570: rs.Fields(defSongPublElse02).Value = 0
    '580: rs.Fields(defMetaDataForeignKeyTable_SourceIS).Value = 0

    '590: End Select

    '600: rs.update()
    '610: recordID = rs.Fields(selIDField).Value


    '620: rs.close()
    '630: 'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '640: If selTable = defTblMetaDataSongCategory Then
    '650: Call WriteDatabaseUpdated("uac")
    '660: modifyPermissionCommandOnCreatingNewCategory("D", recordID)
    '670: End If

    '680: Call WriteDatabaseUpdated("songs")

    '690: AddNewMetaDataSongData = recordID

    'ErrorExiting: 
    '700: Exit Function
    'ErrorHandler: 
    '710: Call ErrorLogWrite("ERR", "AddNewMetaDataSongData: " & Err.Number & "  " & Err.Description & Erl())
    '720: 'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '730: CloseConnection("songs", False)
    '740: Resume ErrorExiting
    '	End Function

    '	Public Function UpdtateMetaDataSongData(ByRef table As String, ByRef IDfield As String, ByRef textField As String, ByRef newText As String, ByRef ID As Integer) As Integer
    '		On Error GoTo ErrorHandler

    '		Dim updateQuery As String

    '		If checkSQLDatabase("songs") = False Then
    '			Exit Function
    '		End If

    '		updateQuery = "UPDATE " & table & " SET " & textField & "= '" & Replace(newText, "'", "chr(39)") & "' WHERE " & IDfield & " = " & ID

    '		frm42NETDatabase.conSQLSongs.Execute(updateQuery)

    '		UpdtateMetaDataSongData = 1

    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Options UpdtateMetaDataSongData: " & Err.Number & "  " & Err.Description)
    '		CloseConnection("songs", False)
    '	End Function

    '	Public Sub recordDelete_Songs(ByRef table As String, ByRef IDfield As String, ByRef ID As Integer)
    '		On Error GoTo ErrorHandler

    '		Dim updateQuery As String

    '		' check frm42netdatabase.conSQLsongs
    '		If checkSQLDatabase("songs") = False Then
    '			Exit Sub
    '		End If

    '		updateQuery = "DELETE FROM " & table & " WHERE " & IDfield & " = " & ID
    '		frm42NETDatabase.conSQLSongs.Execute(updateQuery)

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "Options recordDelete_Main: " & Err.Number & "  " & Err.Description & "  " & Erl())
    '		CloseConnection("songs", False)
    '	End Sub

    '	Public Function AddNewMetaDataForeignData(ByRef callerIS As String) As Integer
    '		On Error GoTo ErrorHandler

    '		Dim recordID As Integer
    '		Dim rs As ADODB.Recordset

    '		' check frm42NETDatabase.conSQLSongs
    '		If checkSQLDatabase("songs") = False Then
    '			'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '			rs = Nothing
    '			Exit Function
    '		End If

    '		rs = New ADODB.Recordset
    '		rs.CursorLocation = ADODB.CursorLocationEnum.adUseServer


    '		With frm42MetaData
    '			Select Case callerIS
    '				' 00_basic
    '				'            Case "00_TitleType"
    '				'                rs.Open defTblMetaDataTitleType, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
    '				'                rs.AddNew
    '				'                rs(defMetaDataForeignKeyTable_Title) = setDatabaseTextFieldNews(.txtAddNewMetaData_00.text, 0)

    '				' 01_contents
    '				Case "01_Genre"
    '					rs.Open(defTblMetaDataGenre, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_01.Text), 0)

    '					' 02_msm
    '				Case "02_Contributor"
    '					rs.Open(defTblMetaDataContributor, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_02.Text), 0)

    '					' 03_production
    '				Case "03_Source"
    '					rs.Open(defTblMetaDataSource, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_03.Text), 0)
    '				Case "03_SourceHolder"
    '					rs.Open(defTblMetaDataSourceHolder, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_03.Text), 0)
    '				Case "03_Quality"
    '					rs.Open(defTblMetaDataQuality, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_03.Text), 0)

    '					' 05_contact
    '				Case "05_ContactType"
    '					rs.Open(defTblMetaDataContactType, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_05.Text), 0)
    '				Case "05_OriginPlace"
    '					rs.Open(defTblMetaDataOriginPlace, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_05.Text), 0)
    '				Case "05_OriginTime"
    '					rs.Open(defTblMetaDataOriginTime, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_05.Text), 0)
    '				Case "05_Rights"
    '					rs.Open(defTblMetaDataRights, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_05.Text), 0)
    '				Case "05_PermissionInternal"
    '					rs.Open(defTblMetaDataPermissionInternal, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_05.Text), 0)
    '				Case "05_PermissionExternal"
    '					rs.Open(defTblMetaDataPermissionExternal, frm42NETDatabase.conSQLSongs, ADODB.CursorTypeEnum.adOpenKeyset, ADODB.LockTypeEnum.adLockOptimistic, ADODB.CommandTypeEnum.adCmdTable)
    '					rs.AddNew()
    '					rs.Fields(defMetaDataForeignKeyTable_Title).Value = setDatabaseTextFieldNews((.txtAddNewMetaData_05.Text), 0)
    '			End Select
    '		End With

    '		rs.update()
    '		recordID = rs.Fields("ID").Value

    '		rs.close()
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing

    '		AddNewMetaDataForeignData = recordID

    'ErrorExiting: 
    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "AddNewMetaDataForeignData: " & Err.Number & "  " & Err.Description & Erl())
    '		'UPGRADE_NOTE: Object rs may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		rs = Nothing
    '		CloseConnection("songs", False)
    '		Resume ErrorExiting
    '	End Function

    '	Public Function checkThisNewTextData(ByVal selCaption As String, ByVal intext As String) As Boolean
    '		On Error GoTo ErrorHandler

    '		Dim errString As String
    '		Dim resultText As String

    '		resultText = Trim(intext)
    '		If Len(resultText) > 0 Then
    '			checkThisNewTextData = True
    '		Else
    '			MsgBox(selCaption & vbNewLine & vbNewLine & sysCaptions_common_warning(5), MsgBoxStyle.Critical, selCaption)
    '		End If


    'ErrorExiting: 
    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("ERR", "checkThisNewTextData: " & Err.Number & "  " & Err.Description & Erl())
    '		Resume ErrorExiting
    '	End Function
End Module