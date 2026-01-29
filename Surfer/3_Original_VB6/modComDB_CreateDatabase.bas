Attribute VB_Name = "modComDB_CreateDatabase"
Option Explicit


'*****************************************************************************************************
'*****************************************************************************************************
'*** PLAYLIST
'*****************************************************************************************************
'*****************************************************************************************************

Public Function Query_Table_Program_Universal(tableName As String) As String
    
    If defAdoMode = "mssql" Then
        Query_Table_Program_Universal = Query_Table_Program_SQL(tableName)
    Else
        Query_Table_Program_Universal = Query_Table_Program_Access(tableName)
    End If
    
End Function

Public Function Query_Table_Program_SQL(tableName As String) As String

    Dim query As String
        
    query = "CREATE TABLE " & tableName & " ("
    query = query & "Flag_01 varchar(1), "
    query = query & "PlayTitle_02 varchar(250), "
    query = query & "EdLength_PlIntro_03 varchar(10), "
    query = query & "EdCategory_Pl_Length_04 varchar(30), "
    query = query & "EdFileMissing_PlPlayLength_05 varchar(10), "
    query = query & "EdS_PlPlayMode_06 varchar(10), "
    query = query & "EdRecord_PlClxItems_07 varchar(1), "
    query = query & "EdRdsTA_PlStatusOnAir_08 varchar(1), "
    query = query & "EdClxGroup_Pl_StatusNext_09 int, "
    query = query & "PLRecPic_10 varchar(1), "
    query = query & "PLSwitchPic_11 varchar(1), "
    query = query & "MSLength_12 int not null, "
    query = query & "MsClx_13 int not null, "
    query = query & "Fixed_14 varchar(6), "
    query = query & "Else_15 varchar(10), "
    query = query & "NoFile_16 varchar(7), "
    query = query & "Path_17 varchar(100), "
    query = query & "Volume_18 smallint not null, "
    query = query & "Category_19 int not null, "
    query = query & "PerfID_20 int not null, "
    query = query & "PlayLength_21 int not null, "
    query = query & "StartCue_22 int not null, "
    query = query & "Loop1_23 int not null, "
    query = query & "Intro1_24 int not null, "
    query = query & "Intro2_25 int not null, "
    query = query & "NextStart_26 int not null, "
    query = query & "Loop2_27 int not null, "
    query = query & "MscPlayTime_28 int not null, "
    query = query & "FadeIn_29 int not null, "
    query = query & "FadeOut_30 int not null, "
    query = query & "PlayerTempStartCue_31 int not null, "
    query = query & "PlayerTempPlaylength_32 int not null, "
    query = query & "PlayerTempLength_33 int not null, "
    query = query & "ID_34 int not null, "
    query = query & "ClxItems_35 text, "
    query = query & "ClxCompilation_36 varchar(100), "
    query = query & "TempPlayMS_37 int not null, "
    query = query & "PlayMode_38 varchar(1), "
    query = query & "PerfID2_39 int not null, "
    query = query & "ArchCommand_40 varchar(10), "
    query = query & "PlayerMissing_41 varchar(10), "
    query = query & "NewsStartCue_42 int not null, "
    query = query & "FadeOutCue_43 int not null, "
    query = query & "CLXUniqID_44 int not null, "
    query = query & "SignalTitle_45 varchar(40), "
    query = query & "SignalMsLength_46 int not null, "
    query = query & "SignalTotalPath_47 varchar(100), "
    query = query & "SignalPosition_48 int not null, "
    query = query & "SignalVolume_49 smallint not null, "
    query = query & "SignalDuckVolume_50 smallint not null, "
    query = query & "StartMode_51 varchar(1), "
    query = query & "EndMode_52 varchar(1), "
    query = query & "ClxVolume_53 smallint not null, "
    query = query & "UnderlayVolume_54 smallint not null, "
    query = query & "Duck_55 smallint not null, "
    query = query & "ClxGroupID_56 int not null, "
    query = query & "More_57 varchar(4), "
    query = query & "TotalLength_58 int not null, "
    query = query & "EndCue_59 int not null, "
    query = query & "SampleStart_60 int not null, "
    query = query & "SampleEnd_61 int not null, "
    query = query & "NextDuck_62 smallint not null, "
    query = query & "NextSignalDuck_63 int not null, "
    query = query & "Info_64 text, "
    query = query & "SelStr_65 int not null, "
    query = query & "SelHourItem_66 varchar(5), "
    query = query & "NewMediaGroup_67 int not null, "
    query = query & "SignalGroup_68 int not null, "
    query = query & "HighCat_69 tinyint, "
    query = query & "GlobalUniqID_70 int not null, "
    query = query & "ClxDescription_71 varchar(10), "
    query = query & "MarkReadCommertials_72 int, "
    query = query & "ClxBlocksGrouping_73 int not null, "
    query = query & "ClxBlocksGroupName_74 varchar(10), "
    query = query & "LoopEnabled_75 varchar(10), "
    query = query & "PlayListDay_76 varchar(11), "
    query = query & "PlayListHour_77 tinyint not null, "
    query = query & "PlayListOrder_78 tinyint not null, "
    query = query & "DropInCommand_79 text, "
    query = query & "SlideCommandX_80 text, "
    query = query & "SlideCommandY_81 text, "
    query = query & "RealGlobalUniqID_82 varchar(40), "
    query = query & "PrimaryID_83 INT IDENTITY PRIMARY KEY)"
    
    Query_Table_Program_SQL = query

End Function

Public Function Query_Table_Program_Access(tableName As String) As String

    Dim query As String
        
    query = "CREATE TABLE " & tableName & " ("
    query = query & "Flag_01 String(1), "
    query = query & "PlayTitle_02 String(250), "
    query = query & "EdLength_PlIntro_03 String(10), "
    query = query & "EdCategory_Pl_Length_04 String(30), "
    query = query & "EdFileMissing_PlPlayLength_05 String(10), "
    query = query & "EdS_PlPlayMode_06 String(10), "
    query = query & "EdRecord_PlClxItems_07 String(1), "
    query = query & "EdRdsTA_PlStatusOnAir_08 String(1), "
    query = query & "EdClxGroup_Pl_StatusNext_09 INTEGER4 DEFAULT 0, "
    query = query & "PLRecPic_10 String(1), "
    query = query & "PLSwitchPic_11 String(1), "
    query = query & "MSLength_12 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "MsClx_13 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "Fixed_14 String(6), "
    query = query & "Else_15 String(10), "
    query = query & "NoFile_16 String(7), "
    query = query & "Path_17 String(100), "
    query = query & "Volume_18 INTEGER2 NOT NULL DEFAULT 0, "
    query = query & "Category_19 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "PerfID_20 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "PlayLength_21 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "StartCue_22 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "Loop1_23 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "Intro1_24 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "Intro2_25 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "NextStart_26 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "Loop2_27 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "MscPlayTime_28 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "FadeIn_29 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "FadeOut_30 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "PlayerTempStartCue_31 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "PlayerTempPlaylength_32 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "PlayerTempLength_33 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "ID_34 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "ClxItems_35 LONGTEXT, "
    query = query & "ClxCompilation_36 String(100), "
    query = query & "TempPlayMS_37 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "PlayMode_38 String(1), "
    query = query & "PerfID2_39 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "ArchCommand_40 String(10), "
    query = query & "PlayerMissing_41 String(10), "
    query = query & "NewsStartCue_42 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "FadeOutCue_43 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "CLXUniqID_44 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "SignalTitle_45 String(40), "
    query = query & "SignalMsLength_46 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "SignalTotalPath_47 String(100), "
    query = query & "SignalPosition_48 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "SignalVolume_49 INTEGER2 NOT NULL DEFAULT 0, "
    query = query & "SignalDuckVolume_50 INTEGER2 NOT NULL DEFAULT 0, "
    query = query & "StartMode_51 String(1), "
    query = query & "EndMode_52 String(1), "
    query = query & "ClxVolume_53 INTEGER2 NOT NULL DEFAULT 0, "
    query = query & "UnderlayVolume_54 INTEGER2 NOT NULL DEFAULT 0, "
    query = query & "Duck_55 INTEGER2 NOT NULL DEFAULT 0, "
    query = query & "ClxGroupID_56 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "More_57 String(4), "
    query = query & "TotalLength_58 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "EndCue_59 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "SampleStart_60 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "SampleEnd_61 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "NextDuck_62 INTEGER2 NOT NULL DEFAULT 0, "
    query = query & "NextSignalDuck_63 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "Info_64 LONGTEXT, "
    query = query & "SelStr_65 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "SelHourItem_66 String(5), "
    query = query & "NewMediaGroup_67 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "SignalGroup_68 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "HighCat_69 INTEGER1, "
    query = query & "GlobalUniqID_70 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "ClxDescription_71 String(10), "
    query = query & "MarkReadCommertials_72 INTEGER4 DEFAULT 0, "
    query = query & "ClxBlocksGrouping_73 INTEGER4 NOT NULL DEFAULT 0, "
    query = query & "ClxBlocksGroupName_74 String(10), "
    query = query & "LoopEnabled_75 String(10), "
    query = query & "PlayListDay_76 String(11), "
    query = query & "PlayListHour_77 INTEGER1 NOT NULL DEFAULT 0, "
    query = query & "PlayListOrder_78 INTEGER1 NOT NULL DEFAULT 0, "
    query = query & "DropInCommand_79 LONGTEXT, "
    query = query & "SlideCommandX_80 LONGTEXT, "
    query = query & "SlideCommandY_81 LONGTEXT, "
    query = query & "RealGlobalUniqID_82 String(40), "
    query = query & "PrimaryID_83 AUTOINCREMENT primary key)"
    
    Query_Table_Program_Access = query

End Function

'*****************************************************************************************************
'*****************************************************************************************************
'*** COMMERCIALS
'*****************************************************************************************************
'*****************************************************************************************************
' in AdminTools when new radio added
Public Sub checkCommercialsRadioIDFields(radioID As Integer)
On Error GoTo ErrorHandler

    Dim selDispoCommandField As String
    Dim selDispoPieceField As String
    
    Dim thisColumnString As String
    
    If checkSQLDatabase("commercials") = False Then Exit Sub
    If radioID = 0 Then Exit Sub
    
    selDispoCommandField = "dCommand" & radioID
    selDispoPieceField = "dPiece" & radioID
    
    If TableFieldExistsUniversal("commercials", defTblCommercial, selDispoCommandField) = False Then
         'Debug.Print "ID: " & radioID & " " & selDispoCommandField & " now creating"
         thisColumnString = convertSQLField(defAdoMode, selDispoCommandField, "longtext", 0, "", "")
         Call TableAddColumnUniversal("commercials", defTblCommercial, thisColumnString)
    End If
    
    If TableFieldExistsUniversal("commercials", defTblCommercial, selDispoPieceField) = False Then
         'Debug.Print "ID: " & radioID & " " & selDispoPieceField & " now creating"
         thisColumnString = convertSQLField(defAdoMode, selDispoPieceField, "integer", 2, "", "DEFAULT 0")
         Call TableAddColumnUniversal("commercials", defTblCommercial, thisColumnString)
         executeQuery_SQL "commercials", "UPDATE " & defTblCommercial & " SET " & selDispoPieceField & " = 0"
    End If
    
    CloseConnection "commercials", False
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings checkCommercialsRadioIDFields: " & Err.Number & "  " & Err.Description)
End Sub

'*****************************************************************************************************
'*****************************************************************************************************
'*** AIR LOG
'*****************************************************************************************************
'*****************************************************************************************************
Public Sub checkSelectionDatabases(ByVal radioName As String)
On Error GoTo ErrorHandler
    
    Dim thisTargetTable As String
    Dim thisQuery As String
    
    If checkSQLDatabase("airlog") = False Then Exit Sub
    
    ' air database songs
    thisTargetTable = setSelectionTableName(radioName, "air-song")
    If TableExistsUniversal("airlog", thisTargetTable) = False Then
        thisQuery = QUERY_CreateThisAirLogTable(thisTargetTable)
        executeQuery_SQL "airlog", thisQuery
    End If
    
    ' air database performers
    thisTargetTable = setSelectionTableName(radioName, "air-performer")
    If TableExistsUniversal("airlog", thisTargetTable) = False Then
        thisQuery = QUERY_CreateThisAirLogTable(thisTargetTable)
        executeQuery_SQL "airlog", thisQuery
    End If
    
    ' selection database songs
    thisTargetTable = setSelectionTableName(radioName, "sel-song")
    If TableExistsUniversal("airlog", thisTargetTable) = False Then
        thisQuery = QUERY_CreateThisAirLogTable(thisTargetTable)
        executeQuery_SQL "airlog", thisQuery
    End If
    
    ' selection database performer
    thisTargetTable = setSelectionTableName(radioName, "sel-performer")
    If TableExistsUniversal("airlog", thisTargetTable) = False Then
        thisQuery = QUERY_CreateThisAirLogTable(thisTargetTable)
        executeQuery_SQL "airlog", thisQuery
    End If
    
    ' selection database commercials
    thisTargetTable = setSelectionTableName(radioName, "commercials")
    If TableExistsUniversal("airlog", thisTargetTable) = False Then
        thisQuery = QUERY_CreateThisAirLogTable(thisTargetTable)
        executeQuery_SQL "airlog", thisQuery
    End If
    
    ' selection database jingles
    thisTargetTable = setSelectionTableName(radioName, "jingle")
    If TableExistsUniversal("airlog", thisTargetTable) = False Then
        thisQuery = QUERY_CreateThisAirLogTable(thisTargetTable)
        executeQuery_SQL "airlog", thisQuery
    End If
    
    ' selection database voices
    thisTargetTable = setSelectionTableName(radioName, "voice")
    If TableExistsUniversal("airlog", thisTargetTable) = False Then
        thisQuery = QUERY_CreateThisAirLogTable(thisTargetTable)
        executeQuery_SQL "airlog", thisQuery
    End If
    
    CloseConnection "airlog", False

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings checkSelectionDatabases: " & Err.Number & "  " & Err.Description)
End Sub

Private Function QUERY_CreateThisAirLogTable(selTableName As String) As String
On Error GoTo ErrorHandler
    
    Dim query As String
    
    query = "CREATE TABLE " & selTableName & " (" & _
                convertSQLField(defAdoMode, "ID", "identity", 0, "", "") & ", " & _
                convertSQLField(defAdoMode, defSelID, "long", 4, "", "DEFAULT 0") & ", " & _
                convertSQLField(defAdoMode, defSelTime, "long", 4, "", "DEFAULT 0") & ")"
    
    QUERY_CreateThisAirLogTable = query
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings QUERY_CreateThisAirLogTable: " & Err.Number & "  " & Err.Description)
End Function

'*****************************************************************************************************
'*****************************************************************************************************
'*** MUSICSCHEDULER
'*****************************************************************************************************
'*****************************************************************************************************
Public Sub createNewStructureTable(strTableName As String)
On Error GoTo ErrorHandler
    
    Dim newStructureTableQuery As String
    '
    newStructureTableQuery = "CREATE TABLE " & strTableName & " (" & _
                                            convertSQLField(defAdoMode, "ID", "long", 4, "NOT NULL", "DEFAULT 0") & ", " & _
                                            convertSQLField(defAdoMode, "selHour", "integer", 2, "NOT NULL", "DEFAULT 0") & ", " & _
                                            convertSQLField(defAdoMode, "m_category", "varchar", 200, "", "") & ", " & _
                                            convertSQLField(defAdoMode, "m_style", "varchar", 200, "", "") & ", " & _
                                            convertSQLField(defAdoMode, "m_tempo", "varchar", 200, "", "") & ", " & _
                                            convertSQLField(defAdoMode, "m_language", "varchar", 200, "", "") & ", " & _
                                            convertSQLField(defAdoMode, "m_bpm", "varchar", 200, "", "") & ", " & _
                                            convertSQLField(defAdoMode, "m_fit", "varchar", 200, "", "") & ", " & _
                                            convertSQLField(defAdoMode, "m_jingleOrder", "varchar", 200, "", "") & ", " & _
                                            convertSQLField(defAdoMode, "m_jingleGroup", "varchar", 200, "", "") & ", " & _
                                            convertSQLField(defAdoMode, "m_plusFrom", "integer", 2, "NOT NULL", "DEFAULT 0") & ")"
    
    executeQuery_SQL "structure", newStructureTableQuery

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector createNewStructureTable: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub insertHourStructureDefaults(newStructureTableName As String, selClock As Integer)
On Error GoTo ErrorHandler
    
    Dim insertQuery As String
    
    insertQuery = insertHourStructureQuery(newStructureTableName, selClock, _
                                        "0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0", _
                                        "0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0", _
                                        "0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0", _
                                        "0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0", _
                                        "000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000|000-000", _
                                        "0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0|0-0", _
                                        " ", "0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0", 0)

    executeQuery_SQL "structure", insertQuery
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector insertHourStructureDefaults " & Err.Number & "  " & Err.Description & "  " & Erl)
End Sub

Public Function insertHourStructureQuery(newStructureTableName As String, selClock As Integer, _
                                        command_Category As String, command_Style As String, command_Tempo As String, _
                                        command_Language As String, command_Bpm As String, command_Fit As String, _
                                        command_JingleOrder As String, command_JingleGroup As String, plusFrom As Integer) As String
On Error GoTo ErrorHandler
    
    Dim insertQuery As String
    
    insertQuery = "INSERT INTO " & newStructureTableName & " (ID, selHour, " & _
                                                        "m_category, m_style, m_tempo, " & _
                                                        "m_language, m_bpm, m_fit, " & _
                                                        "m_jingleOrder, m_jingleGroup, m_plusFrom) " & _
                                                "VALUES (" & selClock & ", " & selClock & ", " & _
                                                        "'" & command_Category & "', '" & command_Style & "', '" & command_Tempo & "', " & _
                                                        "'" & command_Language & "', '" & command_Bpm & "', '" & command_Fit & "', " & _
                                                        "'" & command_JingleOrder & "', '" & command_JingleGroup & "', " & plusFrom & ")"
    
    insertHourStructureQuery = insertQuery
    
Exit Function
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector insertHourStructureQuery " & Err.Number & "  " & Err.Description & "  " & Erl)
End Function

Public Sub updateSelectorForCatCommands()
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim oldStructureTableName As String
    Dim newStructureTableName As String

    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    
    rs.Open "SELECT * FROM " & defSelectorStructureTable, frm42NETDatabase.conSQLStructures, adOpenKeyset, adLockOptimistic
   
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        DoEvents
        
        oldStructureTableName = rs(defSelectorStructureTableName)
        If Left$(oldStructureTableName, 3) = "str" Then
            If TableExistsUniversal("structure", oldStructureTableName) = True Then
                newStructureTableName = Replace(oldStructureTableName, "str", "musStr")
                Call createNewStructureTable(newStructureTableName)
                Call updateThisStructure(oldStructureTableName, newStructureTableName)
                
                ' delete old table
                executeQuery_SQL "structure", "DROP TABLE " & oldStructureTableName, True
                
                ' modify title to new
                executeQuery_SQL "structure", "UPDATE " & defSelectorStructureTable & " SET " & defSelectorStructureTableName & " = '" & newStructureTableName & "' WHERE " & defSelectorStructureTableName & " = '" & oldStructureTableName & "'"
            Else
                
            End If
        End If
        
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector updateSelectorForCatCommands: " & Err.Number & "  " & Err.Description)
    Set rs = Nothing
End Sub



Private Sub updateThisStructure(oldStructureTableName As String, newStructureTableName As String)
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim selClock As Integer
    
    Dim command_Category As String
    Dim command_Style As String
    Dim command_Tempo As String
    Dim command_Language As String
    Dim command_Bpm As String
    Dim command_Fit As String
    Dim command_JingleOrder As String
    Dim command_JingleGroup As String
    Dim plusFrom As Integer
    
    Dim insertQuery As String
    
    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & oldStructureTableName, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    'Debug.Print "updating "; oldStructureTableName
    
    Do While Not rs.EOF
        DoEvents
        selClock = rs("selHour")
        
        command_Category = rs("S01_CAT") & "|" & rs("S02_CAT") & "|" & rs("S03_CAT") & "|" & rs("S04_CAT") & "|" & rs("S05_CAT") & "|" & rs("S06_CAT") & "|" & rs("S07_CAT") & "|" & rs("S08_CAT") & "|" & rs("S09_CAT") & "|" & rs("S10_CAT") & "|" & rs("S11_CAT") & "|" & rs("S12_CAT") & "|" & rs("S13_CAT") & "|" & rs("S14_CAT") & "|0|0|0|0|0|0"
        command_Style = rs("S01_STY") & "|" & rs("S02_STY") & "|" & rs("S03_STY") & "|" & rs("S04_STY") & "|" & rs("S05_STY") & "|" & rs("S06_STY") & "|" & rs("S07_STY") & "|" & rs("S08_STY") & "|" & rs("S09_STY") & "|" & rs("S10_STY") & "|" & rs("S11_STY") & "|" & rs("S12_STY") & "|" & rs("S13_STY") & "|" & rs("S14_STY") & "|0|0|0|0|0|0"
        command_Tempo = rs("S01_TEM") & "|" & rs("S02_TEM") & "|" & rs("S03_TEM") & "|" & rs("S04_TEM") & "|" & rs("S05_TEM") & "|" & rs("S06_TEM") & "|" & rs("S07_TEM") & "|" & rs("S08_TEM") & "|" & rs("S09_TEM") & "|" & rs("S10_TEM") & "|" & rs("S11_TEM") & "|" & rs("S12_TEM") & "|" & rs("S13_TEM") & "|" & rs("S14_TEM") & "|0|0|0|0|0|0"
        command_Language = rs("S01_LAN") & "|" & rs("S02_LAN") & "|" & rs("S03_LAN") & "|" & rs("S04_LAN") & "|" & rs("S05_LAN") & "|" & rs("S06_LAN") & "|" & rs("S07_LAN") & "|" & rs("S08_LAN") & "|" & rs("S09_LAN") & "|" & rs("S10_LAN") & "|" & rs("S11_LAN") & "|" & rs("S12_LAN") & "|" & rs("S13_LAN") & "|" & rs("S14_LAN") & "|0|0|0|0|0|0"
        command_Bpm = rs("S01_BPM") & "|" & rs("S02_BPM") & "|" & rs("S03_BPM") & "|" & rs("S04_BPM") & "|" & rs("S05_BPM") & "|" & rs("S06_BPM") & "|" & rs("S07_BPM") & "|" & rs("S08_BPM") & "|" & rs("S09_BPM") & "|" & rs("S10_BPM") & "|" & rs("S11_BPM") & "|" & rs("S12_BPM") & "|" & rs("S13_BPM") & "|" & rs("S14_BPM") & "|000-000|000-000|000-000|000-000|000-000|000-000"
        command_Fit = rs("S01_FIT") & "-" & rs("S01_FIT") & "|" & rs("S02_FIT") & "-" & rs("S02_FIT") & "|" & rs("S03_FIT") & "-" & rs("S03_FIT") & "|" & rs("S04_FIT") & "-" & rs("S04_FIT") & "|" & rs("S05_FIT") & "-" & rs("S05_FIT") & "|" & rs("S06_FIT") & "-" & rs("S06_FIT") & "|" & rs("S07_FIT") & "-" & rs("S07_FIT") & "|" & rs("S08_FIT") & "-" & rs("S08_FIT") & "|" & rs("S09_FIT") & "-" & rs("S09_FIT") & "|" & rs("S10_FIT") & "-" & rs("S10_FIT") & "|" & rs("S11_FIT") & "-" & rs("S11_FIT") & "|" & rs("S12_FIT") & "-" & rs("S12_FIT") & "|" & rs("S13_FIT") & "-" & rs("S13_FIT") & "|" & rs("S14_FIT") & "-" & rs("S14_FIT") & "|0-0|0-0|0-0|0-0|0-0|0-0"
        command_JingleOrder = rs("SignalCommand")
        
        If TableFieldExistsUniversal("structure", oldStructureTableName, "SignalGroupCommand") = True Then
            command_JingleGroup = correctValuesTo20Items(Format(rs("SignalGroupCommand")))
        Else
            command_JingleGroup = "0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|"
        End If
            
        insertQuery = insertHourStructureQuery(newStructureTableName, selClock, command_Category, command_Style, command_Tempo, command_Language, command_Bpm, command_Fit, command_JingleOrder, command_JingleGroup, 0)
        
        executeQuery_SQL "structure", insertQuery
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector updateThisStructure: " & Err.Number & "  " & Err.Description & " " & Erl)
    Set rs = Nothing
End Sub

Private Function correctValuesTo20Items(selCommand As String) As String
On Error GoTo ErrorHandler

    Dim commandArray() As String
    Dim i As Integer
    Dim selValue As String
    Dim resultCommand As String
        
    If Len(Trim(selCommand)) = 0 Then
        correctValuesTo20Items = ""
    End If
    
    commandArray() = Split(selCommand, "|")
    If (Not commandArray) = True Then
        correctValuesTo20Items = ""
    End If
    
    For i = 0 To 19
        selValue = Trim(getAvailableElementString(commandArray, CInt(i)))
        If Len(selValue) > 0 Then
            resultCommand = resultCommand & selValue & "|"
        Else
            resultCommand = resultCommand & "0|"
        End If
    Next i
    
    correctValuesTo20Items = resultCommand

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector correctValuesTo20Items: " & Err.Number & "  " & Err.Description)
End Function

Public Sub updateSelectorSelStructures()
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim selStructureName As String
    Dim thisColumnString As String

    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & defSelectorStructureTable, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
   
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        DoEvents
        
        selStructureName = rs(defSelectorStructureTableName)
        If TableFieldExistsUniversal("structure", selStructureName, "SignalCommand") = False Then
            thisColumnString = convertSQLField(defAdoMode, "SignalCommand", "varchar", 200, "", "")
            Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        End If
        
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector updateSelectorSelStructures: " & Err.Number & "  " & Err.Description)
    Set rs = Nothing
End Sub

Public Sub checkSelectedStructureAndUpdate(selStructureName As String)
On Error GoTo ErrorHandler
    
    Dim thisColumnString As String
    
    ' new column added 20100504
    If TableFieldExistsUniversal("structure", selStructureName, "SignalGroupCommand") = False Then
        thisColumnString = convertSQLField(defAdoMode, "SignalGroupCommand", "varchar", 200, "", "")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
    End If
    
    ' ne columns added 20101123 categories from 15-18 (indexes 14-17)
    If TableFieldExistsUniversal("structure", selStructureName, "S15_CAT") = False Then
        thisColumnString = convertSQLField(defAdoMode, "S15_CAT", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S15_STY", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S15_TEM", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S15_BPM", "varchar", 7, "", "000-000")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S15_LAN", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S15_FIT", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
    End If
    
    If TableFieldExistsUniversal("structure", selStructureName, "S16_CAT") = False Then
        thisColumnString = convertSQLField(defAdoMode, "S16_CAT", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S16_STY", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S16_TEM", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S16_BPM", "varchar", 7, "", "000-000")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S16_LAN", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S16_FIT", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
    End If
    
    If TableFieldExistsUniversal("structure", selStructureName, "S17_CAT") = False Then
        thisColumnString = convertSQLField(defAdoMode, "S17_CAT", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S17_STY", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S17_TEM", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S17_BPM", "varchar", 7, "", "000-000")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S17_LAN", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S17_FIT", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
    End If
    
    If TableFieldExistsUniversal("structure", selStructureName, "S18_CAT") = False Then
        thisColumnString = convertSQLField(defAdoMode, "S18_CAT", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S18_STY", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S18_TEM", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S18_BPM", "varchar", 7, "", "000-000")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S18_LAN", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
        
        thisColumnString = convertSQLField(defAdoMode, "S18_FIT", "varchar", 4, "", "0")
        Call TableAddColumnUniversal("structure", selStructureName, thisColumnString)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector checkSelectedStructureAndUpdate: " & Err.Number & "  " & Err.Description)
End Sub

