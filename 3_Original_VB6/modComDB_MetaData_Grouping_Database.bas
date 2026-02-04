Attribute VB_Name = "modComDB_MetaData_Grouping_Database"
Option Explicit

Public Function songCategoryQuery_Grouping(ByVal onlyOwnRadio As Integer) As String
On Error GoTo ErrorHandler
    
    Dim query As String
        
    query = "SELECT "

    query = query & defMetaDataForeignKeyTable_ID & ", "
    
    ' color
    query = query & defSongCategoryColor & ", "
    query = query & defMetaDataForeignKeyTable_Title & " as fkColor, "
    
    ' title
    query = query & defMetaDataForeignKeyTable_Title & " as realtitle, "
    
    ' short title
    query = query & defSongCategoryShortTitle & ", "
    
    ' short info
    query = query & defSongCategoryElse02 & ", "    ' added 20120718, does it shows in Playlist in short info
    query = query & defMetaDataForeignKeyTable_Title & " as fkShortInfo, "
    
    ' song max max freq
    query = query & defSongCategoryMaxFreq & ", "
    query = query & defMetaDataForeignKeyTable_Title & " as fkMaxFreq, "
    
    ' pref. max freq
    query = query & defSongCategoryMaxFreqPerformer & ", "
    query = query & defMetaDataForeignKeyTable_Title & " as fkMaxFreqPerformer, "
    
    ' difference
    query = query & defSongCategoryHourDifference & ", "
    query = query & defMetaDataForeignKeyTable_Title & " as fkHourDifference, "
    
    ' radio
    query = query & defMetaDataForeignKeyTable_RadioID & " as fk1radio, "
    query = query & defMetaDataForeignKeyTable_Title & " as fk2radio, "
    query = query & defMetaDataForeignKeyTable_Title & " as fkCompacting"
    query = query & " FROM " & defTblMetaDataSongCategory
    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
    
    If groupingRadioIs(0) > 0 Then
        If onlyOwnRadio = 1 Then
            query = query & " AND " & defMetaDataForeignKeyTable_RadioID & " = " & groupingRadioIs(0)
        Else
            query = query & " AND (" & defMetaDataForeignKeyTable_RadioID & " = 0 OR " & defMetaDataForeignKeyTable_RadioID & " = " & groupingRadioIs(0) & ")"
        End If
    Else
        If onlyOwnRadio = 1 Then query = query & " AND " & defMetaDataForeignKeyTable_RadioID & " = 0"
    End If
    
    query = query & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC"
                
    songCategoryQuery_Grouping = query
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "songCategoryQuery_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Public Function jingleGroupQuery_Grouping(ByVal onlyOwnRadio As Integer) As String
On Error GoTo ErrorHandler

    Dim query As String
        
    query = "SELECT "

    query = query & defSignalGroupsID & ", "
    query = query & defSignalGroupsTitle & " as realtitle, "
    query = query & defSignalGroupsOrder & ", "
    query = query & defSignalGroupsOwnRadio & " as fk1radio, "
    query = query & defSignalGroupsTitle & ", "
    query = query & defSignalGroupsTitle & " as fk1compacting"
    query = query & " FROM " & defTblSignalGroups
    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
    
    If groupingRadioIs(2) > 0 Then
        If onlyOwnRadio = 1 Then
            query = query & " AND " & defSignalGroupsOwnRadio & " = " & groupingRadioIs(2)
        Else
            query = query & " AND (" & defSignalGroupsOwnRadio & " = 0 OR " & defSignalGroupsOwnRadio & " = " & groupingRadioIs(2) & ")"
        End If
    Else
        If onlyOwnRadio = 1 Then query = query & " AND " & defSignalGroupsOwnRadio & " = 0"
    End If
    
    query = query & " ORDER BY " & defSignalGroupsTitle & " ASC"
                
    jingleGroupQuery_Grouping = query

ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "jingleGroupQuery_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Public Function clxGroupQuery_Grouping(ByVal onlyOwnRadio As Integer) As String
On Error GoTo ErrorHandler

    Dim query As String
        
    query = "SELECT "
    query = query & defCLXGroupsID & ", "
    query = query & defCLXGroupsTitle & " as realtitle, "
    query = query & defCLXGroupsOrder & ", "
    query = query & defCLXGroupsOwnRadio & ", "
    query = query & defVoiceGroupsTitle & " as fk1radio, "
    query = query & defCLXGroupsPicture & ", "
    query = query & defVoiceGroupsTitle & " as fk2picture, "
    query = query & defCLXGroupsRdsText
    query = query & " FROM " & defTblCLXGroups
    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
    
    If groupingRadioIs(3) > 0 Then
        If onlyOwnRadio = 1 Then
            query = query & " AND " & defCLXGroupsOwnRadio & " = " & groupingRadioIs(3)
        Else
            query = query & " AND (" & defCLXGroupsOwnRadio & " = 0 OR " & defCLXGroupsOwnRadio & " = " & groupingRadioIs(3) & ")"
        End If
    Else
        If onlyOwnRadio = 1 Then query = query & " AND " & defCLXGroupsOwnRadio & " = 0"
    End If
    
    query = query & " ORDER BY " & defCLXGroupsTitle & " ASC"
    
    'Debug.Print query
    
    clxGroupQuery_Grouping = query

ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "clxGroupQuery_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Public Function voiceGroupQuery_Grouping(ByVal onlyOwnRadio As Integer) As String
On Error GoTo ErrorHandler

    Dim query As String
        
        query = "SELECT "

        query = query & defVoiceGroupsID & ", "
        query = query & defVoiceGroupsTitle & " as realtitle, "
        query = query & defVoiceGroupsOrder & ", "
        query = query & defVoiceGroupsOwnRadio & ", "
        query = query & defVoiceGroupsTitle & " as fk1radio, "
        query = query & defVoiceGroupsTitle & " as fk2nrofvoicesingroup, "
        query = query & defVoiceGroupsTitle & " as fk3lenghtofvoicesingroup, "
        query = query & defVoiceGroupsMinQuota & ", "
        query = query & defVoiceGroupsTitle & " as fk4minquota, "
        query = query & defVoiceGroupsMaxQuota & ", "
        query = query & defVoiceGroupsTitle & " as fk5maxquota, "
        query = query & defVoiceGroupsNotifyIsOn & ", "
        query = query & defVoiceGroupsTitle & " as fk6notify, "
        query = query & defVoiceGroupsNotifyRecipientUser & ", "
        query = query & defVoiceGroupsTitle & " as fk7recipientuser, "
        query = query & defVoiceGroupsTitle & " as fk8markproblem"
        
        query = query & " FROM " & defTblVoiceGroups
        
        query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
        
        If groupingRadioIs(4) > 0 Then
            If onlyOwnRadio = 1 Then
                query = query & " AND " & defVoiceGroupsOwnRadio & " = " & groupingRadioIs(4)
            Else
                query = query & " AND (" & defVoiceGroupsOwnRadio & " = 0 OR " & defVoiceGroupsOwnRadio & " = " & groupingRadioIs(4) & ")"
            End If
        Else
            If onlyOwnRadio = 1 Then query = query & " AND " & defVoiceGroupsOwnRadio & " = 0"
        End If
        
        query = query & " ORDER BY " & defVoiceGroupsTitle & " ASC"
                
    voiceGroupQuery_Grouping = query

ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceGroupQuery_Grouping: " & Err.Number & "  " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function


Public Function AddNewSongCategoryToDatabase(title As String, ownRadio As Integer) As Long
10    On Error GoTo ErrorHandler
          
          Dim rs As ADODB.Recordset
          Dim recordID As Long
          
          ' check frm42netdatabase.conSQLSongs
20        If checkSQLDatabase("songs") = False Then
30            Set rs = Nothing
40            Exit Function
50        End If
          
60        Set rs = New ADODB.Recordset
70        rs.CursorLocation = adUseServer
80        rs.Open defTblMetaDataSongCategory, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
90        rs.AddNew
             
100       rs(defMetaDataForeignKeyTable_Title) = Left$(Replace(title, "'", "`"), 60)
110       rs(defMetaDataForeignKeyTable_SourceIS) = 0
120       rs(defMetaDataForeignKeyTable_RadioID) = ownRadio
130       rs(defMetaDataForeignKeyTable_Data) = ""
          
140       rs(defSongCategoryShortTitle) = ""
150       rs(defSongCategoryMaxFreq) = 0
160       rs(defSongCategoryMaxFreqPerformer) = 0
170       rs(defSongCategoryHourDifference) = 0
180       rs(defSongCategoryColor) = 0
190       rs(defSongCategoryElse02) = 0
200       rs(defSongCategoryElse03) = ""
210       rs(defSongCategoryElse04) = ""
220       rs(defSongCategoryMaxnum) = 0
          
230       rs(defMetaDataForeignKeyTable_Deleted) = 0
240       rs(defMetaDataForeignKeyTable_DeletedUser) = 0
250       rs(defMetaDataForeignKeyTable_DeletedComputer) = ""
260       rs(defMetaDataForeignKeyTable_DeletedInfo) = ""
         
          
270       rs.Update
280       recordID = rs(defMetaDataForeignKeyTable_ID)
          
290       rs.close
300       Set rs = Nothing
          
310       modifyPermissionCommandOnCreatingNewCategory "D", recordID
          
          'Debug.Print "AddNewSongCategoryToDatabase: " & recordID & " " & Left$(Replace(title, "'", "chr(39)"), 60)
          
320       AddNewSongCategoryToDatabase = recordID

330   Exit Function
ErrorHandler:
340       Call ErrorLogWrite("ERR", "AddNewSongCategoryToDatabase: " & Err.Number & "  " & Err.Description & " " & Erl)
350       Set rs = Nothing
360       CloseConnection "songs", False
End Function

Public Function AddNewJingleGroupToDatabase(title As String, ownRadio As Integer) As Long
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim recordID As Long
    
    ' check frm42netdatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open defTblSignalGroups, frm42NETDatabase.conSQLStructures, adOpenKeyset, adLockOptimistic, adCmdTable
    rs.AddNew
       
    rs(defSignalGroupsTitle) = Left$(Replace(title, "'", "`"), 60)
    rs(defSignalGroupsOrder) = 0
    rs(defSignalGroupsOwnRadio) = ownRadio
    
    rs(defMetaDataForeignKeyTable_Deleted) = 0
    rs(defMetaDataForeignKeyTable_DeletedUser) = 0
    rs(defMetaDataForeignKeyTable_DeletedComputer) = ""
    rs(defMetaDataForeignKeyTable_DeletedInfo) = ""
    
    rs.Update
    recordID = rs(defSignalGroupsID)
    
    rs.close
    Set rs = Nothing
    
    modifyPermissionCommandOnCreatingNewCategory "S", recordID
    
    AddNewJingleGroupToDatabase = recordID

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "AddNewJingleGroupToDatabase: " & Err.Number & "  " & Err.Description)
    Set rs = Nothing
    CloseConnection "structure", False
End Function

Public Function AddNewCLXGroupToDatabase(title As String, ownRadio As Integer) As Long
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim recordID As Long
    
    ' check frm42netdatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open defTblCLXGroups, frm42NETDatabase.conSQLStructures, adOpenKeyset, adLockOptimistic, adCmdTable
    rs.AddNew
       
    rs(defCLXGroupsTitle) = Left$(Trim(Replace(title, "'", "`")), 60)
    rs(defCLXGroupsOrder) = 0
    rs(defCLXGroupsPicture) = "-"
    rs(defCLXGroupsRdsText) = " "
    rs(defCLXGroupsOwnRadio) = ownRadio
    
    rs(defMetaDataForeignKeyTable_Deleted) = 0
    rs(defMetaDataForeignKeyTable_DeletedUser) = 0
    rs(defMetaDataForeignKeyTable_DeletedComputer) = ""
    rs(defMetaDataForeignKeyTable_DeletedInfo) = ""
    
    rs.Update
    recordID = rs(defCLXGroupsID)
    
    rs.close
    Set rs = Nothing
    
    modifyPermissionCommandOnCreatingNewCategory "C", recordID
    
    AddNewCLXGroupToDatabase = recordID

Exit Function
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "AddNewCLXGroupToDatabasep: " & Err.Number & "  " & Err.Description & " " & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
End Function

Public Function AddNewVoiceGroupToDatabase(title As String, ownRadio As Integer) As Long
On Error GoTo ErrorHandler

    Dim recordID As Long
    Dim rs As ADODB.Recordset
    
    ' check frm42netdatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open defTblVoiceGroups, frm42NETDatabase.conSQLStructures, adOpenKeyset, adLockOptimistic, adCmdTable
    rs.AddNew
       
    rs(defVoiceGroupsTitle) = Left$(Replace(title, "'", "`"), 60)
    rs(defVoiceGroupsOrder) = 0
    rs(defVoiceGroupsOwnRadio) = ownRadio
    
    rs(defVoiceGroupsMinQuota) = 0
    rs(defVoiceGroupsMaxQuota) = 0
    rs(defVoiceGroupsNotifyIsOn) = 0
    rs(defVoiceGroupsNotifyRecipientUser) = 0
    
    rs(defMetaDataForeignKeyTable_Deleted) = 0
    rs(defMetaDataForeignKeyTable_DeletedUser) = 0
    rs(defMetaDataForeignKeyTable_DeletedComputer) = ""
    rs(defMetaDataForeignKeyTable_DeletedInfo) = ""
    
    rs.Update
    recordID = rs(defVoiceGroupsID)
    
    rs.close
    Set rs = Nothing
    
    modifyPermissionCommandOnCreatingNewCategory "V", recordID
    
    AddNewVoiceGroupToDatabase = recordID
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "AddNewVoiceGroupToDatabase: " & Err.Number & "  " & Err.Description)
    Set rs = Nothing
    CloseConnection "structure", False
End Function

Public Sub deleteThisSongCategory(ID As Long)
On Error GoTo ErrorHandler
    
    executeQuery_SQL "songs", "DELETE FROM " & defTblMetaDataSongCategory & " WHERE " & defMetaDataForeignKeyTable_ID & " = " & ID
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "deleteThisSongCategory: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub deleteThisJingleGroup(ID As Long)
On Error GoTo ErrorHandler
    
    executeQuery_SQL "structure", "DELETE FROM " & defTblSignalGroups & " WHERE " & defSignalGroupsID & " = " & ID
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "deleteThisJingleGroup: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub deleteThisClxGroup(ID As Long)
On Error GoTo ErrorHandler
    
    executeQuery_SQL "structure", "DELETE FROM " & defTblCLXGroups & " WHERE " & defCLXGroupsID & " = " & ID
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "deleteThisClxGroup: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub deleteThisVoiceGroup(ID As Long)
On Error GoTo ErrorHandler
    
    executeQuery_SQL "structure", "DELETE FROM " & defTblVoiceGroups & " WHERE " & defVoiceGroupsID & " = " & ID
    updateVoiceGroupArraysOnChange
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "deleteThisVoiceGroup: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub updateVoiceGroupArraysOnChange()
On Error GoTo ErrorHandler

    setVoiceGroupArray
    setVoiceGroupMinQuotaArray
    setVoiceGroupMaxQuotaArray
    setVoiceGroupNotifyIsOnArray
    setVoiceGroupNotifyUserIDArray
    
    frm42NetGrouping.DataGetMetaDataGroups
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "updateVoiceGroupArraysOnChange: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub countVoicesAndCreateArray()
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim query As String
    
    Dim thisGroupID As Long
    
    ' check frm42netdatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    query = "SELECT " & def_00_VoiceGroup & ", count(" & def_00_ID & "), sum(" & def_00_MSLength & ") FROM " & defTblVoice & " GROUP BY " & def_00_VoiceGroup & " ORDER BY 1 ASC"
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open query, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
        
    If Not rs.EOF Then rs.MoveFirst
    
    Erase voiceGroupItemsCountArray
    Erase voiceGroupItemsLengthArray
    
    Do While Not rs.EOF
        thisGroupID = rs(0)
        ReDim Preserve voiceGroupItemsCountArray(thisGroupID)
        ReDim Preserve voiceGroupItemsLengthArray(thisGroupID)
        
        voiceGroupItemsCountArray(thisGroupID) = rs(1)
        voiceGroupItemsLengthArray(thisGroupID) = rs(2)
        
        rs.MoveNext
    Loop
        
    rs.close
    Set rs = Nothing
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "countVoicesAndCreateArray: " & Err.Number & "  " & Err.Description)
    Set rs = Nothing
    CloseConnection "songs", False
End Sub

'***************************************************************************************************************
'***************************************************************************************************************
'*** TRASH management
'***************************************************************************************************************
'***************************************************************************************************************

Public Function songQueryTrash(feltetel As String, items As Long, showActalVoices As Integer, actualDateLong As Long, ByVal onlyOwnRadio As Integer) As String
On Error GoTo ErrorHandler
    
    Dim query As String
    
    Dim limitString As String
     
    If items > 0 Then
        limitString = "top " & items & " "
    Else
        limitString = ""
    End If
    
    query = "select " & limitString & def_00_DataID & " AS itsID" _
            & ", " & def_00_DataID & " AS ID" _
            & ", " & def_00_Title & " AS sysSong" _
            & ", " & def_00_Title & " AS sysLength" _
            & ", " & def_00_MSLength & " AS itsMSlength" _
            & ", " & def_03_RecordModifyDate & " AS sysDeleted" _
            & ", " & def_03_RecordModifyComputer & " AS sysAHely" _
            & ", " & def_03_RecordModifyMode & " AS sysMod" _
            & ", " & def_03_RecordModifyUser & " AS sysFelhasznala" _
            & ", " & def_00_FirstDay _
            & ", " & def_00_LastDay _
            & ", " & def_00_DayOfDeletion _
            & ", " & def_00_Title & " AS srch" _
            & ", " & def_00_Title & " AS sele" _
            & " From " & defTblSong_Archive _
            & " WHERE valid = 1"
     
'    If showActalVoices = 1 Then
'        query = query & " AND " & def_00_FirstDay & " <= " & actualDateLong
'        query = query & " AND " & def_00_LastDay & " >= " & actualDateLong
'    End If

     If trashManagementRadioIs(0) > 0 Then
        If onlyOwnRadio = 1 Then
            query = query & " WHERE " & def_00_RadioID & " = " & trashManagementRadioIs(0)
        Else
            query = query & " WHERE (" & def_00_RadioID & " = 0 OR " & def_00_RadioID & " = " & trashManagementRadioIs(0) & ")"
        End If
     Else
        If onlyOwnRadio = 1 Then query = query & " WHERE " & def_00_RadioID & " = 0"
     End If
    
     query = query & " Order By " & def_00_ID & " DESC"
    
    songQueryTrash = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "songQueryTrash: " & Err.Number & "  " & Err.Description)
End Function

Public Function jingleQueryTrash(feltetel As String, items As Long, showActalVoices As Integer, actualDateLong As Long, ByVal onlyOwnRadio As Integer) As String
On Error GoTo ErrorHandler
    
    Dim query As String
    Dim limitString As String
     
    If items > 0 Then
        limitString = "top " & items & " "
    Else
        limitString = ""
    End If
    
    query = "select " & limitString & def_00_ID_arch & " AS itsID" _
            & ", " & def_00_ID_arch & " AS ID" _
            & ", " & def_00_Title & " AS sysVoice" _
            & ", " & def_00_Title & " AS sysHossz" _
            & ", " & def_00_MSLength & " AS itsMSlength" _
            & ", " & def_03_RecordModifyDate & " AS sysTorolve" _
            & ", " & def_03_RecordModifyComputer & " AS sysHely" _
            & ", " & def_03_RecordModifyMode & " AS sysMod" _
            & ", " & def_03_RecordModifyUser & " AS sysFelhasznalo" _
            & ", " & def_00_FirstDay _
            & ", " & def_00_LastDay _
            & ", " & def_00_DayOfDeletion _
            & ", " & def_00_Title & " AS srch" _
            & ", " & def_00_Title & " AS sele" _
            & " From " & defTblJingle_Archive
     
'    If showActalVoices = 1 Then
'        query = query & " AND " & def_00_FirstDay & " <= " & actualDateLong
'        query = query & " AND " & def_00_LastDay & " >= " & actualDateLong
'    End If
'
     If trashManagementRadioIs(2) > 0 Then
        If onlyOwnRadio = 1 Then
            query = query & " WHERE " & def_00_RadioID & " = " & trashManagementRadioIs(2)
        Else
            query = query & " WHERE (" & def_00_RadioID & " = 0 OR " & def_00_RadioID & " = " & trashManagementRadioIs(2) & ")"
        End If
    Else
        If onlyOwnRadio = 1 Then query = query & " WHERE " & def_00_RadioID & " = 0"
    End If
        
     query = query & " Order By " & def_00_ID_arch & " DESC"
    
    jingleQueryTrash = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "jingleQueryTrash: " & Err.Number & "  " & Err.Description)
End Function

Public Function clxQueryTrash(feltetel As String, items As Long, showActalVoices As Integer, actualDateLong As Long, ByVal onlyOwnRadio As Integer) As String
On Error GoTo ErrorHandler
    
    Dim query As String
    Dim limitString As String
     
    If items > 0 Then
        limitString = "top " & items & " "
    Else
        limitString = ""
    End If
    
    query = "select " & limitString & defCLXCompID & " AS itsID" _
    & ", " & defCLXCompID & " AS ID" _
    & ", " & defCLXCompTitle & " AS sysTitle" _
    & ", " & defCLXCompBeginningTitle1 _
    & ", " & defCLXCompUnderlayTitle _
    & ", " & defCLXCompBreakTitle _
    & ", " & defCLXCompEndingTitle1 _
    & ", " & defCLXCompCode & " AS fkDelInfo" _
    & ", " & defCLXCompTitle & " AS delDisplay_1" _
    & ", " & defCLXCompTitle & " AS delDisplay_2" _
    & ", " & defCLXCompTitle & " AS delDisplay_3" _
    & ", " & defCLXCompTitle & " AS delDisplay_4" _
    & ", " & defCLXCompGroupID _
    & ", " & defCLXCompTitle & " AS fkGroupDisplay" _
    & ", " & defCLXCompTitle & " AS srch" _
    & ", " & defCLXCompTitle & " AS sele" _
    & " From " & defTblCLXCompositions _
    & " WHERE " & defCLXCompID & " > 0"
    
    '0 ID
    '1 display ID
    '2 title
    '3 beginning
    '4 underlay
    '5 breaking
    '6 ending
    '7 delinfo
    '8 deldisplay1
    '9 deldisplay2
    '10 deldisplay3
    '11 deldisplay4
    '12 groupid
    '13 group display
    '14 srch
    '15 sele
    
    If trashManagementRadioIs(3) > 0 Then
        If onlyOwnRadio = 1 Then
            query = query & " AND " & defCLXCompOwnRadio & " = " & trashManagementRadioIs(3)
        Else
            query = query & " AND (" & defCLXCompOwnRadio & " = 0 OR " & defCLXCompOwnRadio & " = " & trashManagementRadioIs(34) & ")"
        End If
    Else
        If onlyOwnRadio = 1 Then query = query & " AND " & defCLXCompOwnRadio & " = 0"
    End If
    
    query = query & " AND " & defCLXCompCode & " LIKE '%DEL|%'"
    query = query & " Order By " & defCLXCompID & " DESC"
    
    'Debug.Print query
    clxQueryTrash = query

    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "clxQueryTrash: " & Err.Number & "  " & Err.Description)
End Function

Public Function voiceQueryTrash(feltetel As String, items As Long, showActalVoices As Integer, actualDateLong As Long, ByVal onlyOwnRadio As Integer) As String
On Error GoTo ErrorHandler
    
    Dim query As String
    
    Dim limitString As String
     
    If items > 0 Then
        limitString = "top " & items & " "
    Else
        limitString = ""
    End If
    
    query = "select " & limitString & def_00_ID_arch & " AS itsID" _
            & ", " & def_00_ID_arch & " AS ID" _
            & ", " & def_00_Title & " AS sysVoice" _
            & ", " & def_00_Title & " AS sysHossz" _
            & ", " & def_00_MSLength & " AS itsMSlength" _
            & ", " & def_03_RecordModifyDate & " AS sysTorolve" _
            & ", " & def_03_RecordModifyComputer & " AS sysHely" _
            & ", " & def_03_RecordModifyMode & " AS sysMod" _
            & ", " & def_03_RecordModifyUser & " AS sysFelhasznalo" _
            & ", " & def_00_FirstDay _
            & ", " & def_00_LastDay _
            & ", " & def_00_DayOfDeletion _
            & ", " & def_00_Title & " AS srch" _
            & ", " & def_00_Title & " AS sele" _
            & " From " & defTblVoice_Archive
     
'    If showActalVoices = 1 Then
'        query = query & " AND " & def_00_FirstDay & " <= " & actualDateLong
'        query = query & " AND " & def_00_LastDay & " >= " & actualDateLong
'    End If
'
     If trashManagementRadioIs(4) > 0 Then
        If onlyOwnRadio = 1 Then
            query = query & " WHERE " & def_00_RadioID & " = " & trashManagementRadioIs(4)
        Else
            query = query & " WHERE (" & def_00_RadioID & " = 0 OR " & def_00_RadioID & " = " & trashManagementRadioIs(4) & ")"
        End If
    Else
        If onlyOwnRadio = 1 Then query = query & " WHERE " & def_00_RadioID & " = 0"
    End If
    
     query = query & " Order By " & def_00_ID_arch & " DESC"
    
    voiceQueryTrash = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceQueryTrash: " & Err.Number & "  " & Err.Description)
End Function
