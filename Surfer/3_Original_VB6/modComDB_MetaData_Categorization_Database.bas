Attribute VB_Name = "modComDB_MetaData_Categorization_Database"
Option Explicit

Public Sub createPermissionsForSelector()
On Error GoTo ErrorHandler

    If defApplicationName <> "AdminTools" Then addTasksToPermissions_06_MusicScheduler
    openThisUserPermissionThisApp getThisJobID("MusicScheduler")  ' create array: tempPermissionCommandThisApp_All and tempPermissionCommandMam_All

    ' application
    createBiggestPermissionArrayForThisAppication permission_code_06_MusicScheduler  'create array: permissionCommandThisApp
    
    setPermissionBooleanValues_06_MusicScheduler                       ' create boolean values (PERM_APP_04_sur_browser) from permissionCommandThisApp


Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector createPermissionsForSelector: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub fillReceiver(fillWhat As String)
On Error GoTo ErrorHandler
    
    With frm42MetaData.frmEmbedCategorization
        Select Case fillWhat
            Case "category"
                ' selector
                SelectorFlexInit
                Call setCategoryFlexRecordsetGrouping(Query_Select_Table_Category_All, .flxSelectorCategory)
                
                ' categorization
                CategorizationReceiverFlexInit
                Call setCategoryFlexRecordsetGrouping(Query_Select_Table_Category_All, .flxCategoryReceiver)
            Case "style"
                Call setStyleFlexRecordset("clocks style", Query_Select_Table_Style_All, .flxSelectorStyle)
                Call setStyleFlexRecordset("grouping style", Query_Select_Table_Style_All, .flxStyleReceiver)
            Case "tempo"
                Call setStyleFlexRecordset("clocks tempo", Query_Select_Table_Tempo_All, .flxSelectorTempo)
                Call setStyleFlexRecordset("grouping tempo", Query_Select_Table_Tempo_All, .flxTempoReceiver)
            Case "language"
                Call setStyleFlexRecordset("clocks language", Query_Select_Table_Language_All, .flxSelectorLanguage)
                Call setStyleFlexRecordset("grouping language", Query_Select_Table_Language_All, .flxLanguageReceiver)
            
            Case "jingles"
               jingleCategoryFlexInit_Categorization
               DataGetJingleCategoryCategorization .flxJingleGroupReceiver
               JingleGroupSetHeaderSelector

                With .flxJingleGroupReceiver
                    .AddItem 0, 1
                    .TextMatrix(1, 1) = sysCaptions_common_browser(35)
                    .TextMatrix(1, 2) = 0
                    .TextMatrix(1, 3) = 0
                    .TextMatrix(1, 4) = ""
                End With
                
                fillDataCombo_Structure_YesNo .cboSetJingleInAutomatic
                
                DataGetJingleCategoryCategorization .flxSelectorJingle
                JingleSetHeaderSelector
                
        End Select
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Selector fillReceiver: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


'*******************************************************************************************************************
'*******************************************************************************************************************
'**** SONGS
'*******************************************************************************************************************
'*******************************************************************************************************************


' select from main table: Category
Public Function Query_Select_Table_Category_All()
    
    Dim query As String
        query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS HE, " _
                & defMetaDataForeignKeyTable_Title & " AS TIF, " _
                & defSongCategoryMaxFreq & " AS cnt, " _
                & defSongCategoryMaxFreqPerformer & " AS fkprc, " _
                & defSongCategoryHourDifference & " AS fkHighCat, " _
                & defSongCategoryColor & " AS Szín, " _
                & defSongCategoryShortTitle & " AS fkRov, " _
                & defMetaDataForeignKeyTable_ID & " AS IDF" _
                & " FROM " & defTblMetaDataSongCategory _
                & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
            
        'If metaDataRadioOwnerIsMain > 0 Then query = query & " WHERE " & defMetaDataForeignKeyTable_RadioID & " = " & metaDataRadioOwnerIsMain & " OR " & defMetaDataForeignKeyTable_RadioID & " = 0"
        query = query & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC"
    
    Query_Select_Table_Category_All = query
    
End Function

Public Function Query_Select_Table_Style_All()
    Dim query As String
    
        
        query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF, " & defMetaDataForeignKeyTable_Title & " AS cnt, " & defMetaDataForeignKeyTable_Title & " AS prc" _
                & " FROM " & defTblMetaDataSongStyle ' _

    Query_Select_Table_Style_All = query
    
End Function

Public Function Query_Select_Table_Tempo_All()
    Dim query As String
    
        
        query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF, " & defMetaDataForeignKeyTable_Title & " AS cnt, " & defMetaDataForeignKeyTable_Title & " AS prc" _
                & " FROM " & defTblMetaDataSongTempo ' _

    Query_Select_Table_Tempo_All = query
End Function

Public Function Query_Select_Table_Language_All()
    
    Dim query As String
        
        query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF" _
                & ", " & defMetaDataForeignKeyTable_Title & " AS TIF, " & defMetaDataForeignKeyTable_Title & " AS fkcnt, " & defMetaDataForeignKeyTable_Title & " AS fkprc" _
                & " FROM " & defTblMetaDataLanguage
    
    Query_Select_Table_Language_All = query
End Function



Public Function setCategoryFlexRecordsetGrouping(query As String, grid As MSHFlexGrid) As Recordset
On Error GoTo ErrorHandler
   
    Dim lRow As Long
    Dim selColor As Long
    Dim rs As ADODB.Recordset
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    
 
    Set rs = New ADODB.Recordset
    
    rs.Open query, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    'getRecordset = rs
    
    
    With grid
        .Redraw = False
        If rs.RecordCount > 0 Then
            Set .DataSource = rs
        Else
            .Clear
            .Rows = 1
        End If
        
        .AddItem "", 1
        .TextMatrix(1, 1) = sysCaptions_common_metadata(257) & "1" 'defSongHighCategory1
        .TextMatrix(1, 7) = "h1"
        
        .AddItem "", 2
        .TextMatrix(2, 1) = sysCaptions_common_metadata(257) & "2" 'defSongHighCategory2
        .TextMatrix(2, 7) = "h2"
        
        .AddItem "", 3
        .TextMatrix(3, 1) = sysCaptions_common_metadata(257) & "3" 'defSongHighCategory3
        .TextMatrix(3, 7) = "h3"
        
        .AddItem "", 4
        .TextMatrix(4, 1) = sysCaptions_common_browser(35)
        .TextMatrix(4, 7) = "r"
        
        .TextMatrix(0, 0) = ""
        If .Cols > 1 Then .TextMatrix(0, 2) = sysCaptions_selector_expression(18)
        If .Cols > 2 Then .TextMatrix(0, 3) = "%"
        
        ' hit1
        .row = 1
        .col = 0
        .CellBackColor = defHighCatH1Color
                
        .col = 1
        .CellBackColor = &HE0E0E0
                
        .col = 2
        .CellBackColor = &HE0E0E0
        
        ' hit2
        .row = 2
        .col = 0
        .CellBackColor = defHighCatH2Color
                
        .col = 1
        .CellBackColor = &HE0E0E0
                
        .col = 2
        .CellBackColor = &HE0E0E0
        
        ' hit3
        .row = 3
        .col = 0
        .CellBackColor = defHighCatH3Color
                
        .col = 1
        .CellBackColor = &HE0E0E0
                
        .col = 2
        .CellBackColor = &HE0E0E0
        
        ' reserve
        .row = 4
        .col = 0
        .CellBackColor = defReserveCatColor
                
        .col = 1
        .CellBackColor = &HE0E0E0
                
        .col = 2
        .CellBackColor = &HE0E0E0
            
        
        For lRow = 5 To .Rows - 1
            .TextMatrix(lRow, 0) = ""
            If .Cols > 1 Then .TextMatrix(lRow, 2) = 0
            If .Cols > 2 Then .TextMatrix(lRow, 3) = 0
            
            .col = 0
            .row = lRow
            selColor = checkLongNumeric(.TextMatrix(lRow, 5))
            If selColor > 0 Then .CellBackColor = selColor
            
            
        Next lRow
        
        .Redraw = True
    End With
    
    rs.close
    Set rs = Nothing

Exit Function
ErrorHandler:
    grid.Redraw = True
    Call ErrorLogWrite("ERR", "Selector setCategoryFlexRecordsetGrouping: " & Err.Number & "  " & Err.Description)
    Set rs = Nothing
End Function

Public Function setStyleFlexRecordset(caller As String, query As String, grid As MSHFlexGrid) As Recordset
10    On Error GoTo ErrorHandler
          
          Dim lRow As Long
          Dim rs As ADODB.Recordset
          
          ' check frm42NETDatabase.conSQLSongs
20        If checkSQLDatabase("songs") = False Then
30            Set rs = Nothing
40            Exit Function
50        End If
          
60        Set rs = New ADODB.Recordset
        
70        rs.Open query, frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
          
80        With grid
90            If rs.RecordCount > 0 Then
100               Set .DataSource = rs
110           Else
120               .Clear
130               .Rows = 1
140           End If
          
150           If .Cols > 1 Then .TextMatrix(0, 2) = sysCaptions_selector_expression(18)
160           If .Cols > 2 Then .TextMatrix(0, 3) = "%"
              
170           For lRow = 1 To .Rows - 1
180               If .Cols > 1 Then .TextMatrix(lRow, 2) = 0
190               If .Cols > 2 Then .TextMatrix(lRow, 3) = 0
200           Next lRow
210       End With
          
220       rs.close
230       Set rs = Nothing

240   Exit Function
ErrorHandler:
250       Call ErrorLogWrite("ERR", "Selector setStyleFlexRecordset: " & Err.Number & "  " & Err.Description & " " & Erl & " " & caller)
260       Set rs = Nothing
End Function


'***********************************************************************************************
'*** DATA GET SONG
'***********************************************************************************************
Public Sub DataGetSong_Categorization(records As String, searchQuery As String)
10    On Error GoTo ErrorHandler
       
         Dim lCol As Integer
         Dim sRow As Long
         
           
20       With frm42NetCategorization
30            If records = "ALL" Then
40                Call setFlexRecordset_Main("DataGetSong_Categorization", songFlxSearchedQuery_Categorization(""), frm42MetaData.frmEmbedCategorization.flxRecordsSender)
50            ElseIf records = "THIS" Then
60                Call setFlexRecordset_Main("DataGetSong_Categorization", songFlxSearchedQuery_Categorization(searchQuery), frm42MetaData.frmEmbedCategorization.flxRecordsSender)
70            End If
              
              '.btnOpenSongInPlaylistEditor.Enabled = False
              
              '.lblDragSelectedItems_Songs.Caption = ""
              '.lblDragSelectedItems_Songs.backColor = &H8000000F
              
80            SongsSetHeader
              
90            With frm42MetaData.frmEmbedCategorization.flxRecordsSender
100               .Redraw = False
                  
110               For lCol = 3 To .Cols - 1
120                   .ColWidth(lCol) = 0
130               Next lCol
                  
140               frm42NetCategorization.btnDeleteAll.Visible = False
                  
                  'If .Rows > 1 Then
150               If .Rows > 1 And checkLongNumeric(.TextMatrix(1, 4)) > 0 Then
                        'frm42NetCategorization.asxInfoPanel_Songs.Visible = True
                        'frm42NetCategorization.btnDeleteAll.Visible = True
160                     If PERM_APP_06_mus_songs = True Then frm42MetaData.frmEmbedCategorization.btnSelectAllInList_Songs.Visible = True
170                     If PERM_APP_06_mus_songs = True Then frm42MetaData.frmEmbedCategorization.btnDeselect_Songs.Visible = True
180               Else
                      frm42MetaData.frmEmbedCategorization.lblSongCount = sysCaptions_common_warning(34)
                      frm42MetaData.frmEmbedCategorization.btnDeleteAll.Visible = False
      '                frm42NetCategorization.asxInfoPanel_Songs.Visible = False
190                   If PERM_APP_06_mus_songs = True Then frm42MetaData.frmEmbedCategorization.btnSelectAllInList_Songs.Visible = False
200                   If PERM_APP_06_mus_songs = True Then frm42MetaData.frmEmbedCategorization.btnDeselect_Songs.Visible = False

210                     .Visible = True
220                     .Redraw = True
230                     Exit Sub
240               End If
                   
250               For sRow = 1 To .Rows - 1
260                   DoEvents
270                   .TextMatrix(sRow, 0) = Replace(.TextMatrix(sRow, 0), "chr(39)", "'")
280                   .TextMatrix(sRow, 1) = Replace(.TextMatrix(sRow, 1), "chr(39)", "'")
290                   .TextMatrix(sRow, 2) = GetShortTime(checkLongNumeric(.TextMatrix(sRow, 14)) / 1000)
300                   .TextMatrix(sRow, 39) = Replace(.TextMatrix(sRow, 39), "chr(39)", "'")
310                   .TextMatrix(sRow, 40) = Replace(.TextMatrix(sRow, 40), "chr(39)", "'")
320               Next sRow
              
330               If .Rows > 1 Then
                     
340                   frm42MetaData.frmEmbedCategorization.txtSongSearchInLine.Visible = True
350                   .Visible = True
                      frm42MetaData.frmEmbedCategorization.lblSongCount = GetThisLangText(sysCaptions_common_metadata(258), "" & .Rows - 1) 'sysDisplay_selector_grouping(20) & .Rows - 1 & " " & sysDisplay_selector_grouping(21)
360               End If
370               .Redraw = True
380           End With
390       End With
          
400   Exit Sub
ErrorHandler:
410       frm42MetaData.frmEmbedCategorization.flxRecordsSender.Redraw = True
420       Call ErrorLogWrite("ERR", "Selector DataGetSong_Categorization: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub





Private Sub SongsSetHeader()
On Error GoTo ErrorHandler
    
    'recordFlexInitSelector
    
    With frm42MetaData.frmEmbedCategorization.flxRecordsSender
        .TextMatrix(0, 0) = sysCaptions_common_browser(1)
        .TextMatrix(0, 1) = sysCaptions_common_browser(2)
        .TextMatrix(0, 2) = sysCaptions_common_browser(5)
        .TextMatrix(0, 19) = sysCaptions_common_browser(11)
        
        .TextMatrix(0, 39) = sysCaptions_common_browser(3)
        .TextMatrix(0, 40) = sysCaptions_common_browser(4)
    End With
    
Exit Sub
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector SongsSetHeader " & Err.Number & "  " & Err.Description)
End Sub

Public Function songFlxSearchedQuery_Categorization(searchString As String)
On Error GoTo ErrorHandler
    
    Dim query As String
        
        query = "select " & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_Title & " AS TIF " _
                          & ", " & defTblSong & "." & def_00_Title & " AS fk2" _
                          & ", " & defTblSong & "." & def_00_Title & " AS fk3" _
                          & ", " & defTblSong & "." & def_00_ID & ", " & defTblSong & "." & def_00_DataID _
                          & ", " & defTblSong & "." & def_00_Perf1ID & ", " & defTblSong & "." & def_00_Perf2ID _
                          & ", " & defTblSong & "." & def_07_StartCue _
                          & ", " & defTblSong & "." & def_07_Intro1 & ", " & defTblSong & "." & def_07_Intro2 & ", " & defTblSong & "." & def_07_Intro3 _
                          & ", " & defTblSong & "." & def_07_FadeCue & ", " & defTblSong & "." & def_07_NextCue _
                          & ", " & defTblSong & "." & def_07_EndCue _
                          & ", " & defTblSong & "." & def_00_MSLength _
                          & ", " & defTblSong & "." & def_03_RecordDate & ", " & defTblSong & "." & def_03_RecordUser & ", " & defTblSong & "." & def_03_RecordModifyUser _
                          & ", " & defTblSong & "." & def_07_PrimCat & ", " & defTblSong & "." & def_00_Year & " AS fky, " & defTblSong & "." & def_00_Language & ", " & defTblSong & "." & def_07_NoPlay & ", " & defTblSong & "." & def_07_Style _
                          & ", " & defTblSong & "." & def_07_Tempo & ", " & defTblSong & "." & def_07_StartTempo & ", " & defTblSong & "." & def_07_EndTempo & ", " & defTblSong & "." & def_07_OpeningMode & ", " & defTblSong & "." & def_07_ClosingMode _
                          & ", " & defTblSong & "." & def_07_Fit & ", " & defTblSong & "." & def_07_Bpm _
                          & ", " & defTblSong & "." & def_00_Media & ", " & defTblSong & "." & def_00_Publisher _
                          & ", " & defTblSong & "." & def_00_Author1 & ", " & defTblSong & "." & def_00_Author2 & ", " & defTblSong & "." & def_00_Author3 _
                          & ", " & defTblSong & "." & def_00_Volume & ", " & defTblSong & "." & def_07_HighCat & ", " & defTblSong & "." & def_07_NoPlay _
                          & ", " & defTblSong & "." & def_07_NotInList & ", " & defTblSong & "." & def_00_Version & " AS fkVers, " & defTblSong & "." & def_01_ShortInfo & " AS Info" _
                          & ", " & defTblSong & "." & def_00_Title & " AS fakeselection " _
                          & ", " & defTblSong & "." & def_00_Title & " AS fakeselection2 " _
                          & " From " & defTblSong & ", " & defTblMetaDataPerformer _
                          & " Where " & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_ID & " = " & defTblSong & "." & def_00_Perf1ID _
                          & " AND " & def_00_DataID & " > 0 " _
                          & " " & searchString
                          
    If InStr(1, query, "NonCategorized") > 0 Then
        query = Replace$(query, "NonCategorized", "")
        query = query & CreateInQuery_SongsNonCategorized
        'Debug.Print "case0"
    ElseIf InStr(1, query, "md_07_PrimCat =") = 0 Then
        query = query & CreateInQuery_Songs
        'Debug.Print "case1"
    End If
    
    query = query & " ORDER BY " & defTblSong & "." & def_00_ID & " DESC"
    
    songFlxSearchedQuery_Categorization = query
  
Exit Function
ErrorHandler:
        Call ErrorLogWrite("ERR", "Selector songFlxSearchedQuery_Categorization " & Err.Number & "  " & Err.Description)
End Function


'*******************************************************************************************************************
'*******************************************************************************************************************
'**** JINGLES
'*******************************************************************************************************************
'*******************************************************************************************************************
Public Function jingleGroupQuery_Categorization()
    Dim query As String
        query = "select " & defSignalGroupsID _
                & ", " & defSignalGroupsTitle & " AS TIF" _
                & ", " & defSignalGroupsOrder _
                & ", " & defSignalGroupsOwnRadio _
                & ", " & defSignalGroupsTitle & " AS cnt" _
                & " From " & defTblSignalGroups _
                & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0" _
                & " ORDER BY " & defSignalGroupsTitle & " ASC"
                '& " ORDER BY " & defSignalGroupsOrder & " ASC"
    jingleGroupQuery_Categorization = query
End Function

Public Function jinglesQuery_Categorization(selQuery As String)
    Dim query As String
        query = "select " & def_00_Title & " AS TIF, " _
                           & def_00_Title & " As fkLength, " _
                           & def_00_MSLength & ", " _
                           & def_00_ID & " AS sID, " _
                           & def_07_NextCue & ", " _
                           & def_07_FadeCue & ", " _
                           & def_00_Volume & ", " _
                           & def_03_DataCreationDate & ", " _
                           & def_03_DataModifyDate & ", " _
                           & def_03_DataCreationUser & ", " _
                           & def_03_DataModifyUser & ", " _
                           & def_00_Volume & " as fkVol1, " _
                           & def_00_Volume & " as fkVol2, " _
                           & def_00_Title & " as fkTtl, " _
                           & def_07_InAutomatic & ", " _
                           & def_07_StartTempo & ", " _
                           & def_07_EndTempo & ", " _
                           & def_00_RadioID & ", " _
                           & def_00_ExtID & ", " _
                           & def_00_Title & " AS kfts, " _
                           & def_00_Title & " AS fakeselection " _
                           & " From " & defTblJingle _
                           & " WHERE " & def_00_ID & " > 0"
                           
    jinglesQuery_Categorization = query
  
End Function

Public Function jinglesInGroupQuery_Categorization(groupID As Long, inAutomatic As Integer, selRadio As Integer)
    Dim query As String
        query = "select " & def_00_Title & " AS TIF, " _
                           & def_00_Title & " As fkLength, " _
                           & def_00_MSLength & ", " _
                           & def_00_ID & " AS sID, " _
                           & def_07_NextCue & ", " _
                           & def_07_FadeCue & ", " _
                           & def_00_Volume & ", " _
                           & def_03_DataCreationDate & ", " _
                           & def_03_DataModifyDate & ", " _
                           & def_03_DataCreationUser & ", " _
                           & def_03_DataModifyUser & ", " _
                           & def_00_Volume & " as fkVol1, " _
                           & def_00_Volume & " as fkVol2, " _
                           & def_00_Title & " as fkTtl, " _
                           & def_07_InAutomatic & " as realInAutomatic, " _
                           & def_07_StartTempo & ", " _
                           & def_07_EndTempo & ", " _
                           & def_00_RadioID & ", " _
                           & def_00_ExtID & ", " _
                           & def_00_Title & " AS kfts, " _
                           & def_00_Title & " AS fkInAutomatic " _
                           & " From " & defTblJingle _
                           & " WHERE " & def_00_ID & " > 0"
                           
           ' 13 in Automatic display
           ' 14 in Automatic
           ' 18 extID
           
    
    
    'Debug.Print query
    jinglesInGroupQuery_Categorization = query
  
End Function

Public Function jinglesNotInGroupQuery_Categorization(inAutomatic As Integer, selRadio As Integer)
    Dim query As String
        query = "SELECT " & def_00_Title & " AS TIF" _
                & ", " & def_00_Title & " AS fklen" _
                & ", " & def_00_MSLength _
                & ", " & def_00_ID & " AS sID" _
                & ", " & def_07_NextCue _
                & ", " & def_07_FadeCue _
                & ", " & def_00_Volume _
                & ", " & def_03_RecordDate _
                & ", " & def_03_RecordModifyDate _
                & ", " & def_03_RecordUser _
                & ", " & def_03_RecordModifyUser _
                & ", " & def_00_Volume & " as fkVol1" _
                & ", " & def_00_Volume & " as fkVol2" _
                & ", " & def_00_Title & " as fkTitle" _
                & ", " & def_07_InAutomatic _
                & ", " & def_07_StartTempo _
                & ", " & def_07_EndTempo _
                & ", " & def_00_RadioID _
                & ", " & def_00_ExtID & " AS extID" _
                & ", " & def_00_Title & " AS fks" _
                & ", " & def_00_Title & " AS fakeselection " _
                & " FROM " & defTblJingle _
                & " WHERE " & def_00_ID & " > 0"
                
                
           query = query & " AND " & def_00_JingleGroup & " NOT IN (" & QUERY_JingleGroups & ")"
           
           If inAutomatic > -1 Then query = query & " AND " & def_07_InAutomatic & " = " & inAutomatic
           If selRadio > -1 Then query = query & " AND " & def_00_RadioID & " = " & selRadio
           query = query & " Order By " & def_00_ID & " DESC"
              
           'Debug.Print query
    jinglesNotInGroupQuery_Categorization = query
    
End Function

Public Function QUERY_JingleGroups() As String
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim resultString As String
    
    
    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Set rs = New ADODB.Recordset
    rs.Open "SELECT " & defSignalGroupsID & " FROM " & defTblSignalGroups, frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    Do While Not rs.EOF
        resultString = resultString & "" & rs(0) & ", "
        rs.MoveNext
    Loop
    
    resultString = Trim$(resultString)
    If Right$(resultString, 1) = "," Then resultString = Left$(resultString, Len(resultString) - 1)
    
    QUERY_JingleGroups = resultString
    
    rs.close
    Set rs = Nothing
    
Exit Function
ErrorHandler:
    Set rs = Nothing
    Call ErrorLogWrite("ERR", "Selector QUERY_JingleGroups: " & Err.Number & "  " & Err.Description)
End Function

Public Sub DataGetJingleCategoryCategorization(grid As MSHFlexGrid)
On Error GoTo ErrorHandler
    
    Dim sRow As Long
    
    Call setFlexRecordset_Structures("DataGetJingleCategoryCategorization", jingleGroupQuery_Categorization, grid)
    
    With grid
        For sRow = 1 To .Rows - 1
            DoEvents
            .TextMatrix(sRow, 4) = ""   ' clear group count
        Next sRow
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "DataGetJingleCategoryCategorization: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub JingleGroupSetHeaderSelector()
On Error GoTo ErrorHandler

    With frm42MetaData.frmEmbedCategorization.flxJingleGroupReceiver
        .TextMatrix(0, 1) = sysCaptions_common_metadata(72) '"Szignál - csoport"
        .TextMatrix(0, 4) = sysCaptions_selector_expression(18)
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "JingleGroupSetHeaderSelector: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub JingleSetHeaderSelector()
On Error GoTo ErrorHandler

    With frm42MetaData.frmEmbedCategorization.flxSelectorJingle
        .TextMatrix(0, 1) = sysCaptions_common_browser(22)
        .TextMatrix(0, 4) = sysCaptions_selector_expression(18)
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "JingleSetHeaderSelector: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub

Public Sub DataGetJingles_Categorization(selQuery As String)
On Error GoTo ErrorHandler
    
    Dim sRow As Long
    Dim selJingleGroup As Long

   With frm42MetaData.frmEmbedCategorization

        jingleFlexInitCategorization
        setFlexRecordset_Main "DataGetJingles_Categorization", jinglesQuery_Categorization(selQuery), .flxJinglesSender
        JingleSetHeaderSender

'50            If selJingleGroup = 0 Then
'60                Call setFlexRecordset_Main("DataGetJingles_Categorization", jinglesNotInGroupQuery_Categorization(checkLongNumeric(.lblSourceJingleAutoSelection.Caption), _
'                                                                  checkLongNumeric(.lblSourceJingleRadio.Caption)), .flxJinglesSender)
'70            Else
'80                Call setFlexRecordset_Main("DataGetJingles_Categorization", jinglesInGroupQuery_Categorization(checkLongNumeric(.lblSourceJingleGroupID.Caption), _
'                                                                  checkLongNumeric(.lblSourceJingleAutoSelection.Caption), _
'                                                                  checkLongNumeric(.lblSourceJingleRadio.Caption)), .flxJinglesSender)
'90            End If

        
'
'170
'
          With .flxJinglesSender

               .Redraw = False
'210               If .Rows > 1 And checkLongNumeric(.TextMatrix(1, 3)) > 0 Then
'220                   frm42MetaData.frmEmbedCategorization.lblInfoPanel_Jingles.Visible = True
'230                   If PERM_APP_06_mus_jingles = True Then frm42MetaData.frmEmbedCategorization.btnSelectAllInList_Jingles.Visible = True
'240                   If PERM_APP_06_mus_jingles = True Then frm42MetaData.frmEmbedCategorization.btnDeselect_Jingles.Visible = True
'250               Else
'260                   frm42MetaData.frmEmbedCategorization.lblJingleCount = sysCaptions_common_warning(35)
'270                   frm42MetaData.frmEmbedCategorization.lblInfoPanel_Jingles.Visible = False
'280                   frm42MetaData.frmEmbedCategorization.btnSelectAllInList_Jingles.Visible = False
'290                   frm42MetaData.frmEmbedCategorization.btnDeselect_Jingles.Visible = False
'300                     .Redraw = True
'310                     Exit Sub
'320               End If
'
               For sRow = 1 To .Rows - 1
                   DoEvents
                   .TextMatrix(sRow, 0) = Replace(.TextMatrix(sRow, 0), "chr(39)", "'")
                   .TextMatrix(sRow, 1) = GetShortTime(.TextMatrix(sRow, 2) / 1000)

                   If .TextMatrix(sRow, 14) = 1 Then
                         .TextMatrix(sRow, 13) = sysCaptions_common_expression(10)
                   Else
                         .TextMatrix(sRow, 13) = sysCaptions_common_expression(11)
                   End If
              Next sRow

              .col = 0
              .row = .Rows - 1

               If .Rows > 1 Then
                   frm42MetaData.frmEmbedCategorization.txtJingleSearchInLine.Visible = True
                   .Visible = True
                   frm42MetaData.frmEmbedCategorization.lblJingleCount = GetThisLangText(sysCaptions_common_metadata(259), "" & .Rows - 1) 'sysDisplay_selector_grouping(20) & .Rows - 1 & " " & LCase(sysCaptions_common_browser(22))
               End If
               .Redraw = True
          End With
    End With
    
Exit Sub
ErrorHandler:
    frm42MetaData.frmEmbedCategorization.flxJinglesSender.Redraw = True
    Call ErrorLogWrite("ERR", "Selector DataGetJingles_Categorization: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub




