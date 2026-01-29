Attribute VB_Name = "modSoundBrowser_DataGet"
Option Explicit



' database update

Public lastUpdated_Offset As Long

Public lastUpdated_UAC As Long

Public lastUpdated_Songs As Long
Public lastUpdated_Jingles As Long
Public lastUpdated_CLX As Long
Public lastUpdated_Voices As Long

Public QUERY_FastSearch As String



'***********************************************************************************************
'*** Queries
'***********************************************************************************************

' 0 def_00_Title defSongTitle & " AS Elõadó
' 1 def_00_Title defSongTitle & " AS Dalcím
' 2 def_00_Version defSongVersion & " AS Verzió
' 3 def_00_Title defSongDisplayLength & " AS Mas
' 4 def_00_Title defSongDisplayLength & " AS Hossz
' 5 def_00_Title defSongDisplayLength & " AS Cue
' 6 def_00_Title defSongDisplayLength & " AS Bpm
' 7 def_00_DataID defSongID
' 8 def_00_Perf1ID 'defSongPerfID
' 9 def_00_Perf1ID 'defSongPerfID2
' 10 def_07_StartCue 'defSongStartCue
' 11 def_07_Intro1 'defSongIntro1
' 12 def_07_Intro2 'defSongIntro2
' 13 def_07_Intro3 'defSongIntro3
' 14 def_07_FadeCue 'defSongFadeCue
' 15 def_07_NextCue 'defSongNextCue
' 16 def_07_EndCue 'defSongEndCue
' 17 def_00_MSLength 'def_00_MSLength
' 18 def_03_RecordDate 'defSoundAdded
' 19 def_03_RecordUser 'defSoundAddUser
' 20 def_03_RecordModifyUser 'defSoundUpdUser
' 21 def_07_PrimCat 'defSongCatID
' 22 def_00_Year, defSongYear
' 23 def_00_Language 'defSongLangID
' 24 def_07_NoPlay, defSongCurrent
' 25 def_07_Style 'defSongStyle
' 26 def_07_Tempo 'defSongTempo
' 27 def_07_StartTempo 'defSongStartTempo
' 28 def_07_EndTempo 'defSongEndTempo
' 29 def_07_OpeningMode 'defSongOpening
' 30 def_07_ClosingMode 'defSongClosing
' 31 def_07_Fit 'defSongFit
' 32 def_07_Bpm 'defSongBPM
' 33 def_00_Media 'defSongMedia
' 34 def_00_Publisher 'defSongPublisher
' 35 def_00_Author1 'defSongAuthor1
' 36 def_00_Author2 'defSongAuthor2
' 37 def_00_Author3 'defSongAuthor3
' 38 def_00_Volume 'defSongVolume
' 39 def_07_LoopStart 'defSongLoopStart
' 40 def_07_LoopEnd 'defSongLoopEnd
' 41 def_07_HookStart 'defSongSelStart
' 42 def_07_HookEnd 'defSongSelEnd
' 43 def_07_HighCat 'defSongHighCat
' 44 def_03_RecordDate, defSongCreated
' 45 def_03_RecordModifyDate 'defsongUpdated
' 46 def_00_Title defSongDisplayLength & " AS Lp"
' 47 def_00_Title defSongDisplayLength & " AS Te"
' 48 def_00_Version
' 49 def_01_Description defSongComment1
' 50 def_01_ShortInfo 'defSongShortNotice

' song dataInfo

'    ssDataInfo = ssID & "|" & _
'    ssPerformer & "|" & _
'    ssTitle & "|" & _
'    ssAuthor1 & "|" & _
'    ssAuthor2 & "|" & _
'    ssAuthor3 & "|" & _
'    ssPublisher & "|" & _
'    ssCategory & "|" & _
'    ssStyle & "|" & _
'    ssTempo & "|" & _
'    ssLanguage & "|" & _
'    ssYear & "|" & _
'     0 & "|" & _
'     0 & "|" & _
'     0 & "|" & _
'     ssHighCat & "|" & _
'     0 & "|" & _
'     0 & "|" & _
'     "version: " & ssVersion & "|" & _
'     "shortinfo: " & ssShortNotice & "|" & _
'     ssPerformer3ID & "|" & _
'     ssSongCollab

Public Sub getRadiosToCBO(cbo As ComboBox)
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim thisRadio As String
    
    If (Not radioArray) = True Then Exit Sub
    
    With cbo
        .Clear
        For i = 1 To UBound(radioArray)
            thisRadio = getAvailableElementString(radioArray, i)
            If Len(thisRadio) > 0 Then
                .AddItem thisRadio: .ItemData(.newIndex) = i
            End If
        Next i
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player getRadiosToCBO: " & Err.Number)
End Sub

'Public Function getThisRadio(ID As Long) As String
'On Error GoTo ErrorHandler
'
'    Dim radioShTitle As String
'
'    If (Not radioArray) = True Then Exit Function
'
'    If ID = 0 Then
'        getThisRadio = ""
'        Exit Function
'    End If
'
'    radioShTitle = getAvailableElementString(radioArray(), CLng(ID))
'
'    If Len(radioShTitle) > 0 Then
'        getThisRadio = radioShTitle
'    Else
'        If programIsLoaded = True Then
'            Call ErrorLogWrite("CATCH-ERR", "A rádió adatai nem találhatók: ID=" & ID)
'        Else
'            'Call ErrorLogWrite("ERR", "A rádió adatai nem találhatók: ID=" & ID)
'        End If
'    End If
'
'Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Player getThisRadio: " & Err.Number)
'End Function

'*********************************************************************************************************
'*********************************************************************************************************
'*** IMPORT
'*********************************************************************************************************
'*********************************************************************************************************
Public Sub importAll()
On Error GoTo ErrorHandler


Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player importSongs: " & Err.Description & " " & Erl)
End Sub

'Public Sub importSongs()
'On Error GoTo ErrorHandler
'
'    DoEvents
'
''    ' check dbPlayerDatabase
''    If checkDatabase_Player = False Then
''        Call ErrorLogWrite("CATCH-ERR", "Player importSongs: none database")
''        Exit Sub
''    End If
''
''    dbPlayerDatabase.Execute "DELETE * FROM t42song"
''    dbPlayerDatabase.Execute "Insert INTO t42song Select * FROM [MS Access;Database=" & defSongDatabase & ";Pwd=" & dbpMain & "].t42song"
'
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Player importSongs: " & Err.Description & " " & Erl)
'End Sub
'
'Public Sub importSignals()
'On Error GoTo ErrorHandler
'
'    DoEvents
'
''    ' check dbPlayerDatabase
''    If checkDatabase_Player = False Then
''        Call ErrorLogWrite("CATCH-ERR", "Player importSignals: none database")
''        Exit Sub
''    End If
''
''    dbPlayerDatabase.Execute "DELETE * FROM dt42signal"
''    dbPlayerDatabase.Execute "Insert INTO dt42signal Select * FROM [MS Access;Database=" & defSongDatabase & ";Pwd=" & dbpMain & "].dt42signal"
'
'    lastUpdated_Signals = Format(Now, "yyyy.MM.dd hh.nn.ss")
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Player importSignals: " & Err.Description & " " & Erl)
'End Sub
'
'Public Sub importSignalGroups()
'On Error GoTo ErrorHandler
'
'    DoEvents
'
'    ' check dbPlayerDatabase
''    If checkDatabase_Player = False Then
''        Call ErrorLogWrite("CATCH-ERR", "Player importSignalGroups: none database")
''        Exit Sub
''    End If
''
''    dbPlayerDatabase.Execute "DELETE * FROM strSignalGroup"
''    dbPlayerDatabase.Execute "Insert INTO strSignalGroup Select * FROM [MS Access;Database=" & defStructureDatabase & ";Pwd=" & dbpStructures & "].strSignalGroup"
'
'    lastUpdated_SignalGroups = Format(Now, "yyyy.MM.dd hh.nn.ss")
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Player importSignalGroups: " & Err.Description & " " & Erl)
'End Sub
'
'Public Sub importSignalCompositions()
'On Error GoTo ErrorHandler
'
'    DoEvents
'
''    ' check dbPlayerDatabase
''    If checkDatabase_Player = False Then
''        Call ErrorLogWrite("CATCH-ERR", "Player importSignalCompositions: none database")
''        Exit Sub
''    End If
''
''    dbPlayerDatabase.Execute "DELETE * FROM strSignalComp"
''    dbPlayerDatabase.Execute "Insert INTO strSignalComp Select * FROM [MS Access;Database=" & defSongDatabase & ";Pwd=" & dbpMain & "].strSignalComp"
'
'    lastUpdated_SignalCompositions = Format(Now, "yyyy.MM.dd hh.nn.ss")
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Player importSignalCompositions: " & Err.Description & " " & Erl)
'End Sub
'
'Public Sub importCLXGroups()
'On Error GoTo ErrorHandler
'
'    DoEvents
'
''    ' check dbPlayerDatabase
''    If checkDatabase_Player = False Then
''        Call ErrorLogWrite("CATCH-ERR", "Player importCLXGroups: none database")
''        Exit Sub
''    End If
''
''    dbPlayerDatabase.Execute "DELETE * FROM strCLXGroup"
''    dbPlayerDatabase.Execute "Insert INTO strCLXGroup Select * FROM [MS Access;Database=" & defStructureDatabase & ";Pwd=" & dbpStructures & "].strCLXGroup"
'
'    lastUpdated_CLXGroups = Format(Now, "yyyy.MM.dd hh.nn.ss")
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Player importCLXGroups: " & Err.Description & " " & Erl)
'End Sub
'
'Public Sub importCLXCompositions()
'On Error GoTo ErrorHandler
'
'    DoEvents
'
''    ' check dbPlayerDatabase
''    If checkDatabase_Player = False Then
''        Call ErrorLogWrite("CATCH-ERR", "Player importCLXCompositions: none database")
''        Exit Sub
''    End If
''
''    dbPlayerDatabase.Execute "DELETE * FROM strCLXComp"
''    dbPlayerDatabase.Execute "Insert INTO strCLXComp Select * FROM [MS Access;Database=" & defStructureDatabase & ";Pwd=" & dbpStructures & "].strCLXComp"
'
'    lastUpdated_CLXCompositions = Format(Now, "yyyy.MM.dd hh.nn.ss")
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Player importCLXCompositions: " & Err.Description & " " & Erl)
'End Sub
'
'Public Sub importVoiceGroups()
'On Error GoTo ErrorHandler
'
'    DoEvents
'
''    ' check dbPlayerDatabase
''    If checkDatabase_Player = False Then
''        Call ErrorLogWrite("CATCH-ERR", "Player importVoiceGroups: none database")
''        Exit Sub
''    End If
''
''    dbPlayerDatabase.Execute "DELETE * FROM strVoiceGroup"
''    dbPlayerDatabase.Execute "Insert INTO strVoiceGroup Select * FROM [MS Access;Database=" & defStructureDatabase & ";Pwd=" & dbpStructures & "].strVoiceGroup"
'
'    lastUpdated_VoiceGroups = Format(Now, "yyyy.MM.dd hh.nn.ss")
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Player importVoiceGroups: " & Err.Description & " " & Erl)
'End Sub
'
'Public Sub importJingles()
'On Error GoTo ErrorHandler
'
'    DoEvents
'
''    ' check dbPlayerDatabase
''    If checkDatabase_Player = False Then
''        Call ErrorLogWrite("CATCH-ERR", "Player importJingles: none database")
''        Exit Sub
''    End If
''
''    dbPlayerDatabase.Execute "DELETE * FROM strJinglePalette"
''    dbPlayerDatabase.Execute "Insert INTO strJinglePalette Select * FROM [MS Access;Database=" & defStructureDatabase & ";Pwd=" & dbpStructures & "].strJinglePalette"
'
'    lastUpdated_Jingles = Format(Now, "yyyy.MM.dd hh.nn.ss")
'
'Exit Sub
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "Player importJingles: " & Err.Description & " " & Erl)
'End Sub
'





Public Sub setTableArray_Performers()
On Error GoTo ErrorHandler
    
    DoEvents
    Erase performersArray
    performersArray = getAngleArray_Main("perf table", defTblMetaDataPerformer, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player setTableArray_Performers: " & Err.Number & " " & Erl)
End Sub

Public Sub setTableArray_Style()
On Error GoTo ErrorHandler
    
    DoEvents
    Erase styleArray
    styleArray = getAngleArray_Main("style table", defTblMetaDataSongStyle, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player setTableArrays_Style: " & Err.Number & " " & Erl)
End Sub

Public Sub setTableArray_Category()
On Error GoTo ErrorHandler
    
    DoEvents
    Erase songCategoryArray
    Erase catShortTitleArray
    Erase catColorArray
    songCategoryArray = getAngleArray_Main("cat table", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
    catShortTitleArray = getAngleArray_Main("cat shorts", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defSongCategoryShortTitle)
    catColorArray = getAngleArray_Main_Long("cat color", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defSongCategoryColor)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player setTableArrays_Category: " & Err.Number & " " & Erl)
End Sub

Public Sub setTableArray_Language()
On Error GoTo ErrorHandler
    
    DoEvents
    Erase langArray
    langArray = getAngleArray_Main("lang table", defTblMetaDataLanguage, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player setTableArrays_Language: " & Err.Number & " " & Erl)
End Sub

Public Sub setTableArray_Tempo()
On Error GoTo ErrorHandler
    
    DoEvents
    Erase tempoArray
    tempoArray = getAngleArray_Main("tempo table", defTblMetaDataSongTempo, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player setTableArrays_Tempo: " & Err.Number & " " & Erl)
End Sub

Public Sub setArray_sYear()
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim rs As ADODB.Recordset
    
    ' check  frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Erase yearArray()
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT DISTINCT(" & def_00_Year & ") FROM " & defTblSong & " order by " & def_00_Year & " DESC", frm42NETDatabase.conSQLSongs, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then rs.MoveFirst
    
    Do While Not rs.EOF
        If rs(0) > 0 Then
            ReDim Preserve yearArray(i)
            yearArray(i) = rs(0)
            i = i + 1
        End If
        rs.MoveNext
    Loop
    
    rs.close
    Set rs = Nothing
     
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player setArray_sYear: " & Err.Description & " " & Erl)
    Set rs = Nothing
    CloseConnection "songs", False
End Sub

Public Sub setArray_BPM()
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim b As Integer
    
    Erase bpmArray()
    
    For b = 250 To 40 Step -10
        ReDim Preserve bpmArray(i)
        bpmArray(i) = Format(b - 10, "000") & "-" & Format(b, "000")
        i = i + 1
    Next b
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player setArray_BPM: " & Err.Description & " " & Erl)
End Sub

Public Sub setTableArray_Publisher()
On Error GoTo ErrorHandler
    
    DoEvents
    Erase publArray
    publArray = getAngleArray_Main("publisher table", defTblMetaDataPublisher, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player setTableArrays_Publisher: " & Err.Number & " " & Erl)
End Sub

Public Sub setTableArray_Author()
On Error GoTo ErrorHandler
    
    DoEvents
    Erase authorArray
    authorArray = getAngleArray_Main("author table", defTblMetaDataAuthor, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title)
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player setTableArrays_Author: " & Err.Number & " " & Erl)
End Sub

Public Function getThisCollab(collabCommand As String, Index As Long) As String
On Error GoTo ErrorHandler
    
    Dim collabCommandArray() As String
    Dim resultString As String
    
    If Len(Trim(collabCommand)) = 0 Then Exit Function
    
    collabCommandArray = Split(collabCommand, "~")
    
    resultString = getAvailableElementString(collabCommandArray, Index)
    If Len(resultString) = 0 Then resultString = "/"
    
    getThisCollab = resultString
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player getThisCollab: " & Err.Number & " " & Erl)
End Function

Public Function getThisPerformer(ID As Long) As String
On Error GoTo ErrorHandler

     getThisPerformer = getAvailableElementString(performersArray(), ID)
     
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player getThisPerformer: " & Err.Number & " " & Erl)
End Function

Public Function getThisAuthor(ID As Long) As String
On Error GoTo ErrorHandler

     getThisAuthor = getAvailableElementString(authorArray(), ID)
     
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player getThisAuthor: " & Err.Number & " " & Erl)
End Function

Public Function getThisPublisher(ID As Long) As String
On Error GoTo ErrorHandler

    getThisPublisher = getAvailableElementString(publArray(), ID)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player getThisPublisher: " & Err.Number & " " & Erl)
End Function

Public Function getThisCategory(ID As Integer) As String
On Error GoTo ErrorHandler

    getThisCategory = getAvailableElementString(songCategoryArray(), CLng(ID))
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player getThisCategory: " & Err.Number & " " & Erl)
End Function

Public Function getThisStyle(ID As Integer) As String
On Error GoTo ErrorHandler

    getThisStyle = getAvailableElementString(styleArray(), CLng(ID))
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player getThisStyle: " & Err.Number & " " & Erl)
End Function

Public Function getThisTempo(ID As Integer) As String
On Error GoTo ErrorHandler

    getThisTempo = getAvailableElementString(tempoArray(), CLng(ID))
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player getThisTempo: " & Err.Number & " " & Erl)
End Function

Public Function getThisLanguage(ID As Integer) As String
On Error GoTo ErrorHandler

    getThisLanguage = getAvailableElementString(langArray(), CLng(ID))
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Player getThisLanguage: " & Err.Number & " " & Erl)
End Function

'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
'*** DATA GET SONGS
'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
' mode1: one station
' mode2: more stations normal user
' mode3: more stations admin user

Public Sub GetSongCategory()
On Error GoTo ErrorHandler
    
    'getNrOfRadios = 1
    
    If getNrOfRadios = 1 Then
        GetSongCategory_NormalUser
    Else
        GetSongCategory_AdminUser
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetSongCategory: " & Err.Description)
End Sub

Private Sub GetSongCategory_NormalUser()
On Error GoTo ErrorHandler
    
    ' group
    Dim i As Long
    Dim thisMainCategoryTitle As String
    
    ' grid
    Dim where As Integer
    
    Dim firstNormalRow As Integer
    
    Dim uboundValueCategory As Long
    
    where = 1
    
    If (Not songCategoryArray) = True Then
        uboundValueCategory = 0
    Else
        uboundValueCategory = UBound(songCategoryArray)
    End If
    
    With frm42SoundBrowser.flxSongCategory
        .Redraw = False
        
        For i = 0 To uboundValueCategory 'UBound(songCategoryArray)
            thisMainCategoryTitle = getAvailableElementString(songCategoryArray, i)
            If i = 0 Then thisMainCategoryTitle = sysCaptions_common_browser(31) '"Minden dal"
            
            If Len(thisMainCategoryTitle) > 0 Then
                If i = 0 Or (getAvailableElementBoolean(radioArray_VIS, songCategoryRadioIDArray(i)) = True And songCategoryArray_CAT_VIS(i) = True And songCategoryDeletedArray(i) = 0) Then
                    .AddItem "", where
                    .TextMatrix(where, 0) = thisMainCategoryTitle
                    .TextMatrix(where, 1) = i
                    .TextMatrix(where, 2) = 0 ' order, not used yet
                    .TextMatrix(where, 3) = getAvailableElementLong(songCategoryRadioIDArray, i)
                    .TextMatrix(where, 4) = "G"
                    where = where + 1
                    If i = 0 Then firstNormalRow = where
                End If
            End If
        Next i
        
        If .Rows - 1 > firstNormalRow Then
            .Col = 0
            .Row = firstNormalRow
            .RowSel = .Rows - 1
            .Sort = flexSortStringAscending
        End If
        
        If songCategoryArray_CAT_VIS(0) = True Then
            .AddItem "", where
            .TextMatrix(where, 0) = sysCaptions_common_browser(35) '"Nem kategorizált"
            .TextMatrix(where, 1) = -1
            .TextMatrix(where, 2) = 0 ' order, not used yet
            .TextMatrix(where, 3) = -1
            .TextMatrix(where, 4) = "G"
            where = where + 1
        End If
        
        .Redraw = True
        highlightThisPlainFlexRowMarkDifferentRadio frm42SoundBrowser.flxSongCategory, 1, 4, 1, 0, True
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetSongCategory_NormalUser: " & Err.Description)
End Sub

Private Sub GetSongCategory_AdminUser()
On Error GoTo ErrorHandler
     
    ' radio
    Dim R As Long
    Dim thisRadioTitle As String
    
    ' group
    Dim i As Long
    Dim thisMainCategoryTitle As String
    
    ' grid
    Dim where As Integer
    
    Dim firstNormalRow As Integer
    Dim lastNormalRow As Integer
    
    Dim uboundValueCategory As Long
         
    where = 1
    
    If (Not songCategoryArray) = True Then
        uboundValueCategory = 0
    Else
        uboundValueCategory = UBound(songCategoryArray)
    End If
       
    With frm42SoundBrowser.flxSongCategory
        .Redraw = False
        For R = 0 To UBound(radioArray)
            thisRadioTitle = getAvailableElementString(radioTitleArray, CLng(R))
            If R = 0 Then thisRadioTitle = sysCaptions_common_browser(30) '"Minden rádióban"
            
            If Len(thisRadioTitle) > 0 Then
                
                If getAvailableElementBoolean(radioArray_VIS, R) = True Then
                    .AddItem "", where
                    .Row = where
                    .Col = 0
                    .CellAlignment = flexAlignLeftCenter
                    .TextMatrix(where, 0) = thisRadioTitle
                    .TextMatrix(where, 1) = 0
                    .TextMatrix(where, 2) = 0
                    .TextMatrix(where, 3) = R
                    .TextMatrix(where, 4) = "R"
                    where = where + 1
                
                 
                    For i = 0 To uboundValueCategory 'UBound(songCategoryArray)
                        thisMainCategoryTitle = getAvailableElementString(songCategoryArray, i)
                        If i = 0 Then thisMainCategoryTitle = sysCaptions_common_browser(31) '"Minden dal"
                        
                        If Len(thisMainCategoryTitle) > 0 Then
                            If i = 0 Or (getAvailableElementBoolean(radioArray_VIS, R) = True And getAvailableElementLong(songCategoryRadioIDArray, i) = R) Then
                                If i = 0 Or (songCategoryArray_CAT_VIS(i) = True And songCategoryDeletedArray(i) = 0) Then
                                    .AddItem "", where
                                    .TextMatrix(where, 0) = thisMainCategoryTitle
                                    .TextMatrix(where, 1) = i
                                    .TextMatrix(where, 2) = 0 ' order, not used yet
                                    .TextMatrix(where, 3) = R
                                    .TextMatrix(where, 4) = "G"
                                    where = where + 1
                                    If i = 0 Then firstNormalRow = where
                                End If
                            End If
                        End If
                    Next i
                End If
                
                lastNormalRow = where - 1
                
                If lastNormalRow > firstNormalRow Then
                    .Col = 0    ' secret: .Col must placed first, otwerwise, all non fixed rows will be sorted
                    .Row = firstNormalRow
                    .RowSel = where - 1
                    .Sort = flexSortStringAscending
                End If
            End If
        Next R
        
        If songCategoryArray_CAT_VIS(0) = True Then
            .AddItem "", where
            .TextMatrix(where, 0) = sysCaptions_common_browser(35) '"Nem kategorizált"
            .TextMatrix(where, 1) = -1
            .TextMatrix(where, 2) = 0 ' order, not used yet
            .TextMatrix(where, 3) = -1
            .TextMatrix(where, 4) = "G"
            where = where + 1
        End If
        
        .Redraw = True
        highlightThisPlainFlexRowMarkDifferentRadio frm42SoundBrowser.flxSongCategory, 1, 4, 1, 0, True
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetSongCategory_AdminUser: " & Err.Description)
    frm42SoundBrowser.flxSongCategory.Redraw = True
End Sub

Public Sub GetSongOtherCategory(ByVal grid As MSFlexGrid, selArray() As String)
On Error GoTo ErrorHandler
    
    ' group
    Dim i As Long
    Dim thisMainCategoryTitle As String
    
    ' grid
    Dim where As Integer
    
    Dim tmpArray() As String
    
    tmpArray = selArray
    
    If (Not tmpArray) = True Then Exit Sub
         
    where = 1
       
    With grid
        .Redraw = False
        For i = LBound(tmpArray) To UBound(tmpArray)
            thisMainCategoryTitle = getAvailableElementString(tmpArray, i)
            If Len(thisMainCategoryTitle) > 0 Then
                .AddItem "", where
                .Row = where
                .Col = 0
                .CellAlignment = flexAlignLeftCenter
                .TextMatrix(where, 0) = "     " & thisMainCategoryTitle
                .TextMatrix(where, 1) = i
                .TextMatrix(where, 2) = 0 ' order, not used yet
                .TextMatrix(where, 3) = ""
                .TextMatrix(where, 4) = ""
                where = where + 1
            End If
        Next i
        
        highlightThisPlainFlexRowMarkDifferentRadio grid, 1, 4, 1, 0, False
        .Redraw = True
    End With
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetSongOtherCategory: " & Err.Description)
    grid.Redraw = True
End Sub

Private Function QUERY_CreateFilter_Common(ByVal ssIndex As Integer, callerIS As String) As String
On Error GoTo ErrorHandler
    
    Dim query As String
    Dim displayFilter As String
    
    Dim G As Long
    
    Dim inQuery As String
    
    Dim displayNonCategorizedSoundsTitle As String
    Dim displayAllSoundsTitle As String
    Dim displayCategoryTitle As String
    
    Dim mainCategoryField As String
    
    Dim todayStartUnix As Long
    Dim todayEndUnix As Long
              
    todayStartUnix = NormalToUnix(Format(Date, "yyyy.MM.dd") & " 00:00:00", "QUERY_CreateFilter_Common")
    todayEndUnix = NormalToUnix(Format(Date, "yyyy.MM.dd") & " 23:59:59", "QUERY_CreateFilter_Common")

    
    ' lets' display caller data
    'Debug.Print "radio: " & metaDataActualRadioOwner(ssIndex) ' = thisRadio
    'Debug.Print "category: " & metaDataActualCategory(ssIndex) '= thisCategory
    
    'Debug.Print callerIS & " index: " & ssIndex
    
    Select Case ssIndex
        Case 0
            displayNonCategorizedSoundsTitle = sysCaptions_common_browser(36) '"Nem kategorizált dalok"
            displayAllSoundsTitle = sysCaptions_common_browser(31) '"Minden dal"
            displayCategoryTitle = getAvailableElementString(songCategoryArray, metaDataActualCategory(ssIndex))
            mainCategoryField = def_07_PrimCat
        Case 2
            displayNonCategorizedSoundsTitle = sysCaptions_common_browser(37) '"Nem kategorizált szignálok"
            displayAllSoundsTitle = sysCaptions_common_browser(32) '"Minden szignál"
            displayCategoryTitle = getAvailableElementString(jingleGroupArray, metaDataActualCategory(ssIndex))
            mainCategoryField = def_00_JingleGroup
        Case 3
            displayNonCategorizedSoundsTitle = sysCaptions_common_browser(38) '"Nem kategorizált clx-k"
            displayAllSoundsTitle = sysCaptions_common_browser(33) 'Minden clx"
            displayCategoryTitle = getAvailableElementString(clxGroupArray, metaDataActualCategory(ssIndex))
            mainCategoryField = defCLXCompGroupID
        Case 4
            displayNonCategorizedSoundsTitle = sysCaptions_common_browser(39) '"Nem kategorizált voicek"
            displayAllSoundsTitle = sysCaptions_common_browser(34) '"Minden voice"
            displayCategoryTitle = getAvailableElementString(voiceGroupArray, metaDataActualCategory(ssIndex))
            mainCategoryField = def_00_VoiceGroup
    End Select
    
    With frm42SoundBrowser
        Select Case callerIS
            Case "SEARCHFORM"
                ' reszletes kereses
                displayFilter = "Részletes keresés"
                inQuery = QUERY_IN_NonCategorized(ssIndex) & QUERY_IN_AllEnabledAndNotDeleted(ssIndex) ' & metaDatSearchQuery(ssIndex)
                  
                
                
            Case "FASTSEARCH", "START"
                ' gyorskereso
                inQuery = QUERY_IN_NonCategorized(ssIndex) & QUERY_IN_AllEnabledAndNotDeleted(ssIndex)
                
                If callerIS = "START" Then
                    displayFilter = sysCaptions_surfer_expression(15) ' "Összesen"
                Else
                    displayFilter = ""
                End If
                
            Case Else
                '
                Select Case metaDataActualCategory(ssIndex)
                    Case -1
                        ' nem kategorizalt
                        displayFilter = displayNonCategorizedSoundsTitle
                        
                        inQuery = QUERY_IN_NonCategorized(ssIndex)
                    
                    Case 0
                        ' minden dal a radioban
                        If metaDataActualRadioOwner(0) > 0 Then
                            displayFilter = getAvailableElementString(radioTitleArray, metaDataActualRadioOwner(ssIndex)) & "/" & displayAllSoundsTitle
                        Else
                            displayFilter = sysCaptions_common_browser(30) & "/" & displayAllSoundsTitle '"Minden rádióban/" & displayAllSoundsTitle
                        End If
                        inQuery = QUERY_IN_EnabledInRadio(ssIndex, metaDataActualRadioOwner(ssIndex)) & QUERY_IN_NonCategorized(ssIndex)
                        
                    Case Else
                        ' kivalasztott kategoria
                        If metaDataActualRadioOwner(ssIndex) > 0 Then
                            displayFilter = getAvailableElementString(radioTitleArray, metaDataActualRadioOwner(ssIndex)) & "/" & displayCategoryTitle
                        Else
                            displayFilter = sysCaptions_common_browser(30) & "/" & displayCategoryTitle
                        End If
                        
                        Select Case ssIndex
                            Case 0
                                If songCategoryArray_ITEM_VIS(metaDataActualCategory(ssIndex)) = True Then
                                    inQuery = "" & metaDataActualCategory(ssIndex)
                                End If
                            
                            Case 2
                                If jingleGroupArray_ITEM_VIS(metaDataActualCategory(ssIndex)) = True Then
                                    inQuery = "" & metaDataActualCategory(ssIndex)
                                End If
                                
                            Case 3
                                If clxGroupArray_ITEM_VIS(metaDataActualCategory(ssIndex)) = True Then
                                    inQuery = "" & metaDataActualCategory(ssIndex)
                                End If
                                
                            Case 4
                                If voiceGroupArray_ITEM_VIS(metaDataActualCategory(ssIndex)) = True Then
                                    inQuery = "" & metaDataActualCategory(ssIndex)
                                End If
                        End Select
                End Select
        End Select
          
        inQuery = Trim$(inQuery)
        If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
        If Len(inQuery) > 0 Then
            query = " AND " & mainCategoryField & " IN (" & inQuery & ")"
        Else
            query = query & " AND " & mainCategoryField & " = 999999" ' impossible value
        End If
        
        'AdminWrite query
        
        If ssIndex = 4 Then
            If defOnlyTodays_Voice = 1 Then query = query & " AND " & def_03_RecordModifyDate & " >= " & todayStartUnix & " And " & def_03_RecordModifyDate & " <= " & todayEndUnix
            If defOnlyLast1000_Voice = 1 Then query = query & " ORDER BY " & def_03_RecordModifyDate & " DESC"
        End If
         
        .lblSelectedSoundBrowserInfo(ssIndex).Caption = Trim$(displayFilter)
        
        If callerIS = "SEARCHFORM" Then query = query & metaDatSearchQuery(ssIndex)
        
        QUERY_CreateFilter_Common = query
        
    End With
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "QUERY_CreateFilter_Common: " & Err.Number)
End Function

'Private Function XXXXXQUERY_CreateFromFilter_Songs(maybeAll As String) As String
'On Error GoTo ErrorHandler
'
'    Dim query As String
'    Dim thisID As Long
'
'    Dim displayFilter As String
'
'    ' radio
'    If nrOfRadiosPublic > 1 And PERM_APP_12_mam_08_D = True Then
'        If metaDataActualRadioOwner(0) > 0 Then
'            displayFilter = displayFilter & getAvailableElementString(radioTitleArray, metaDataActualRadioOwner(0)) & "/"
'        Else
'            displayFilter = displayFilter & "Minden rádióban" & "/"
'        End If
'    End If
'
'    With frm42SoundBrowser
'        ' category
'        If .btnSongFilter(0).Clicked = True And maybeAll <> "ALL" Then
'            thisID = checkLongNumeric(.btnSongFilter(0).Tag)
'            If thisID > 0 Then
'                query = query & " AND " & def_07_PrimCat & " = " & thisID
'                displayFilter = displayFilter & sysCaptions_common_browser(7) & ": " & getAvailableElementString(songCategoryArray, thisID)
'            Else
'                If nrOfRadiosPublic > 1 And PERM_APP_12_mam_08_D = True Then query = QUERY_CategoryInRadio_Songs(metaDataActualRadioOwner(0), maybeAll)
'                displayFilter = displayFilter & " " & sysCaptions_common_browser(7) & ": Minden dal"
'            End If
'        Else
'            If nrOfRadiosPublic > 1 And PERM_APP_12_mam_08_D = True Then query = QUERY_CategoryInRadio_Songs(metaDataActualRadioOwner(0), maybeAll)
'            displayFilter = displayFilter & "Minden dal" & "/"
'        End If
'
'        If Len(QUERY_songCategory_ITEM_VIS) > 0 Then query = query & " AND " & def_07_PrimCat & " NOT IN (" & QUERY_songCategory_ITEM_VIS & ")"
'
'        ' style
'        If .btnSongFilter(1).Clicked = True And maybeAll <> "ALL" Then
'            thisID = checkLongNumeric(.btnSongFilter(1).Tag)
'            query = query & " AND " & def_07_Style & " = " & thisID
'            displayFilter = displayFilter & " " & sysCaptions_common_browser(8)  & ": " & getAvailableElementString(styleArray, thisID)
'        End If
'
'        ' language
'        If .btnSongFilter(2).Clicked = True And maybeAll <> "ALL" Then
'            thisID = checkLongNumeric(.btnSongFilter(2).Tag)
'            query = query & " AND " & def_00_Language & " = " & thisID
'            displayFilter = displayFilter & " " & sysCaptions_common_browser(10) & ": " & getAvailableElementString(langArray, thisID)
'        End If
'
'        ' tempo
'        If .btnSongFilter(3).Clicked = True And maybeAll <> "ALL" Then
'            thisID = checkLongNumeric(.btnSongFilter(3).Tag)
'            query = query & " AND " & def_07_Tempo & " = " & thisID
'            displayFilter = displayFilter & " " & sysCaptions_common_browser(9) & ": " & getAvailableElementString(tempoArray, thisID)
'        End If
'
'        ' bpm
'        If .btnSongFilter(4).Clicked = True And maybeAll <> "ALL" Then
'            thisID = checkLongNumeric(.btnSongFilter(4).Tag)
'            query = query & " AND " & def_07_Bpm & " BETWEEN " & CInt(Left$(bpmArray(thisID), 3)) & " AND " & CInt(Right$(bpmArray(thisID), 3))
'            displayFilter = displayFilter & " " & sysCaptions_common_browser(12) & ": " & getAvailableElementString(bpmArray, thisID)
'        End If
'
'        ' year
'        If .btnSongFilter(5).Clicked = True And maybeAll <> "ALL" Then
'            thisID = checkLongNumeric(.btnSongFilter(5).Tag)
'            query = query & " AND " & def_00_Year & " = " & thisID
'            displayFilter = displayFilter & " " & sysCaptions_common_browser(11) & ": " & thisID
'        End If
'
'        ' fit
'        If PERM_APP_04_sur_browser_admin = True And maybeAll <> "ALL" Then
'            If .btnSongFilter(6).Clicked = True Then
'                thisID = checkLongNumeric(.btnSongFilter(6).Tag)
'                query = query & " AND " & def_07_Fit & " = " & thisID
'                displayFilter = displayFilter & " " & sysCaptions_common_browser(13) & ": " & thisID
'            End If
'        End If
'
'        ' acts
'        If PERM_APP_04_sur_browser_admin = True And maybeAll <> "ALL" Then
'            If .btnSongFilter(7).Clicked = True Then
'                thisID = checkLongNumeric(.btnSongFilter(7).Tag)
'                query = query & " AND " & def_07_NoPlay & " = " & thisID
'                displayFilter = displayFilter & " " & sysDisplay_surfer_soundsource_grid_caption_songcats(9) & ": " & getYesNoValueInverse(thisID)
'            End If
'        End If
'
'        ' not in list
'        If PERM_APP_04_sur_browser_admin = False And maybeAll <> "ALL" Then
'            query = query & " AND " & def_07_NotInList & " = 0"
'        Else
'            If .btnSongFilter(8).Clicked = True Then
'                thisID = checkLongNumeric(.btnSongFilter(8).Tag)
'                query = query & " AND " & def_07_NotInList & " = " & thisID
'                displayFilter = displayFilter & " " & sysCaptions_common_browser(14) & ": " & getYesNoValueInverse(thisID)
'            End If
'        End If
'
'        If maybeAll <> "ALL" Then
'            .lblSelectedSoundBrowserInfo(0).Caption = " " & Trim$(displayFilter)
'        Else
'            .lblSelectedSoundBrowserInfo(0).Caption = " Összes dal"
'        End If
'
'    End With
'
'
'    QUERY_CreateFromFilter_Songs = query
'
'Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "QUERY_CreateFromFilter_Songs " & Err.Number)
'End Function

Public Function songFlxQuery_Player()
On Error GoTo ErrorHandler
    
    Dim query As String
    
        query = "SELECT " & def_00_Title & " AS " & sysCaptions_common_browser(1) _
                          & ", " & def_00_Title & " AS " & sysCaptions_common_browser(2) _
                          & ", " & def_00_Version & " AS " & sysCaptions_common_browser(3) _
                          & ", " & def_01_ShortInfo & " AS " & sysCaptions_common_browser(4) _
                          & ", " & def_00_Title & " AS " & sysCaptions_common_browser(5) _
                          & ", " & def_00_Title & " AS Intro" _
                          & ", " & def_00_Title & " AS Bpm" _
                          & ", " & def_00_DataID _
                          & ", " & def_00_Perf1ID & ", " & def_00_Perf2ID _
                          & ", " & def_07_StartCue & ", " & def_07_Intro1 & ", " & def_07_Intro2 & ", " & def_00_ID _
                          & ", " & def_07_FadeCue & ", " & def_07_NextCue & ", " & def_07_EndCue & ", " & def_00_MSLength _
                          & ", " & def_03_RecordDate & ", " & def_03_RecordUser & ", " & def_03_RecordModifyUser _
                          & ", " & def_07_PrimCat & ", " & def_00_Year & ", " & def_00_Language & ", " & def_07_NoPlay & ", " & def_07_Style _
                          & ", " & def_07_Tempo & ", " & def_07_StartTempo & ", " & def_07_EndTempo & ", " & def_07_OpeningMode & ", " & def_07_ClosingMode & ", " & def_07_Fit & ", " & def_07_Bpm _
                          & ", " & def_00_Media & ", " & def_00_Publisher & ", " & def_00_Author1 & ", " & def_00_Author2 & ", " & def_00_Author3 & ", " & def_00_Volume _
                          & ", " & def_07_LoopStart & ", " & def_07_LoopEnd & ", " & def_07_HookStart & ", " & def_07_HookEnd _
                          & ", " & def_07_HighCat & ", " & def_03_RecordDate & " as rd, " & def_03_RecordModifyDate & ", " & def_00_Title & " AS Lp" & ", " & def_00_Title & " AS Te" _
                          & ", " & def_00_Version & " as fksearch, " & def_01_Description & ", " & def_01_ShortInfo _
                          & ", " & def_07_PowerIntroID & ", " & def_07_PowerIntroPos & ", " & def_07_PowerIntroDuck & ", " & def_07_PowerIntroTitle _
                          & ", " & def_00_Perf3ID & ", " & def_00_CollabMode & ", " & def_00_Version & " as fkselected" _
                          & ", " & def_00_FirstDay & ", " & def_00_LastDay & ", " & def_00_DayOfDeletion & ", " & def_00_Format _
                          & ", " & def_00_TitleTranslated & ", " & def_00_TitleAlt & ", " & def_00_TitleItem & ", " & def_00_Title & " AS fkAuthor" _
                          & ", " & def_00_ExtID _
                          & ", " & def_00_DataID & " FROM " & defTblSong _
                          & " WHERE " & def_00_DataID & " > 0" '_
                          
                          
      
                          
    '47 teaser
    '48 search
    '57 selected
    '58 firstday
    '59 lastday
    '60 deleteday
    '61 sound format
    
    '62 translated title
    '63 alternative title
    '64 item title
    
    songFlxQuery_Player = query
    
    'AdminWrite "" & query
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "songFlxQuery_Player " & Err.Number)
End Function


Public Sub DataGetSong(ByVal callerIS As String)
On Error GoTo ErrorHandler
   
   Dim query As String
   
   Dim lngStartTime As Long
   Dim performerDisplay As String
   Dim performer1 As String
   Dim performer2 As String
   Dim performer3 As String
   Dim collab1 As String
   Dim collab2 As String
   Dim author1ID As Long
   Dim author2ID As Long
   Dim author3ID As Long
   Dim authorDisplay As String
   
   Dim displayLength As Long
   
   Dim lRow As Long
   Dim selLoop As Long
   Dim selTeaser As Long
   
   Dim todayDay As String
   Dim totalCount As Long
   
   
   todayDay = Format(Date, "yyyy.mm.dd.")
   
   isUpdating = True
   
   ' always clear selection
    selectBrowserItemFrom(0) = 0
    selectBrowserItemTo(0) = 0
    
   unHighlightAllBrowserItems
   
   recordFlexInit
   
   With frm42SoundBrowser
        
        .flxRecords.Redraw = False
        DoEvents
'        Select Case records
'            Case "ALL"
'                 If setFlexRecordset_Player("songs all", songFlxQuery_Player, .flxRecords) = 0 Then Exit Sub
'            ' if category selected
'            Case "Category"
'                If setFlexRecordset_Player("songs by cat", songFlxQuerySelCategory_Player(def_07_PrimCat, ID), .flxRecords) = 0 Then Exit Sub
'            Case "Style"
'                If setFlexRecordset_Player("songs by style", songFlxQuerySelCategory_Player(def_07_Style, ID), .flxRecords) = 0 Then Exit Sub
'            Case "Tempo"
'                If setFlexRecordset_Player("songs by tempo", songFlxQuerySelCategory_Player(def_07_Tempo, ID), .flxRecords) = 0 Then Exit Sub
'            Case "Language"
'                If setFlexRecordset_Player("songs by language", songFlxQuerySelCategory_Player(def_00_Language, ID), .flxRecords) = 0 Then Exit Sub
'            Case "sYear"
'                If setFlexRecordset_Player("songs by year", songFlxQuerySelCategory_Player(def_00_Year, ID), .flxRecords) = 0 Then Exit Sub
'            Case "BPM"
'                Dim bpmQuery As String
'                Dim bpmFrom As Integer
'                Dim bpmTo As Integer
'                bpmFrom = CInt(Left$(bpmArray(ID), 3))
'                bpmTo = CInt(Right$(bpmArray(ID), 3))
'                bpmQuery = " AND " & def_07_NotInList & " = 0 AND " & def_07_Bpm & " BETWEEN " & bpmFrom & " AND " & bpmTo
'                If setFlexRecordset_Player("songs by bpm", songFlxQuerySelCondition_Player(bpmQuery), .flxRecords) = 0 Then Exit Sub
'
'            Case "SEARCHFORM"
'                If setFlexRecordset_Player("searchform", songFlxQuerySelCondition_Player(metaDatSearchQuery(0)), .flxRecords) = 0 Then Exit Sub
'            Case Else
'                .flxRecords.Redraw = True
'                Exit Sub
'        End Select
       
        query = songFlxQuery_Player & QUERY_CreateFilter_Common(0, callerIS)
        If callerIS = "FASTSEARCH" Then
'            If metaDataActualCategory(0) > 0 Then
'                query = query & " AND " & def_07_PrimCat & " = " & metaDataActualCategory(0)
'            End If
            'query = query & " AND (md_00_Title LIKE '%song%')"
        End If
        
        'AdminWrite "DataGetSong start"
        
        If setFlexRecordset_Player("DataGetSong: " & callerIS, query, .flxRecords) = 0 Then
            .lblSelectedSoundBrowserInfo(0).Caption = .lblSelectedSoundBrowserInfo(0).Caption & _
                                                  "  " & "(" & sysCaptions_surfer_expression(17) & ")" 'nincs találat
            isUpdating = False
            lngFillBrowserID = lngFillBrowserID + 1
            fillSoundBrowser lngFillBrowserID
            Exit Sub
        End If
        
        'AdminWrite "callerIs: " & callerIS & " " & query
             
        With .flxRecords
            .Redraw = False
            For lRow = 1 To .Rows - 1
                DoEvents
               
                .TextMatrix(lRow, 1) = Replace(.TextMatrix(lRow, 1), "chr(39)", "'")
                .TextMatrix(lRow, 2) = Replace(.TextMatrix(lRow, 2), "chr(39)", "'") 'songVersion
                .TextMatrix(lRow, 3) = Replace(.TextMatrix(lRow, 3), "chr(39)", "'") 'shortNotice
                
                displayLength = checkLongNumeric(.TextMatrix(lRow, 17)) - (checkLongNumeric(.TextMatrix(lRow, 10)) + checkLongNumeric(.TextMatrix(lRow, 16)) + checkLongNumeric(.TextMatrix(lRow, 15)))
                .TextMatrix(lRow, 4) = GetShortTime(displayLength / 1000)
                
                ' dislplayed intro value is intro-starcue, but only if is set
                If checkNumeric(.TextMatrix(lRow, 11)) > 0 Then
                    .TextMatrix(lRow, 5) = GetShortSecTime((checkLongNumeric(.TextMatrix(lRow, 11)) - checkLongNumeric(.TextMatrix(lRow, 10))) / 1000)
                Else: .TextMatrix(lRow, 5) = "--"
                End If
                
                If checkNumeric(.TextMatrix(lRow, 32)) > 0 Then
                    .TextMatrix(lRow, 6) = Format(.TextMatrix(lRow, 32), "000")
                Else
                    .TextMatrix(lRow, 6) = "---"
                End If
                
                selLoop = checkLongNumeric(.TextMatrix(lRow, 40)) - checkLongNumeric(.TextMatrix(lRow, 39))
                If selLoop > 0 Then
                    .TextMatrix(lRow, 46) = GetShortSecTime(GetShortSecTime(selLoop / 1000))
                Else
                    .TextMatrix(lRow, 46) = "--"
                End If
                
                selTeaser = checkLongNumeric(.TextMatrix(lRow, 42)) - checkLongNumeric(.TextMatrix(lRow, 41))
                If selTeaser > 0 Then
                    .TextMatrix(lRow, 47) = GetShortSecTime(GetShortSecTime(selTeaser / 1000))
                Else
                    .TextMatrix(lRow, 47) = "--"
                End If
                
                collab1 = ""
                collab2 = ""
                
                ' performers
                performer1 = ""
                performer2 = ""
                performer3 = ""
                
                If .TextMatrix(lRow, 8) > 0 Then
                    performer1 = getThisPerformer(.TextMatrix(lRow, 8))
                Else
                    performer1 = "-"
                End If
                
                If .TextMatrix(lRow, 9) > 0 Then
                    collab1 = getThisCollab(.TextMatrix(lRow, 56), 0)
                    performer2 = getThisPerformer(.TextMatrix(lRow, 9))
                End If
                 
                If .TextMatrix(lRow, 55) > 0 Then
                    collab2 = getThisCollab(.TextMatrix(lRow, 56), 1)
                    performer3 = getThisPerformer(.TextMatrix(lRow, 55))
                End If
                
                performerDisplay = performer1 & " " & collab1 & " " & performer2 & " " & collab2 & " " & performer3
                
                .TextMatrix(lRow, 0) = Replace(performerDisplay, "chr(39)", "'")
                
               
                author1ID = checkLongNumeric(.TextMatrix(lRow, 35))
                author2ID = checkLongNumeric(.TextMatrix(lRow, 36))
                author3ID = checkLongNumeric(.TextMatrix(lRow, 37))
                
                'Ha az Author NULL-al tér vissza, akkor elszáll a program.
                ' authors
                authorDisplay = ""
                If author1ID > 0 Then authorDisplay = getAvailableElementString(authorArray, author1ID)
                If author2ID > 0 Then authorDisplay = authorDisplay & " " & getAvailableElementString(authorArray, author2ID)
                If author3ID > 0 Then authorDisplay = authorDisplay & " " & getAvailableElementString(authorArray, author3ID)
                .TextMatrix(lRow, 65) = Replace(authorDisplay, "chr(39)", "'")
                
                'Call ErrorLogWrite("ERR", "Song - " & " Performer: " & performerDisplay & " - Author: " & authorDisplay & " - 1: " & .TextMatrix(lRow, 1) & " - 2: " & .TextMatrix(lRow, 2) & " - 3: " & .TextMatrix(lRow, 3))
                
                totalCount = totalCount + 1
            Next lRow
                        
            reorderGridBySelectedAndFlagIndex "DataGetSong", defSortField_Songs, defSortMode_Songs, False
            
            .Redraw = True
        End With
        
        'AdminWrite "DataGetSong end"
        
        .lblSelectedSoundBrowserInfo(0).Caption = .lblSelectedSoundBrowserInfo(0).Caption & _
                                                  "  " & "(" & totalCount & " " & sysCaptions_surfer_expression(16) & ")"
        .lblBrowserInfo_Big(0).Caption = .lblSelectedSoundBrowserInfo(0).Caption
    End With
     
    isUpdating = False

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "DataGetSong: " & Err.Number & " " & Erl & " " & lRow)
    frm42SoundBrowser.flxRecords.Redraw = True
    Resume ExitFromSub
End Sub

'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
'*** DATA GET SIGNAL
'***********************************************************************************************
'********************************************************************************
'********************************************************************************
Public Sub GetSignalGroups()
On Error GoTo ErrorHandler
    
    If getNrOfRadios = 1 Then
        GetSignalGroups_NormalUser
    Else
        GetSignalGroups_AdminUser
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetSignalGroups: " & Err.Description)
End Sub

Private Sub GetSignalGroups_NormalUser()
10    On Error GoTo ErrorHandler
          
          ' group
          Dim i As Long
          Dim thisMainCategoryTitle As String
          
          ' grid
          Dim where As Integer
          
          Dim firstNormalRow As Integer
          
          Dim uboundValueCategory As Long
          
20        signalGroupFlexInit
          
30        where = 1
          
40        If (Not jingleGroupArray) = True Then
50            uboundValueCategory = 0
60        Else
70            uboundValueCategory = UBound(jingleGroupArray)
80        End If
          
90        With frm42SoundBrowser.flxSignalGroups
100           .Redraw = False
110           For i = 0 To uboundValueCategory
120               thisMainCategoryTitle = getAvailableElementString(jingleGroupArray, i)
130               If i = 0 Then thisMainCategoryTitle = sysCaptions_common_browser(32) '"Minden szignál"
                  
140               If Len(thisMainCategoryTitle) > 0 Then
150                   If i = 0 Or (getAvailableElementBoolean(radioArray_VIS, jingleGroupRadioIDArray(i)) = True And jingleGroupArray_CAT_VIS(i) = True And jingleGroupDeletedArray(i) = 0) Then
160                       .AddItem "", where
170                       .Row = where
180                       .Col = 0
190                       .CellAlignment = flexAlignLeftCenter
200                       .TextMatrix(where, 0) = thisMainCategoryTitle
210                       .TextMatrix(where, 1) = i
220                       .TextMatrix(where, 2) = 0 ' order, not used yet
230                       .TextMatrix(where, 3) = getAvailableElementLong(jingleGroupRadioIDArray, i)
240                       .TextMatrix(where, 4) = "G"
250                       where = where + 1
260                       If i = 0 Then firstNormalRow = where
270                   End If
280               End If
290           Next i
              
300           If .Rows - 1 > firstNormalRow Then
310               .Col = 0
320               .Row = firstNormalRow
330               .RowSel = .Rows - 1
340               .Sort = flexSortStringAscending
350           End If
              
360           If jingleGroupArray_CAT_VIS(0) = True Then
370               .AddItem "", where
380               .TextMatrix(where, 0) = sysCaptions_common_browser(35) '"Nem kategorizált"
390               .TextMatrix(where, 1) = -1
400               .TextMatrix(where, 2) = 0 ' order, not used yet
410               .TextMatrix(where, 3) = -1
420               .TextMatrix(where, 4) = "G"
430               where = where + 1
440           End If
              
450           .Redraw = True
460           highlightThisPlainFlexRowMarkDifferentRadio frm42SoundBrowser.flxSignalGroups, 1, 4, 1, 0, True
470       End With
          
480   Exit Sub
ErrorHandler:
    Debug.Print i
490       Call ErrorLogWrite("OPT - ERR", "GetSignalGroups_NormalUser: " & Err.Description & " " & Erl)
End Sub

Private Sub GetSignalGroups_AdminUser()
On Error GoTo ErrorHandler
     
    ' radio
    Dim R As Long
    Dim thisRadioTitle As String
    
    ' group
    Dim i As Long
    Dim thisMainCategoryTitle As String
    
    ' grid
    Dim where As Integer
    
    Dim firstNormalRow As Integer
    Dim lastNormalRow As Integer
    
    Dim uboundValueCategory As Long
    
    signalGroupFlexInit
         
    where = 1
    
    If (Not jingleGroupArray) = True Then
        uboundValueCategory = 0
    Else
        uboundValueCategory = UBound(jingleGroupArray)
    End If
        
    With frm42SoundBrowser.flxSignalGroups
        .Redraw = False
        
        For R = 0 To UBound(radioArray)
            thisRadioTitle = getAvailableElementString(radioTitleArray, CLng(R))
            If R = 0 Then thisRadioTitle = sysCaptions_common_browser(30) ' &"Minden rádióban"
            
            If Len(thisRadioTitle) > 0 Then
                If getAvailableElementBoolean(radioArray_VIS, R) = True Then
                    .AddItem "", where
                    .Row = where
                    .Col = 0
                    .CellAlignment = flexAlignLeftCenter
                    .TextMatrix(where, 0) = thisRadioTitle
                    .TextMatrix(where, 1) = 0
                    .TextMatrix(where, 2) = 0
                    .TextMatrix(where, 3) = R
                    .TextMatrix(where, 4) = "R"
                    where = where + 1
                     
                    For i = 0 To uboundValueCategory 'UBound(jingleGroupArray)
                        thisMainCategoryTitle = getAvailableElementString(jingleGroupArray, i)
                        If i = 0 Then thisMainCategoryTitle = sysCaptions_common_browser(32) '"Minden szignál"
                        
                        If Len(thisMainCategoryTitle) > 0 Then
                            If i = 0 Or (getAvailableElementBoolean(radioArray_VIS, R) = True And getAvailableElementLong(jingleGroupRadioIDArray, i) = R) Then
                                If i = 0 Or (jingleGroupArray_CAT_VIS(i) = True And jingleGroupDeletedArray(i) = 0) Then
                                    .AddItem "", where
                                    .Row = where
                                    .Col = 0
                                    .CellAlignment = flexAlignLeftCenter
                                    .TextMatrix(where, 0) = thisMainCategoryTitle
                                    .TextMatrix(where, 1) = i
                                    .TextMatrix(where, 2) = 0 ' order, not used yet
                                    .TextMatrix(where, 3) = R
                                    .TextMatrix(where, 4) = "G"
                                    where = where + 1
                                    If i = 0 Then firstNormalRow = where
                                End If
                            End If
                        End If
                    Next i
                End If
                
                lastNormalRow = where - 1
                
                If lastNormalRow > firstNormalRow Then
                    .Col = 0    ' secret: .Col must placed first, otwerwise, all non fixed rows will be sorted
                    .Row = firstNormalRow
                    .RowSel = lastNormalRow
                    .Sort = flexSortStringAscending
                End If
            End If
        Next R
        
        If jingleGroupArray_CAT_VIS(0) = True Then
            .AddItem "", where
            .TextMatrix(where, 0) = sysCaptions_common_browser(35) '"Nem kategorizált"
            .TextMatrix(where, 1) = -1
            .TextMatrix(where, 2) = 0 ' order, not used yet
            .TextMatrix(where, 3) = -1
            .TextMatrix(where, 4) = "G"
            where = where + 1
        End If
        
        .Redraw = True
        highlightThisPlainFlexRowMarkDifferentRadio frm42SoundBrowser.flxSignalGroups, 1, 4, 1, 0, True
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetSignalGroups_AdminUser: " & "" & Err.Description & " " & Erl)
    frm42SoundBrowser.flxSignalGroups.Redraw = True
End Sub

'***********************************************************************************************
'*** Signals
'***********************************************************************************************

Public Function signalFlxQuery()
On Error GoTo ErrorHandler
    
    Dim query As String
         query = "select " & def_00_Title & " AS " & sysCaptions_common_browser(22) & ", " _
                           & def_00_Title & " AS " & sysCaptions_common_browser(5) & ", " _
                           & def_00_MSLength & ", " _
                           & def_00_ID & ", " _
                           & def_07_NextCue & ", " _
                           & def_07_FadeCue & ", " _
                           & def_00_Title & " AS " & sysCaptions_common_browser(23) & ", " _
                           & def_03_RecordDate & ", " _
                           & def_03_RecordModifyDate & ", " _
                           & def_03_RecordUser & ", " _
                           & def_03_RecordModifyUser & ", " _
                           & def_00_JingleGroup & ", " _
                           & def_00_FirstDay & " as fk2, " _
                           & def_00_LastDay & " as fk3, " _
                           & def_00_DayOfDeletion & " as fk4, " _
                           & def_07_Intro1 & ", " _
                           & def_00_Volume & ", " _
                           & def_00_Title & " AS srch, " _
                           & def_00_Title & " AS fkselected, " _
                           & def_00_Volume & " AS fkStartCue, " _
                           & def_00_Volume & " AS fkEndCue, " _
                           & def_00_Format & ", " _
                           & def_00_ExtID & ", " _
                           & def_00_ID & " From " & defTblJingle _
                           & " Where " & def_00_ID & " > 0"
          
           
         '  6=diplay intro
         ' 15=intro
         ' 16=volume
         ' 17=searched
         ' 18=selected
         ' 19=startcue ' added 20120308
         ' 20=endcue ' added 20120308
         ' 21=sound format ' added 20120611
         ' 22=extID ' added 20150211 :)
    
    signalFlxQuery = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "signalFlxQuery: " & Err.Number)
End Function

Public Sub DataGetSignal(ByVal callerIS As String)
On Error GoTo ErrorHandler
    
    Dim query As String
    Dim sRow As Long
    
    Dim todayDay As String
    Dim totalCount As Long
    
    Dim thisLength As Long
    Dim totalLength As Long
    
    todayDay = Format(Date, "yyyy.mm.dd.")
    
    isUpdating = True
    
    ' always clear selection
    selectBrowserItemFrom(2) = 0
    selectBrowserItemTo(2) = 0
    
    unHighlightAllBrowserItems
    
    
    signalFlexInit
    
    With frm42SoundBrowser
        query = signalFlxQuery & QUERY_CreateFilter_Common(2, callerIS)
'        If callerIS <> "SEARCHFORM" Then
'            query = signalFlxQuery & QUERY_CreateFromFilter_Jingle(callerIS)
'        Else
'            .lblSelectedSoundBrowserInfo(2).Caption = "Részletes keresés"
'            query = signalFlxQuery & metaDatSearchQuery(2)
'            If Len(QUERY_jingleGroup_ITEM_VIS) > 0 Then query = query & " AND " & def_00_JingleGroup & " NOT IN (" & QUERY_jingleGroup_ITEM_VIS & ")"
'        End If
'
        'Debug.Print callerIS & " " & query
        
        
        If setFlexRecordset_Player("DataGetSignal: " & callerIS, query, frm42SoundBrowser.flxSignals) = 0 Then
            .lblSelectedSoundBrowserInfo(2).Caption = .lblSelectedSoundBrowserInfo(2).Caption & _
                                                  "  " & "(" & sysCaptions_surfer_expression(17) & ")" 'nincs találat
            'displayGroupInfo_Voices groupID, 0
            
            'Debug.Print
            If .rtfText(4).Visible = False Then displayGroupInfo_Jingle metaDataActualCategory(2), 0
            isUpdating = False
            lngFillBrowserID = lngFillBrowserID + 1
            fillSoundBrowser lngFillBrowserID
            Exit Sub
        End If
    
        With .flxSignals
            If .Rows = 0 Then
                 .Redraw = True
                 isUpdating = False
                Exit Sub
            End If
            
            .Redraw = False
            For sRow = 1 To .Rows - 1
                
                DoEvents
                .TextMatrix(sRow, 0) = Replace(.TextMatrix(sRow, 0), "chr(39)", "'")
                .TextMatrix(sRow, 1) = GetShortTime(checkLongNumeric(.TextMatrix(sRow, 2)) / 1000)
                .TextMatrix(sRow, 6) = " " & GetShortSecTime(checkLongNumeric(.TextMatrix(sRow, 15)) / 1000)
                
                .TextMatrix(sRow, 19) = 0   'fkStartCue
                .TextMatrix(sRow, 20) = 0   'fkEndCue

                thisLength = checkLongNumeric(.TextMatrix(sRow, 2))
                totalLength = totalLength + thisLength
                
                totalCount = totalCount + 1
                
            Next sRow
            
            reorderGridBySelectedAndFlagIndex "DataGetSignal", defSortField_Jingles, defSortMode_Jingles, False
            
            .Redraw = True
        End With
        
        If .rtfText(4).Visible = False Then displayGroupInfo_Jingle metaDataActualCategory(2), totalLength
        .lblSelectedSoundBrowserInfo(2).Caption = .lblSelectedSoundBrowserInfo(2).Caption & _
                                                  "  " & "(" & totalCount & " " & sysCaptions_surfer_expression(16) & ")"
        .lblBrowserInfo_Big(0).Caption = .lblSelectedSoundBrowserInfo(2).Caption
    End With
    
    isUpdating = False

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "DataGetSignal: " & Err.Description & " " & Erl)
    frm42SoundBrowser.flxSignals.Redraw = True
    Resume ExitFromSub
End Sub

'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
'*** DATA GET CLX
'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
Public Sub GetCLXGroups()
On Error GoTo ErrorHandler

    If getNrOfRadios = 1 Then
        GetCLXGroups_NormalUser
    Else
       GetCLXGroups_AdminUser
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetCLXGroups: " & Err.Description)
End Sub

Private Sub GetCLXGroups_NormalUser()
On Error GoTo ErrorHandler
    
    ' group
    Dim i As Long
    Dim thisMainCategoryTitle As String
    
    ' grid
    Dim where As Integer
    
    Dim firstNormalRow As Integer
    
    Dim uboundValueCategory As Long
    
    CLXGroupFlexInit
    
    where = 1
    
    If (Not clxGroupArray) = True Then
        uboundValueCategory = 0
    Else
        uboundValueCategory = UBound(clxGroupArray)
    End If
    
    With frm42SoundBrowser.flxClxGroups
        .Redraw = False
        For i = 0 To uboundValueCategory 'UBound(clxGroupArray)
            thisMainCategoryTitle = getAvailableElementString(clxGroupArray, i)
            If i = 0 Then thisMainCategoryTitle = sysCaptions_common_browser(33) '"Minden clx"
            
            If Len(thisMainCategoryTitle) > 0 Then
                If i = 0 Or (getAvailableElementBoolean(radioArray_VIS, clxGroupRadioIDArray(i)) = True And clxGroupArray_CAT_VIS(i) = True And clxGroupDeletedArray(i) = 0) Then
                    .AddItem "", where
                    .Row = where
                    .Col = 0
                    .CellAlignment = flexAlignLeftCenter
                    .TextMatrix(where, 0) = "     " & thisMainCategoryTitle
                    .TextMatrix(where, 1) = i
                    .TextMatrix(where, 2) = 0 ' order, not used yet
                    .TextMatrix(where, 3) = getAvailableElementLong(clxGroupRadioIDArray, i)
                    .TextMatrix(where, 4) = "G"
                    where = where + 1
                    If i = 0 Then firstNormalRow = where
                End If
            End If
        Next i
            
        If .Rows - 1 > firstNormalRow Then
            .Col = 0
            .Row = firstNormalRow
            .RowSel = .Rows - 1
            .Sort = flexSortStringAscending
        End If
        
        If clxGroupArray_CAT_VIS(0) = True Then
            .AddItem "", where
            .TextMatrix(where, 0) = sysCaptions_common_browser(35) '"Nem kategorizált"
            .TextMatrix(where, 1) = -1
            .TextMatrix(where, 2) = 0 ' order, not used yet
            .TextMatrix(where, 3) = -1
            .TextMatrix(where, 4) = "G"
            where = where + 1
        End If
            
        .Redraw = True
        highlightThisPlainFlexRowMarkDifferentRadio frm42SoundBrowser.flxClxGroups, 1, 4, 1, 0, True
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetCLXGroups_NormalUser: " & Err.Description)
End Sub

Private Sub GetCLXGroups_AdminUser()
On Error GoTo ErrorHandler
     
    ' radio
    Dim R As Long
    Dim thisRadioTitle As String
    
    ' group
    Dim i As Long
    Dim thisMainCategoryTitle As String
    
    ' grid
    Dim where As Integer
    
    Dim firstNormalRow As Integer
    Dim lastNormalRow As Integer
    
    Dim uboundValueCategory As Long
    
    CLXGroupFlexInit
         
    where = 1
    
    If (Not clxGroupArray) = True Then
        uboundValueCategory = 0
    Else
        uboundValueCategory = UBound(clxGroupArray)
    End If
       
    With frm42SoundBrowser.flxClxGroups
        .Redraw = False
        
        For R = 0 To UBound(radioArray)
            thisRadioTitle = getAvailableElementString(radioTitleArray, CLng(R))
            If R = 0 Then thisRadioTitle = sysCaptions_common_browser(30) '"Minden rádióban"
            
            If Len(thisRadioTitle) > 0 Then
                If getAvailableElementBoolean(radioArray_VIS, R) = True Then
                    .AddItem "", where
                    .Row = where
                    .Col = 0
                    .CellAlignment = flexAlignLeftCenter
                    .TextMatrix(where, 0) = thisRadioTitle
                    .TextMatrix(where, 1) = 0
                    .TextMatrix(where, 2) = 0
                    .TextMatrix(where, 3) = R
                    .TextMatrix(where, 4) = "R"
                    where = where + 1
                     
                    For i = 0 To uboundValueCategory 'UBound(clxGroupArray)
                        thisMainCategoryTitle = getAvailableElementString(clxGroupArray, i)
                        If i = 0 Then thisMainCategoryTitle = sysCaptions_common_browser(33) '"Minden clx"
                        
                        If Len(thisMainCategoryTitle) > 0 Then
                            If i = 0 Or (getAvailableElementBoolean(radioArray_VIS, R) = True And getAvailableElementLong(clxGroupRadioIDArray, i) = R) Then
                                If i = 0 Or (clxGroupArray_CAT_VIS(i) = True And clxGroupDeletedArray(i) = 0) Then
                                    .AddItem "", where
                                    .Row = where
                                    .Col = 0
                                    .CellAlignment = flexAlignLeftCenter
                                    .TextMatrix(where, 0) = "     " & thisMainCategoryTitle
                                    .TextMatrix(where, 1) = i
                                    .TextMatrix(where, 2) = 0 ' order, not used yet
                                    .TextMatrix(where, 3) = R
                                    .TextMatrix(where, 4) = "G"
                                    where = where + 1
                                    If i = 0 Then firstNormalRow = where
                                End If
                            End If
                        End If
                    Next i
                End If
                
                lastNormalRow = where - 1
                
                If lastNormalRow > firstNormalRow Then
                    .Col = 0    ' secret: .Col must placed first, otwerwise, all non fixed rows will be sorted
                    .Row = firstNormalRow
                    .RowSel = lastNormalRow
                    .Sort = flexSortStringAscending
                End If
            End If
        Next R
        
        If clxGroupArray_CAT_VIS(0) = True Then
            .AddItem "", where
            .TextMatrix(where, 0) = sysCaptions_common_browser(35) '"Nem kategorizált"
            .TextMatrix(where, 1) = -1
            .TextMatrix(where, 2) = 0 ' order, not used yet
            .TextMatrix(where, 3) = -1
            .TextMatrix(where, 4) = "G"
            where = where + 1
        End If
        
        .Redraw = True
        highlightThisPlainFlexRowMarkDifferentRadio frm42SoundBrowser.flxClxGroups, 1, 4, 1, 0, True
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetCLXGroups_AdminUser: " & Err.Number)
    frm42SoundBrowser.flxClxGroups.Redraw = True
End Sub


Public Sub DataGetCLX(ByVal callerIS As String)
On Error GoTo ErrorHandler
    
    Dim lRow As Long
    Dim query As String
    
    Dim sBegExist1 As Boolean, sUndExist As Boolean, sEndExist1 As Boolean
    Dim ExistOK As Boolean
    Dim ErrorString As String
    Dim MSLengthBeg1 As Long, MSLengthBeg2 As Long, MSLengthUnd As Long, MSLengthEnd1 As Long, MSLengthEnd2 As Long, MSLengthBre As Long
    
    Dim totalCount As Long
    Dim todayDay As String
    Dim lngTodayDay As Long
    
    ' always clear selection
    selectBrowserItemFrom(3) = 0
    selectBrowserItemTo(3) = 0
    
    unHighlightAllBrowserItems
    
    If defIsInLocalPathMode = True Then Exit Sub
    
    isUpdating = True
    
    todayDay = Format(Date, "yyyy.MM.dd.")
    lngTodayDay = NormalToUnix(Date, "DataGetCLX")
    
    clxFlexInit
    
    query = clxQuerySurfer & QUERY_CreateFilter_Common(3, callerIS)
    'query = "select ID, title AS sysCompilation, groupID, groupTitle, beginningID1, beginningTitle1, beginningID2, beginningTitle2, underlayID, underlayTitle, endingID1, endingTitle1, endingID2, endingTitle2, breakID, breakTitle, undervol, ID as F_LEN_BEG1, ID as F_LEN_BEG2, ID as F_LEN_UND, ID as F_LEN_END1, ID as F_LEN_END2, ID as F_LEN_BRE, ID AS sysLength, title AS fk1FirstDay, title AS fk2LastDay, title AS fk3DeleteDay, title AS fk4Searched, title AS fk5Selected, refLength FROM strCLXComp WHERE ID > 0 AND compCode NOT LIKE '%DEL|%' AND groupID IN (1, 2, 3, 10, 13, 16, 17, 19, 20, 23, 0, 4, 5, 6, 7, 8, 9, 11, 12, 14, 15, 18, 21, 22)"
    
    'query = "select ID, title AS sysCompilation, groupID, groupTitle, beginningID1, beginningTitle1, beginningID2, beginningTitle2, underlayID, underlayTitle, endingID1, endingTitle1, endingID2, endingTitle2, breakID, breakTitle, undervol, ID as F_LEN_BEG1, ID as F_LEN_BEG2, ID as F_LEN_UND, ID as F_LEN_END1, ID as F_LEN_END2, ID as F_LEN_BRE, ID AS sysLength, title AS fk1FirstDay, title AS fk2LastDay, title AS fk3DeleteDay, title AS fk4Searched, title AS fk5Selected, refLength FROM strCLXComp WHERE (compCode NOT LIKE '%DEL%' OR compCode IS NULL)" ' > 0 AND  AND groupID IN (1, 2, 3, 10, 13, 16, 17, 19, 20, 23, 0, 4, 5, 6, 7, 8, 9, 11, 12, 14, 15, 18, 21, 22)"

    'Debug.Print query
    
    With frm42SoundBrowser
        If setFlexRecordset_Structures("DataGetCLX: " & callerIS, query, .flxComplex) = 0 Then
        Debug.Print "no results"
            .lblSelectedSoundBrowserInfo(3).Caption = .lblSelectedSoundBrowserInfo(3).Caption & _
                                                  "  " & "(" & sysCaptions_surfer_expression(17) & ")"
            isUpdating = False
            lngFillBrowserID = lngFillBrowserID + 1
            fillSoundBrowser lngFillBrowserID
            Exit Sub
        End If
   
        With .flxComplex
        
        
            If .Rows = 0 Then Exit Sub
            .Redraw = False
    
            For lRow = 1 To .Rows - 1
                DoEvents
                .TextMatrix(lRow, 23) = GetShortTime(initCLXLength(MSLengthBeg1, MSLengthEnd1) / 1000)
                .TextMatrix(lRow, 24) = lngTodayDay
                .TextMatrix(lRow, 25) = lngTodayDay + 8640
                .TextMatrix(lRow, 26) = lngTodayDay + 120960
                
                'formatStatusColorNonVoices frm42SoundBrowser.flxComplex, lRow, 0, 23, todayDay, .TextMatrix(lRow, 24), .TextMatrix(lRow, 25), .TextMatrix(lRow, 26), .TextMatrix(lRow, 27), .TextMatrix(lRow, 28)
               
                totalCount = totalCount + 1
            Next lRow
            .Redraw = True
        End With
        
        reorderGridBySelectedAndFlagIndex "DataGetCLX", defSortField_CLX, defSortMode_CLX, False
        
        .lblSelectedSoundBrowserInfo(3).Caption = .lblSelectedSoundBrowserInfo(3).Caption & _
                                                     "  " & "(" & totalCount & " " & sysCaptions_surfer_expression(16) & ")"
        .lblBrowserInfo_Big(0).Caption = .lblSelectedSoundBrowserInfo(3).Caption
                                                
        If .rtfText(4).Visible = False Then displayGroupInfo_CLX metaDataActualCategory(3), 0
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("PLAYER - ERR", "DataGetCLX: " & Err.Number & " " & Err.Description & " " & Erl)
    frm42SoundBrowser.flxComplex.Redraw = True
    Resume ExitFromSub
End Sub

Public Function initCLXLength(beginLength As Long, endLength As Long) As Long
On Error GoTo ErrorHandler
    
    If beginLength > 0 And endLength > 0 Then initCLXLength = (beginLength + endLength) - 2 * defNextCLXInTime
    If beginLength > 0 And endLength <= 0 Then initCLXLength = beginLength - defNextCLXInTime
    If beginLength <= 0 And endLength > 0 Then initCLXLength = endLength - defNextCLXInTime
    If beginLength <= 0 And endLength <= 0 Then initCLXLength = 0
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("PLAYER - ERR", "initCLXLength: " & Err.Number)
End Function

'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
'*** DATA GET VOICE
'***********************************************************************************************
'***********************************************************************************************
'***********************************************************************************************
Public Sub GetVoiceGroups()
On Error GoTo ErrorHandler

    If getNrOfRadios = 1 Then
        GetVoiceGroups_NormalUser
    Else
        GetVoiceGroups_AdminUser
    End If

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetVoiceGroups: " & Err.Description)
End Sub

Private Sub GetVoiceGroups_NormalUser()
On Error GoTo ErrorHandler

    ' group
    Dim i As Long
    Dim thisMainCategoryTitle As String
    
    ' grid
    Dim where As Integer
    
    Dim firstNormalRow As Integer
    
    Dim uboundValueCategory As Long
    
    voiceGroupFlexInit
         
    where = 1
    
    If (Not voiceGroupArray) = True Then
        uboundValueCategory = 0
    Else
        uboundValueCategory = UBound(voiceGroupArray)
    End If
       
    With frm42SoundBrowser.flxVoiceGroups
        .Redraw = False
        For i = 0 To uboundValueCategory 'UBound(voiceGroupArray)
            thisMainCategoryTitle = getAvailableElementString(voiceGroupArray, i)
            If i = 0 Then thisMainCategoryTitle = sysCaptions_common_browser(34) '"Minden voice"
            
            If Len(thisMainCategoryTitle) > 0 Then
                If i = 0 Or (getAvailableElementBoolean(radioArray_VIS, voiceGroupRadioIDArray(i)) = True And voiceGroupArray_CAT_VIS(i) = True And voiceGroupDeletedArray(i) = 0) Then
                    .AddItem "", where
                    .Row = where
                    .Col = 0
                    .CellAlignment = flexAlignLeftCenter
                    .TextMatrix(where, 0) = "     " & thisMainCategoryTitle
                    .TextMatrix(where, 1) = i
                    .TextMatrix(where, 2) = 0 ' order, not used yet
                    .TextMatrix(where, 3) = getAvailableElementLong(voiceGroupRadioIDArray, i)
                    .TextMatrix(where, 4) = "G"
                    where = where + 1
                    If i = 0 Then firstNormalRow = where
                End If
            End If
        Next i
        
        If .Rows - 1 > firstNormalRow Then
            .Col = 0
            .Row = firstNormalRow
            .RowSel = .Rows - 1
            .Sort = flexSortStringAscending
        End If
        
        If voiceGroupArray_CAT_VIS(0) = True Then
            .AddItem "", where
            .TextMatrix(where, 0) = sysCaptions_common_browser(35) '"Nem kategorizált"
            .TextMatrix(where, 1) = -1
            .TextMatrix(where, 2) = 0 ' order, not used yet
            .TextMatrix(where, 3) = -1
            .TextMatrix(where, 4) = "G"
            where = where + 1
        End If
        
        .Redraw = True
        highlightThisPlainFlexRowMarkDifferentRadio frm42SoundBrowser.flxVoiceGroups, 1, 4, 1, 0, True
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetVoiceGroups_NormalUser: " & Err.Description)
    frm42SoundBrowser.flxVoiceGroups.Redraw = True
End Sub

Private Sub GetVoiceGroups_AdminUser()
On Error GoTo ErrorHandler
     
    ' radio
    Dim R As Long
    Dim thisRadioTitle As String
    
    ' group
    Dim i As Long
    Dim thisMainCategoryTitle As String
    
    ' grid
    Dim where As Integer
    
    Dim firstNormalRow As Integer
    Dim lastNormalRow As Integer
    
    Dim uboundValueCategory As Long
    
    voiceGroupFlexInit
         
    where = 1
    
    If (Not voiceGroupArray) = True Then
        uboundValueCategory = 0
    Else
        uboundValueCategory = UBound(voiceGroupArray)
    End If
       
    With frm42SoundBrowser.flxVoiceGroups
        .Redraw = False
        
        For R = 0 To UBound(radioArray)
            thisRadioTitle = getAvailableElementString(radioTitleArray, CLng(R))
            If R = 0 Then thisRadioTitle = sysCaptions_common_browser(30) '&"Minden rádióban"
            
            If Len(thisRadioTitle) > 0 Then
            
                If getAvailableElementBoolean(radioArray_VIS, R) = True Then
                    .AddItem "", where
                    .Row = where
                    .Col = 0
                    .CellAlignment = flexAlignLeftCenter
                    .TextMatrix(where, 0) = thisRadioTitle
                    .TextMatrix(where, 1) = 0
                    .TextMatrix(where, 2) = 0
                    .TextMatrix(where, 3) = R
                    .TextMatrix(where, 4) = "R"
                    where = where + 1
                     
                    For i = 0 To uboundValueCategory 'UBound(voiceGroupArray)
                        thisMainCategoryTitle = getAvailableElementString(voiceGroupArray, i)
                        If i = 0 Then thisMainCategoryTitle = sysCaptions_common_browser(34) '"Minden voice"
                        
                        If Len(thisMainCategoryTitle) > 0 Then
                            If i = 0 Or (getAvailableElementBoolean(radioArray_VIS, R) = True And getAvailableElementLong(voiceGroupRadioIDArray, i) = R) Then
                                If i = 0 Or (voiceGroupArray_CAT_VIS(i) = True And voiceGroupDeletedArray(i) = 0) Then
                                    .AddItem "", where
                                    .Row = where
                                    .Col = 0
                                    .CellAlignment = flexAlignLeftCenter
                                    .TextMatrix(where, 0) = "     " & thisMainCategoryTitle
                                    .TextMatrix(where, 1) = i
                                    .TextMatrix(where, 2) = 0 ' order, not used yet
                                    .TextMatrix(where, 3) = R
                                    .TextMatrix(where, 4) = "G"
                                    where = where + 1
                                    If i = 0 Then firstNormalRow = where
                                End If
                            End If
                        End If
                    Next i
                End If
                
                lastNormalRow = where - 1
                
                If lastNormalRow > firstNormalRow Then
                    .Col = 0    ' secret: .Col must placed first, otwerwise, all non fixed rows will be sorted
                    .Row = firstNormalRow
                    .RowSel = lastNormalRow
                    .Sort = flexSortStringAscending
                End If
            End If
        Next R
        
        If voiceGroupArray_CAT_VIS(0) = True Then
            .AddItem "", where
            .TextMatrix(where, 0) = sysCaptions_common_browser(35) '"Nem kategorizált"
            .TextMatrix(where, 1) = -1
            .TextMatrix(where, 2) = 0 ' order, not used yet
            .TextMatrix(where, 3) = -1
            .TextMatrix(where, 4) = "G"
            where = where + 1
        End If
        
        .Redraw = True
        highlightThisPlainFlexRowMarkDifferentRadio frm42SoundBrowser.flxVoiceGroups, 1, 4, 1, 0, True
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("OPT - ERR", "GetVoiceGroups_AdminUser: " & Err.Number)
    frm42SoundBrowser.flxVoiceGroups.Redraw = True
End Sub

Public Sub DataGetVoice(ByVal callerIS As String) 'records As String, groupID As Long, pattern As String)
On Error GoTo ErrorHandler
    
    Dim query As String
    
    If defIsInLocalPathMode = True Then Exit Sub
    
    isUpdating = True
    
    ' preserve voicegroup for use in jingle palette with voices
    'jinglePreserveVoiceGroup = groupID
    
    ' always clear selection
    selectBrowserItemFrom(4) = 0
    selectBrowserItemTo(4) = 0
    
    unHighlightAllBrowserItems
    
    voiceFlexInit
    
    query = voiceQuerySurfer & QUERY_CreateFilter_Common(4, callerIS)
    'AdminWrite query
    
    With frm42SoundBrowser
        If setFlexRecordset_Player("DataGetVoice: " & callerIS, query, .flxVoices) = 0 Then
            .lblSelectedSoundBrowserInfo(4).Caption = .lblSelectedSoundBrowserInfo(4).Caption & _
                                                  "  " & "(" & sysCaptions_surfer_expression(17) & ")"
            If .rtfText(4).Visible = False Then displayGroupInfo_Voices metaDataActualCategory(4), 0
            isUpdating = False
            
            lngFillBrowserID = lngFillBrowserID + 1
            fillSoundBrowser lngFillBrowserID
            Exit Sub
        End If
    End With
    
    
'    With frm42SoundBrowser
'        Select Case records
'            Case "THIS"
'                If setFlexRecordset_Main("voice in group", voiceQuerySurfer(groupID, query, defVoiceShowItemCount), .flxVoices) = 0 Then
'                    displayGroupInfo_Voices groupID, 0
'                    Exit Sub
'                End If
'            Case "ALL"
'                If setFlexRecordset_Main("voice all", voiceQuerySurfer(groupID, query, defVoiceShowItemCount), .flxVoices) = 0 Then
'                    displayGroupInfo_Voices groupID, 0
'                    Exit Sub
'                End If
'            Case "SEARCHFORM"
'                query = " Where " & def_00_ID & " > " & 0
'                query = query & metaDatSearchQuery(4)
'                If setFlexRecordset_Main("voice all", voiceQuerySurfer(groupID, query, defVoiceShowItemCount), .flxVoices) = 0 Then
'                    displayGroupInfo_Voices groupID, 0
'                    Exit Sub
'                End If
'        End Select
'
        
        formatWholeGridByStatus_Voices metaDataActualCategory(4), True, True
        
        
    isUpdating = False

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "DataGetVoice: " & Err.Description & " " & Erl)
    frm42SoundBrowser.flxVoices.Redraw = True
    Resume ExitFromSub
End Sub

Public Sub formatWholeGridByStatus_Voices(ByVal groupID As Long, toClearSearch As Boolean, toClearSelected As Boolean)
10    On Error GoTo ErrorHandler
          
          Dim todayDay As String
          Dim lRow As Long
          
          Dim thisLength As Long
          Dim totalLength As Double
          
          Dim totalCount As Long
          
20        todayDay = Format(Date, "yyyy.MM.dd.")
          
30        With frm42SoundBrowser
40            With .flxVoices
50                If .Rows > 0 Then
60                    .Redraw = False
70                    doCanExit = False
80                    For lRow = 1 To .Rows - 1
90                        DoEvents
100                       .TextMatrix(lRow, 1) = UnixToNormal(checkLongNumeric(.TextMatrix(lRow, 7)))
110                       thisLength = checkLongNumeric(.TextMatrix(lRow, 3))
120                       totalLength = totalLength + thisLength
130                       .TextMatrix(lRow, 2) = GetShortTime(thisLength / 1000)
                           
140                       totalCount = totalCount + 1
150                   Next lRow
                      
160                   reorderGridBySelectedAndFlagIndex "formatWholeGridByStatus_Voices", defSortField_Voice, defSortMode_Voice, False
                      
170                   .Redraw = True
180               End If
190           End With
          
200           .lblSelectedSoundBrowserInfo(4).Caption = .lblSelectedSoundBrowserInfo(4).Caption & _
                                                            "  " & "(" & totalCount & " " & sysCaptions_surfer_expression(16) & ")"
210           .lblBrowserInfo_Big(0).Caption = .lblSelectedSoundBrowserInfo(4).Caption
220       End With
          
230       displayGroupInfo_Voices groupID, totalLength
          
ExitFromSub:
240       Exit Sub
ErrorHandler:
250       Call ErrorLogWrite("ERR", "formatWholeGridByStatus_Voices: " & Err.Description & " " & Erl)
            Debug.Print "totalLength: " & totalLength
260       frm42SoundBrowser.flxVoices.Redraw = True
270       Resume ExitFromSub
End Sub





'***********************************************************************************************
'*** DATA GET Mp3
'***********************************************************************************************

Public Sub GetMp3Folders()
On Error GoTo ErrorHandler
    Dim lRow As Long, where As Long
    Dim Path As String
    
    With frm42SoundBrowser
        
        If DirExists(defMp3Path) = False Then
            Call ErrorLogWrite("CATCH-ERR", "Mp3 folder not exist: " & defMp3Path)
            Exit Sub
        End If
        
        .drlMp3.Path = defMp3Path
        .drlMp3.Refresh
      
        where = 1
        .flxMp3Path.Redraw = False
        For lRow = 0 To .drlMp3.ListCount - 1
           DoEvents
           Path = .drlMp3.List(lRow)
           .flxMp3Path.AddItem ExtractFileName(Path)
           .flxMp3Path.TextMatrix(where, 1) = Path
           .flxMp3Path.Row = where: .flxMp3Path.Col = 0: .flxMp3Path.CellAlignment = flexAlignLeftCenter
           where = where + 1
        Next lRow
        
        .flxMp3Path.Redraw = True
     End With

ExitFromSub:
    frm42SoundBrowser.flxMp3Path.Redraw = True
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetMp3Folders: " & Err.Description & " " & defMp3Path)
    Resume ExitFromSub
End Sub

' Mp3 Directory stuffs
Public Sub DataGetMp3(ByVal Path As String)
On Error GoTo ErrorHandler

    With frm42SoundBrowser.flxMp3
        Dim strTmp As String
        Dim lRow As Long
        Dim i As Long
        Dim selDateTime As Date
        Dim onlyTodays As Boolean
        
        Dim totalInList As Long ' for progressbar
        Dim totalCount As Long
        
        Dim thisLength As Long
        Dim totalLength As Long
        
        Dim thisFile As String
        
        'Debug.Print "DataGetMp3: " & Path
        
        unHighlightAllBrowserItems
        
        frm42SoundBrowser.fraMainProgressbar.Visible = True
        frm42SoundBrowser.fraMainProgressbar.ZOrder 0
        frm42SoundBrowser.asxMainProgressbar.Caption = ""
        DoEvents
        
        mp3FlexInit
        
        ' add '\' to the end of valid direcory
        If Len(Path) > 3 Then Path = Path & "\"
        
        If DirExists(Path) Then
            With frm42SoundBrowser
                .flbTempMp3Dir.Path = Path
                .flbTempMp3Dir.Refresh
                totalInList = .flbTempMp3Dir.ListCount
                
                .pgbMainProgressBar.value = 0
                If totalInList > 1 Then
                    .pgbMainProgressBar.max = totalInList
                Else
                    .pgbMainProgressBar.max = 2
                End If
            End With
            
            If defOnlyTodays_Wav = 1 Then onlyTodays = True
            
            ' this is important
'            Call LogWrite(defPlaylistFileName, 0, "", "-", "M-INIT", "Mp3/Wav folders INIT " & VBStrFromAnsiPtr(BASS_GetDeviceDescription(defSndCrdPFL)), 0, 0, 0, 0, 0, 0, 0, "")
'            Call BASS_SetDevice(defSndCrdPFL)
            
            .Redraw = False
            For i = 0 To totalInList - 1
                frm42SoundBrowser.pgbMainProgressBar.value = i
                frm42SoundBrowser.asxMainProgressbar.Caption = frm42SoundBrowser.lblMp3Path.Caption & " (" & i & "/" & totalInList - 1 & ")"
                DoEvents
                selDateTime = FileDateTime(Path & frm42SoundBrowser.flbTempMp3Dir.List(i))
                
                If onlyTodays = False Or (onlyTodays = True And (selDateTime >= Date And selDateTime <= Date + 1)) Then
                    lRow = lRow + 1
                    .AddItem frm42SoundBrowser.flbTempMp3Dir.List(i), lRow
                    thisFile = Path & frm42SoundBrowser.flbTempMp3Dir.List(i)
                    
                    .TextMatrix(lRow, 3) = GetMp3SoundMSLength(thisFile)
                    thisLength = .TextMatrix(lRow, 3)
                    totalLength = totalLength + thisLength
                    .TextMatrix(lRow, 2) = GetShortTime(.TextMatrix(lRow, 3) / 1000)
                    .TextMatrix(lRow, 1) = Format(selDateTime, "yyyy.mm.dd HH:mm:ss")
                    .TextMatrix(lRow, 4) = thisFile
                    .TextMatrix(lRow, 5) = ""   ' mark search
                    
                    .TextMatrix(lRow, 6) = 0    ' startcue      ' added 20120309
                    .TextMatrix(lRow, 7) = 0    ' endcue        ' added 20120309
                    .TextMatrix(lRow, 8) = 0    ' volume        ' added 20120309
                    
                    .TextMatrix(lRow, 9) = 0    ' nextcue        ' added 20120309
                    .TextMatrix(lRow, 10) = 0    ' fadecue        ' added 20120309
                    .TextMatrix(lRow, 11) = GetInfosWithAttention_Short_Universal(-1, thisFile)    ' sound format  ' added 20120611
                    
                    If .TextMatrix(lRow, 3) < 1000 Then .TextMatrix(lRow, 0) = sysCaptions_common_warning(20) & .TextMatrix(lRow, 0) '">> hibás fájl: "
                    If Len(Trim(.TextMatrix(lRow, 0))) <> Len(.TextMatrix(lRow, 0)) Then .TextMatrix(lRow, 0) = sysCaptions_common_warning(20) & .TextMatrix(lRow, 0)
                    
                    .Row = lRow: .Col = 0: .CellAlignment = flexAlignLeftCenter
                    
                    totalCount = totalCount + 1
                End If
            Next i
               
            If frm42SoundBrowser.rtfText(4).Visible = False Then
                displayGroupInfo_Mp3 Path, totalLength
            End If
            
            .Redraw = True
        Else
            Call ErrorLogWrite("CATCH-ERR", "Mp3 folder not exist: " & defMp3Path)
        End If
     
        If .Rows > 1 Then .Rows = .Rows - 1
        
        reorderGridBySelectedAndFlagIndex "DataGetMp3", defSortField_Wav, defSortMode_Wav, False
        'Debug.Print "DataGetMp3"
        frm42SoundBrowser.fraMainProgressbar.Visible = False

    End With
    
    With frm42SoundBrowser
        .lblSelectedSoundBrowserInfo(1).Caption = .lblMp3Path.Caption & "  (" & totalCount & " " & sysCaptions_surfer_expression(16) & ")"
        .lblBrowserInfo_Big(0).Caption = .lblSelectedSoundBrowserInfo(sSourceSelectedIndex).Caption
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "DataGetMp3: " & Err.Number)
    frm42SoundBrowser.fraMainProgressbar.Visible = False
    frm42SoundBrowser.flxMp3.Redraw = True
    Resume ExitFromSub
End Sub

'********************************************************************************
'** voice groups
'********************************************************************************

Public Sub setCLXTimeArray(atStart As Boolean)
On Error GoTo ErrorHandler
    
    Dim selCLXGroupID As Long
    Dim selCLXCompID As Long
    
    Dim i As Long
    
    Dim beginningID1  As Long
    Dim endingID1  As Long
    
    Dim beginLength As Long
    Dim underLength As Long
    Dim endLength As Long
    Dim clxLength As Long
    Dim clxPlayLength As Long
    Dim beginFile1 As String
    Dim underFile As String
    Dim endFile1 As String
    
    Dim rs As ADODB.Recordset
    
    ' at program start update anyway
    If atStart = False Then
        If checkFileModifiedDate(defCommonDataPath & "clx_updated.sav") > lastUpdated_CLX Then
            'Call importCLXCompositions
        Else
            Exit Sub
        End If
    End If
    
    ' check frm42NETDatabase.conSQLStructures
    If checkSQLDatabase("structure") = False Then
        Set rs = Nothing
        Exit Sub
    End If
    
    Erase clxTimeArray
    
    Set rs = New ADODB.Recordset
    
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM " & defTblCLXCompositions & " WHERE groupID IN (SELECT ID FROM strCLXGroup WHERE gPicture = 'news' OR gPicture = 'commertials') ORDER BY " & defCLXCompID & " ASC", frm42NETDatabase.conSQLStructures, adOpenStatic, adLockReadOnly
    
    If rs.RecordCount > 0 Then
    
        
        If Not rs.EOF Then rs.MoveFirst
        
        Do While Not rs.EOF
            DoEvents
            selCLXGroupID = rs(defCLXCompGroupID)
            
            If selCLXGroupID = defSelectedAdCLXGroup Or checkNewsJob(selCLXGroupID) = True Then
                selCLXCompID = rs(defCLXCompID)
                
                beginningID1 = rs(defCLXCompBeginningID1)
                beginLength = 0
                If beginningID1 > 0 Then
                    beginFile1 = GetTotalPath("S", beginningID1)
                    If sFileExist(beginFile1) = True Then
                        beginLength = GetSoundMSLength(beginFile1)
                        If beginLength <= 0 Then
                            beginLength = GetSoundMSLength(beginFile1)
                            WriteLog "retrieve length 2nd time beginning of " & rs(defCLXCompBeginningTitle1)
                        End If
                    End If
                End If
                
                endingID1 = rs(defCLXCompEndingID1)
                endLength = 0
                If endingID1 > 0 Then
                    endFile1 = GetTotalPath("S", endingID1)
                    If sFileExist(endFile1) = True Then
                        endLength = GetSoundMSLength(endFile1)
                        If endLength <= 0 Then
                            endLength = GetSoundMSLength(endFile1)
                            WriteLog "retrieve length 2nd time beginning of " & rs(defCLXCompEndingTitle1)
                        End If
                    End If
                End If
    
                clxLength = initCLXLength(beginLength, endLength)
                
                ' write in
                i = selCLXCompID
                
                If i > 0 Then
                    ReDim Preserve clxTimeArray(i)
                    
                    clxTimeArray(i) = clxLength
                End If
                
            End If
            
            rs.MoveNext
        Loop
        
    End If

    rs.close
    Set rs = Nothing
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCLXTimeArray: " & Err.Number & "  " & Erl)
    Set rs = Nothing
    CloseConnection "structure", False
    Resume ExitFromSub
End Sub

Public Function checkNewsJob(clxID As Long) As Boolean
On Error GoTo ErrorHandler
    
    Dim i As Integer
    
    If (Not newsJobArray) = True Then
        checkNewsJob = False
        Exit Function
    End If
    
    For i = 0 To UBound(newsJobArray) - 1
        If clxID = checkLongNumeric(newsJobArray(i)) Then
            checkNewsJob = True
            Exit Function
        End If
    Next i
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkNewsJob: " & Err.Number)
End Function
