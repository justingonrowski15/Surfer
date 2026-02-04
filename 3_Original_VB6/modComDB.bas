Attribute VB_Name = "modComDB"
Option Explicit

Public defAdoMode As String
Public defAdoServer As String
Public defAdoInstance As String

Public defAdoServerAltenative As Integer ' stored in local 42Player.ini

Public defAdoMasterLogin As String
Public defAdoMasterPassword As String

Public defForceDisableDatabaseActions As Boolean
Public settingsIsLocal As Boolean


Public dbpStructures As String
Public dbpMain As String
Public dbpNews As String
Public dbpCommercials As String
Public dbpNewMedia As String
Public dbpErrors As String
Public dbpAirLog As String
Public dbpProgram As String
Public dbpPlayer As String
Public dbpProfiles As String

Public defAccountNumber As String

'**********************************************************************************************************
'**********************************************************************************************************
'*** licence info
'**********************************************************************************************************
'**********************************************************************************************************

Public Const defLicenceInfoDatabase As String = "strLicenceInfo"
Public Const defLicenceInfoCustomerNR As String = "customerNR"
Public Const defLicenceInfoCreated As String = "t_created"
Public Const defLicenceInfoComputerName As String = "t_computer"


' tables to alter to allow null
' voices:
   'rs(defVoiceValidFrom) = 0
    'rs(defVoiceValidTo) = 0
    
    'rs(defVoiceInterviewPerson) = 0
    'rs(defVoiceNewMediaGroup) = 0

Public Sub setDBP()
On Error GoTo ErrorHandler
 
    dbpStructures = "erutcurts"
    dbpMain = "esabatad"
    dbpNews = "swen"
    dbpCommercials = "slaitremmoc"
    dbpNewMedia = "aidemwen"
    dbpErrors = "srorre"
    dbpAirLog = "golria"
    dbpProgram = "margorp"
    dbpPlayer = "reyalp"
    dbpProfiles = "seliforpoidar"
    
Exiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setDBP: " & Err.Number)
    Resume Exiting
End Sub

Public Sub readIniDefaultLanguage()
On Error GoTo ErrorHandler
    
    defCommonSettingsLanguage = defCommonPath & "\data\42SettingsLanguage.ini"
    defSelectedLanguageCode = Trim$(sReadINI("Language", "Default", defCommonSettingsLanguage))
    
    If Len(defSelectedLanguageCode) = 0 Then
        defSelectedLanguageCode = "en"
        sWriteINI2 "Language", "Default", defSelectedLanguageCode, defCommonSettingsLanguage
    End If
    
    If defSelectedLanguageCode = "hu" Then
        defLanguage = 0
        setLanguage (defLanguage)
    Else
        defLanguage = 1
        setLanguage (defLanguage)
    End If
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "readIniDefaultLanguage: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Public Sub readIniDatabase()
On Error GoTo ErrorHandler
    
    If sFileExist2(defCommonSettingsDatabase) = False Then
        Call MsgBox(sysCaptions_common_warning(9), vbCritical, "42NET")
        End
    End If
    
    defAdoMode = Trim$(sReadINI("Database", "Mode", defCommonSettingsDatabase))
    If defAdoMode <> "mssql" And defAdoMode <> "access" Then defAdoMode = "access"
    
    defAdoServerAltenative = checkNumeric(sReadINI("Database", "Server", INIFileNameCommon))    '42Player
   
    If defAdoServerAltenative > 1 Then
        defAdoServer = Trim$(sReadINI("Database", "Server" & defAdoServerAltenative, defCommonSettingsDatabase))
        defAdoInstance = Trim$(sReadINI("Database", "Instance" & defAdoServerAltenative, defCommonSettingsDatabase))
    Else
        defAdoServer = Trim$(sReadINI("Database", "Server", defCommonSettingsDatabase))
        defAdoInstance = Trim$(sReadINI("Database", "Instance", defCommonSettingsDatabase))
    End If
    
    defAdoMasterLogin = Trim$(sReadINI("Database", "MasterLogin", defCommonSettingsDatabase))
    defAdoMasterPassword = Trim$(sReadINI("Database", "MasterPassword", defCommonSettingsDatabase))
 
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "readIniDatabase: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub

Public Function showAdoError(selErrorNR As Long, selErrorString As String) As String
On Error GoTo ErrorHandler
    
    Dim str As String
    Dim ans As Integer
    Dim disableDatabaseActions As Boolean
    
    Select Case selErrorNR
        Case 3706
            str = "SQL SERVER: Please check Native Client Options (Provider not found)"
            disableDatabaseActions = True
        Case -2147467259
            If defAdoMode = "access" Then
                str = "Database is corrupted. Please contact system administrator!"
            Else
                str = "SQL SERVER: Error Locating SQL Server/Instance"
            End If
            disableDatabaseActions = True
        Case -2147217843
            str = "SQL SERVER: sikertelen hitelesítése"
        Case Else
            str = "AdoError: " & selErrorNR & "  " & selErrorString
    End Select
    
    If defApplicationName = "AdminTools" Then
        ans = MsgBox(str, vbOKOnly + vbCritical, "AdminTools")
        
        If ans = vbOK Then
            CloseConnection "songs", True
            CloseConnection "structure", True
            CloseConnection "commercials", True
            CloseConnection "news", True
            CloseConnection "playlist", True
            CloseConnection "airlog", True
        End If
        settingsIsLocal = True
        defForceDisableDatabaseActions = disableDatabaseActions
    End If
    
    Call ErrorLogWrite("ERR", str)
    

ExitFromFunction:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "showAdoError: " & Err.Number & "  " & Err.Description)
    Resume ExitFromFunction
End Function

Public Sub rollBackSelectedTransaction(ByVal databaseIS As String)
On Error GoTo ErrorHandler
    
    With frm42NETDatabase
        Select Case databaseIS
            Case "structure"
                .conSQLStructures.RollbackTrans
            Case "playlist"
                .conSQLPlaylist.RollbackTrans
        End Select
    End With
    
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "rollBackSelectedTransaction: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub initThisAdoConnection(ByVal databaseIS As String)
On Error GoTo ErrorHandler
    
    With frm42NETDatabase
        Select Case databaseIS
            Case "master"
                Set .conSQLMaster = New ADODB.Connection
            Case "songs"
                 Set .conSQLSongs = New ADODB.Connection
            Case "structure"
                Set .conSQLStructures = New ADODB.Connection
            Case "commercials"
                Set .conSQLCommercials = New ADODB.Connection
            Case "news"
                Set .conSQLNews = New ADODB.Connection
            Case "playlist"
                Set .conSQLPlaylist = New ADODB.Connection
            Case "airlog"
                Set .conSQLAirLog = New ADODB.Connection
            Case "player"
                Set .conSQLPlayer = New ADODB.Connection
            Case "local"
                Set .conSQLLocal = New ADODB.Connection
            
            '*******************************************************************************************
            '*** remote
            '*******************************************************************************************
            Case "songs-remote"
                Set .conSQLSongsRemote = New ADODB.Connection
            Case "structure-remote"
                Set .conSQLStructuresRemote = New ADODB.Connection
            Case "commercials-remote"
                Set .conSQLCommercialsRemote = New ADODB.Connection
            Case "news-remote"
                Set .conSQLNewsRemote = New ADODB.Connection
            Case "playlist-remote"
                Set .conSQLPlaylistRemote = New ADODB.Connection
            Case "airlog-remote"
                Set .conSQLAirLogRemote = New ADODB.Connection
        End Select
     End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "initThisAdoConnection: " & Err.Number & "  " & Err.Description)
End Sub


Public Sub closeAdoConnections(toCloseMaster As Boolean, _
                              toCloseSongs As Boolean, _
                              toCloseStructures As Boolean, _
                              toCloseCommercials As Boolean, _
                              toCloseNews As Boolean, _
                              toClosePlaylist As Boolean, _
                              toCloseAirLog As Boolean, toDestroy As Boolean)
On Error GoTo ErrorHandler

    If toCloseMaster = True Then CloseConnection "master", toDestroy
    If toCloseSongs = True Then CloseConnection "songs", toDestroy
    If toCloseStructures = True Then CloseConnection "structure", toDestroy
    If toCloseCommercials = True Then CloseConnection "commercials", toDestroy
    If toCloseNews = True Then CloseConnection "news", toDestroy
    If toClosePlaylist = True Then CloseConnection "playlist", toDestroy
    If toCloseAirLog = True Then CloseConnection "airlog", toDestroy

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "closeAdoConnections: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub CloseConnection(ByVal databaseIS As String, toDestroy As Boolean)
10    On Error GoTo ErrorHandler
          
20        With frm42NETDatabase
30            Select Case databaseIS
                  Case "master"
40                    If .conSQLMaster.State = adStateOpen Then .conSQLMaster.close
50                    If toDestroy = True Then Set .conSQLMaster = Nothing
60                Case "songs"
70                    If .conSQLSongs.State = adStateOpen Then .conSQLSongs.close
80                    If toDestroy = True Then Set .conSQLSongs = Nothing
90                Case "structure"
100                   If .conSQLStructures.State = adStateOpen Then .conSQLStructures.close
110                   If toDestroy = True Then Set .conSQLStructures = Nothing
120               Case "commercials"
130                   If .conSQLCommercials.State = adStateOpen Then .conSQLCommercials.close
140                   If toDestroy = True Then Set .conSQLCommercials = Nothing
150               Case "news"
160                   If .conSQLNews.State = adStateOpen Then .conSQLNews.close
170                   If toDestroy = True Then Set .conSQLNews = Nothing
180               Case "playlist"
190                   If .conSQLPlaylist.State = adStateOpen Then .conSQLPlaylist.close
200                   If toDestroy = True Then Set .conSQLPlaylist = Nothing
210               Case "airlog"
220                   If .conSQLAirLog.State = adStateOpen Then .conSQLAirLog.close
230                   If toDestroy = True Then Set .conSQLAirLog = Nothing
240               Case "player"
250                   If .conSQLPlayer.State = adStateOpen Then .conSQLPlayer.close
260                   If toDestroy = True Then Set .conSQLPlayer = Nothing
270               Case "local"
280                   If .conSQLLocal.State = adStateOpen Then .conSQLLocal.close
290                   If toDestroy = True Then Set .conSQLLocal = Nothing
                  '*******************************************************************************************
                  '*** remote
                  '*******************************************************************************************
300               Case "songs-remote"
310                   If .conSQLSongsRemote.State = adStateOpen Then .conSQLSongsRemote.close
320                   If toDestroy = True Then Set .conSQLSongsRemote = Nothing
330               Case "structure-remote"
340                   If .conSQLStructuresRemote.State = adStateOpen Then .conSQLStructuresRemote.close
350                   If toDestroy = True Then Set .conSQLStructuresRemote = Nothing
360               Case "commercials-remote"
370                   If .conSQLCommercialsRemote.State = adStateOpen Then .conSQLCommercialsRemote.close
380                   If toDestroy = True Then Set .conSQLCommercialsRemote = Nothing
390               Case "news-remote"
400                   If .conSQLNewsRemote.State = adStateOpen Then .conSQLNewsRemote.close
410                   If toDestroy = True Then Set .conSQLNewsRemote = Nothing
420               Case "playlist-remote"
430                   If .conSQLPlaylistRemote.State = adStateOpen Then .conSQLPlaylistRemote.close
440                   If toDestroy = True Then Set .conSQLPlaylistRemote = Nothing
450               Case "airlog-remote"
460                   If .conSQLAirLogRemote.State = adStateOpen Then .conSQLAirLogRemote.close
470                   If toDestroy = True Then Set .conSQLAirLogRemote = Nothing
480               Case Else
490                   Debug.Print "CloseConnection: unknown databaseis: " & databaseIS
500           End Select
510       End With
         
520   Exit Sub
ErrorHandler:
530       Call ErrorLogWrite("ERR", "CloseConnection: " & Err.Number & "  " & Err.Description & " " & databaseIS)
End Sub

Public Function openSQLconnectionSelected(databaseIS As String, selConnection As ADODB.Connection, connectAsMaster As Boolean) As Integer
10    On Error GoTo ErrorHandler
          
          Dim connString As String
          
20        If defForceDisableDatabaseActions = True Then
30            Call ErrorLogWrite("ERR", "Force disable database actions")
40            Exit Function
50        End If
          
60        If selConnection.State = 1 Then
70            openSQLconnectionSelected = 2 '" already connected"
80            Exit Function
90        End If
          
100       connString = createConnectionString(databaseIS, connectAsMaster)
          
          
120       Let selConnection.ConnectionString = connString
          'selConnection.CommandTimeout = 100
          
130       selConnection.Open
140       selConnection.CursorLocation = adUseClient
          
          
160       openSQLconnectionSelected = 1
                                  
170   Exit Function
ErrorHandler:
180       showAdoError Err.Number, databaseIS & " " & Err.Description
End Function

Public Function createConnectionString(databaseIS As String, connectAsMaster As Boolean) As String
On Error GoTo ErrorHandler
    
    Dim connString As String
    
    Dim databaseNameSQL As String
    Dim databaseFileSQL As String
    Dim databaseNameAccess As String
    Dim dataIsLocal As Boolean
    Dim userIDSQL As String
    Dim passwSQL As String
    Dim passwAccess As String
    
    If connectAsMaster = False Then
        userIDSQL = "d42user"
        passwSQL = "123456"
    Else
        userIDSQL = defAdoMasterLogin
        passwSQL = defAdoMasterPassword
    End If
    
        
    Select Case databaseIS
        Case "master"
            databaseNameSQL = "master"
        Case "songs", "song"
             databaseNameSQL = "d42Database"
             databaseNameAccess = defCommonPath & "database\42Database.mdb" 'defSongDatabase
             passwAccess = dbpMain
        Case "structure", "structures"
            databaseNameSQL = "d42Structure"
            databaseNameAccess = defCommonPath & "database\42Structure.mdb" 'defStructureDatabase
            passwAccess = dbpStructures
        Case "commercials"
            databaseNameSQL = "d42Commercials"
            databaseNameAccess = defCommonPath & "database\42Commertials.mdb" 'defAdMainDatabase
            passwAccess = dbpCommercials
        Case "news"
            databaseNameSQL = "d42News"
            databaseNameAccess = defCommonPath & "database\42News.mdb" 'defNewsMainDatabase
            passwAccess = dbpNews
        Case "playlist"
            databaseNameSQL = "d42Playlist"
            databaseNameAccess = defCommonPath & "database\42Playlist.mdb" 'defPlaylistDatabase
            passwAccess = dbpMain
        Case "airlog"
            databaseNameSQL = "d42AirLog"
            databaseNameAccess = defCommonPath & "database\42AirLog.mdb" 'defAirLogDatabase
            passwAccess = dbpAirLog
        Case "player"
            databaseNameSQL = "d42Player"
            'databaseNameAccess =
            passwAccess = dbpPlayer
        Case "local"
            dataIsLocal = True
            databaseNameAccess = defPlayerDatabase
            passwAccess = dbpPlayer
        '*******************************************************************************************
        '*** remote
        '*******************************************************************************************
        Case "songs-remote"
            databaseNameSQL = "d42Database"
            databaseNameAccess = defCommonRemotePath & "database\42Database.mdb" 'defSongDatabase
            passwAccess = dbpMain
        Case "structure-remote"
            databaseNameSQL = "d42Structure"
            databaseNameAccess = defCommonRemotePath & "database\42Structure.mdb" 'defStructureDatabase
            passwAccess = dbpStructures
        Case "commercials-remote"
            databaseNameSQL = "d42Commercials"
            databaseNameAccess = defCommonRemotePath & "database\42Commertials.mdb" 'defAdMainDatabase
            passwAccess = dbpCommercials
        Case "news-remote"
            databaseNameSQL = "d42News"
            databaseNameAccess = defCommonRemotePath & "database\42News.mdb" 'defNewsMainDatabase
            passwAccess = dbpNews
        Case "playlist-remote"
            databaseNameSQL = "d42Playlist"
            databaseNameAccess = defCommonRemotePath & "database\42Playlist.mdb" 'defPlaylistDatabase
            passwAccess = dbpMain
        Case "airlog-remote"
            databaseNameSQL = "d42AirLog"
            databaseNameAccess = defCommonRemotePath & "database\42AirLog.mdb" 'defAirLogDatabase
            passwAccess = dbpAirLog
        
        Case Else
            Debug.Print "createConnectionString: wrong caller name: " & databaseIS
    End Select
        
    If defAdoMode = "mssql" And databaseIS <> "local" Then
        connString = "Provider=SQLNCLI10;" _
                            & "Data Source=" & defAdoServer & "\" & defAdoInstance & ";" _
                            & "Initial Catalog=" & databaseNameSQL & ";" _
                            & "MARS Connection=True;" _
                            & "Persist Security Info=False;" _
                            & "User Id=" & userIDSQL & ";" _
                            & "Password=" & passwSQL ' & ";" _
                            '& "DataTypeCompatibility=80;" _
                            '& "MARS Connection=True;"
    Else
        
        ' coonction string for access mode and local database (player, playlisteditor selection, surfer)
        connString = "Provider=Microsoft.Jet.OLEDB.4.0;Data source=" & databaseNameAccess & ";" & _
                        "Jet OLEDB:Database Password=" & passwAccess
                        
        If Len(databaseNameAccess) = 0 Then Debug.Print databaseIS & " access database not found"
    End If
    
    ' mysql
    '"Provider=MSDASQL; DRIVER={MySQL ODBC 3.51Driver}; SERVER= localhost; DATABASE=Your_MySQL_Database; UID= Your_Username; PASSWORD=Your_Password; OPTION=3"
     
     'If databaseIs = "songs" Then connString = "MS Access;Database=" & defSongDatabase & ";Pwd=" & dbpMain
    createConnectionString = connString
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "createConnectionString: " & Err.Number & "  " & Err.Description)
End Function

Public Function checkSQLDatabase(databaseIS As String, Optional callerIS As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim isConnected As Boolean
    
    ' trick to check network
    'If DirExists(defCommonDataPath) = False Then
    If sFileExist(defCommonSettingsDatabase) = False Then
        CloseConnection databaseIS, False
        isUpdating = False
        Call ErrorLogWrite("CATCH - ERR", "Hálózati vagy Adatbázis probléma!" & vbNewLine & " Az adatbázis nem található!" & vbNewLine & "Ado mode not found!")
        Exit Function
    End If
    
    If defForceDisableDatabaseActions = True Then
        Call ErrorLogWrite("ERR", "Force disable database actions")
        Exit Function
    End If
    
    With frm42NETDatabase
        Select Case databaseIS
            Case "master"
                If .conSQLMaster.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLMaster, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "songs"
                ' if no connection
                If .conSQLSongs.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLSongs, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "structure"
                If .conSQLStructures.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLStructures, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "commercials"
                If .conSQLCommercials.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLCommercials, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "news"
                If .conSQLNews.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLNews, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "playlist"
                If .conSQLPlaylist.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLPlaylist, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "airlog"
                If .conSQLAirLog.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLAirLog, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "player"
                If .conSQLPlayer.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLPlayer, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "local"
                If .conSQLLocal.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLLocal, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            
            '*******************************************************************************************
            '*** remote
            '*******************************************************************************************
            Case "songs-remote"
                If .conSQLSongsRemote.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLSongsRemote, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "structure-remote"
                If .conSQLStructuresRemote.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLStructuresRemote, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "commercials-remote"
                If .conSQLCommercialsRemote.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLCommercialsRemote, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "news-remote"
                If .conSQLNewsRemote.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLNewsRemote, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "playlist-remote"
                If .conSQLPlaylistRemote.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLPlaylistRemote, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            Case "airlog-remote"
                If .conSQLAirLogRemote.State <> adStateOpen Then
                    If openSQLconnectionSelected(databaseIS, .conSQLAirLogRemote, False) = 1 Then isConnected = True
                Else
                    isConnected = True
                End If
            
            Case Else
                Debug.Print "checkSQLDatabase not valid caller"
        End Select
    End With
    
    checkSQLDatabase = isConnected
    
    If isConnected = False Then
        Call ErrorLogWrite("ERR", "check databasee: " & databaseIS)
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkSQLDatabase: " & databaseIS & " " & callerIS & " " & Err.Description & " " & Erl)
End Function

Public Sub setLocalDatabase(ByVal callerIS As String, ByVal secondStationNR As Integer)
On Error GoTo ErrorHandler

    Select Case callerIS
        Case "player"
            If secondStationNR > 0 Then
                defPlayerDatabase = defApplicationPath & "database\42PlayerLocal" & secondStationNR & ".mdb"
            Else
                defPlayerDatabase = defApplicationPath & "database\42PlayerLocal.mdb"
            End If
        Case "playlisteditor"
            defPlayerDatabase = defApplicationPath & "database\42LocalSelection.mdb"
        Case Else
            defPlayerDatabase = defApplicationPath & "database\42" & callerIS & ".mdb"
    End Select
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLocalDatabase: " & callerIS & " " & Err.Description & " " & Erl)
End Sub
    
Public Sub executeQuery_SQL(ByVal databaseIS As String, query As String, Optional execNoRecords As Boolean)
On Error GoTo ErrorHandler
    
    If defForceDisableDatabaseActions = True Then
        Call ErrorLogWrite("ERR", "Force disable database actions")
        Exit Sub
    End If
    
    If checkSQLDatabase(databaseIS) = False Then Exit Sub
    
    With frm42NETDatabase
        If execNoRecords = True Then
            Select Case databaseIS
                Case "master"
                    .conSQLMaster.Execute query, adExecuteNoRecords
                Case "songs"
                    .conSQLSongs.Execute query, adExecuteNoRecords
                Case "structure", "structures"  ' if missed
                    .conSQLStructures.Execute query, adExecuteNoRecords
                Case "commercials"
                    .conSQLCommercials.Execute query, adExecuteNoRecords
                Case "news"
                    .conSQLNews.Execute query, adExecuteNoRecords
                Case "playlist"
                     .conSQLPlaylist.Execute query, adExecuteNoRecords
                Case "airlog"
                     .conSQLAirLog.Execute query, adExecuteNoRecords
                Case "player"
                     .conSQLPlayer.Execute query, adExecuteNoRecords
                Case "local"
                     .conSQLLocal.Execute query, adExecuteNoRecords
                '*******************************************************************************************
                '*** remote
                '*******************************************************************************************
                Case "songs-remote"
                    .conSQLSongsRemote.Execute query, adExecuteNoRecords
                Case "structure-remote"
                    .conSQLStructuresRemote.Execute query, adExecuteNoRecords
                Case "commercials-remote"
                    .conSQLCommercialsRemote.Execute query, adExecuteNoRecords
                Case "news-remote"
                    .conSQLNewsRemote.Execute query, adExecuteNoRecords
                Case "playlist-remote"
                    .conSQLPlaylistRemote.Execute query, adExecuteNoRecords
                Case "airlog-remote"
                    .conSQLAirLogRemote.Execute query, adExecuteNoRecords
                Case Else
                    Debug.Print "executeQuery_SQL: bad caller " & databaseIS
            End Select
        Else
            Select Case databaseIS
                Case "master"
                    .conSQLMaster.Execute query
                Case "songs"
                    .conSQLSongs.Execute query
                Case "structure", "structures"
                    .conSQLStructures.Execute query
                Case "commercials"
                    .conSQLCommercials.Execute query
                Case "news"
                    .conSQLNews.Execute query
                Case "playlist"
                     .conSQLPlaylist.Execute query
                Case "airlog"
                     .conSQLAirLog.Execute query
                Case "player"
                     .conSQLPlayer.Execute query
                Case "local"
                     .conSQLLocal.Execute query
                '*******************************************************************************************
                '*** remote
                '*******************************************************************************************
                Case "songs-remote"
                    .conSQLSongsRemote.Execute query
                Case "structure-remote"
                    .conSQLStructuresRemote.Execute query
                Case "commercials-remote"
                    .conSQLCommercialsRemote.Execute query
                Case "news-remote"
                    .conSQLNewsRemote.Execute query
                Case "playlist-remote"
                    .conSQLPlaylistRemote.Execute query
                Case "airlog-remote"
                    .conSQLAirLogRemote.Execute query
                Case Else
                    Debug.Print "executeQuery_SQL: bad caller " & databaseIS
            End Select
        End If
    End With
    
Exit Sub
ErrorHandler:
    If App.LogMode = 0 Then Debug.Print query
    'If Err.Number <> -2147217873 Then ' violation of Primary key
    Call ErrorLogWrite("ERR", "executeQuery_SQL: " & Err.Number & "  " & Err.Description & " " & query)
    'End If
End Sub

Public Function setSelectionTableName(ByVal targetRadio As String, tableIs As String) As String
On Error GoTo ErrorHandler
    
    Dim str As String
    
    Select Case tableIs
        Case "air-song"
            str = "air_" & targetRadio & "_song"
        Case "air-performer"
            str = "air_" & targetRadio & "_performer"
        Case "sel-song"
            str = "selector_" & targetRadio & "_song"
        Case "sel-performer"
            str = "selector_" & targetRadio & "_performer"
        Case "commercials"
            str = "air_" & targetRadio & "_comm"
        Case "jingle"
            str = "air_" & targetRadio & "_jingle"
        Case "voice"
            str = "air_" & targetRadio & "_voice"
        Case Else
            Debug.Print "setSelectionTableName wrong parameter: " & tableIs
    End Select
    
    setSelectionTableName = str

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "setSelectionTableName: " & Err.Number & "  " & Err.Description)
End Function

Public Function getMaxIDOfTable(caller As String, databaseConnection As ADODB.Connection, selTable As String) As Long
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim ID As Long
    
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    
    rs.Open "SELECT MAX(ID) FROM " & selTable, databaseConnection, adOpenForwardOnly, adLockReadOnly
    ID = rs(0)
    
    rs.close
    Set rs = Nothing
    
    getMaxIDOfTable = ID
    
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Ads getMaxIDOfTable: " & Err.Number & "  " & Err.Description & Erl)
    Set rs = Nothing
End Function


'Public Function checkDatabase_songslocalselection() As Boolean
'On Error GoTo ErrorHandler
'
'    If sFileExist(defSongDatabaseLocalSelection) = False Then
'        Call ErrorLogWrite("CATCH - ERR", "Hálózati vagy Adatbázis probléma!" & vbNewLine & " A helyi hanganyagok adatbázis nem található!")
'        Exit Function
'    End If
'
'    checkDatabase_songslocalselection = True
'
'Exit Function
'ErrorHandler:
'    Call ErrorLogWrite("ERR", "editor checkDatabase_songslocalselection: " & Err.Number & " " & Erl)
'End Function

'*************************************************************************************************************
'*************************************************************************************************************
'*************************************************************************************************************
' *** check functions
'*************************************************************************************************************
'*************************************************************************************************************
'*************************************************************************************************************
Public Function TableExistsUniversal(databaseIS As String, selTable As String) As Boolean
On Error GoTo ErrorHandler
    
    If checkSQLDatabase(databaseIS) = False Then Exit Function
    
    If defAdoMode = "mssql" Then
        TableExistsUniversal = TableExists_SQL(databaseIS, selTable)
    Else
        TableExistsUniversal = TableExists_Access(databaseIS, selTable)
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "TableExistsUniversal: " & Err.Description & " " & selTable)
End Function

Public Function TableExists_SQL(databaseIS As String, selTableName As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    
    Set cmd = New ADODB.Command
    
    Dim databaseName As String
    Dim tableFound As Boolean
    
    With cmd
        Select Case databaseIS
            Case "songs"
                .ActiveConnection = frm42NETDatabase.conSQLSongs
                databaseName = "d42Database"
            Case "structure"
                .ActiveConnection = frm42NETDatabase.conSQLStructures
                databaseName = "d42Structure"
            Case "commercials"
                .ActiveConnection = frm42NETDatabase.conSQLCommercials
                databaseName = "d42Commercials"
            Case "news"
                .ActiveConnection = frm42NETDatabase.conSQLNews
                databaseName = "d42News"
            Case "playlist"
                .ActiveConnection = frm42NETDatabase.conSQLPlaylist
                databaseName = "d42Playlist"
            Case "airlog"
                .ActiveConnection = frm42NETDatabase.conSQLAirLog
                databaseName = "d42AirLog"
                
            '*******************************************************************************************
            '*** remote
            '*******************************************************************************************
            Case "songs-remote"
                .ActiveConnection = frm42NETDatabase.conSQLSongsRemote
                databaseName = "d42Database"
            Case "structure-remote"
                .ActiveConnection = frm42NETDatabase.conSQLStructuresRemote
                databaseName = "d42Structure"
            Case "commercials-remote"
                .ActiveConnection = frm42NETDatabase.conSQLCommercialsRemote
                databaseName = "d42Commercials"
            Case "news-remote"
                .ActiveConnection = frm42NETDatabase.conSQLNewsRemote
                databaseName = "d42News"
            Case "playlist-remote"
                .ActiveConnection = frm42NETDatabase.conSQLPlaylistRemote
                databaseName = "d42Playlist"
            Case "airlog-remote"
                .ActiveConnection = frm42NETDatabase.conSQLAirLogRemote
                databaseName = "d42AirLog"
        End Select
        
        .commandText = "SELECT top 1 * FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_CATALOG = '" & databaseName & "' AND TABLE_SCHEMA = 'dbo' AND TABLE_NAME = '" & selTableName & "'"
    End With
    
    Set rs = New ADODB.Recordset
    Set rs = cmd.Execute

    
    If rs.RecordCount > 0 Then
        TableExists_SQL = True
        
        rs.close
        Set rs = Nothing
    
        Set cmd = Nothing
        Exit Function
    End If
    
    If Not rs.EOF Then rs.MoveFirst
     
    Do While Not rs.EOF
        DoEvents
        tableFound = True
        rs.MoveNext
    Loop
    
    TableExists_SQL = tableFound
    
    rs.close
    Set rs = Nothing
    
    Set cmd = Nothing

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "TableExists_SQL" & " " & Err.Description & " " & Erl)
    Set rs = Nothing
    Set cmd = Nothing
End Function

Public Function TableExists_Access(databaseIS As String, selTableName As String) As Boolean
On Error GoTo ErrorHandler


    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    
    Set cmd = New ADODB.Command
    
    With cmd
        Select Case databaseIS
            Case "songs"
                .ActiveConnection = frm42NETDatabase.conSQLSongs
            Case "structure"
                .ActiveConnection = frm42NETDatabase.conSQLStructures
            Case "commercials"
                .ActiveConnection = frm42NETDatabase.conSQLCommercials
            Case "news"
                .ActiveConnection = frm42NETDatabase.conSQLNews
            Case "playlist"
                .ActiveConnection = frm42NETDatabase.conSQLPlaylist
            Case "airlog"
                .ActiveConnection = frm42NETDatabase.conSQLAirLog
            
            '*******************************************************************************************
            '*** remote
            '*******************************************************************************************
            Case "songs-remote"
                .ActiveConnection = frm42NETDatabase.conSQLSongsRemote
            Case "structure-remote"
                .ActiveConnection = frm42NETDatabase.conSQLStructuresRemote
            Case "commercials-remote"
                .ActiveConnection = frm42NETDatabase.conSQLCommercialsRemote
            Case "news-remote"
                .ActiveConnection = frm42NETDatabase.conSQLNewsRemote
            Case "playlist-remote"
                .ActiveConnection = frm42NETDatabase.conSQLPlaylistRemote
            Case "airlog-remote"
                .ActiveConnection = frm42NETDatabase.conSQLAirLogRemote
        End Select
        
        .commandText = "SELECT top 1 * FROM " & selTableName
    End With
    
    Set rs = New ADODB.Recordset
    Set rs = cmd.Execute
    
    TableExists_Access = True
    
    rs.close
    Set rs = Nothing
    
    Set cmd = Nothing
    
Exit_For:
    Set rs = Nothing
    Set cmd = Nothing
Exit Function
ErrorHandler:
    GoTo Exit_For
End Function

Public Function TableExists_ClosedDatabase_ADO(ByVal databaseName As String, dbPassword As String, strTable As String) As Boolean
On Error GoTo ErrorHandler

    Dim db As ADODB.Connection
    Dim rs As ADODB.Recordset
      
    Set db = New ADODB.Connection
    
    db.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data source=" & databaseName & ";" & _
                                "Jet OLEDB:Database Password=" & dbPassword
    
    db.Open
    Set rs = New Recordset
    rs.Open "SELECT top 1 * FROM " & strTable, db, adOpenStatic, adLockReadOnly
      
    TableExists_ClosedDatabase_ADO = True
  
Exit_For:
    If rs.State = adStateOpen Then rs.close
    Set rs = Nothing
    If db.State = adStateOpen Then db.close
    Set db = Nothing
  
Exit Function
ErrorHandler:
    GoTo Exit_For
End Function
'
Public Function TableFieldExistsUniversal(databaseIS As String, selTable As String, selField As String) As Boolean
On Error GoTo ErrorHandler

    If checkSQLDatabase(databaseIS) = False Then Exit Function

    If defAdoMode = "mssql" Then
        TableFieldExistsUniversal = TableFieldExists_SQL(databaseIS, selTable, selField)
    Else
        TableFieldExistsUniversal = TableFieldExists_Access(databaseIS, selTable, selField)
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "TableFieldExistsUniversal: " & Err.Description & " " & selTable)
End Function

Public Function TableFieldExists_SQL(databaseIS As String, selTableName As String, selFieldName As String) As Boolean
On Error GoTo ErrorHandler
    
    On Error GoTo ErrorHandler
    
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    
    Set cmd = New ADODB.Command
    
    Dim databaseName As String
    Dim fieldFound As Boolean
    
    With cmd
        Select Case databaseIS
            Case "songs"
                .ActiveConnection = frm42NETDatabase.conSQLSongs
                databaseName = "d42Database"
            Case "structure"
                .ActiveConnection = frm42NETDatabase.conSQLStructures
                databaseName = "d42Structure"
            Case "commercials"
                .ActiveConnection = frm42NETDatabase.conSQLCommercials
                databaseName = "d42Commercials"
            Case "news"
                .ActiveConnection = frm42NETDatabase.conSQLNews
                databaseName = "d42News"
            Case "playlist"
                .ActiveConnection = frm42NETDatabase.conSQLPlaylist
                databaseName = "d42Playlist"
            Case "airlog"
                .ActiveConnection = frm42NETDatabase.conSQLAirLog
                databaseName = "d42AirLog"
        End Select
        .commandText = "SELECT top 1 * FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_CATALOG = '" & databaseName & "' AND TABLE_SCHEMA = 'dbo' AND TABLE_NAME = '" & selTableName & "' AND COLUMN_NAME = '" & selFieldName & "'"
    End With
    
    Set rs = New ADODB.Recordset
    Set rs = cmd.Execute
    
    If rs.RecordCount > 0 Then
        TableFieldExists_SQL = True
        
        rs.close
        Set rs = Nothing
    
        Set cmd = Nothing
        Exit Function
    End If
    
    If Not rs.EOF Then rs.MoveFirst
     
    Do While Not rs.EOF
        DoEvents
        fieldFound = True
        rs.MoveNext
    Loop
    
    TableFieldExists_SQL = fieldFound
    
    rs.close
    Set rs = Nothing
    
    Set cmd = Nothing

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "TableFieldExists_SQL" & " " & Err.Description & " " & Erl)
    Set rs = Nothing
    Set cmd = Nothing
End Function

Public Function TableFieldExists_Access(databaseIS As String, selTableName As String, selFieldName As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    
    ' Use OpenSchema and get the table names.
    ' The final argument in the parameter array ' gives the table's name.
    Select Case databaseIS
        Case "songs"
            Set rs = frm42NETDatabase.conSQLSongs.OpenSchema(adSchemaColumns, Array(Empty, Empty, selTableName))
        Case "structure"
            Set rs = frm42NETDatabase.conSQLStructures.OpenSchema(adSchemaColumns, Array(Empty, Empty, selTableName))
        Case "commercials"
            Set rs = frm42NETDatabase.conSQLCommercials.OpenSchema(adSchemaColumns, Array(Empty, Empty, selTableName))
        Case "news"
            Set rs = frm42NETDatabase.conSQLNews.OpenSchema(adSchemaColumns, Array(Empty, Empty, selTableName))
        Case "playlist"
            Set rs = frm42NETDatabase.conSQLPlaylist.OpenSchema(adSchemaColumns, Array(Empty, Empty, selTableName))
        Case "airlog"
            Set rs = frm42NETDatabase.conSQLAirLog.OpenSchema(adSchemaColumns, Array(Empty, Empty, selTableName))
        Case Else
            Debug.Print "TableFieldExists_Access wrong caller name"
    End Select

    Do While Not rs.EOF
        If rs!COLUMN_NAME = selFieldName Then
            TableFieldExists_Access = True
            Exit Do
        End If
        rs.MoveNext
    Loop

    rs.close
    Set rs = Nothing

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "TableFieldExists_Access: " & Err.Description & " " & selFieldName)
End Function

Public Sub TableAddColumnUniversal(databaseIS As String, selTable As String, selFieldSpecification As String)
On Error GoTo ErrorHandler
    
    Dim query As String
    
    If checkSQLDatabase(databaseIS) = False Then Exit Sub
    
    If defAdoMode = "mssql" Then
        query = "ALTER TABLE " & selTable & " ADD " & selFieldSpecification
    Else
        query = "ALTER TABLE " & selTable & " ADD COLUMN " & selFieldSpecification
    End If
     
    executeQuery_SQL databaseIS, query, True
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "TableAddColumnUniversal: " & Err.Description & " " & selFieldSpecification)
End Sub

Public Sub TableDropColumnUniversal(databaseIS As String, selTable As String, droppedField As String)
On Error GoTo ErrorHandler
    
    Dim query As String
    
    If checkSQLDatabase(databaseIS) = False Then Exit Sub
    
    If defAdoMode = "mssql" Then
        query = "ALTER TABLE " & selTable & " DROP COLUMN " & droppedField
    Else
        query = "ALTER TABLE " & selTable & " DROP COLUMN " & droppedField
    End If
    
    executeQuery_SQL databaseIS, query
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "TableDropColumnUniversal: " & Err.Description & " " & droppedField)
End Sub

Public Sub addTableColumn_ClosedDatabase_ADO(databaseName As String, dbPassword As String, tableName As String, columnName As String, columnType As String, defaultValue As String)
On Error GoTo ErrorHandler

    Dim conn As ADODB.Connection
    Dim query As String

    ' Open the connection.
    Set conn = New ADODB.Connection
    conn.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data source=" & databaseName & ";" & _
              "Jet OLEDB:Database Password=" & dbPassword
    
    conn.Open

    query = "ALTER TABLE " & tableName & " ADD COLUMN " & columnName & " " & columnType
    If Len(Trim$(defaultValue)) > 0 Then query = query & " DEFAULT " & defaultValue
    
    conn.Execute query
    conn.close
    Set conn = Nothing

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "addTableColumn_ClosedDatabase_ADO: " & Err.Number & "  " & Err.Description & " column: " & columnName & " " & Erl)
    Set conn = Nothing
End Sub

Public Function convertSQLField(explicitMode As String, ByVal selFieldTitle As String, ByVal selType As String, ByVal selLength As Integer, selNotNull As String, selDefaultValue As String) As String
On Error GoTo ErrorHandler
    
    Dim str As String
    Dim thisMode As String
    
    If Len(explicitMode) > 0 Then
        thisMode = explicitMode
    Else
        thisMode = defAdoMode
    End If
    
    If thisMode = "mssql" Then
        Select Case selType
            Case "identity"
                str = selFieldTitle & " INT IDENTITY PRIMARY KEY"
            Case "varchar"
                str = selFieldTitle & " " & "varchar(" & selLength & ")"
            Case "long"
                str = selFieldTitle & " " & "int " & selNotNull
            Case "integer"
                str = selFieldTitle & " " & "smallint " & selNotNull
            Case "smallinteger", "byte"
                str = selFieldTitle & " " & "tinyint " & selNotNull
            Case "longtext"
                str = selFieldTitle & " " & "text"
            Case "longbinary"
                str = selFieldTitle & " " & "image"
            Case "currency"
                str = selFieldTitle & " " & "money" '(+922,337,203,685,477.5807) or smallmoney (+214,748.3647)
            Case "single"
                str = selFieldTitle & " " & "real " & selNotNull
            Case "boolean"
              
        End Select
        
    Else
        Select Case selType
            Case "identity"
                str = selFieldTitle & " " & "AUTOINCREMENT primary key"
            Case "varchar"
                str = selFieldTitle & " " & "STRING(" & selLength & ")"
            Case "long"
                str = selFieldTitle & " " & "INTEGER4" & " " & selNotNull & " " & selDefaultValue
            Case "integer"
                str = selFieldTitle & " " & "INTEGER2" & " " & selNotNull & " " & selDefaultValue
            Case "smallinteger", "byte"
                str = selFieldTitle & " " & "INTEGER1" & " " & selNotNull & " " & selDefaultValue
            Case "longtext"
                str = selFieldTitle & " " & "LONGTEXT"
            Case "longbinary"
                str = selFieldTitle & " " & "OLEObject"
            Case "currency"
                str = selFieldTitle & " " & "Currency"
            Case "single"
                str = selFieldTitle & " " & "Single" & " " & selNotNull & " " & selDefaultValue
            Case "boolean"
            
        End Select
        
    End If
    
    convertSQLField = Trim$(str)
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "convertSQLField: " & Err.Number & "  " & Err.Description)
End Function

