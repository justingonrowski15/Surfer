Option Explicit On
Option Strict Off

Imports System.Data
Imports System.Data.SqlClient
Imports System.Diagnostics.Eventing
Imports System.Text
Imports _42NET.Common.Configuration.IniSetting
Imports _42NET.Common.Database
Imports _42NET.Common.Database.d42CommercialsTables
Imports _42NET.Common.Database.d42DatabaseTables
Imports _42NET.Common.Database.d42NewsTables
Imports _42NET.Common.Database.d42StructureTables
Imports _42NET.Common.Database.Helper
Imports _42NET.Common.Database.Helper.MSSQLDatabaseHelper.Databases.Database
Imports _42NET.Common.Functions.Extensions
Imports MySql.Data.MySqlClient

Module modComFunctionsDatabase
    Public Sub showAdoError(ByVal selErrorNR As Integer, ByVal selErrorString As String, ByVal callerIs As String)

        Dim str_Renamed As String
        Dim ans As Short
        Dim disableDatabaseActions As Boolean

        Try
            Select Case selErrorNR
                Case 3706
                    str_Renamed = "SQL SERVER: Please check Native Client Options " & selErrorString
                    disableDatabaseActions = True
                Case -2147467259
                    If Application.Settings.NewIniHelper.CommonData.SettingDatabaseIni.Database.Mode = "access" Then
                        str_Renamed = "Database is corrupted. Please contact system administrator! " & selErrorString
                    Else
                        str_Renamed = "SQL SERVER: Error Locating SQL Server/Instance " & selErrorString
                    End If
                    disableDatabaseActions = True
                Case -2147217843
                    str_Renamed = "SQL SERVER: sikertelen hitelesítése " & selErrorString
                Case Else
                    str_Renamed = "AdoError: " & selErrorNR & "  " & selErrorString
            End Select

            If defApplicationName = "AdminTools" Then
                ans = MsgBox(str_Renamed, MsgBoxStyle.OkOnly + MsgBoxStyle.Critical, "AdminTools")

                If ans = MsgBoxResult.Ok Then
                    CloseConnection("songs", True)
                    CloseConnection("structure", True)
                    CloseConnection("commercials", True)
                    CloseConnection("news", True)
                    CloseConnection("playlist", True)
                    CloseConnection("airlog", True)
                End If
                settingsIsLocal = True
                defForceDisableDatabaseActions = disableDatabaseActions
            End If

            Call clsComLog.ErrorLogWrite("ERR", "showAdoError " & callerIs & ": " & str_Renamed)

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "showAdoError: " & callerIs & ": " & ex.ToString)
        End Try
    End Sub

    Public Sub CloseConnection(ByVal databaseIS As String, ByRef toDestroy As Boolean)

        Try
            Select Case databaseIS
                '*******************************************************************************************
                '*** MSSQL Native
                '*******************************************************************************************
                Case dbSongsSQLNative
                    If conSQLSongsNative IsNot Nothing Then
                        conSQLSongsNative.Close()
                        If True = toDestroy Then
                            conSQLSongsNative.Dispose()
                            conSQLSongsNative = Nothing
                        End If
                    End If
                Case dbStructuresNative
                    If conSQLStructuresNative IsNot Nothing Then
                        conSQLStructuresNative.Close()
                        If True = toDestroy Then
                            conSQLStructuresNative.Dispose()
                            conSQLStructuresNative = Nothing
                        End If
                    End If
                Case dbCommercialsNative
                    If conSQLCommercialsNative IsNot Nothing Then
                        conSQLCommercialsNative.Close()
                        If True = toDestroy Then
                            conSQLCommercialsNative.Dispose()
                            conSQLCommercialsNative = Nothing
                        End If
                    End If
                Case dbNewsNative
                    If conSQLNewsNative IsNot Nothing Then
                        conSQLNewsNative.Close()
                        If True = toDestroy Then
                            conSQLNewsNative.Dispose()
                            conSQLNewsNative = Nothing
                        End If
                    End If
                Case dbPlaylistNative
                    If conSQLPlaylistNative IsNot Nothing Then
                        conSQLPlaylistNative.Close()
                        If True = toDestroy Then
                            conSQLPlaylistNative.Dispose()
                            conSQLPlaylistNative = Nothing
                        End If
                    End If
                Case dbAirlogNative
                    If conSQLAirlogNative IsNot Nothing Then
                        conSQLAirlogNative.Close()
                        If True = toDestroy Then
                            conSQLAirlogNative.Dispose()
                            conSQLAirlogNative = Nothing
                        End If
                    End If
                Case Else
                    Call clsComLog.ErrorLogWrite("ERR", "CloseConnection unknown databaseis: " & databaseIS)
            End Select

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "CloseConnection: " & ex.ToString)
        End Try
    End Sub

    Public Function openSQLconnectionSelectedNative(ByRef databaseIS As String, ByRef selConnection As SqlConnection, ByRef connectAsMaster As Boolean) As Short

        Dim connString As String = ""

        Try

            If defForceDisableDatabaseActions = True Then
                Call clsComLog.ErrorLogWrite("ERR", "Force disable database actions")
                Return 0
                Exit Function
            End If

            If selConnection.State = System.Data.ConnectionState.Open Then
                Return 2 '" already connected"
                Exit Function
            End If

            connString = createConnectionString(databaseIS, connectAsMaster, dbConnectionTypeSQLNative)

            selConnection.ConnectionString = connString
            selConnection.Open()

            Return 1

        Catch ex As Exception
            'Debug.Print(ex.ToString)
            showAdoError(0, databaseIS & " " & ex.ToString, "openSQLconnectionSelected " & " " & connString)
            CloseSelectedDatabaseOnError(databaseIS)
            Return 0
        End Try
    End Function

    Private Sub CloseSelectedDatabaseOnError(ByVal databaseIs As String)
        Try
            CloseConnection(databaseIs, False)
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "CloseSelectedDatabaseOnError: database: " & databaseIs & " " & ex.ToString)
        End Try
    End Sub

    Public Function createConnectionString(ByRef databaseIS As String, ByRef connectAsMaster As Boolean, ByRef p_connectionType As String) As String

        Dim connString As String

        Dim databaseNameSQL As String
        Dim databaseNameAccess As String
        Dim dataIsLocal As Boolean
        Dim userIDSQL As String
        Dim passwSQL As String
        Dim passwAccess As String

        Try
            If connectAsMaster = False Then
                userIDSQL = "d42user"
                passwSQL = "123456"
            Else
                userIDSQL = Application.Settings.NewIniHelper.CommonData.SettingDatabaseIni.Database.MasterLogin
                passwSQL = Application.Settings.NewIniHelper.CommonData.SettingDatabaseIni.Database.MasterPassword
            End If

            Select Case databaseIS
                Case "master", "ole-master"
                    databaseNameSQL = "master"
                    databaseNameAccess = ""
                    passwAccess = ""
                Case "songs", "song", "ole-songs", dbSongsSQLNative
                    databaseNameSQL = "d42Database"
                    databaseNameAccess = defCommonPath & "database\42Database.mdb" 'defSongDatabase
                    passwAccess = dbpMain
                Case "structure", "structures", "ole-structure", dbStructuresNative
                    databaseNameSQL = "d42Structure"
                    databaseNameAccess = defCommonPath & "database\42Structure.mdb" 'defStructureDatabase
                    passwAccess = dbpStructures
                Case "commercials", "ole-commercials", dbCommercialsNative
                    databaseNameSQL = "d42Commercials"
                    databaseNameAccess = defCommonPath & "database\42Commertials.mdb" 'defAdMainDatabase
                    passwAccess = dbpCommercials
                Case "news", "ole-news", dbNewsNative
                    databaseNameSQL = "d42News"
                    databaseNameAccess = defCommonPath & "database\42News.mdb" 'defNewsMainDatabase
                    passwAccess = dbpNews
                Case "playlist", "ole-playlist", dbPlaylistNative
                    databaseNameSQL = "d42Playlist"
                    databaseNameAccess = defCommonPath & "database\42Playlist.mdb" 'defPlaylistDatabase
                    passwAccess = dbpMain
                Case "airlog", "ole-airlog", dbAirlogNative
                    databaseNameSQL = "d42AirLog"
                    databaseNameAccess = defCommonPath & "database\42AirLog.mdb" 'defAirLogDatabase
                    passwAccess = dbpAirLog
                Case "player"
                    databaseNameSQL = "d42Player"
                    databaseNameAccess = ""
                    passwAccess = dbpPlayer
                Case "local"
                    databaseNameSQL = ""
                    dataIsLocal = True
                    databaseNameAccess = ""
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
                    databaseNameSQL = ""
                    databaseNameAccess = ""
                    passwAccess = ""
                    Debug.Print("createConnectionString: wrong caller name: " & databaseIS)
            End Select

            If p_connectionType = "mssql" And databaseIS <> "local" Then
                connString = "Provider=SQLNCLI10;" &
                             "Data Source=" & Application.Settings.NewIniHelper.CommonData.SettingDatabaseIni.Database.Server & "\" & Application.Settings.NewIniHelper.CommonData.SettingDatabaseIni.Database.Instance & ";" &
                             "Initial Catalog=" & databaseNameSQL & ";" &
                             "MARS Connection=True;" &
                             "Persist Security Info=False;" &
                             "User Id=" & userIDSQL & ";" &
                             "Password=" & passwSQL ' & ";" |                            '& "DataTypeCompatibility=80;" |                            '& "MARS Connection=True;"
            ElseIf p_connectionType = dbConnectionTypeSQLNative And databaseIS <> "local" Then
                ' TODO: add the connectionstring constructor from the MSSQLDatabaseHelper
                connString = "Server=" & Application.Settings.NewIniHelper.CommonData.SettingDatabaseIni.Database.Server & "\" & Application.Settings.NewIniHelper.CommonData.SettingDatabaseIni.Database.Instance &
                             ";Database=" & databaseNameSQL &
                             ";User Id=" & userIDSQL &
                             ";Password=" & passwSQL &
                             ";MultipleActiveResultSets=True"
            Else
                ' coonction string for access mode and local database (player, playlisteditor selection, surfer)
                connString = "Provider=Microsoft.Jet.OLEDB.4.0;Data source=" & databaseNameAccess & ";" & "Jet OLEDB:Database Password=" & passwAccess

                If Len(databaseNameAccess) = 0 Then Debug.Print(databaseIS & " access database not found")
            End If

            ' mysql
            '"Provider=MSDASQL; DRIVER={MySQL ODBC 3.51Driver}; SERVER= localhost; DATABASE=Your_MySQL_Database; UID= Your_Username; PASSWORD=Your_Password; OPTION=3"

            'If databaseIs = "songs" Then connString = "MS Access;Database=" & defSongDatabase & ";Pwd=" & dbpMain
            Return connString
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "createConnectionString: database: " & databaseIS & " " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function checkSQLDatabase(ByRef databaseIS As String) As Boolean

        Dim isConnected As Boolean

        Try
            ' trick to check network
            'If DirExists(defCommonDataPath) = False Then
            If sFileExist2(defCommonSettingsDatabase) = False Then
                CloseConnection(databaseIS, False)
                isUpdating = False
                Call clsComLog.ErrorLogWrite("CATCH - ERR", "Hálózati vagy  Adatbázis probléma!" & vbNewLine & " Az adatbázis nem található!" & vbNewLine & "Ado mode not found!")
                Return False
                Exit Function
            End If

            If defForceDisableDatabaseActions = True Then
                Call clsComLog.ErrorLogWrite("ERR", "Force disable database actions")
                Return False
                Exit Function
            End If

            Select Case databaseIS
                '*******************************************************************************************
                '*** Native SQL server
                '*******************************************************************************************
                Case dbSongsSQLNative
                    ' if no connection
                    If conSQLSongsNative.State <> System.Data.ConnectionState.Open Then
                        If openSQLconnectionSelectedNative(databaseIS, conSQLSongsNative, False) = 1 Then
                            isConnected = True
                        End If
                    Else
                        isConnected = True
                    End If
                Case dbStructuresNative
                    ' if no connection
                    If conSQLStructuresNative.State <> System.Data.ConnectionState.Open Then
                        If openSQLconnectionSelectedNative(databaseIS, conSQLStructuresNative, False) = 1 Then
                            isConnected = True
                        End If
                    Else
                        isConnected = True
                    End If
                Case dbCommercialsNative
                    ' if no connection
                    If conSQLCommercialsNative.State <> System.Data.ConnectionState.Open Then
                        If openSQLconnectionSelectedNative(databaseIS, conSQLCommercialsNative, False) = 1 Then
                            isConnected = True
                        End If
                    Else
                        isConnected = True
                    End If
                Case dbNewsNative
                    ' if no connection
                    If conSQLNewsNative.State <> System.Data.ConnectionState.Open Then
                        If openSQLconnectionSelectedNative(databaseIS, conSQLNewsNative, False) = 1 Then
                            isConnected = True
                        End If
                    Else
                        isConnected = True
                    End If
                Case dbPlaylistNative
                    ' if no connection
                    If conSQLPlaylistNative.State <> System.Data.ConnectionState.Open Then
                        If openSQLconnectionSelectedNative(databaseIS, conSQLPlaylistNative, False) = 1 Then
                            isConnected = True
                        End If
                    Else
                        isConnected = True
                    End If
                Case dbAirlogNative
                    ' if no connection
                    If conSQLAirlogNative.State <> System.Data.ConnectionState.Open Then
                        If openSQLconnectionSelectedNative(databaseIS, conSQLAirlogNative, False) = 1 Then
                            isConnected = True
                        End If
                    Else
                        isConnected = True
                    End If

                Case Else
                    Call clsComLog.ErrorLogWrite("ERR", "checkSQLDatabase not valid caller")
                    'Debug.Print("checkSQLDatabase not valid caller")
            End Select

            If isConnected = False Then Call clsComLog.ErrorLogWrite("ERR", "check database: " & databaseIS)

            Return isConnected

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "createConnectionString: " & ex.ToString)
            Return ""
        End Try
    End Function

    ' TODO: remove this function
    Public Function setSelectionTableName(ByVal targetRadio As String, ByRef tableIs As String) As String

        'UPGRADE_NOTE: str was upgraded to str_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
        Dim str_Renamed As String

        Try
            Select Case tableIs
                Case c_selWhatAirSong
                    str_Renamed = "air_" & targetRadio & "_song"
                Case c_selWhatAirPerformer
                    str_Renamed = "air_" & targetRadio & "_performer"
                Case c_selWhatSelSong
                    str_Renamed = "selector_" & targetRadio & "_song"
                Case c_selWhatSelPerformer
                    str_Renamed = "selector_" & targetRadio & "_performer"
                Case c_selWhatCommercials
                    str_Renamed = "air_" & targetRadio & "_comm"
                Case c_selwhatJingle
                    str_Renamed = "air_" & targetRadio & "_jingle"
                Case c_selWhatVoice
                    str_Renamed = "air_" & targetRadio & "_voice"
                Case Else
                    str_Renamed = ""
                    Debug.Print("setSelectionTableName wrong parameter: " & tableIs)
            End Select

            Return str_Renamed
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setSelectionTableName: " & ex.ToString)
            Return ""
        End Try
    End Function

    '*************************************************************************************************************
    '*************************************************************************************************************
    '*************************************************************************************************************
    ' *** check functions
    '*************************************************************************************************************
    '*************************************************************************************************************
    '*************************************************************************************************************

    ''' <summary>
    ''' Returns the number of records from a table using thee specified connection and where clause
    ''' </summary>
    ''' <param name="p_connection">The SqlConnection type connection object to use for the query. It should be opened</param>
    ''' <param name="p_table">The table name to count the record for</param>
    ''' <param name="p_whereClause">If there is a where clause that needs to be added to the query. It should contain the 'WHERE' word'</param>
    ''' <returns>The number of records</returns>
    ' TODO: refactor this function call and use the MSSQLDatabaseHelper
    Public Function getRecordCount(ByRef p_connection As SqlConnection, ByRef p_table As String, ByRef p_whereClause As String) As Integer
        Dim l_queryString As StringBuilder = New StringBuilder(255)
        Dim l_recordCount As Integer = -1

        Try
            If p_connection.State <> ConnectionState.Open Then
                Throw New Exception("getRecordCount(): connection is not open")
            End If

            l_queryString.Append("SELECT COUNT(*) FROM ").Append(p_table).Append(" ").Append(p_whereClause)

            Using l_sqlCommand = New SqlCommand(l_queryString.ToString(), p_connection)
                ' retrieve data from the database
                Using l_reader = l_sqlCommand.ExecuteReader()
                    If l_reader.Read() = True Then
                        l_recordCount = CInt(l_reader.GetValue(0))
                    Else
                        l_recordCount = 0
                    End If
                End Using
            End Using

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getRecordCount: " & p_table & " " & ex.ToString)
            l_recordCount = -1
        Finally
        End Try

        Return l_recordCount
    End Function

    ''' <summary>
    ''' This function is used to get the SQLConnection object that is to be used for the databse contant
    ''' </summary>
    ''' <param name="databaseIS">the database constant used for nativ connections defined in modComDefinitions.vb</param>
    ''' <returns>SqlConnection object to be used with the database in queries</returns>
    Public Function getSQLNativeConnectionForDB(ByVal databaseIS As String) As SqlConnection

        Dim l_sqlConnection As SqlConnection

        Select Case databaseIS
            Case dbSongsSQLNative
                l_sqlConnection = conSQLSongsNative
            Case dbStructuresNative
                l_sqlConnection = conSQLStructuresNative
            Case dbCommercialsNative
                l_sqlConnection = conSQLCommercialsNative
            Case dbNewsNative
                l_sqlConnection = conSQLNewsNative
            Case dbPlaylistNative
                l_sqlConnection = conSQLPlaylistNative
            Case dbAirlogNative
                l_sqlConnection = conSQLAirlogNative
            Case Else
                Throw New System.Exception("Cannot find the native connection object for database: " & databaseIS)
        End Select

        Return l_sqlConnection
    End Function

    'Public Function convertSQLField(ByRef explicitMode As String, ByVal selFieldTitle As String, ByVal selType As String, ByVal selLength As Short, ByRef selNotNull As String, ByRef selDefaultValue As String) As String

    '    'UPGRADE_NOTE: str was upgraded to str_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
    '    Dim str_Renamed As String
    '    Dim thisMode As String

    '    Try
    '        If Len(explicitMode) > 0 Then
    '            thisMode = explicitMode
    '        Else
    '            thisMode = IniParser.Instance.Settings.Common.Database.Database.Mode
    '        End If

    '        str_Renamed = ""

    '        If thisMode = "mssql" Then
    '            Select Case selType
    '                Case "identity"
    '                    str_Renamed = selFieldTitle & " INT IDENTITY PRIMARY KEY"
    '                Case "varchar"
    '                    str_Renamed = selFieldTitle & " " & "varchar(" & selLength & ")"
    '                Case "long"
    '                    str_Renamed = selFieldTitle & " " & "int " & selNotNull
    '                Case "integer"
    '                    str_Renamed = selFieldTitle & " " & "smallint " & selNotNull
    '                Case "smallinteger", "byte"
    '                    str_Renamed = selFieldTitle & " " & "tinyint " & selNotNull
    '                Case "longtext"
    '                    str_Renamed = selFieldTitle & " " & "text"
    '                Case "longbinary"
    '                    str_Renamed = selFieldTitle & " " & "image"
    '                Case "currency"
    '                    str_Renamed = selFieldTitle & " " & "money" '(+922,337,203,685,477.5807) or smallmoney (+214,748.3647)
    '                Case "single"
    '                    str_Renamed = selFieldTitle & " " & "real " & selNotNull
    '                Case "boolean"
    '                    str_Renamed = "not yet"
    '                Case "else"
    '                    str_Renamed = "not yet"
    '            End Select
    '        Else
    '            Select Case selType
    '                Case "identity"
    '                    str_Renamed = selFieldTitle & " " & "AUTOINCREMENT primary key"
    '                Case "varchar"
    '                    str_Renamed = selFieldTitle & " " & "STRING(" & selLength & ")"
    '                Case "long"
    '                    str_Renamed = selFieldTitle & " " & "INTEGER4" & " " & selNotNull & " " & selDefaultValue
    '                Case "integer"
    '                    str_Renamed = selFieldTitle & " " & "INTEGER2" & " " & selNotNull & " " & selDefaultValue
    '                Case "smallinteger", "byte"
    '                    str_Renamed = selFieldTitle & " " & "INTEGER1" & " " & selNotNull & " " & selDefaultValue
    '                Case "longtext"
    '                    str_Renamed = selFieldTitle & " " & "LONGTEXT"
    '                Case "longbinary"
    '                    str_Renamed = selFieldTitle & " " & "OLEObject"
    '                Case "currency"
    '                    str_Renamed = selFieldTitle & " " & "Currency"
    '                Case "single"
    '                    str_Renamed = selFieldTitle & " " & "Single" & " " & selNotNull & " " & selDefaultValue
    '                Case "boolean"
    '                    str_Renamed = "not yet"
    '                Case Else
    '                    str_Renamed = "not yet"
    '            End Select

    '        End If

    '        str_Renamed = Trim(str_Renamed)
    '        Return str_Renamed

    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "convertSQLField: " & ex.ToString)
    '        Return ""
    '    End Try
    'End Function

    Public Sub WriteDatabaseUpdated(whichDatabase As String)

        Dim File_Name As String
        Dim iFile As Integer

        Try
            If DirExists(defCommonDataPath) = False Then
                Call clsComLog.ErrorLogWrite("ERR", "Nem találom a " & defCommonDataPath & " mappát")
                Exit Sub
            End If

            File_Name = defCommonDataPath & whichDatabase & "_updated" & ".sav"
            iFile = FreeFile()

            If sFileExist2(File_Name) = True Then
                'removeFileAttr(File_Name)
                Kill(File_Name)
            End If

            FileOpen(iFile, File_Name, OpenMode.Binary)
            FilePut(iFile, "Adatbázis módosítása: " & whichDatabase & " " & currentUser & " " & defComputerName)

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "WriteDatabaseUpdated: " & ex.ToString)
        Finally
            FileClose(iFile)
        End Try
    End Sub

End Module

Module modComDB_MetaData_Functions
    Public Function setDatabaseTextField(ByVal inputText As String, ByVal limitLength As Integer) As String

        Dim resultText As String

        Try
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

            Return resultText

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setDatabaseTextField: " & ex.ToString)
            Return ""
        End Try

    End Function

    Public Function setDatabaseTextFieldNews(ByVal inputText As String, ByVal limitLength As Integer) As String

        Dim resultText As String

        Try
            'resultText = Replace(inputText, "'", "chr(39)")
            resultText = Replace(inputText, "|", " ")
            resultText = Replace(resultText, "~", " ")
            resultText = Replace(resultText, "+", " ")
            resultText = Trim(resultText)

            If limitLength > 0 Then resultText = Left$(resultText, limitLength)

            If Len(resultText) > 0 Then
                resultText = resultText
            Else
                resultText = " " & resultText
            End If

            Return resultText

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setDatabaseTextFieldNews: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function setDatabaseTextFieldNews_ExceptPlus(ByVal inputText As String, ByVal limitLength As Integer) As String

        Dim resultText As String

        Try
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

            Return resultText
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setDatabaseTextFieldNews_ExceptPlus: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function setDatabaseTextField_DoNotReplaceSystemChars(ByVal inputText As String) As String

        Dim resultText As String

        Try
            resultText = Replace(inputText, "'", "chr(39)")
            resultText = Trim(resultText)

            If Len(resultText) > 0 Then
                resultText = resultText
            Else
                resultText = " " & resultText
            End If

            Return resultText
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setDatabaseTextField_DoNotReplaceSystemChars: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function setDatabaseTextFieldSingleLine(ByVal inputText As String) As String

        Dim resultText As String

        Try
            resultText = Replace$(inputText, "'", "chr(39)")
            resultText = Trim$(resultText)
            resultText = Replace$(resultText, vbNewLine, "")

            If Len(resultText) > 0 Then
                resultText = resultText
            Else
                resultText = " " & resultText
            End If

            Return resultText

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setDatabaseTextFieldSingleLine: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function setDatabaseTextFieldSingleLineDisplay(ByVal inputText As String) As String

        Dim resultText As String

        Try
            resultText = Replace$(inputText, "chr(39)", "'")
            resultText = Trim$(resultText)
            resultText = Replace$(resultText, vbNewLine, "")

            If Len(resultText) > 0 Then
                resultText = resultText
            Else
                resultText = " " & resultText
            End If

            Return resultText
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setDatabaseTextFieldSingleLineDisplay: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function setDatabaseTextFieldDisplay(ByVal inputText As String) As String

        Dim resultText As String

        Try
            resultText = Replace(inputText, "chr(39)", "'")
            resultText = Trim(resultText)

            If Len(resultText) > 0 Then
                resultText = resultText
            Else
                resultText = " " & resultText
            End If

            Return resultText

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setDatabaseTextFieldDisplay: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function getYesNoValueInverse(ByVal selIntValue As Integer) As String
        Try
            If selIntValue = 0 Then
                Return Application.Current.FindResource("com_exp_010")
            Else
                Return Application.Current.FindResource("com_exp_011")
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getYesNoValueInverse: " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Function convertPasswordToStars(ByVal selString As String) As String

        Dim I As Integer
        Dim strReturn As String = ""

        Try
            For I = 1 To Len(selString)
                strReturn = strReturn & "*"
            Next

            Return strReturn

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getYesNoValueInverse: " & ex.ToString)
            Return ""
        End Try
    End Function


    Public Function getYesNoValue(ByVal selIntValue As Integer) As String
        Try
            If selIntValue = 0 Then
                Return Application.Current.FindResource("com_exp_011")
            Else
                Return Application.Current.FindResource("com_exp_010")
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getYesNoValue: " & ex.ToString)
            Return ""
        End Try
    End Function

End Module

Module modComDB_MetaData_Database_Functions
    '******************************************************************************************************
    '******************************************************************************************************
    '*** arrays SET
    '******************************************************************************************************
    '******************************************************************************************************

    ' TODO: remove this function
    Public Function getRadioID(ByVal targetRadio As String) As Long
        Dim l_fName As String = "getRadioID()"

        Dim I As Integer = 0
        Dim thisRadio As String = String.Empty
        Dim lngReturnValue As Long = 0

        Try
            For Each l_radio As TblStrRadios In Application.GlobalVariables.RadiosRs.Records.Values
                thisRadio = Trim(LCase(l_radio.ShTitle))
                If thisRadio = Trim(LCase(targetRadio)) Then
                    lngReturnValue = l_radio.Id
                    Exit For
                End If
            Next


        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return lngReturnValue
    End Function

    Public Sub setPerformer_GroupsID_Array()
        Dim l_fName As String = "setPerformer_GroupsID_Array()"

        Dim selCommand As String
        Dim i As Integer = 0 ' index of commandArray
        Dim selPerfID As Long = 0  ' ID of performer in array
        Dim selGroupID As Integer = 0

        Dim l_queryString As StringBuilder = New StringBuilder(255)
        Dim l_commandList As New List(Of String)

        Try

            Dim l_perfromerGroupsRS As New TblRecordSet(Of TblPerformerGroup)(Application.GlobalVariables.DBHelper)
            l_perfromerGroupsRS.Refresh()


            Application.GlobalVariables.performerGroupsIDsDict.Clear()
            Application.GlobalVariables.performerMembersInGroupsDict.Clear()

            For Each l_perfGroup As TblPerformerGroup In l_perfromerGroupsRS.Records.Values

                selGroupID = l_perfGroup.Id
                selCommand = l_perfGroup.Performers

                If String.IsNullOrWhiteSpace(selCommand) = False Then
                    l_commandList = Split(selCommand, "|").ToList()
                    Dim l_commandCounter As Integer = l_commandList.Count

                    For i = 0 To l_commandCounter - 1
                        selPerfID = checkLongNumeric(l_commandList(i))
                        If selPerfID > 0 Then
                            If Application.GlobalVariables.performerGroupsIDsDict.ContainsKey(selPerfID) = True Then
                                Application.GlobalVariables.performerGroupsIDsDict(selPerfID) += selGroupID + "|"
                            Else
                                Application.GlobalVariables.performerGroupsIDsDict(selPerfID) = selGroupID + "|"
                            End If

                            If Application.GlobalVariables.performerMembersInGroupsDict.ContainsKey(selPerfID) = True Then
                                Application.GlobalVariables.performerMembersInGroupsDict(selPerfID) += selCommand + "|"
                            Else
                                Application.GlobalVariables.performerMembersInGroupsDict(selPerfID) = selCommand + "|"
                            End If

                        End If
                    Next i
                End If
            Next

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    Public Sub setSongTableArrays()
        Dim l_fName As String = "setSongTableArrays()"
        Dim l_language As New TblLanguage()
        Dim l_authorTbl As New TblAuthor()
        Dim l_dbHelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_sqlParameter() As SqlParameter = {}

        Try

            Using l_sqlConnection As New SqlConnection(l_dbHelper.GetConnectionString(MSSQLDatabaseHelper.Databases.Database.DatabaseName))
                l_sqlConnection.Open()
                l_dbHelper.GetIdAndTextAll(l_sqlConnection,
                                            l_language.TblName,
                                            TblLanguage.FldId,
                                            TblLanguage.FldTitle,
                                            String.Empty,
                                            l_sqlParameter,
                                            Application.GlobalVariables.languageDict)

                Application.GlobalVariables.SongStyleRs.Refresh(l_sqlConnection)
                Application.GlobalVariables.SongTempoRs.Refresh(l_sqlConnection)

                l_dbHelper.GetIdAndTextAll(l_sqlConnection,
                                            l_authorTbl.TblName,
                                            TblAuthor.FldId,
                                            TblAuthor.FldTitle,
                                            String.Empty,
                                            l_sqlParameter,
                                            Application.GlobalVariables.authorsDict)
            End Using

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    Public Sub setNewsCategorySolidBrushColorDict()
        Dim l_fName As String = "setNewsCategorySolidBrushColorDict()"

        Try

            For Each l_currentNewsCategories As TblNewsCategories In Application.GlobalVariables.NewsCategoriesRs.Records.Values

                Application.GlobalVariables.NewsCategoriesColoursDict(l_currentNewsCategories.Id) = convertLongColorToSolidBrush(l_currentNewsCategories.Color)

            Next

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    Public Function convertLongColorToSolidBrush(ByVal selColorInteger As Integer) As SolidColorBrush
        Try
            Dim mySolidColorBrush As SolidColorBrush
            Dim thisColorHex As String
            mySolidColorBrush = New SolidColorBrush()

            thisColorHex = "#" & Right(selColorInteger.ToString("X6"), 2) & Right(Left(selColorInteger.ToString("X6"), 4), 2) & Left(selColorInteger.ToString("X6"), 2)
            mySolidColorBrush = New BrushConverter().ConvertFrom(thisColorHex) '"#ffaacc"

            Return mySolidColorBrush

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "convertLongColorToSolidBrush: " & selColorInteger & " " & ex.ToString)
            Return Nothing
        End Try
    End Function

    Public Function convertHexToSolidBrush(ByVal selColorHex As String) As SolidColorBrush
        Try
            Dim mySolidColorBrush As SolidColorBrush
            mySolidColorBrush = New SolidColorBrush()
            mySolidColorBrush = New BrushConverter().ConvertFrom(selColorHex)

            Return mySolidColorBrush

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "convertHexToSolidBrush: " & ex.ToString)
            Return Nothing
        End Try
    End Function

    Public Function convertRgbToSolidBrush(ByVal selColorRed As Byte, ByVal selColorGreen As Byte, ByVal selColorBlue As Byte) As SolidColorBrush
        Try
            Dim mySolidColorBrush As SolidColorBrush
            mySolidColorBrush = New SolidColorBrush(Color.FromRgb(selColorRed, selColorGreen, selColorBlue))

            Return mySolidColorBrush

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "convertRgbToSolidBrush: " & ex.ToString)
            Return Nothing
        End Try
    End Function

    'Public Function getThisRadioTitleWithAllRadio(ByVal ID As Long) As String

    '    Dim radioTitle As String = String.Empty

    '    Try
    '        ''TODO ez miert volt jo?
    '        'If Application.GlobalVariables.RadiosRs.Records.Count > 0 Then
    '        '    Return radioTitle
    '        '    Exit Function
    '        'End If

    '        If ID = 0 Then
    '            Return Application.GetLanguageString("com_bws_030") '"minden állomás"
    '            Exit Function
    '        End If

    '        radioTitle = Application.GlobalVariables.RadiosRs.GetRecord(ID).Title

    '        If String.IsNullOrWhiteSpace(radioTitle) = False Then
    '            If programIsLoaded = True Then
    '                Call clsComLog.ErrorLogWrite("CATCH-ERR", "A rádió adatai nem találhatók: ID=" & ID)
    '            Else
    '                'Call ErrorLogWrite("ERR", "A rádió adatai nem találhatók: ID=" & ID)
    '            End If
    '        End If
    '    Catch ex As Exception
    '        clsComLog.ErrorLogWrite("ERR", "getThisRadioTitleWithAllRadio: " & ex.ToString)
    '    End Try

    '    Return radioTitle
    'End Function

    'Public Function getAngleArray_News(ByVal callerIS As String, ByVal angleTable As String, ByVal IDfield As String, ByVal titleField As String) As String()

    '    Dim angleArray(0) As String
    '    Dim i As Integer = 0
    '    Dim l_nrOfRecords As Integer = 0
    '    Dim l_maxId As Integer = 0
    '    Dim l_queryString As StringBuilder = New StringBuilder(255)
    '    Dim l_database As String = dbNewsNative

    '    Try
    '        ' check conSQLNewsNativee
    '        If checkSQLDatabase(l_database) = False Then
    '            Return angleArray
    '            Exit Function
    '        End If

    '        ' create the query string
    '        ' queryString = "SELECT " & IDfield & "," & titleField & "  FROM " & angleTable & " order by " & IDfield & " desc"
    '        l_queryString.Append("SELECT ").Append(IDfield).Append(",").Append(titleField)
    '        l_queryString.Append("  FROM ").Append(angleTable)
    '        l_queryString.Append("  ORDER BY ").Append(IDfield).Append(" DESC")

    '        Using l_sqlCommand = New SqlCommand(l_queryString.ToString(), getSQLNativeConnectionForDB(l_database))

    '            ' retrieve data from the database
    '            Using l_reader = l_sqlCommand.ExecuteReader()
    '                If True = l_reader.HasRows Then
    '                    l_reader.Read()
    '                    l_maxId = l_reader.GetInt32(0)
    '                    ReDim Preserve angleArray(l_maxId)
    '                    Do
    '                        i = l_reader.GetInt32(0)
    '                        If i > 0 Then
    '                            If True = l_reader.IsDBNull(1) Then
    '                                angleArray(i) = ""
    '                            Else
    '                                angleArray(i) = l_reader.GetValue(1).ToString()
    '                            End If
    '                        End If
    '                        l_nrOfRecords += 1
    '                    Loop While (True = l_reader.Read())
    '                End If
    '                l_reader.Close()
    '            End Using
    '        End Using

    '        Return angleArray

    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "getAngleArray_News: " & callerIS & " " & ex.ToString)
    '        CloseConnection(dbNewsNative, False)
    '        Return angleArray
    '    Finally
    '    End Try
    'End Function

    'Public Function getAngleArrayLong_News(ByVal callerIS As String, ByVal angleTable As String, ByVal IDfield As String, ByVal longField As String)

    '    Dim angleArray(0) As Long
    '    Dim i As Integer

    '    Dim l_queryString As StringBuilder = New StringBuilder(255)
    '    Dim l_nrOfRecords As Integer = 0
    '    Dim l_maxId As Integer = 0

    '    Dim l_database As String = dbNewsNative

    '    Try

    '        ' check conSQLNews 'conSQLNews
    '        If checkSQLDatabase(l_database) = False Then
    '            Return angleArray
    '            Exit Function
    '        End If

    '        ' create query string
    '        ' queryString = "SELECT " & IDfield & "," & longField & "  FROM " & angleTable & " order by " & IDfield & " desc"
    '        l_queryString.Append("SELECT ").Append(IDfield).Append(",").Append(longField)
    '        l_queryString.Append("  FROM ").Append(angleTable)
    '        l_queryString.Append("  ORDER BY ").Append(IDfield).Append(" DESC")

    '        Using l_sqlCommand = New SqlCommand(l_queryString.ToString(), getSQLNativeConnectionForDB(l_database))
    '            ' retrieve data from the database
    '            Using l_reader = l_sqlCommand.ExecuteReader()
    '                If True = l_reader.HasRows Then

    '                    l_reader.Read()
    '                    l_maxId = l_reader.GetInt32(0)
    '                    ReDim Preserve angleArray(l_maxId)

    '                    Do
    '                        i = l_reader.GetInt32(0)

    '                        If i > 0 Then
    '                            If True = l_reader.IsDBNull(1) Then
    '                                angleArray(i) = 0
    '                            Else
    '                                angleArray(i) = CLng(l_reader.GetValue(1))
    '                            End If
    '                        End If

    '                        l_nrOfRecords += 1
    '                    Loop While (True = l_reader.Read())

    '                End If

    '                l_reader.Close()
    '            End Using
    '        End Using

    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("getAngleArrayLong_News", "Exception: " & callerIS & ex.ToString)
    '        CloseConnection(l_database, False)
    '    Finally
    '    End Try

    '    Return angleArray
    'End Function

    'Public Function getAngleArrayLong_Structures(ByVal callerIS As String, ByVal angleTable As String, ByVal IDfield As String, ByVal longField As String) As Object

    '    Dim angleArray(0) As Long
    '    Dim i As Integer
    '    Dim l_maxid As Integer
    '    Dim l_nrOfRecords As Integer
    '    Dim l_queryString As StringBuilder = New StringBuilder(255)
    '    Dim l_database As String = dbStructuresNative

    '    Try

    '        ' check conSQLStructuresNative
    '        If checkSQLDatabase(l_database) = False Then
    '            Return angleArray
    '            Exit Function
    '        End If

    '        ' create the query string
    '        'rs.Open("SELECT " & IDfield & ", " & longField & " FROM " & angleTable & " order by " & IDfield, conSQLStructures, ADODB.CursorTypeEnum.adOpenStatic, ADODB.LockTypeEnum.adLockReadOnly)
    '        l_queryString.Append("SELECT ").Append(IDfield).Append(",").Append(longField)
    '        l_queryString.Append("  FROM ").Append(angleTable)
    '        l_queryString.Append("  ORDER BY ").Append(IDfield).Append(" DESC")

    '        Using l_sqlCommand = New SqlCommand(l_queryString.ToString(), getSQLNativeConnectionForDB(l_database))

    '            ' retrieve data from the database
    '            Using l_reader = l_sqlCommand.ExecuteReader()
    '                l_nrOfRecords = 0
    '                If True = l_reader.HasRows Then
    '                    l_reader.Read()
    '                    l_maxid = l_reader.GetInt32(0)
    '                    ReDim Preserve angleArray(l_maxid)
    '                    Do
    '                        i = l_reader.GetInt32(0)
    '                        If i > 0 Then
    '                            If True = l_reader.IsDBNull(1) Then
    '                                angleArray(i) = 0
    '                            Else
    '                                angleArray(i) = CLng(l_reader.GetValue(1))
    '                            End If
    '                        End If
    '                        l_nrOfRecords += 1
    '                    Loop While (True = l_reader.Read())
    '                End If
    '                l_reader.Close()
    '            End Using

    '        End Using

    '        Return angleArray

    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("getAngleArrayLong_Structures", "Excemtion: " & callerIS & " " & ex.ToString)
    '        CloseConnection(dbStructuresNative, False)
    '        Return angleArray
    '    Finally
    '    End Try

    'End Function

    'Public Function getAngleArray_Structures(ByVal callerIS As String, ByVal angleTable As String, ByVal IDfield As String, ByVal titleField As String) As Array

    '    Dim angleArray(0) As String
    '    Dim i As Integer
    '    Dim l_queryString As StringBuilder = New StringBuilder(255)
    '    Dim l_nrOfRecords As Integer
    '    Dim l_maxId As Integer
    '    Dim l_database As String = dbStructuresNative

    '    Try

    '        ' check conSQLStructures
    '        If checkSQLDatabase(l_database) = False Then
    '            Return angleArray
    '            Exit Function
    '        End If

    '        ' create the query string
    '        l_queryString.Append("SELECT ").Append(IDfield).Append(",").Append(titleField)
    '        l_queryString.Append("  FROM ").Append(angleTable)
    '        l_queryString.Append("  ORDER BY ").Append(IDfield).Append(" DESC")

    '        Using l_sqlCommand = New SqlCommand(l_queryString.ToString(), getSQLNativeConnectionForDB(l_database))

    '            ' retrieve data from the database
    '            Using l_reader = l_sqlCommand.ExecuteReader()
    '                l_nrOfRecords = 0
    '                If True = l_reader.HasRows Then
    '                    l_reader.Read()
    '                    l_maxId = l_reader.GetInt32(0)
    '                    ReDim Preserve angleArray(l_maxId)
    '                    Do
    '                        i = l_reader.GetInt32(0)
    '                        If i > 0 Then
    '                            If True = l_reader.IsDBNull(1) Then
    '                                angleArray(i) = ""
    '                            Else
    '                                angleArray(i) = l_reader.GetValue(1).ToString()
    '                            End If
    '                        End If
    '                        l_nrOfRecords += 1
    '                    Loop While (True = l_reader.Read())
    '                End If
    '                l_reader.Close()
    '            End Using 'l_reader

    '        End Using 'l_sqlCommand

    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "getAngleArray_Structures: " & callerIS & ex.ToString)
    '        CloseConnection(l_database, False)
    '    Finally
    '    End Try

    '    Return angleArray

    'End Function

    Public Function getAngleArray_Main(ByVal callerIS As String, ByVal angleTable As String, ByVal IDfield As String, ByVal titleField As String) As String()

        Dim angleArray(0) As String
        Dim i As Integer

        Dim l_maxId As Integer = 0
        Dim l_queryString As New StringBuilder("SELECT ", 255)
        Dim l_nrOfRecords As Integer
        Dim l_database As String = dbSongsSQLNative

        Try

            ' check  conSQLSongs
            If checkSQLDatabase(l_database) = False Then
                Return angleArray
                Exit Function
            End If

            ' create the query string
            l_queryString.Append(IDfield).Append(",").Append(titleField)
            l_queryString.Append(" FROM ").Append(angleTable)
            l_queryString.Append(" ORDER BY ").Append(IDfield).Append(" DESC")

            ' create the SQL command
            Using l_sqlCommand = New SqlCommand(l_queryString.ToString(), getSQLNativeConnectionForDB(l_database))

                ' retrieve data from the database
                Using l_reader = l_sqlCommand.ExecuteReader()
                    l_nrOfRecords = 0
                    If True = l_reader.HasRows Then
                        l_reader.Read()
                        l_maxId = l_reader.GetInt32(0)
                        ReDim Preserve angleArray(l_maxId)
                        Do
                            i = l_reader.GetInt32(0)
                            If i > 0 Then
                                'TODO: itt szerintem rossz az isdbnull ellenőrzés IsDBNull(l_reader.GetValue(1)) kéne
                                If True = l_reader.IsDBNull(1) Then
                                    angleArray(i) = ""
                                Else
                                    angleArray(i) = l_reader.GetValue(1).ToString()
                                End If
                            End If
                            l_nrOfRecords += 1
                        Loop While (True = l_reader.Read())
                    End If
                    l_reader.Close()
                End Using

            End Using

            If callerIS = "setSongCategoryArray" Then
                ReDim Preserve angleArray(l_maxId + 3)
                l_maxId += 1
                angleArray(l_maxId) = "HIT 1"

                l_maxId += 1
                angleArray(l_maxId) = "HIT 2"

                l_maxId += 1
                angleArray(l_maxId) = "HIT 3"
            End If

            Return angleArray

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getAngleArray_Main: " & callerIS & ex.ToString)
            CloseConnection(dbSongsSQLNative, False)
            Return angleArray
        Finally
        End Try
    End Function

    'Public Function getAngleArray_Main_Long(ByVal callerIS As String, ByVal angleTable As String, ByVal IDfield As String, ByVal longField As String)

    '    Dim angleArray(0) As Long
    '    Dim i As Integer
    '    Dim l_maxId As Integer
    '    Dim l_nrOfRecords As Integer
    '    Dim l_queryString As StringBuilder = New StringBuilder(255)
    '    Dim l_database As String = dbSongsSQLNative

    '    Try

    '        ' check  conSQLSongsNative
    '        If checkSQLDatabase(l_database) = False Then
    '            Return angleArray
    '            Exit Function
    '        End If

    '        ' create the query string
    '        ' queryString = "SELECT " & IDfield & "," & longField & "  FROM " & angleTable & " order by " & IDfield & " desc"
    '        l_queryString.Append("SELECT ").Append(IDfield).Append(",").Append(longField)
    '        l_queryString.Append("  FROM ").Append(angleTable)
    '        l_queryString.Append("  ORDER BY ").Append(IDfield).Append(" DESC")

    '        Using l_sqlCommand = New SqlCommand(l_queryString.ToString(), getSQLNativeConnectionForDB(l_database))

    '            ' retrieve data from the database
    '            Using l_reader = l_sqlCommand.ExecuteReader()
    '                l_nrOfRecords = 0
    '                If True = l_reader.HasRows Then
    '                    l_reader.Read()
    '                    l_maxId = l_reader.GetInt32(0)
    '                    ReDim Preserve angleArray(l_maxId)
    '                    Do
    '                        i = l_reader.GetInt32(0)
    '                        If i > 0 Then
    '                            If True = l_reader.IsDBNull(1) Then
    '                                angleArray(i) = 0
    '                            Else
    '                                angleArray(i) = CLng(l_reader.GetValue(1))
    '                            End If
    '                        End If
    '                        l_nrOfRecords += 1
    '                    Loop While (True = l_reader.Read())
    '                End If
    '                l_reader.Close()
    '            End Using

    '        End Using

    '        Return angleArray

    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "getAngleArray_Main_Long: " & callerIS & ex.ToString)
    '        CloseConnection(l_database, False)
    '        Return angleArray
    '    Finally
    '    End Try

    'End Function

    'Public Function getAngleArray_WithQuery_Main(ByVal callerIS As String, ByVal IDfield As String, ByVal titleField As String, ByVal angleQuery As String)

    '    Dim angleArray(0) As String
    '    Dim i As Integer

    '    Dim l_nrOfRecords As Integer = 0
    '    Dim l_database As String = dbSongsSQLNative

    '    Try

    '        If checkSQLDatabase(l_database) = False Then
    '            Return angleArray
    '            Exit Function
    '        End If

    '        Using l_sqlCommand = New SqlCommand(angleQuery, getSQLNativeConnectionForDB(l_database))
    '            ' retrieve data from the database
    '            Using l_reader = l_sqlCommand.ExecuteReader()
    '                Do While (True = l_reader.Read())
    '                    i = l_reader.GetInt32(l_reader.GetOrdinal(IDfield))

    '                    If i > angleArray.GetUpperBound(0) Then
    '                        ReDim Preserve angleArray(i)
    '                        angleArray(i) = l_reader.GetValue(l_reader.GetOrdinal(titleField)).ToString()
    '                    End If

    '                    l_nrOfRecords += 1
    '                Loop
    '                l_reader.Close()
    '            End Using
    '        End Using

    '    Catch ex As Exception
    '        clsComLog.ErrorLogWrite("getAngleArray_WithQuery_Main", "Exception: " & callerIS & ex.ToString)
    '        CloseConnection(l_database, False)
    '    Finally
    '    End Try

    '    Return angleArray

    'End Function

    '    Public Function getAngleArrayWithQuery_Main_Long(ByRef callerIS As String, ByRef angleQuery As String, ByRef IDfield As String, ByRef titleField As String)

    '        Dim angleArray(0) As Long

    '        Dim i As Long = 0
    '        Dim l_nrOfRecords As Integer = 0
    '        Dim l_database As String = dbSongsSQLNative

    '        Try
    '            ' check frm42netdatabase.conSQLSongs
    '            If checkSQLDatabase(l_database) = False Then
    '                Return angleArray
    '                Exit Function
    '            End If

    '            Using l_sqlCommand = New SqlCommand(angleQuery, getSQLNativeConnectionForDB(l_database))
    '                ' retrieve data from the database
    '                Using l_reader = l_sqlCommand.ExecuteReader()
    '                    Do While (True = l_reader.Read())
    '                        i = l_reader.GetInt32(l_reader.GetOrdinal(IDfield))

    '                        If i > angleArray.GetUpperBound(0) Then
    '                            ReDim Preserve angleArray(i)
    '                            angleArray(i) = CLng(l_reader.GetValue(l_reader.GetOrdinal(titleField)))
    '                        End If

    '                        l_nrOfRecords += 1
    '                    Loop
    '                    l_reader.Close()
    '                End Using
    '            End Using

    '        Catch ex As Exception
    '            clsComLog.ErrorLogWrite("getAngleArrayWithQuery_Main_Long", "Exception: " & callerIS & ex.ToString)
    '            CloseConnection(l_database, False)
    '        Finally
    '        End Try

    '        Return angleArray
    '    End Function

End Module

Module modComDB_MetaData_Database_SQL
    '***********************************************************************************************************
    '***********************************************************************************************************
    '*** ADD NEW DIFFERENT FROM METADATA FORM
    '***********************************************************************************************************
    '***********************************************************************************************************
    Public Function getLastDayByFlag(ByVal selFlag As String, ByVal fromDay As DateTime) As Long

        Dim dayTarget As DateTime

        Try
            dayTarget = fromDay.AddDays(7)

            Select Case selFlag
                Case "V"
                    getLastDayByFlag = NormalToUnix(NowToStringForUnixTime(dayTarget), "getLastDayByFlag")
                Case Else
                    getLastDayByFlag = NormalToUnix("2030.01.01", "getLastDayByFlag")
            End Select
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getLastDayByFlag: " & ex.ToString)
            Return 0
        End Try

    End Function

    Public Function getDeletedDayByFlag(ByVal selFlag As String, ByVal fromDay As DateTime) As Long
        Dim dayTarget As DateTime

        Try
            dayTarget = fromDay.AddDays(14)
            Select Case selFlag
                Case "V"
                    Return NormalToUnix(NowToStringForUnixTime(dayTarget), "getDeletedDayByFlag")
                Case Else
                    Return NormalToUnix("2038.01.01", "getDeletedDayByFlag")
            End Select
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getDeletedDayByFlag: " & ex.ToString)
            Return 0
        End Try

    End Function

    ''' <summary>
    ''' add new song to databse and dict
    ''' </summary>
    ''' <param name="selInfo"></param>
    ''' <param name="dataID"></param>
    ''' <param name="stockID"></param>
    ''' <param name="title"></param>
    ''' <param name="startCue"></param>
    ''' <param name="intro1"></param>
    ''' <param name="intro2"></param>
    ''' <param name="intro3"></param>
    ''' <param name="fadeCue"></param>
    ''' <param name="nextCue"></param>
    ''' <param name="totalLength"></param>
    ''' <param name="endCue"></param>
    ''' <param name="sYear"></param>
    ''' <param name="sBPM"></param>
    ''' <param name="tempo"></param>
    ''' <param name="startTempo"></param>
    ''' <param name="endTempo"></param>
    ''' <param name="openingMode"></param>
    ''' <param name="closingmode"></param>
    ''' <param name="fit"></param>
    ''' <param name="style"></param>
    ''' <param name="created"></param>
    ''' <param name="noPlay"></param>
    ''' <param name="perfID1"></param>
    ''' <param name="perfID2"></param>
    ''' <param name="perfID3"></param>
    ''' <param name="collabCommand"></param>
    ''' <param name="language"></param>
    ''' <param name="author1"></param>
    ''' <param name="author2"></param>
    ''' <param name="author3"></param>
    ''' <param name="publisher"></param>
    ''' <param name="media"></param>
    ''' <param name="category"></param>
    ''' <param name="sVolume"></param>
    ''' <param name="songVersion"></param>
    ''' <param name="shortInfo"></param>
    ''' <param name="sTrackOrder"></param>
    ''' <param name="sComment"></param>
    ''' <param name="sRole"></param>
    ''' <param name="loopStart"></param>
    ''' <param name="loopEnd"></param>
    ''' <param name="selStart"></param>
    ''' <param name="selEnd"></param>
    ''' <param name="radioOwn"></param>
    ''' <param name="metaDataCreationModeIs"></param>
    ''' <param name="fadeIn"></param>
    ''' <param name="extro"></param>
    ''' <param name="selOrigin"></param>
    ''' <param name="selOwnProduction"></param>
    ''' <param name="onlyUpdate"></param>
    ''' <returns></returns>
    Public Function AddNewSound_Song(ByVal selInfo As String, ByVal dataID As Long, ByVal stockID As String, ByVal title As String,
                                                      ByVal startCue As Long, ByVal intro1 As Long, ByVal intro2 As Long, ByVal intro3 As Long,
                                                      ByVal fadeCue As Long, ByVal nextCue As Long, ByVal totalLength As Long, ByVal endCue As Long,
                                                      ByVal sYear As Integer, ByVal sBPM As Integer, ByVal tempo As Long, ByVal startTempo As Integer,
                                     ByVal endTempo As Integer, ByVal openingMode As Integer, ByVal closingmode As Integer, ByVal fit As Integer, ByVal style As Long,
                                                      ByVal created As Long, ByVal noPlay As Integer, ByVal perfID1 As Long, ByVal perfID2 As Long, ByVal perfID3 As Long,
                                     ByVal collabCommand As String, ByVal language As Long,
                                                      ByVal author1 As Long, ByVal author2 As Long, ByVal author3 As Long, ByVal publisher As Long, ByVal media As Long,
                                     ByVal category As Long, ByVal sVolume As Integer, ByVal songVersion As String, ByVal shortInfo As String,
                                                      ByVal sTrackOrder As String, ByVal sComment As String, ByVal sRole As Integer,
                                                      ByVal loopStart As Long, ByVal loopEnd As Long, ByVal selStart As Long, ByVal selEnd As Long,
                                                      ByVal radioOwn As Long, ByVal metaDataCreationModeIs As String, ByVal fadeIn As Long, ByVal extro As Long,
                                                      ByVal selOrigin As Integer, ByVal selOwnProduction As Integer,
                                                      Optional ByVal onlyUpdate As Boolean = False) As Long

        Dim l_fname As String = "AddNewSound_Song()"
        Dim l_recordID As Long = 0
        Dim l_lngNowTimeUnix As Long = 0
        Dim l_songTable As New TblSong()


        Try

            l_lngNowTimeUnix = NormalToUnix(NowToStringForUnixTime(DateTime.Now), "AddNewSound_Song")

            l_songTable.DataID = dataID

            ' 00_
            ' 00_
            l_songTable.Title = setDatabaseTextFieldNews(title, 60)
            l_songTable.TitleType = 0
            l_songTable.TitleAlt =
            l_songTable.Version = setDatabaseTextFieldNews(songVersion, 60)
            l_songTable.ExtID = setDatabaseTextFieldNews(stockID, 0)

            l_songTable.Editor1 = currentUserID
            l_songTable.Editor2 = 0

            ' 00_ right
            l_songTable.Perf1Id = perfID1
            l_songTable.Perf2Id = perfID2
            l_songTable.Perf3Id = perfID3

            l_songTable.CollabMode = collabCommand   ' added 20110204
            l_songTable.PerfRole = sRole

            l_songTable.Language = language
            l_songTable.MOrigin = selOrigin

            l_songTable.Media = media
            l_songTable.MediaTrackOrder = setDatabaseTextFieldNews(sTrackOrder, 0)

            If sYear > 0 Then
                l_songTable.Year = sYear
                l_songTable.Month = 0
            Else
                l_songTable.Year = Year(Now)
                l_songTable.Month = Month(Now)
            End If

            l_songTable.Publisher = publisher

            l_songTable.Author1 = author1
            l_songTable.Author2 = author2
            l_songTable.Author3 = author3

            l_songTable.FirstDay = l_lngNowTimeUnix
            l_songTable.LastDay = getLastDayByFlag("D", DateTime.Today)
            l_songTable.DayOfDeletion = getDeletedDayByFlag("D", DateTime.Today)

            l_songTable.MsLength = totalLength
            l_songTable.Volume = sVolume

            l_songTable.FileLength = 0
            l_songTable.IsTaken = 0
            l_songTable.RadioId = radioOwn
            l_songTable.nmGroup = 0
            l_songTable.nmStatus = 0
            l_songTable.HbModified = 0

            ' 01_contents
            l_songTable.ShortInfo = setDatabaseTextFieldNews(shortInfo, 0)

            l_songTable.Description = setDatabaseTextFieldNews(sComment, 0)
            l_songTable.Genre = 0

            ' 02_msm
            l_songTable.Contributor = 0

            ' create record
            l_songTable.RecordDate = l_lngNowTimeUnix
            l_songTable.RecordComputer = setDatabaseTextFieldNews(defComputerName, 0)
            l_songTable.RecordMode = metaDataCreationModeIs
            l_songTable.RecorderUser = currentUserID

            ' modify record
            l_songTable.RecordModifyDate = l_lngNowTimeUnix
            l_songTable.RecordModifyComputer = setDatabaseTextFieldNews(defComputerName, 0)
            l_songTable.RecordModifyMode = metaDataCreationModeIs
            l_songTable.RecordModifyUser = currentUserID

            ' Create data
            l_songTable.DataCreationDate = 0
            l_songTable.DataCreationUser = 0

            ' modify data
            l_songTable.DataModifyDate = 0
            l_songTable.DataModifyUser = 0

            l_songTable.ValidityDate = getLastDayByFlag("D", DateTime.Today)
            l_songTable.CopyrightExpirationDate = getDeletedDayByFlag("D", DateTime.Today)

            l_songTable.Source = 0
            l_songTable.SourceHolder = 0

            l_songTable.Quality = 0
            l_songTable.ArchiveRecorder = 0
            l_songTable.Reviewer = 0

            ' 04_ontheair
            l_songTable.OnAirFirstDate = l_lngNowTimeUnix
            l_songTable.OnAirFirstRadio = 0
            l_songTable.OnAirLastDate = l_lngNowTimeUnix
            l_songTable.OnAirLastRadio = 0
            l_songTable.OnAirFurtherDate = l_lngNowTimeUnix
            l_songTable.OnAirFurtherRadio = 0

            ' 05_contact
            l_songTable.ContactType = 0
            l_songTable.OriginPlace = 0
            l_songTable.OriginTime = 0
            l_songTable.Rights = 0
            l_songTable.PermissionInternal = 0
            l_songTable.PermissionExternal = 0

            ' 06_remark

            ' 07_songs specific
            l_songTable.PrimCat = category
            l_songTable.HighCat = 0

            l_songTable.Fit = fit
            l_songTable.Style = style
            l_songTable.Tempo = tempo
            l_songTable.Bpm = sBPM

            l_songTable.OpeningMode = openingMode
            l_songTable.ClosingMode = closingmode

            l_songTable.Intro1 = intro1
            l_songTable.NextCue = nextCue
            l_songTable.FadeCue = fadeCue

            l_songTable.StartTempo = startTempo
            l_songTable.EndTempo = endTempo

            l_songTable.FilterCommand = " "

            l_songTable.MsLength = totalLength
            l_songTable.Volume = sVolume

            l_songTable.StartCue = startCue
            l_songTable.EndCue = endCue

            l_songTable.LoopStart = loopStart
            l_songTable.LoopEnd = loopEnd
            l_songTable.HookStart = selStart
            l_songTable.HookEnd = selEnd

            l_songTable.NotInList = 0
            l_songTable.NoPlay = noPlay

            ' 07_songs specific not yet used
            l_songTable.FadeIn1 = fadeIn
            l_songTable.FadeIn2 = 0
            l_songTable.Intro2 = intro2
            l_songTable.Intro3 = intro3
            l_songTable.Intro4 = 0
            l_songTable.Extro = extro
            l_songTable.Era = 0
            l_songTable.Mood = 0
            l_songTable.Texture = 0
            l_songTable.CanOpen = 0
            l_songTable.FTimeMin = 0
            l_songTable.FTimeMax = 0
            l_songTable.RotValue = 0
            l_songTable.Appr = 0
            l_songTable.WedID = 0

            l_songTable.PowerIntroID = 0
            l_songTable.PowerIntroPos = 0
            l_songTable.PowerIntroDuck = 0

            If Len(Trim$(songVersion)) > 0 Then
                l_songTable.Classification = 1
            Else
                l_songTable.Classification = 0
            End If

            l_songTable.MGenre = 0
            l_songTable.MAges = 1
            l_songTable.MMttv = 0
            l_songTable.MPublicService = 0
            l_songTable.MOwnProduction = selOwnProduction
            l_songTable.MProgramType = 0
            l_songTable.MCommunityMediaServiceType = 0

            'If sFileExist(selFile).Value = True Then
            ' rs.Fields(def_00_Format).Value = setDatabaseTextFieldNews(selInfo, 58) 'GetInfosWithAttention_Short_Universal(-1, selFile)" . A kovetkezo logika alapjan :"rs.Fields(def_00_DataID).Value = dataID" nezzen igy ki :"l_songTable.DataID = dataID"

            l_songTable.Format = setDatabaseTextFieldNews(selInfo, 58)

            'End If

            l_songTable.CommitChangesToDb(Application.GlobalVariables.DBHelper)
            Application.GlobalVariables.songsDict.Add(l_songTable.Id, l_songTable)
            Application.GlobalVariables.songDataIDsLookupDict.Add(l_songTable.DataID, l_songTable.Id)
            l_recordID = l_songTable.Id

            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fname, "New song was added to database with ID: " & l_recordID)

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fname, ex)
        End Try
        Return l_recordID

    End Function

    ''' <summary>
    ''' Crates a new jingle from data insert ot DB and Dict
    ''' </summary>
    ''' <param name="selInfo"></param>
    ''' <param name="soundFlag"></param>
    ''' <param name="stockID"></param>
    ''' <param name="title"></param>
    ''' <param name="extID"></param>
    ''' <param name="msLength"></param>
    ''' <param name="volume"></param>
    ''' <param name="intro"></param>
    ''' <param name="nextCue"></param>
    ''' <param name="fadeCue"></param>
    ''' <param name="startTempo"></param>
    ''' <param name="endTempo"></param>
    ''' <param name="inAutomatic"></param>
    ''' <param name="sFilterCommand"></param>
    ''' <param name="voiceGroup"></param>
    ''' <param name="voiceCommand"></param>
    ''' <param name="radioOwn"></param>
    ''' <param name="metaDataCreationModeIs"></param>
    ''' <param name="voiceText"></param>
    ''' <returns></returns>
    Public Function AddNewJingleToDb(ByVal selInfo As String, ByVal soundFlag As String,
                                    ByVal stockID As String, ByVal title As String, ByVal extID As String,
                                    ByVal msLength As Long, ByVal volume As Integer,
                                    ByVal intro As Long, ByVal nextCue As Long, ByVal fadeCue As Long,
                                    ByVal startTempo As Integer, ByVal endTempo As Integer,
                                    ByVal inAutomatic As Integer, ByVal sFilterCommand As String,
                                    ByVal voiceGroup As Long, ByVal voiceCommand As String,
                                    ByVal radioOwn As Long, ByVal metaDataCreationModeIs As String,
                                    Optional ByVal voiceText As String = "") As Integer

        Dim l_fname As String = "AddNewJingleToDb()"
        Dim l_recordID As Long = 0
        Dim l_newJinlge As New TblJingles()

        Dim l_newID As Integer = 0

        Dim l_lngNowTimeUnix As Long = 0
        Dim l_lngFirstDayUnix As Long
        Dim l_lngLastDayUnix As Long
        Dim l_lngDeletedDayUnix As Long

        Try
            l_lngNowTimeUnix = NormalToUnix(NowToStringForUnixTime(DateTime.Now), "AddNewJingleToDb")
            l_lngFirstDayUnix = NormalToUnix(Format(DateTime.Now, "yyyy.MM.dd 00:00:00"), "AddNewJingleToDb")
            l_lngLastDayUnix = getLastDayByFlag(soundFlag, DateTime.Today)
            l_lngDeletedDayUnix = getDeletedDayByFlag(soundFlag, DateTime.Today)

            ' 00_
            l_newJinlge.Title = setDatabaseTextFieldNews(title, 94)
            l_newJinlge.TitleType = 0

            l_newJinlge.Editor1 = currentUserID
            l_newJinlge.Editor2 = 0

            ' 00_ right
            l_newJinlge.Language = 0
            l_newJinlge.Media = 0
            l_newJinlge.Year = Year(Now)
            l_newJinlge.Month = Month(Now)

            l_newJinlge.Publisher = 0

            l_newJinlge.Author1 = 0
            l_newJinlge.Author2 = 0
            l_newJinlge.Author3 = 0


            l_newJinlge.FirstDay = l_lngFirstDayUnix
            l_newJinlge.LastDay = l_lngLastDayUnix
            l_newJinlge.DayOfDeletion = l_lngDeletedDayUnix

            l_newJinlge.MsLength = msLength
            l_newJinlge.Volume = volume

            l_newJinlge.FileLength = 0
            l_newJinlge.IsTaken = 0
            l_newJinlge.RadioId = radioOwn
            l_newJinlge.nmGroup = 0
            l_newJinlge.nmStatus = 0
            l_newJinlge.HbModified = 0

            ' 01_contents
            If String.IsNullOrWhiteSpace(voiceText) = False Then
                l_newJinlge.Text = setDatabaseTextFieldNews(voiceText, 0)
            End If

            l_newJinlge.Genre = 0

            ' 02_msm
            l_newJinlge.Contributor = 0

            ' create record
            l_newJinlge.RecordDate = l_lngNowTimeUnix
            l_newJinlge.RecordComputer = setDatabaseTextFieldNews(defComputerName, 0)
            l_newJinlge.RecordMode = metaDataCreationModeIs
            l_newJinlge.RecorderUser = currentUserID

            ' modify record
            l_newJinlge.RecordModifyDate = l_lngNowTimeUnix
            l_newJinlge.RecordModifyComputer = setDatabaseTextFieldNews(defComputerName, 0)
            l_newJinlge.RecordModifyMode = metaDataCreationModeIs
            l_newJinlge.RecordModifyUser = currentUserID

            ' Create data
            ' detect, if first
            l_newJinlge.DataCreationDate = 0
            l_newJinlge.DataCreationUser = 0

            ' modify data
            l_newJinlge.DataModifyDate = 0
            l_newJinlge.DataModifyUser = 0

            l_newJinlge.ValidityDate = l_lngLastDayUnix
            l_newJinlge.CopyrightExpirationDate = l_lngDeletedDayUnix

            l_newJinlge.Source = 0
            l_newJinlge.SourceHolder = 0

            l_newJinlge.Quality = 0
            l_newJinlge.ArchiveRecorder = 0
            l_newJinlge.Reviewer = 0

            ' 04_ontheair
            l_newJinlge.OnAirFirstDate = l_lngNowTimeUnix
            l_newJinlge.OnAirFirstRadio = 0
            l_newJinlge.OnAirLastDate = l_lngLastDayUnix
            l_newJinlge.OnAirLastRadio = 0
            l_newJinlge.OnAirFurtherDate = l_lngNowTimeUnix
            l_newJinlge.OnAirFurtherRadio = 0

            ' 05_contact
            l_newJinlge.ContactType = 0
            l_newJinlge.OriginPlace = 0
            l_newJinlge.OriginTime = 0
            l_newJinlge.Rights = 0
            l_newJinlge.PermissionInternal = 0
            l_newJinlge.PermissionExternal = 0

            l_newJinlge.JingleGroup = voiceGroup

            l_newJinlge.Intro1 = intro
            l_newJinlge.NextCue = nextCue
            l_newJinlge.FadeCue = fadeCue

            l_newJinlge.StartTempo = startTempo
            l_newJinlge.EndTempo = endTempo

            l_newJinlge.FilterCommand = sFilterCommand

            l_newJinlge.InAutomatic = inAutomatic

            'nmhh
            l_newJinlge.Classification = 0
            l_newJinlge.MGenre = 0
            l_newJinlge.MOrigin = 1
            l_newJinlge.MAges = 1
            l_newJinlge.MMttv = 0
            l_newJinlge.MPublicService = 0
            l_newJinlge.MOwnProduction = 1
            l_newJinlge.MProgramType = 0
            l_newJinlge.MCommunityMediaServiceType = 0

            ' previously not used
            l_newJinlge.ExtID = setDatabaseTextFieldNews(stockID, 0)

            l_newJinlge.Perf1Id = 0
            l_newJinlge.Perf2Id = 0
            l_newJinlge.Perf3Id = 0
            l_newJinlge.PerfRole = 0
            l_newJinlge.LStyle = 0

            l_newJinlge.Format = setDatabaseTextFieldNews(selInfo, 58) 'GetInfosWithAttention_Short_Universal(-1, selFile)


            l_newJinlge.CommitChangesToDb(Application.GlobalVariables.DBHelper)
            Application.GlobalVariables.jinglesDict.Add(l_newJinlge.Id, l_newJinlge)
            l_newID = l_newJinlge.Id

            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fname,
                                          $"New Signal/Jingle was added to db with ID:{l_newJinlge.Id}, Title:{l_newJinlge.Title}")
        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fname, ex)
            Return 0
        End Try

        Return l_newID
    End Function
    ''' <summary>
    ''' Crates a new jingle from data insert ot DB and Dict
    ''' </summary>
    ''' <param name="selInfo"></param>
    ''' <param name="soundFlag"></param>
    ''' <param name="stockID"></param>
    ''' <param name="title"></param>
    ''' <param name="extID"></param>
    ''' <param name="msLength"></param>
    ''' <param name="volume"></param>
    ''' <param name="intro"></param>
    ''' <param name="nextCue"></param>
    ''' <param name="fadeCue"></param>
    ''' <param name="startTempo"></param>
    ''' <param name="endTempo"></param>
    ''' <param name="inAutomatic"></param>
    ''' <param name="sFilterCommand"></param>
    ''' <param name="voiceGroup"></param>
    ''' <param name="voiceCommand"></param>
    ''' <param name="radioOwn"></param>
    ''' <param name="metaDataCreationModeIs"></param>
    ''' <param name="voiceText"></param>
    ''' <returns></returns>
    Public Function AddNewCommercialsToDb(ByVal selInfo As String, ByVal soundFlag As String,
                                            ByVal stockID As String, ByVal title As String, ByVal extID As String,
                                            ByVal msLength As Long, ByVal volume As Integer,
                                            ByVal intro As Long, ByVal nextCue As Long, ByVal fadeCue As Long,
                                            ByVal startTempo As Integer, ByVal endTempo As Integer,
                                            ByVal inAutomatic As Integer, ByVal sFilterCommand As String,
                                            ByVal voiceGroup As Long, ByVal voiceCommand As String,
                                            ByVal radioOwn As Long, ByVal metaDataCreationModeIs As String,
                                            Optional ByVal voiceText As String = "") As Long

        Dim l_fname As String = "AddNewJingleToDb()"
        Dim l_recordID As Long = 0
        Dim l_newCommercials As New TblCommercials()

        Dim l_newID As Integer = 0

        Dim l_lngNowTimeUnix As Long = 0
        Dim l_lngFirstDayUnix As Long
        Dim l_lngLastDayUnix As Long
        Dim l_lngDeletedDayUnix As Long

        Try
            l_lngNowTimeUnix = NormalToUnix(NowToStringForUnixTime(DateTime.Now), "AddNewJingleToDb")
            l_lngFirstDayUnix = NormalToUnix(Format(DateTime.Now, "yyyy.MM.dd 00:00:00"), "AddNewJingleToDb")
            l_lngLastDayUnix = getLastDayByFlag(soundFlag, DateTime.Today)
            l_lngDeletedDayUnix = getDeletedDayByFlag(soundFlag, DateTime.Today)

            ' 00_
            l_newCommercials.Title = setDatabaseTextFieldNews(title, 94)
            l_newCommercials.TitleType = 0

            l_newCommercials.Editor1 = currentUserID
            l_newCommercials.Editor2 = 0

            ' 00_ right
            l_newCommercials.Language = 0
            l_newCommercials.Media = 0
            l_newCommercials.Year = Year(Now)
            l_newCommercials.Month = Month(Now)

            l_newCommercials.Publisher = 0

            l_newCommercials.Author1 = 0
            l_newCommercials.Author2 = 0
            l_newCommercials.Author3 = 0


            l_newCommercials.FirstDay = l_lngFirstDayUnix
            l_newCommercials.LastDay = l_lngLastDayUnix
            l_newCommercials.DayOfDeletion = l_lngDeletedDayUnix

            l_newCommercials.MsLength = msLength
            l_newCommercials.Volume = volume

            l_newCommercials.FileLength = 0
            l_newCommercials.IsTaken = 0
            l_newCommercials.RadioId = radioOwn
            l_newCommercials.nmGroup = 0
            l_newCommercials.nmStatus = 0
            l_newCommercials.HbModified = 0

            ' 01_contents
            If String.IsNullOrWhiteSpace(voiceText) = False Then
                l_newCommercials.Text = setDatabaseTextFieldNews(voiceText, 0)
            End If

            l_newCommercials.Genre = 0

            ' 02_msm
            l_newCommercials.Contributor = 0

            ' create record
            l_newCommercials.RecordDate = l_lngNowTimeUnix
            l_newCommercials.RecordComputer = setDatabaseTextFieldNews(defComputerName, 0)
            l_newCommercials.RecordMode = metaDataCreationModeIs
            l_newCommercials.RecorderUser = currentUserID

            ' modify record
            l_newCommercials.RecordModifyDate = l_lngNowTimeUnix
            l_newCommercials.RecordModifyComputer = setDatabaseTextFieldNews(defComputerName, 0)
            l_newCommercials.RecordModifyMode = metaDataCreationModeIs
            l_newCommercials.RecordModifyUser = currentUserID

            ' Create data
            ' detect, if first
            l_newCommercials.DataCreationDate = 0
            l_newCommercials.DataCreationUser = 0

            ' modify data
            l_newCommercials.DataModifyDate = 0
            l_newCommercials.DataModifyUser = 0

            l_newCommercials.ValidityDate = l_lngLastDayUnix
            l_newCommercials.CopyrightExpirationDate = l_lngDeletedDayUnix

            l_newCommercials.Source = 0
            l_newCommercials.SourceHolder = 0

            l_newCommercials.Quality = 0
            l_newCommercials.ArchiveRecorder = 0
            l_newCommercials.Reviewer = 0

            ' 04_ontheair
            l_newCommercials.OnAirFirstDate = l_lngNowTimeUnix
            l_newCommercials.OnAirFirstRadio = 0
            l_newCommercials.OnAirLastDate = l_lngLastDayUnix
            l_newCommercials.OnAirLastRadio = 0
            l_newCommercials.OnAirFurtherDate = l_lngNowTimeUnix
            l_newCommercials.OnAirFurtherRadio = 0

            ' 05_contact
            l_newCommercials.ContactType = 0
            l_newCommercials.OriginPlace = 0
            l_newCommercials.OriginTime = 0
            l_newCommercials.Rights = 0
            l_newCommercials.PermissionInternal = 0
            l_newCommercials.PermissionExternal = 0

            ' 06_remark

            l_newCommercials.VoiceCommand = setDatabaseTextField_DoNotReplaceSystemChars(voiceCommand)

            'nmhh
            l_newCommercials.Classification = 0
            l_newCommercials.MGenre = 0
            l_newCommercials.MOrigin = 1
            l_newCommercials.MAges = 1
            l_newCommercials.MMttv = 0
            l_newCommercials.MPublicService = 0
            l_newCommercials.MOwnProduction = 1
            l_newCommercials.MProgramType = 0
            l_newCommercials.MCommunityMediaServiceType = 0

            ' previously not used
            l_newCommercials.ExtID = setDatabaseTextFieldNews(stockID, 0)

            l_newCommercials.Perf1Id = 0
            l_newCommercials.Perf2Id = 0
            l_newCommercials.Perf3Id = 0
            l_newCommercials.PerfRole = 0
            l_newCommercials.LStyle = 0

            l_newCommercials.Format = setDatabaseTextFieldNews(selInfo, 58) 'GetInfosWithAttention_Short_Universal(-1, selFile)

            l_newCommercials.CommitChangesToDb(Application.GlobalVariables.DBHelper)
            Application.GlobalVariables.commercialsDict.Add(l_newCommercials.Id, l_newCommercials)
            l_newID = l_newCommercials.Id

            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fname,
                                          $"New Commercials was added to db with ID:{l_newCommercials.Id}, Title:{l_newCommercials.Title}")
        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fname, ex)
            Return 0
        End Try

        Return l_newID
    End Function

    ''' <summary>
    ''' Crates a new Voice from data insert ot DB and Dict
    ''' </summary>
    ''' <param name="selInfo"></param>
    ''' <param name="soundFlag"></param>
    ''' <param name="stockID"></param>
    ''' <param name="title"></param>
    ''' <param name="extID"></param>
    ''' <param name="msLength"></param>
    ''' <param name="volume"></param>
    ''' <param name="intro"></param>
    ''' <param name="nextCue"></param>
    ''' <param name="fadeCue"></param>
    ''' <param name="startTempo"></param>
    ''' <param name="endTempo"></param>
    ''' <param name="inAutomatic"></param>
    ''' <param name="sFilterCommand"></param>
    ''' <param name="voiceGroup"></param>
    ''' <param name="voiceCommand"></param>
    ''' <param name="radioOwn"></param>
    ''' <param name="metaDataCreationModeIs"></param>
    ''' <param name="voiceText"></param>
    ''' <returns></returns>
    Public Function AddNewVoiceToDb(ByVal selInfo As String, ByVal soundFlag As String,
                                    ByVal stockID As String, ByVal title As String, ByVal extID As String,
                                    ByVal msLength As Long, ByVal volume As Integer,
                                    ByVal intro As Long, ByVal nextCue As Long, ByVal fadeCue As Long,
                                    ByVal startTempo As Integer, ByVal endTempo As Integer,
                                    ByVal inAutomatic As Integer, ByVal sFilterCommand As String,
                                    ByVal voiceGroup As Long, ByVal voiceCommand As String,
                                    ByVal radioOwn As Long, ByVal metaDataCreationModeIs As String,
                                    Optional ByVal voiceText As String = "") As Long

        Dim l_fname As String = "AddNewJingleToDb()"
        Dim l_recordID As Long = 0
        Dim l_newVoice As New TblVoice()

        Dim l_newID As Integer = 0

        Dim l_lngNowTimeUnix As Long = 0
        Dim l_lngFirstDayUnix As Long
        Dim l_lngLastDayUnix As Long
        Dim l_lngDeletedDayUnix As Long

        Try
            l_lngNowTimeUnix = NormalToUnix(NowToStringForUnixTime(DateTime.Now), "AddNewJingleToDb")
            l_lngFirstDayUnix = NormalToUnix(Format(DateTime.Now, "yyyy.MM.dd 00:00:00"), "AddNewJingleToDb")
            l_lngLastDayUnix = getLastDayByFlag(soundFlag, DateTime.Today)
            l_lngDeletedDayUnix = getDeletedDayByFlag(soundFlag, DateTime.Today)

            ' 00_
            l_newVoice.Title = setDatabaseTextFieldNews(title, 94)
            l_newVoice.TitleType = 0

            l_newVoice.Editor1 = currentUserID
            l_newVoice.Editor2 = 0

            ' 00_ right
            l_newVoice.Language = 0
            l_newVoice.Media = 0
            l_newVoice.Year = Year(Now)
            l_newVoice.Month = Month(Now)

            l_newVoice.Publisher = 0

            l_newVoice.Author1 = 0
            l_newVoice.Author2 = 0
            l_newVoice.Author3 = 0


            l_newVoice.FirstDay = l_lngFirstDayUnix
            l_newVoice.LastDay = l_lngLastDayUnix
            l_newVoice.DayOfDeletion = l_lngDeletedDayUnix

            l_newVoice.MsLength = msLength
            l_newVoice.Volume = volume

            l_newVoice.FileLength = 0
            l_newVoice.IsTaken = 0
            l_newVoice.RadioId = radioOwn
            l_newVoice.nmGroup = 0
            l_newVoice.nmStatus = 0
            l_newVoice.HbModified = 0

            ' 01_contents
            If String.IsNullOrWhiteSpace(voiceText) = False Then
                l_newVoice.Text = setDatabaseTextFieldNews(voiceText, 0)
            End If

            l_newVoice.Genre = 0

            ' 02_msm
            l_newVoice.Contributor = 0

            ' create record
            l_newVoice.RecordDate = l_lngNowTimeUnix
            l_newVoice.RecordComputer = setDatabaseTextFieldNews(defComputerName, 0)
            l_newVoice.RecordMode = metaDataCreationModeIs
            l_newVoice.RecorderUser = currentUserID

            ' modify record
            l_newVoice.RecordModifyDate = l_lngNowTimeUnix
            l_newVoice.RecordModifyComputer = setDatabaseTextFieldNews(defComputerName, 0)
            l_newVoice.RecordModifyMode = metaDataCreationModeIs
            l_newVoice.RecordModifyUser = currentUserID

            ' Create data
            ' detect, if first
            l_newVoice.DataCreationDate = 0
            l_newVoice.DataCreationUser = 0

            ' modify data
            l_newVoice.DataModifyDate = 0
            l_newVoice.DataModifyUser = 0

            l_newVoice.ValidityDate = l_lngLastDayUnix
            l_newVoice.CopyrightExpirationDate = l_lngDeletedDayUnix

            l_newVoice.Source = 0
            l_newVoice.SourceHolder = 0

            l_newVoice.Quality = 0
            l_newVoice.ArchiveRecorder = 0
            l_newVoice.Reviewer = 0

            ' 04_ontheair
            l_newVoice.OnAirFirstDate = l_lngNowTimeUnix
            l_newVoice.OnAirFirstRadio = 0
            l_newVoice.OnAirLastDate = l_lngLastDayUnix
            l_newVoice.OnAirLastRadio = 0
            l_newVoice.OnAirFurtherDate = l_lngNowTimeUnix
            l_newVoice.OnAirFurtherRadio = 0

            ' 05_contact
            l_newVoice.ContactType = 0
            l_newVoice.OriginPlace = 0
            l_newVoice.OriginTime = 0
            l_newVoice.Rights = 0
            l_newVoice.PermissionInternal = 0
            l_newVoice.PermissionExternal = 0

            ' 06_remark

            ' flag specific
            l_newVoice.VoiceGroup = voiceGroup

            'nmhh
            l_newVoice.Classification = 0
            l_newVoice.MGenre = 0
            l_newVoice.MOrigin = 1
            l_newVoice.MAges = 1
            l_newVoice.MMttv = 0
            l_newVoice.MPublicService = 0
            l_newVoice.MOwnProduction = 1
            l_newVoice.MProgramType = 0
            l_newVoice.MCommunityMediaServiceType = 0

            ' previously not used
            l_newVoice.ExtID = setDatabaseTextFieldNews(stockID, 0)

            l_newVoice.Perf1Id = 0
            l_newVoice.Perf2Id = 0
            l_newVoice.Perf3Id = 0
            l_newVoice.PerfRole = 0
            l_newVoice.LStyle = 0

            l_newVoice.Format = setDatabaseTextFieldNews(selInfo, 58) 'GetInfosWithAttention_Short_Universal(-1, selFile)


            l_newVoice.CommitChangesToDb(Application.GlobalVariables.DBHelper)
            Application.GlobalVariables.voicesDict.Add(l_newVoice.Id, l_newVoice)
            l_newID = l_newVoice.Id

            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fname,
                                          $"New Voice was added to db with ID:{l_newVoice.Id}, Title:{l_newVoice.Title}")
        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fname, ex)
            Return 0
        End Try

        Return l_newID
    End Function


    'Public Function Query_GroupDeletion(ByVal tableIs As String, ByVal ID As Long, ByVal deleteMode As String) As String

    '    Dim query As String

    '    Dim thisTable As String
    '    Dim thisIDField As String

    '    Try
    '        thisTable = ""
    '        thisIDField = ""
    '        Select Case tableIs
    '            Case "songs"
    '                thisTable = defTblMetaDataSongCategory
    '                thisIDField = defMetaDataForeignKeyTable_ID

    '            Case "jingles"
    '                thisTable = defTblSignalGroups
    '                thisIDField = defSignalGroupsID

    '            Case "clx"
    '                thisTable = defTblCLXGroups
    '                thisIDField = defCLXGroupsID

    '            Case "voice"
    '                thisTable = defTblVoiceGroups
    '                thisIDField = defVoiceGroupsID
    '        End Select

    '        query = "UPDATE " & thisTable & " SET " & defMetaDataForeignKeyTable_Deleted & " = " & NormalToUnix(NowToStringForUnixTime(DateTime.Now), "Query_GroupDeletion") & ", " &
    '                    defMetaDataForeignKeyTable_DeletedUser & " = " & currentUserID & ", " &
    '                    defMetaDataForeignKeyTable_DeletedComputer & " = '" & Environment.MachineName & "', " &
    '                    defMetaDataForeignKeyTable_DeletedInfo & " = '" & deleteMode & "'" &
    '                    " WHERE " & thisIDField & " = " & ID

    '        Return query
    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "Query_GroupDeletion: " & ex.ToString)
    '        Return ""
    '    End Try
    'End Function


    '***********************************************************************************************************
    '***********************************************************************************************************
    '***********************************************************************************************************
    '***********************************************************************************************************
    '*** SONGS
    '***********************************************************************************************************
    '***********************************************************************************************************
    '***********************************************************************************************************
    '***********************************************************************************************************
    '******************************************
    '* performer
    '******************************************
    ' select from main table: Performer
    'Public Function Query_Select_Table_Performer() As String
    '    Dim query As String
    '    query = "select " & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_ID & " AS IDF " _
    '            & ", " & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_Title & " AS TIF " _
    '            & " From " _
    '            & defTblMetaDataPerformer _
    '            & " Order By " _
    '            & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_Title

    '    Return query
    'End Function

    '' select from main table: Performer groups
    'Public Function Query_Select_Table_PerformerGroup() As String
    '    Dim query As String
    '    query = "select " & defTblMetaDataPerformerGroup & "." & defMetaDataForeignKeyTable_ID & " AS IDF " _
    '            & ", " & defTblMetaDataPerformerGroup & "." & defMetaDataForeignKeyTable_Title & " AS TIF " _
    '            & ", " & defTblMetaDataPerformerGroup & "." & defSongPerfGroupCommand _
    '            & " From " _
    '            & defTblMetaDataPerformerGroup _
    '            & " Order By " _
    '            & defTblMetaDataPerformerGroup & "." & defMetaDataForeignKeyTable_Title

    '    Return query
    'End Function

    'Public Function Query_Select_Table_Category(ByVal selectOnlyOneRadio As Boolean, ByVal selRadioOwnerID As Long) As String
    '    Dim query As String

    '    query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongCategory
    '    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"

    '    If selectOnlyOneRadio = False Then
    '        If selRadioOwnerID > 0 Then query = query & " AND " & defMetaDataForeignKeyTable_RadioID & " = " & selRadioOwnerID & " OR " & defMetaDataForeignKeyTable_RadioID & " = 0"
    '    Else
    '        If selRadioOwnerID > 0 Then query = query & " AND " & defMetaDataForeignKeyTable_RadioID & " = " & selRadioOwnerID
    '    End If

    '    query = query & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC"


    '    Return query
    'End Function

    'Public Function Query_Select_Table_Category_ByPermission() As String

    '    Dim query As String

    '    query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongCategory
    '    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
    '    If Len(QUERY_songCategory_CAT_VIS) > 0 Then query = query & " AND " & defMetaDataForeignKeyTable_ID & " NOT IN (" & QUERY_songCategory_CAT_VIS & ")"

    '    query = query & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC"



    '    Return query
    'End Function

    '******************************************
    '* language
    '******************************************
    ' select from main table: Language
    'Public Function Query_Select_Table_Language() As String
    '    Dim query As String
    '    query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF " _
    '            & ", " & defMetaDataForeignKeyTable_Title & " AS TIF " _
    '            & " From " _
    '            & defTblMetaDataLanguage _
    '            & " Order By " _
    '            & defMetaDataForeignKeyTable_Title & " ASC"

    '    Return query
    'End Function

    '******************************************
    '* style
    '******************************************
    ' select from main table: Style
    'Public Function Query_Select_Table_Style() As String
    '    Dim query As String

    '    query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF, " &
    '                        defMetaDataForeignKeyTable_Title & " AS TIF" _
    '            & " From " & defTblMetaDataSongStyle _
    '            & " Order By " _
    '            & defMetaDataForeignKeyTable_Title & " ASC"

    '    Return query
    'End Function

    ''******************************************
    ''* tempo
    ''******************************************
    '' select from main table: Tempo
    'Public Function Query_Select_Table_Tempo() As String
    '    Dim query As String

    '    query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF" _
    '            & " From " & defTblMetaDataSongTempo _
    '            & " Order By " _
    '            & defMetaDataForeignKeyTable_Title & " ASC"

    '    Return query
    'End Function

    ''******************************************
    ''* media
    ''******************************************
    '' select from main table: Media
    'Public Function Query_Select_Table_Media() As String
    '    Dim query As String

    '    query = "select " _
    '          & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF" _
    '          & " From " & defTblMetaDataMedia _
    '          & " Order By " & defMetaDataForeignKeyTable_Title

    '    Return query
    'End Function

    ''******************************************
    ''* publisher
    ''******************************************
    '' select from main table: Publisher
    'Public Function Query_Select_Table_Publisher() As String
    '    Dim query As String

    '    query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF" _
    '             & " From " & defTblMetaDataPublisher _
    '             & " Order By " & defMetaDataForeignKeyTable_Title


    '    Return query
    'End Function

    '******************************************
    '* author
    '******************************************
    '' select from main table: Author
    'Public Function Query_Select_Table_Author() As String
    '    Dim query As String

    '    query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF" _
    '            & " From " & defTblMetaDataAuthor _
    '            & " Order By " _
    '            & defMetaDataForeignKeyTable_Title & " ASC"

    '    Return query
    'End Function

    ''***********************************************************************************************************
    ''***********************************************************************************************************
    ''*** VOICE QUERY
    ''***********************************************************************************************************
    ''***********************************************************************************************************
    'Public Function voiceQueryNews(ByVal feltetel As String, ByVal items As Long, ByVal showActalVoices As Integer,
    '                               ByVal actualDateLongStart As Long, ByVal actualDateLongEnd As Long) As String

    '    Dim query As String
    '    Dim limitString As String

    '    If items > 0 Then
    '        limitString = "top " & items & " "
    '    Else
    '        limitString = ""
    '    End If

    '    query = "select " & limitString & def_00_ID &
    '            ", " & def_00_Title & " AS sysColCim" &
    '            ", " & def_00_MSLength &
    '            ", " & def_03_RecordModifyDate &
    '            ", " & def_03_RecordModifyUser &
    '            " From " & defTblVoice

    '    If feltetel <> "norecords" Then
    '        query = query & " Where " & feltetel
    '    Else
    '        query = query & " Where " & def_00_ID & " = 0"
    '        Return query
    '        Exit Function
    '    End If

    '    If showActalVoices = 1 Then
    '        query = query & " AND " & def_00_FirstDay & " <= " & actualDateLongStart
    '        query = query & " AND " & def_00_LastDay & " >= " & actualDateLongEnd
    '    End If

    '    query = query & " Order By " & def_00_ID & " DESC"

    '    'Debug.Print("actualDateLongStart: " & actualDateLongStart & " " & UnixToNormal(actualDateLongStart))
    '    'Debug.Print("actualDateLongEnd: " & actualDateLongEnd & " " & UnixToNormal(actualDateLongEnd))

    '    'Debug.Print(query)

    '    Return query
    'End Function

    'Public Function voiceQueryReceditor(ByVal groupID As Long, ByVal itemsToShow As Integer) As String

    '    Dim query As String

    '    If itemsToShow < 10 Then itemsToShow = 50

    '    query = "select top " & itemsToShow & " " & def_00_Title & " AS Button" _
    '            & ", " & def_00_Title & " AS sysVoice" _
    '            & ", " & def_00_Title & " AS sysIdo" _
    '            & ", " & def_00_ID _
    '            & ", " & def_00_MSLength _
    '            & ", " & def_00_FirstDay _
    '            & ", " & def_00_LastDay _
    '            & ", " & def_00_DayOfDeletion _
    '            & " From " & defTblVoice

    '    If groupID > 0 Then query = query & " Where " & def_00_VoiceGroup & " = " & groupID

    '    query = query & " Order By " & def_00_ID & " DESC"

    '    Return query

    'End Function


    'Public Function voiceQueryPlayer(ByVal ID As Long, ByVal feltetel As String, ByVal itemCount As Integer) As String

    '    Dim query As String

    '    query = "select top " & itemCount & " " & def_00_Title & " AS sysTitle" _
    '            & ", " & def_00_Title & " AS sysRecorded" _
    '            & ", " & def_00_Title & " AS sysLength" _
    '            & ", " & def_00_MSLength & " AS itsMSlength" _
    '            & ", " & def_00_ID & " AS itsID" _
    '            & ", " & def_00_IsTaken & " AS isTaken" _
    '            & ", " & def_00_Volume & " AS itsvolume" _
    '            & ", " & def_03_RecordDate & " AS itcreated" _
    '            & ", " & def_03_RecordModifyDate & " AS itupdated" _
    '            & ", " & def_00_FirstDay _
    '            & ", " & def_00_LastDay _
    '            & ", " & def_00_DayOfDeletion _
    '            & " From " & defTblVoice

    '    query = query & feltetel
    '    query = query & " Order By " & def_00_ID & " DESC"

    '    Return query

    'End Function

    ' used in surfer and playlistEditor
    '*** SimpleCLX: GetVoiceGroups, PlaylistEditor: GetVoiceGroups
    '***
    '***

    'Public Function voiceGroupQuery() As String

    '    Dim query As String

    '    query = "SELECT " & defVoiceGroupsID & ", "
    '    query = query & defVoiceGroupsTitle & ", "
    '    query = query & defVoiceGroupsOrder & ", "
    '    query = query & defVoiceGroupsOwnRadio
    '    query = query & " FROM " & defTblVoiceGroups
    '    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
    '    'query = query & " WHERE (" & defVoiceGroupsOwnRadio & " = 0 OR " & defVoiceGroupsOwnRadio & " = " & metaDataRadioOwnerIsMain & ")"

    '    If Len(QUERY_voiceGroup_CAT_VIS) > 0 Then query = query & " AND " & defVoiceGroupsID & " NOT IN (" & QUERY_voiceGroup_CAT_VIS & ")"

    '    query = query & " ORDER BY " & defVoiceGroupsTitle & " ASC"

    '    Return query

    'End Function

    'Public Function voiceGroupQueryIdf() As String

    '    Dim query As String

    '    query = "SELECT " & defVoiceGroupsID & " AS IDF, "
    '    query = query & defVoiceGroupsTitle & " AS TIF "
    '    query = query & " FROM " & defTblVoiceGroups
    '    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
    '    'query = query & " WHERE (" & defVoiceGroupsOwnRadio & " = 0 OR " & defVoiceGroupsOwnRadio & " = " & metaDataRadioOwnerIsMain & ")"

    '    If Len(QUERY_voiceGroup_CAT_VIS) > 0 Then query = query & " AND " & defVoiceGroupsID & " NOT IN (" & QUERY_voiceGroup_CAT_VIS & ")"

    '    query = query & " ORDER BY " & defVoiceGroupsTitle & " ASC"

    '    Return query

    'End Function

    'Public Function voiceGroupQueryAdminMode() As String

    '    Dim query As String

    '    query = "SELECT " & defVoiceGroupsID & ", "
    '    query = query & defVoiceGroupsTitle & ", "
    '    query = query & defVoiceGroupsOrder & ", "
    '    query = query & defVoiceGroupsOwnRadio
    '    query = query & " FROM " & defTblVoiceGroups
    '    If Len(QUERY_voiceGroup_CAT_VIS) > 0 Then query = query & " AND " & defVoiceGroupsID & " NOT IN (" & QUERY_voiceGroup_CAT_VIS & ")"

    '    query = query & " ORDER BY " & defVoiceGroupsOwnRadio & " ASC, " & defVoiceGroupsTitle & " ASC"

    '    Return query

    'End Function

    'Public Function voiceQuerySurfer()

    '    Dim query As String

    '    If defOnlyLast1000_Voice = 1 Then
    '        query = "select top 1000 "
    '    Else
    '        query = "select "
    '    End If

    '    query = query & def_00_Title & " AS sysSound" _
    '            & ", " & def_00_Title & " AS sysRecorded" _
    '            & ", " & def_00_Title & " AS sysLength" _
    '            & ", " & def_00_MSLength & " AS itsMSlength" _
    '            & ", " & def_00_ID & " AS itsID" _
    '            & ", " & def_00_IsTaken & " AS isTaken" _
    '            & ", " & def_00_Volume & " AS itsvolume" _
    '            & ", " & def_03_RecordDate & " AS itcreated" _
    '            & ", " & def_03_RecordModifyDate & " AS itupdated" _
    '            & ", " & def_00_FirstDay _
    '            & ", " & def_00_LastDay _
    '            & ", " & def_00_DayOfDeletion _
    '            & ", " & def_00_Title & " AS srch" _
    '            & ", " & def_00_Title & " AS sele" _
    '            & ", " & def_00_VoiceGroup _
    '            & ", " & def_00_Volume & " AS fkStartCue" _
    '            & ", " & def_00_Volume & " AS fkEndCue" _
    '            & ", " & def_00_Volume & " AS fkNextCue" _
    '            & ", " & def_00_Volume & " AS fkFadeCue" _
    '            & ", " & def_00_Format _
    '            & " From " & defTblVoice _
    '            & " WHERE " & def_00_ID & " > 0"

    '    ' 12=search
    '    ' 13=select

    '    ' 19=sound format ' added 20120611

    '    Return query

    'End Function


    'Public Function voiceQueryJinglesPalette(ByVal groupID As Long, ByVal radioID As Integer)

    '    Dim query As String

    '    query = "select top 20 " & def_00_Title _
    '            & ", " & def_00_MSLength _
    '            & ", " & def_00_ID _
    '            & ", " & def_00_Volume _
    '            & " From " & defTblVoice
    '    If groupID > 0 Then
    '        query = query & " Where " & def_00_VoiceGroup & " = " & groupID
    '        query = query & " AND (" & def_00_RadioID & " = " & radioID & " OR " & def_00_RadioID & " = 0)"
    '    Else
    '        query = query & " WHERE (" & def_00_RadioID & " = " & radioID & " OR " & def_00_RadioID & " = 0)"
    '        If Len(QUERY_voiceGroup_CAT_VIS) > 0 Then query = query & " AND " & def_00_VoiceGroup & " NOT IN (" & QUERY_voiceGroup_CAT_VIS & ")"
    '    End If

    '    query = query & " Order By " & def_00_ID & " DESC"

    '    Return query

    'End Function


    'Public Function voiceQuerySimpleCLX(groupID As Long, itemCount As Integer) As String

    '    Dim query As String
    '    Dim limitString As String

    '    If itemCount < 10 Then itemCount = 500

    '    If itemCount > 0 Then
    '        limitString = "top " & itemCount & " "
    '    Else
    '        limitString = ""
    '    End If

    '    query = "select " & limitString & def_00_ID &
    '            ", " & def_00_Title &
    '            ", " & def_00_MSLength &
    '            ", " & def_03_RecordModifyDate &
    '            ", " & def_03_RecordModifyUser &
    '            " From " & defTblVoice

    '    query = query & " WHERE " & def_00_ID & " > 0"

    '    If groupID > 0 Then
    '        query = query & " AND " & def_00_VoiceGroup & " = " & groupID
    '    Else
    '        'query = query & CreateInQuery_Voices()
    '    End If
    '    query = query & " Order By " & def_00_ID & " DESC"

    '    'Debug.Print(query)

    '    Return query
    'End Function

    'Public Function AdSoundsQuerySimpleCLX(itemCount As Integer) As String

    '    Dim query As String
    '    Dim limitString As String

    '    If itemCount < 10 Then itemCount = 500

    '    If itemCount > 0 Then
    '        limitString = "top " & itemCount & " "
    '    Else
    '        limitString = ""
    '    End If

    '    query = "select " & limitString & def_00_ID &
    '            ", " & def_00_Title &
    '            ", " & def_00_MSLength &
    '            ", " & def_03_RecordModifyDate &
    '            ", " & def_08_VoiceCommand &
    '            " From " & defTblCommercialsSound

    '    query = query & " WHERE " & def_00_ID & " > 0"

    '    query = query & " Order By " & def_00_ID & " DESC"
    '    Return query

    'End Function

    'Public Function CreateInQuery_Songs() As String

    '    Dim query As String = ""
    '    Dim inQuery As String

    '    inQuery = QUERY_IN_AllEnabledAndNotDeleted(0) & QUERY_IN_NonCategorized(0)

    '    inQuery = Trim$(inQuery)

    '    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    '    If Len(inQuery) > 0 Then
    '        query = " AND " & def_07_PrimCat & " IN (" & inQuery & ")"
    '    Else
    '        query = query & " AND " & def_07_PrimCat & " = 999999" ' impossible value
    '    End If

    '    Return query

    'End Function

    'Public Function CreateInQuery_SongsNonCategorized() As String

    '    Dim query As String = ""
    '    Dim inQuery As String

    '    inQuery = QUERY_IN_NonCategorized(0)

    '    inQuery = Trim$(inQuery)

    '    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    '    If Len(inQuery) > 0 Then
    '        query = " AND " & def_07_PrimCat & " IN (" & inQuery & ")"
    '    Else
    '        query = query & " AND " & def_07_PrimCat & " = 999999" ' impossible value
    '    End If

    '    Return query

    'End Function

    'Public Function CreateInQuery_Jingles() As String

    '    Dim query As String = ""
    '    Dim inQuery As String

    '    inQuery = QUERY_IN_AllEnabledAndNotDeleted(2) & QUERY_IN_NonCategorized(2)
    '    inQuery = Trim$(inQuery)
    '    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    '    If Len(inQuery) > 0 Then
    '        query = " AND " & def_00_JingleGroup & " IN (" & inQuery & ")"
    '    Else
    '        query = query & " AND " & def_00_JingleGroup & " = 999999" ' impossible value
    '    End If

    '    Return query
    'End Function

    'Public Function CreateInQuery_Clx() As String

    '    Dim query As String = ""
    '    Dim inQuery As String

    '    inQuery = QUERY_IN_AllEnabledAndNotDeleted(3) & QUERY_IN_NonCategorized(3)
    '    inQuery = Trim$(inQuery)
    '    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    '    If Len(inQuery) > 0 Then
    '        query = " AND " & defCLXCompGroupID & " IN (" & inQuery & ")"
    '    Else
    '        query = query & " AND " & defCLXCompGroupID & " = 999999" ' impossible value
    '    End If

    '    Return query
    'End Function

    'Public Function CreateInQuery_Voices() As String

    '    Dim query As String = ""
    '    Dim inQuery As String

    '    inQuery = QUERY_IN_AllEnabledAndNotDeleted(4) & QUERY_IN_NonCategorized(4)
    '    inQuery = Trim$(inQuery)
    '    If Right$(inQuery, 1) = "," Then inQuery = Left$(inQuery, Len(inQuery) - 1)
    '    If Len(inQuery) > 0 Then
    '        query = " AND " & def_00_VoiceGroup & " IN (" & inQuery & ")"
    '    Else
    '        query = query & " AND " & def_00_VoiceGroup & " = 999999" ' impossible value
    '    End If

    '    Return query

    'End Function

    'Public Function QUERY_IN_AllEnabledAndNotDeleted(ByVal ssIndex As Integer) As String

    '    Dim G As Long
    '    Dim inQuery As String = ""

    '    Select Case ssIndex
    '        Case 0 '"D"
    '            If (songCategoryArray Is Nothing) = True Then
    '                Return inQuery
    '                Exit Function
    '            End If

    '            For G = LBound(songCategoryArray) To UBound(songCategoryArray)
    '                If G > 0 Then
    '                    If songCategoryArray_ITEM_VIS(G) = True Then
    '                        If songCategoryDeletedArray.Length > G Then
    '                            If songCategoryDeletedArray(G) = 0 And
    '                                   Len(getAvailableElementString(songCategoryArray, G)) > 0 And
    '                                   getAvailableElementBoolean(radioArray_VIS, songCategoryRadioIDArray(G)) = True Then inQuery = inQuery & G & ", "
    '                        End If
    '                    End If
    '                End If
    '                Debug.Print(G & "   inQuery:  " & inQuery)
    '            Next G

    '        Case 2 '"S"
    '            If (jingleGroupArray Is Nothing) = True Then
    '                Return inQuery
    '                Exit Function
    '            End If

    '            For G = LBound(jingleGroupArray) To UBound(jingleGroupArray)
    '                If G > 0 Then
    '                    If jingleGroupArray_ITEM_VIS(G) = True Then
    '                        If jingleGroupDeletedArray.Length > G Then
    '                            If jingleGroupDeletedArray(G) = 0 And
    '                                    Len(getAvailableElementString(jingleGroupArray, G)) > 0 And
    '                                    getAvailableElementBoolean(radioArray_VIS, jingleGroupRadioIDArray(G)) = True Then inQuery = inQuery & G & ", "
    '                        End If
    '                    End If
    '                End If
    '            Next G

    '        Case 3 '"C"
    '            If (clxGroupArray Is Nothing) = True Then
    '                Return inQuery
    '                Exit Function
    '            End If

    '            For G = LBound(clxGroupArray) To UBound(clxGroupArray)
    '                If G > 0 Then
    '                    If clxGroupArray_ITEM_VIS(G) = True Then
    '                        If clxGroupDeletedArray.Length > G Then
    '                            If clxGroupDeletedArray(G) = 0 And
    '                                    Len(getAvailableElementString(clxGroupArray, G)) > 0 And
    '                                    getAvailableElementBoolean(radioArray_VIS, clxGroupRadioIDArray(G)) = True Then inQuery = inQuery & G & ", "
    '                        End If
    '                    End If
    '                End If
    '            Next G

    '        Case 4 '"V"
    '            If (voiceGroupArray Is Nothing) = True Then
    '                Return inQuery
    '                Exit Function
    '            End If

    '            For G = LBound(voiceGroupArray) To UBound(voiceGroupArray)
    '                If G > 0 Then
    '                    If voiceGroupArray_ITEM_VIS(G) = True Then
    '                        If voiceGroupDeletedArray.Length > G Then
    '                            If voiceGroupDeletedArray(G) = 0 And
    '                                    Len(getAvailableElementString(voiceGroupArray, G)) > 0 And
    '                                    getAvailableElementBoolean(radioArray_VIS, voiceGroupRadioIDArray(G)) = True Then inQuery = inQuery & G & ", "
    '                        End If
    '                    End If
    '                End If
    '            Next G

    '    End Select

    '    Return inQuery

    'End Function


    'Public Function QUERY_IN_NonCategorized(ByVal ssIndex As Integer) As String

    '    Dim G As Long
    '    Dim inQuery As String = String.Empty


    '    Select Case ssIndex
    '        Case 0 '"D"
    '            If (songCategoryArray Is Nothing) = True Then
    '                Return String.Empty
    '            End If

    '            If songCategoryArray_ITEM_VIS(0) = False Then
    '                Return String.Empty
    '            End If

    '            For G = 0 To LBound(songCategoryArray) - 1
    '                inQuery = "0, "
    '            Next G

    '            For G = LBound(songCategoryArray) To UBound(songCategoryArray)
    '                If songCategoryDeletedArray.Length > G Then
    '                    If songCategoryDeletedArray(G) > 0 Or Len(getAvailableElementString(songCategoryArray, G)) = 0 Then inQuery = inQuery & G & ", "
    '                End If
    '            Next G

    '        Case 2
    '            If (jingleGroupArray Is Nothing) = True Then
    '                Return String.Empty
    '            End If

    '            If jingleGroupArray_ITEM_VIS(0) = False Then
    '                Return String.Empty
    '            End If

    '            For G = 0 To LBound(jingleGroupArray) - 1
    '                inQuery = "0, "
    '            Next G

    '            For G = LBound(jingleGroupArray) To UBound(jingleGroupArray)
    '                If jingleGroupDeletedArray.Length > G Then
    '                    If jingleGroupDeletedArray(G) > 0 Or Len(getAvailableElementString(jingleGroupArray, G)) = 0 Then inQuery = inQuery & G & ", "
    '                End If
    '            Next G

    '        Case 3
    '            If (clxGroupArray Is Nothing) = True Then
    '                Return String.Empty
    '            End If

    '            If clxGroupArray_ITEM_VIS(0) = False Then
    '                Return String.Empty
    '            End If

    '            For G = 0 To LBound(clxGroupArray) - 1
    '                inQuery = "0, "
    '            Next G

    '            For G = LBound(clxGroupArray) To UBound(clxGroupArray)
    '                If clxGroupDeletedArray.Length > G Then
    '                    If clxGroupDeletedArray(G) > 0 Or Len(getAvailableElementString(clxGroupArray, G)) = 0 Then inQuery = inQuery & G & ", "
    '                End If
    '            Next G

    '        Case 4
    '            If (voiceGroupArray Is Nothing) = True Then
    '                Return String.Empty
    '            End If

    '            If voiceGroupArray_ITEM_VIS(0) = False Then
    '                Return String.Empty
    '            End If

    '            For G = 0 To LBound(voiceGroupArray) - 1
    '                inQuery = "0, "
    '            Next G

    '            For G = LBound(voiceGroupArray) To UBound(voiceGroupArray)
    '                If voiceGroupDeletedArray.Length > G Then
    '                    If voiceGroupDeletedArray(G) > 0 Or Len(getAvailableElementString(voiceGroupArray, G)) = 0 Then inQuery = inQuery & G & ", "
    '                End If
    '            Next G
    '    End Select

    '    Return inQuery
    'End Function

    ''***********************************************************************************************************
    ''***********************************************************************************************************
    ''*** VOICE MODIFY
    ''***********************************************************************************************************
    ''***********************************************************************************************************
    'Public Sub voiceUpdateVoiceDatabase(ByVal dataID As Long, ByVal v_00_Title As String, ByVal v_00_MSLength As Long, ByVal v_03_RecordModifyMode As String, Optional ByVal voiceText As String = "")

    '    Dim query As String

    '    Try
    '        ' check conSQLSongs
    '        If checkSQLDatabase("songs") = False Then
    '            Exit Sub
    '        End If

    '        query = "UPDATE " & defTblVoice & " SET "
    '        If Len(v_00_Title) > 0 Then query = query & def_00_Title & " = '" & v_00_Title & "', "
    '        If v_00_MSLength <> -1 Then query = query & def_00_MSLength & " = " & v_00_MSLength & ", "
    '        query = query & def_03_RecordModifyDate & " = " & NormalToUnix(NowToStringForUnixTime(DateTime.Now), "voiceUpdateVoiceDatabase") & ", "
    '        query = query & def_03_RecordModifyComputer & " = '" & setDatabaseTextFieldNews(defComputerName, 0) & "', "
    '        query = query & def_03_RecordModifyMode & " = '" & v_03_RecordModifyMode & "', "
    '        query = query & def_03_RecordModifyUser & " = " & currentUserID

    '        If Len(voiceText) > 0 Then query = query & ", " & def_01_Text & " = '" & setDatabaseTextFieldNews(voiceText, 0) & "'"

    '        query = query & " where " & def_00_ID & " = " & dataID

    '        executeNonQuery_SQLNative(dbSongsSQLNative, query)

    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "voiceUpdateVoiceDatabase: " & ex.ToString)
    '    End Try
    'End Sub


    'Public Sub updateSelectedDatabase(ByVal selFlag As String, ByVal selTable As String, ByVal selIDField As String, ByVal dataID As Long, ByVal v_00_Title As String, ByVal v_00_MSLength As Long, ByVal v_03_RecordModifyMode As String, Optional ByVal voiceText As String = "")

    '    Dim query As String

    '    Try
    '        ' check conSQLSongs
    '        If checkSQLDatabase("songs") = False Then
    '            Exit Sub
    '        End If

    '        query = "UPDATE " & selTable & " SET "
    '        If Len(v_00_Title) > 0 Then query = query & def_00_Title & " = '" & v_00_Title & "', "
    '        If v_00_MSLength <> -1 Then query = query & def_00_MSLength & " = " & v_00_MSLength & ", "
    '        query = query & def_03_RecordModifyDate & " = " & NormalToUnix(NowToStringForUnixTime(DateTime.Now), "updateSelectedDatabase") & ", "
    '        query = query & def_03_RecordModifyComputer & " = '" & setDatabaseTextFieldNews(defComputerName, 0) & "', "
    '        query = query & def_03_RecordModifyMode & " = '" & v_03_RecordModifyMode & "', "
    '        query = query & def_03_RecordModifyUser & " = " & currentUserID

    '        If Len(voiceText) > 0 Then query = query & ", " & def_01_Text & " = '" & setDatabaseTextFieldNews(voiceText, 0) & "'"

    '        query = query & " where " & selIDField & " = " & dataID

    '        executeNonQuery_SQLNative(dbSongsSQLNative, query)
    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "updateSelectedDatabase: " & ex.ToString)
    '    End Try
    'End Sub

    '**********************************************************************************************************
    '**********************************************************************************************************
    '*** RADIO CBO
    '**********************************************************************************************************
    '**********************************************************************************************************
    '*** SimpleCLX: Calendar load
    '*** PlaylistEditor
    '*** AdminTools: initNewsSettings_Common_1, frmOptions_Archiving load, initAdDayStructuresRadios, frmSettings_RDS load, frm42Archiver load
    '*** Player: startPlayer

    Public Sub getRadiosToCBO(ByVal cbo As ComboBox,
                                Optional ByVal NeedAddAllStationCBOItem As Boolean = False,
                                Optional ByVal NeedAddAllSongsCBOItem As Boolean = False,
                                Optional ByVal p_needAddAllJinglesCBOItem As Boolean = False,
                                Optional ByVal p_needAddAllClxCBOItem As Boolean = False,
                                Optional ByVal p_needAddAllCommercialsCBOItem As Boolean = False,
                                Optional ByVal p_needAddAllVoiceCBOItem As Boolean = False)

        Dim l_fName As String = "getRadiosToCBO()"
        Dim i As Long = 0
        Dim l_radioTitle As String = String.Empty

        Try

            With cbo
                .Items.Clear()
                If NeedAddAllSongsCBOItem = True Then
                    .Items.Add(New clsComDescriptionPair(-1, Application.GetLanguageString("sh_langDict_00149") & " " &
                                                         Application.GetLanguageString("sh_langDict_00150")))
                ElseIf p_needAddAllJinglesCBOItem = True Then
                    .Items.Add(New clsComDescriptionPair(-1, Application.GetLanguageString("sh_langDict_00149") & " " &
                                                         Application.GetLanguageString("sh_langDict_00151")))
                ElseIf p_needAddAllClxCBOItem = True Then
                    .Items.Add(New clsComDescriptionPair(-1, Application.GetLanguageString("sh_langDict_00149") & " " &
                                                         Application.GetLanguageString("edi_con_098")))
                ElseIf p_needAddAllCommercialsCBOItem = True Then
                    .Items.Add(New clsComDescriptionPair(-1, Application.GetLanguageString("sh_langDict_00149") & " " &
                                                         Application.GetLanguageString("edi_con_099")))
                ElseIf p_needAddAllVoiceCBOItem = True Then
                    .Items.Add(New clsComDescriptionPair(-1, Application.GetLanguageString("sh_langDict_00149") & " " &
                                                         Application.GetLanguageString("edi_con_113")))

                End If
                If NeedAddAllStationCBOItem = True Then .Items.Add(New clsComDescriptionPair(0, Application.GetLanguageString("sh_langDict_00152") & " " &
                                                                                             Application.GetLanguageString("sh_langDict_00153")))


                For Each l_radio As TblStrRadios In Application.GlobalVariables.RadiosRs.Records.Values

                    If String.IsNullOrEmpty(l_radio.Title) = False Then
                        If String.IsNullOrEmpty(l_radio.ShTitle) = False Then
                            .Items.Add(New clsComDescriptionPair(l_radio.Id, l_radio.Title))
                        End If
                    End If
                Next
            End With

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    Public Function Query_Table_Program_SQL(tableName As String) As String

        Dim query As New StringBuilder(4098)

        query.Append("CREATE TABLE " & tableName & " (")
        query.Append("Flag_01 varchar(1), ")
        query.Append("PlayTitle_02 varchar(250), ")
        query.Append("EdLength_PlIntro_03 varchar(10), ")
        query.Append("EdCategory_Pl_Length_04 varchar(30), ")
        query.Append("EdFileMissing_PlPlayLength_05 varchar(10), ")
        query.Append("EdS_PlPlayMode_06 varchar(10), ")
        query.Append("EdRecord_PlClxItems_07 varchar(1), ")
        query.Append("EdRdsTA_PlStatusOnAir_08 varchar(1), ")
        query.Append("EdClxGroup_Pl_StatusNext_09 int, ")
        query.Append("PLRecPic_10 varchar(1), ")
        query.Append("PLSwitchPic_11 varchar(1), ")
        query.Append("MSLength_12 int not null, ")
        query.Append("MsClx_13 int not null, ")
        query.Append("Fixed_14 varchar(6), ")
        query.Append("Else_15 varchar(10), ")
        query.Append("NoFile_16 varchar(7), ")
        query.Append("Path_17 varchar(100), ")
        query.Append("Volume_18 smallint not null, ")
        query.Append("Category_19 int not null, ")
        query.Append("PerfID_20 int not null, ")
        query.Append("PlayLength_21 int not null, ")
        query.Append("StartCue_22 int not null, ")
        query.Append("Loop1_23 int not null, ")
        query.Append("Intro1_24 int not null, ")
        query.Append("Intro2_25 int not null, ")
        query.Append("NextStart_26 int not null, ")
        query.Append("Loop2_27 int not null, ")
        query.Append("MscPlayTime_28 int not null, ")
        query.Append("FadeIn_29 int not null, ")
        query.Append("FadeOut_30 int not null, ")
        query.Append("PlayerTempStartCue_31 int not null, ")
        query.Append("PlayerTempPlaylength_32 int not null, ")
        query.Append("PlayerTempLength_33 int not null, ")
        query.Append("ID_34 int not null, ")
        query.Append("ClxItems_35 text, ")
        query.Append("ClxCompilation_36 varchar(100), ")
        query.Append("TempPlayMS_37 int not null, ")
        query.Append("PlayMode_38 varchar(1), ")
        query.Append("PerfID2_39 int not null, ")
        query.Append("ArchCommand_40 varchar(10), ")
        query.Append("PlayerMissing_41 varchar(10), ")
        query.Append("NewsStartCue_42 int not null, ")
        query.Append("FadeOutCue_43 int not null, ")
        query.Append("CLXUniqID_44 int not null, ")
        query.Append("SignalTitle_45 varchar(40), ")
        query.Append("SignalMsLength_46 int not null, ")
        query.Append("SignalTotalPath_47 varchar(100), ")
        query.Append("SignalPosition_48 int not null, ")
        query.Append("SignalVolume_49 smallint not null, ")
        query.Append("SignalDuckVolume_50 smallint not null, ")
        query.Append("StartMode_51 varchar(1), ")
        query.Append("EndMode_52 varchar(1), ")
        query.Append("ClxVolume_53 smallint not null, ")
        query.Append("UnderlayVolume_54 smallint not null, ")
        query.Append("Duck_55 smallint not null, ")
        query.Append("ClxGroupID_56 int not null, ")
        query.Append("More_57 varchar(4), ")
        query.Append("TotalLength_58 int not null, ")
        query.Append("EndCue_59 int not null, ")
        query.Append("SampleStart_60 int not null, ")
        query.Append("SampleEnd_61 int not null, ")
        query.Append("NextDuck_62 smallint not null, ")
        query.Append("NextSignalDuck_63 int not null, ")
        query.Append("Info_64 text, ")
        query.Append("SelStr_65 int not null, ")
        query.Append("SelHourItem_66 varchar(5), ")
        query.Append("NewMediaGroup_67 int not null, ")
        query.Append("SignalGroup_68 int not null, ")
        query.Append("HighCat_69 tinyint, ")
        query.Append("GlobalUniqID_70 int not null, ")
        query.Append("ClxDescription_71 varchar(10), ")
        query.Append("MarkReadCommertials_72 int, ")
        query.Append("ClxBlocksGrouping_73 int not null, ")
        query.Append("ClxBlocksGroupName_74 varchar(10), ")
        query.Append("LoopEnabled_75 varchar(10), ")
        query.Append("PlayListDay_76 varchar(11), ")
        query.Append("PlayListHour_77 tinyint not null, ")
        query.Append("PlayListOrder_78 tinyint not null, ")
        query.Append("DropInCommand_79 text, ")
        query.Append("SlideCommandX_80 text, ")
        query.Append("SlideCommandY_81 text, ")
        query.Append("RealGlobalUniqID_82 varchar(40), ")
        query.Append("PrimaryID_83 INT IDENTITY PRIMARY KEY,")
        query.Append(MSSQLDatabaseHelper.Databases.Playlist.PlaylistTable.FldRanking & " [varbinary](max) NULL  ) ")

        Query_Table_Program_SQL = query.ToString()

    End Function


    Public Function setTextFieldNotNull(ByVal selText As String) As String
        Try
            If Len(selText) > 0 Then
                Return Replace(selText, "'", "chr(39)")
            Else
                Return " "
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "Content setTextFieldNotNull: " & ex.ToString)
            Return " "
        End Try
    End Function

    Public Function setTextFieldNotNullWithLimit(ByVal selText As String, Optional ByVal selLimit As Integer = 0) As String
        Try
            If Len(selText) > 0 Then
                If selLimit > 0 Then
                    Return Left(Replace(selText, "'", "''"), selLimit)
                Else
                    Return Replace(selText, "'", "''")
                End If
            Else
                Return " "
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "Content setTextFieldNotNullWithLimit: " & ex.ToString)
            Return " "
        End Try
    End Function

End Module

Module modCom_MetaData_ComboBox

    Public Sub SelectItemInBoundComboBox(ByVal cbo As ComboBox, ByVal selID As Long)
        Try

            With cbo
                .SelectedValue = selID
            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "SelectItemInBoundComboBox: " & ex.ToString)
        End Try
    End Sub

    Public Function checkExistMent_BoundCombobox(ByVal cbo As ComboBox, ByVal selText As String) As Boolean
        Dim blnReturnValue As Boolean

        Dim thisItem As String
        Dim checkItem As String = ""

        Try
            checkItem = Trim(LCase(selText))

            With cbo
                For Each row As DataRowView In .Items
                    thisItem = row.Item("TIF")
                    thisItem = Trim(LCase((thisItem)))

                    If thisItem = checkItem Then
                        blnReturnValue = True
                        Exit For
                    End If
                Next
            End With

            Return blnReturnValue
            'If cbo.Items.Contains(selText) Then
            '    Return True
            'Else
            '    Return False
            'End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkExistMent_BoundCombobox: " & ex.ToString)
            Return False
        End Try
    End Function

    Public Function checkExistMent_DescriptionPairComboBox(ByVal cbo As ComboBox, ByVal selText As String) As Boolean
        Dim blnReturnValue As Boolean

        Dim thisItem As String
        Dim checkItem As String = ""

        Try
            checkItem = Trim(LCase(selText))

            With cbo
                For Each vdp As clsComDescriptionPair In cbo.Items
                    thisItem = Trim(LCase(vdp.Description))
                    If thisItem = checkItem Then
                        blnReturnValue = True
                        Exit For
                    End If
                Next
            End With

            Return blnReturnValue

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkExistMent_DescriptionPairComboBox: " & ex.ToString)
            Return False
        End Try
    End Function

    Public Function checkIsNotDefined(ByVal callerIS As String, ByVal checkValue As String) As Boolean
        Dim inData As String
        Dim blnReturn As Boolean

        Try
            inData = Trim(checkValue)

            Select Case inData
                Case Application.Current.FindResource("com_exp_006")
                    blnReturn = True
                Case ""
                    blnReturn = True
                Case "Nincs adat"
                    blnReturn = True
                Case "<not defined>"
                    blnReturn = True
                Case "<nincs adat>"
                    blnReturn = True
                Case Else
                    If Left$(inData, 1) = "<" Then
                        blnReturn = True
                    ElseIf Right$(inData, 1) = ">" Then
                        blnReturn = True
                    Else
                        blnReturn = False
                    End If
            End Select

            Return blnReturn


        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkIsNotDefined: " & ex.ToString)
            Return False
        End Try

    End Function

    Public Function getBoundComboBox_ID(ByVal cbo As ComboBox) As Long
        Try
            With cbo
                If .Items.Count > 0 Then
                    If .SelectedIndex > -1 Then
                        Return .SelectedItem.Item("IDF")
                    Else
                        Return 0
                    End If
                Else
                    Return 0
                End If
            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getBoundComboBox_ID: " & cbo.Name & " " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Function getBoundComboBox_Title(ByVal cbo As ComboBox) As String
        Try
            With cbo
                If .Items.Count > 0 Then
                    If .SelectedIndex > -1 Then
                        Return cbo.SelectedItem.Item("TIF")
                    Else
                        Return ""
                    End If
                Else
                    Return ""
                End If
            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getBoundComboBox_Title: " & cbo.Name & " " & ex.ToString)
            Return ""
        End Try
    End Function

    Public Sub AddListBoxElementToComboBox(ByVal cbo As ComboBox, ByVal ID As Long, ByVal Title As String)
        Try
            cbo.Items.DispatchNow(Sub(p) p.Add(New clsComDescriptionPair(ID, Title)))
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "AddListBoxElementToComboBox: " & ex.ToString)
        End Try
    End Sub

    Public Sub RemoveListBoxElementFromComboBox(ByVal cbo As ComboBox, ByVal ID As Long)
        Try
            If cbo.Items.Count = 0 Then Exit Sub

            'Debug.Print("SelectItemData exited")

            For Each vdp As clsComDescriptionPair In cbo.Items
                If vdp.Value = ID Then
                    cbo.Items.DispatchNow(Sub(p) p.Remove(vdp))
                    Exit For
                End If
            Next

        Catch ex As Exception
            clsComLog.ErrorLogWrite("ERR", "RemoveListBoxElementFromComboBox: " & ex.ToString)
        End Try
    End Sub

    Public Sub SelectItemData(ByVal cbo As ComboBox, ByVal ID As Long)
        Try
            'Debug.Print(cbo.Name & " SelectItemData arrived")
            'Debug.Print(cbo.Items.Count)
            'Debug.Print(cbo.HasItems)

            If cbo.Items.Count = 0 Then Exit Sub

            'Debug.Print("SelectItemData exited")

            For Each vdp As clsComDescriptionPair In cbo.Items
                If vdp.Value = ID Then
                    cbo.SelectedItem = vdp
                    Exit For
                End If
            Next

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "SelectItemData: " & cbo.Name & " " & ex.ToString)
        End Try
    End Sub

    Public Function CheckIDExistInDesciptionPairCbo(ByVal cbo As ComboBox, ByVal ID As Long) As Boolean
        Dim l_fName As String = "CheckIDExistInDesciptionPairCbo()"
        Dim l_returnValue As Boolean = False

        Try
            'Debug.Print(cbo.Name & " SelectItemData arrived")
            'Debug.Print(cbo.Items.Count)
            'Debug.Print(cbo.HasItems)

            If cbo.Items.Count = 0 Then Return False

            'Debug.Print("SelectItemData exited")

            For Each vdp As clsComDescriptionPair In cbo.Items
                If vdp.Value = ID Then
                    l_returnValue = True
                    Exit For
                End If
            Next

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnValue
    End Function

    Public Sub SelectItemDataByTitle(ByVal cbo As ComboBox, ByVal selTitle As String)
        Try
            If cbo.Items.Count = 0 Then Exit Sub

            'Debug.Print("SelectItemData exited")

            For Each vdp As clsComDescriptionPair In cbo.Items
                If vdp.Description = selTitle Then
                    cbo.SelectedItem = vdp
                    Exit For
                End If
            Next

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "SelectItemDataByTitle: " & cbo.Name & " " & ex.ToString)
        End Try
    End Sub

    Public Function getDescriptionPairComboBox_ID(ByVal cbo As ComboBox) As Integer
        Dim l_fName As String = "getDescriptionPairComboBox_ID()"
        Dim l_returnValue As Integer = 0
        Try
            With cbo
                If .Items.Count > 0 Then
                    If .SelectedIndex > -1 Then
                        l_returnValue = CType(cbo.SelectedItem, clsComDescriptionPair).Value
                    Else
                        l_returnValue = 0
                    End If
                Else
                    l_returnValue = 0
                End If
            End With

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnValue
    End Function

    Public Function getDescriptionPairComboBox_Title(ByVal cbo As ComboBox) As String
        Try
            With cbo
                If .Items.Count > 0 Then
                    If .SelectedIndex > -1 Then
                        Return CType(cbo.SelectedValue, clsComDescriptionPair).Description
                    Else
                        Return 0
                    End If
                Else
                    Return 0
                End If
            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getDescriptionPairComboBox_Title: " & cbo.Name & " " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Sub setNormalCBOValueByTitle(ByVal cbo As ComboBox, ByVal selText As String)
        Dim thisInText As String
        Dim thisCboItem As String
        Dim thisItem As String
        Dim I As Long


        Try
            thisInText = Trim(selText)

            With cbo
                For Each thisItem In .Items
                    thisCboItem = Trim(thisItem)
                    If thisCboItem = thisInText Then
                        .SelectedIndex = I
                        Exit For
                    End If
                    I = I + 1
                Next
            End With

            'Dim index = From x In cbo.Items Where thisInText = x

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setNormalCBOValueByTitle: " & cbo.Name & " " & ex.ToString)
        End Try
    End Sub

    Public Sub setPerformersToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setPerformersToCBO()"
        Dim l_performersList As New List(Of TblPerformer)
        Try

            ''MSSQLDatabaseHelper.FindAll(Of TblPerformer)(Application.GlobalVariables.DBHelper, Application.GlobalVariables.performersDict)
            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For Each l_User As TblPerformer In Application.GlobalVariables.performersDict.Values
                If l_User.Valid = True Then
                    l_performersList.Add(l_User)
                End If
            Next
            ''order by name
            l_performersList = (From word In l_performersList
                                Order By word.Title
                                Select word).ToList()
            If l_performersList.Count > 0 Then
                For Each l_selPerformer As TblPerformer In l_performersList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selPerformer.Id,
                                                l_selPerformer.Title)
                Next
            End If

            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub setAuthorsToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setAuthorsToCBO()"
        Dim l_authorList As New Dictionary(Of Integer, String)
        Dim l_sqlParameter() As SqlParameter = {}
        Dim l_dbHelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_author As New TblAuthor()

        Try
            Using l_sqlConnection As New SqlConnection(l_dbHelper.GetConnectionString(MSSQLDatabaseHelper.Databases.Database.DatabaseName))
                l_sqlConnection.Open()
                l_dbHelper.GetIdAndTextAll(l_sqlConnection,
                                            l_author.TblName,
                                            TblAuthor.FldId,
                                            TblAuthor.FldTitle,
                                            String.Empty,
                                            l_sqlParameter,
                                            Application.GlobalVariables.authorsDict)
            End Using

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            ''order by name
            l_authorList = (From word In Application.GlobalVariables.authorsDict
                            Order By word.Value
                            Select word).ToDictionary(Of Integer, String)(Function(k) k.Key, Function(v) v.Value)
            If l_authorList.Count > 0 Then
                For Each l_selAuthor As KeyValuePair(Of Integer, String) In l_authorList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selAuthor.Key,
                                                l_selAuthor.Value)
                Next
            End If

            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))
        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    ''' <summary>
    ''' set medias/db from database to selected cbo box
    ''' </summary>
    ''' <param name="p_cbo"></param>
    Public Sub setMediasToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setMediasToCBO()"
        Dim l_mediasList As New List(Of TblMedia)
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            Dim l_MediasRS As New TblRecordSet(Of TblMedia)(Application.GlobalVariables.DBHelper)
            l_MediasRS.Refresh()
            For Each l_User As TblMedia In l_MediasRS.Records.Values
                If l_User.Valid = True Then
                    l_mediasList.Add(l_User)
                End If
            Next
            ''order by name
            l_mediasList = (From word In l_mediasList
                            Order By word.Title
                            Select word).ToList()
            If l_mediasList.Count > 0 Then
                For Each l_selMedia As TblMedia In l_mediasList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selMedia.Id,
                                                l_selMedia.Title)
                Next
            End If
            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub


    Public Sub setCategoriesToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setCategoriesToCBO()"
        Dim l_songCategoriesList As New List(Of TblSongCategory)
        Try

            Application.GlobalVariables.SongCategoriesRs.Refresh()
            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For Each l_User As TblSongCategory In Application.GlobalVariables.SongCategoriesRs.Records.Values
                If l_User.Valid = True Then
                    l_songCategoriesList.Add(l_User)
                End If
            Next
            ''order by name
            l_songCategoriesList = (From word In l_songCategoriesList
                                    Order By word.Title
                                    Select word).ToList()
            If l_songCategoriesList.Count > 0 Then
                For Each l_selSongCat As TblSongCategory In l_songCategoriesList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selSongCat.Id,
                                                l_selSongCat.Title)
                Next
            End If
            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub setLanguagesToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setAuthorsToCBO()"
        Dim l_languagesList As New Dictionary(Of Integer, String)
        Dim l_sqlParameter() As SqlParameter = {}
        Dim l_dbHelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_language As New TblLanguage()

        Try
            Using l_sqlConnection As New SqlConnection(l_dbHelper.GetConnectionString(MSSQLDatabaseHelper.Databases.Database.DatabaseName))
                l_sqlConnection.Open()
                l_dbHelper.GetIdAndTextAll(l_sqlConnection,
                                            l_language.TblName,
                                            TblLanguage.FldId,
                                            TblLanguage.FldTitle,
                                            String.Empty,
                                            l_sqlParameter,
                                            Application.GlobalVariables.languageDict)
            End Using

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            ''order by name
            l_languagesList = (From word In Application.GlobalVariables.languageDict
                               Order By word.Value
                               Select word).ToDictionary(Of Integer, String)(Function(k) k.Key, Function(v) v.Value)
            If l_languagesList.Count > 0 Then
                For Each l_selLanguage As KeyValuePair(Of Integer, String) In l_languagesList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selLanguage.Key,
                                                l_selLanguage.Value)
                Next
            End If
            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub setPublishersToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setPublishersToCBO()"
        Dim l_publishersList As New Dictionary(Of Integer, String)
        Dim l_sqlParameter() As SqlParameter = {}
        Dim l_dbHelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_publisher As New TblPublisher()

        Try
            Using l_sqlConnection As New SqlConnection(l_dbHelper.GetConnectionString(MSSQLDatabaseHelper.Databases.Database.DatabaseName))
                l_sqlConnection.Open()
                l_dbHelper.GetIdAndTextAll(l_sqlConnection,
                                            l_publisher.TblName,
                                            TblPublisher.FldId,
                                            TblPublisher.FldTitle,
                                            String.Empty,
                                            l_sqlParameter,
                                            Application.GlobalVariables.publishersDict)
            End Using

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            ''order by name
            l_publishersList = (From word In Application.GlobalVariables.publishersDict
                                Order By word.Value
                                Select word).ToDictionary(Of Integer, String)(Function(k) k.Key, Function(v) v.Value)
            If l_publishersList.Count > 0 Then
                For Each l_selPublisher As KeyValuePair(Of Integer, String) In l_publishersList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selPublisher.Key,
                                                l_selPublisher.Value)
                Next
            End If
            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub setStylesToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setStylesToCBO()"
        Dim l_songStylesList As New List(Of TblSongStyle)
        Try

            Application.GlobalVariables.SongStyleRs.Refresh()
            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For Each l_User As TblSongStyle In Application.GlobalVariables.SongStyleRs.Records.Values
                If l_User.Valid = True Then
                    l_songStylesList.Add(l_User)
                End If
            Next
            ''order by name
            l_songStylesList = (From word In l_songStylesList
                                Order By word.Title
                                Select word).ToList()
            If l_songStylesList.Count > 0 Then
                For Each l_selSongStyles As TblSongStyle In l_songStylesList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selSongStyles.Id,
                                                l_selSongStyles.Title)
                Next
            End If
            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub setTemposToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setTemposToCBO()"
        Dim l_songTempoList As New List(Of TblSongTempo)
        Try

            Application.GlobalVariables.SongTempoRs.Refresh()
            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For Each l_User As TblSongTempo In Application.GlobalVariables.SongTempoRs.Records.Values
                If l_User.Valid = True Then
                    l_songTempoList.Add(l_User)
                End If
            Next
            ''order by name
            l_songTempoList = (From word In l_songTempoList
                               Order By word.Title
                               Select word).ToList()
            If l_songTempoList.Count > 0 Then
                For Each l_selSongTempo As TblSongTempo In l_songTempoList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selSongTempo.Id,
                                                l_selSongTempo.Title)
                Next
            End If
            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    ''' <summary>
    ''' set genre from database to selected cbo box
    ''' </summary>
    ''' <param name="p_cbo"></param>
    Public Sub setGenresToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setGenresToCBO()"
        Dim l_genreList As New List(Of TblGenre)
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            Dim l_GenresRS As New TblRecordSet(Of TblGenre)(Application.GlobalVariables.DBHelper)
            l_GenresRS.Refresh()
            For Each l_User As TblGenre In l_GenresRS.Records.Values
                If l_User.Valid = True Then
                    l_genreList.Add(l_User)
                End If
            Next
            ''order by name
            l_genreList = (From word In l_genreList
                           Order By word.Title
                           Select word).ToList()
            If l_genreList.Count > 0 Then
                For Each l_selMedia As TblGenre In l_genreList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selMedia.Id,
                                                l_selMedia.Title)
                Next
            End If
            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    ''' <summary>
    ''' set genre from database to selected cbo box
    ''' </summary>
    ''' <param name="p_cbo"></param>
    Public Sub setPerfRolesToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setPerfRolesToCBO()"
        Dim l_perfRoleList As New List(Of TblPerformerRole)
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            Dim l_perfRolesRS As New TblRecordSet(Of TblPerformerRole)(Application.GlobalVariables.DBHelper)
            l_perfRolesRS.Refresh()
            For Each l_User As TblPerformerRole In l_perfRolesRS.Records.Values
                l_perfRoleList.Add(l_User)
            Next
            ''order by name
            l_perfRoleList = (From word In l_perfRoleList
                              Order By word.Title
                              Select word).ToList()
            If l_perfRoleList.Count > 0 Then
                For Each l_selMedia As TblPerformerRole In l_perfRoleList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selMedia.Id,
                                                l_selMedia.Title)
                Next
            End If
            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    ''' <summary>
    '''  set MusicStructres from StrSelStructures database to selected cbo box
    '''  AND add them to CollectionLists
    ''' </summary>
    ''' <param name="p_cbo"></param>
    Public Sub setStructuresToCBOAndFillList(p_cbo As ComboBox)
        Dim l_fName As String = "setStructuresToCBO()"
        Dim l_orderedStructuresDict As New Dictionary(Of Integer, TblStrSelStructures)
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            GLOBAL_COLLECTION_LIST_MUSIC_STRUCTURE.Clear()

            Dim l_structuresRS As New TblRecordSet(Of TblStrSelStructures)(Application.GlobalVariables.DBHelper)
            l_structuresRS.Refresh()

            l_orderedStructuresDict = l_structuresRS.Records.OrderBy(Function(x) x.Value.StrName).ToDictionary(Function(x) x.Key, Function(x) x.Value)
            If l_orderedStructuresDict.Count > 0 Then
                For Each l_selStructure As TblStrSelStructures In l_orderedStructuresDict.Values
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selStructure.Id,
                                                l_selStructure.StrName)

                    Dim LOCAL_OBJ As CLASS_PROPERTY_MUSIC_STRUCTURE = New CLASS_PROPERTY_MUSIC_STRUCTURE()
                    LOCAL_OBJ.PROPERTY_TEMPLATE_ID = l_selStructure.Id
                    LOCAL_OBJ.PROPERTY_TEMPLATE_TITLE = l_selStructure.StrName
                    LOCAL_OBJ.PROPERTY_TEMPLATE_TABLENAME = l_selStructure.StrTable

                    GLOBAL_COLLECTION_LIST_MUSIC_STRUCTURE.Add(LOCAL_OBJ)

                Next
                SelectItemData(p_cbo, 1)
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    Public Sub setdividersToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setdividersToCBO()"
        Try

            For Each l_selPublisher As KeyValuePair(Of Integer, String) In Application.GlobalVariables.collabDividersDictinary
                AddListBoxElementToComboBox(p_cbo,
                                            l_selPublisher.Key,
                                            l_selPublisher.Value)
            Next

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    Public Sub setYearsToCBO(p_cbo As ComboBox,
                             p_from As Integer,
                             p_to As Integer,
                             Optional p_needAllShowsOptins As Boolean = False)

        Dim l_fName As String = "setYearsToCBO()"
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For l_year As Integer = p_from To p_to
                AddListBoxElementToComboBox(p_cbo,
                                            l_year,
                                            l_year.ToString())
            Next

            If p_needAllShowsOptins = True Then
                AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("edi_con_156"))
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub setMonthToCBO(p_cbo As ComboBox,
                             Optional p_needAllShowsOptins As Boolean = False)
        Dim l_fName As String = "setMonthToCBO()"
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For l_Month As Integer = 1 To 12
                AddListBoxElementToComboBox(p_cbo,
                                            l_Month,
                                            l_Month.ToString("D2"))
            Next

            If p_needAllShowsOptins = True Then
                AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("edi_con_157"))
            End If

            p_cbo.DispatchNow(Sub(p) p.SelectedIndex = Today.Month - 1)

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub
    Public Sub setHoursToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setHoursToCBO()"
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For l_hour As Integer = 0 To 23
                AddListBoxElementToComboBox(p_cbo,
                                            l_hour,
                                            l_hour.ToString("D2"))
            Next

            p_cbo.DispatchNow(Sub(p) p.SelectedIndex = 0)

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub
    Public Sub setMinutesSecondsToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setMinutesSecondsToCBO()"
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For l_MinutesSeconds As Integer = 0 To 59
                AddListBoxElementToComboBox(p_cbo,
                                            l_MinutesSeconds,
                                            l_MinutesSeconds.ToString("D2"))
            Next

            p_cbo.DispatchNow(Sub(p) p.SelectedIndex = 0)

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub setSignalGroupsToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setSignalGroupsToCBO()"
        Dim l_SignalGroupsList As New List(Of TblStrSignalGroup)
        Try

            Application.GlobalVariables.jingleGroupsRs.Refresh()
            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For Each l_SignalGroup As TblStrSignalGroup In Application.GlobalVariables.jingleGroupsRs.Records.Values
                If l_SignalGroup.Valid = True Then
                    l_SignalGroupsList.Add(l_SignalGroup)
                End If
            Next
            ''order by name
            l_SignalGroupsList = (From word In l_SignalGroupsList
                                  Order By word.Title
                                  Select word).ToList()
            If l_SignalGroupsList.Count > 0 Then
                For Each l_selSignalGroup As TblStrSignalGroup In l_SignalGroupsList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selSignalGroup.Id,
                                                l_selSignalGroup.Title)
                Next
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    ''' <summary>
    ''' set NewsOptions from database to selected cbo box
    ''' </summary>
    ''' <param name="p_cbo"></param>
    Public Sub setNewsOptionsToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setNewsOptionsToCBO()"
        Dim l_newsOptionsList As New List(Of TblNewsOptions)
        Dim l_newsOptionsRS As New TblRecordSet(Of TblNewsOptions)(Application.GlobalVariables.DBHelper)
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            l_newsOptionsRS.Refresh()
            ''order by name
            l_newsOptionsList = (From word In l_newsOptionsRS.Records.Values
                                 Order By word.Title
                                 Select word).ToList()
            If l_newsOptionsList.Count > 0 Then
                For Each l_selMedia As TblNewsOptions In l_newsOptionsList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selMedia.Id,
                                                l_selMedia.Title)
                Next
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    ''' <summary>
    ''' set News Categories from database to selected cbo box
    ''' </summary>
    ''' <param name="p_cbo"></param>
    Public Sub setNewsCategoriesToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setNewsCategoriesToCBO()"
        Dim l_newsCategoriesList As New List(Of TblNewsCategories)
        Dim l_newsCategoriesRS As New TblRecordSet(Of TblNewsCategories)(Application.GlobalVariables.DBHelper)
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            l_newsCategoriesRS.Refresh()
            ''order by name
            l_newsCategoriesList = (From word In l_newsCategoriesRS.Records.Values
                                    Order By word.Category
                                    Select word).ToList()
            If l_newsCategoriesList.Count > 0 Then
                For Each l_selMedia As TblNewsCategories In l_newsCategoriesList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selMedia.Id,
                                                l_selMedia.Category)
                Next
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    ''' <summary>
    ''' set News SubCategories from database to selected cbo box
    ''' </summary>
    ''' <param name="p_cbo"></param>
    Public Sub setNewsSubCategoriesToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setNewsSubCategoriesToCBO()"
        Dim l_newsSubCategoriesList As New List(Of TblNewsSubCategories)
        Dim l_newsSubCategoriesRS As New TblRecordSet(Of TblNewsSubCategories)(Application.GlobalVariables.DBHelper)
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            l_newsSubCategoriesRS.Refresh()
            ''order by name
            l_newsSubCategoriesList = (From word In l_newsSubCategoriesRS.Records.Values
                                       Order By word.SubCategory
                                       Select word).ToList()
            If l_newsSubCategoriesList.Count > 0 Then
                For Each l_selMedia As TblNewsSubCategories In l_newsSubCategoriesList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selMedia.Id,
                                                l_selMedia.SubCategory)
                Next
            End If


        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    ''' <summary>
    ''' set Users from database to selected cbo box
    ''' </summary>
    ''' <param name="p_cbo"></param>
    Public Sub setUsersToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setUsersToCBO()"
        Dim l_UsersList As New List(Of TblStrUsers)
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            Dim l_UsersRS As New TblRecordSet(Of TblStrUsers)(Application.GlobalVariables.DBHelper)
            l_UsersRS.Refresh()
            For Each l_User As TblStrUsers In l_UsersRS.Records.Values
                If l_User.TDeleted = 0 Then
                    l_UsersList.Add(l_User)
                End If
            Next
            ''order by name
            l_UsersList = (From word In l_UsersList
                           Order By word.Name
                           Select word).ToList()
            If l_UsersList.Count > 0 Then
                For Each l_selUsers As TblStrUsers In l_UsersList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selUsers.Id,
                                                l_selUsers.Name)
                Next
            End If

            ''Hozzaadjuka  nincs adat, ID=0 elemet, igy azt is ki lehessen valasztani, ha esetleg nem akarunk tobb elem eseten albumot kiolvasni.
            AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("com_exp_006"))

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub

    ''' <summary>
    ''' set Customers from database to selected cbo box
    ''' </summary>
    ''' <param name="p_cbo"></param>
    Public Sub setCustomersToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setCustomersToCBO()"
        Dim l_CustomersList As New List(Of TblCustomers)
        Try

            p_cbo.Items.DispatchNow(Sub(p) p.Clear())

            Dim l_CustomersRS As New TblRecordSet(Of TblCustomers)(Application.GlobalVariables.DBHelper)
            l_CustomersRS.Refresh()
            For Each l_User As TblCustomers In l_CustomersRS.Records.Values
                If l_User.TDeleted = 0 Then
                    l_CustomersList.Add(l_User)
                End If
            Next
            ''order by name
            l_CustomersList = (From word In l_CustomersList
                               Order By word.Title
                               Select word).ToList()
            If l_CustomersList.Count > 0 Then
                For Each l_selUsers As TblCustomers In l_CustomersList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selUsers.Id,
                                                l_selUsers.Title)
                Next
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
    End Sub


    Public Sub setRadioTitlesToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setRadioTitlesToCBO()"
        Dim l_radiosList As New List(Of TblStrRadios)
        Try

            Application.GlobalVariables.RadiosRs.Refresh()
            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For Each l_radios As TblStrRadios In Application.GlobalVariables.RadiosRs.Records.Values
                If l_radios.Valid = True Then
                    l_radiosList.Add(l_radios)
                End If
            Next

            ''order by name
            l_radiosList = (From word In l_radiosList
                            Order By word.Title
                            Select word).ToList()

            If l_radiosList.Count > 0 Then
                For Each l_selRadio As TblStrRadios In l_radiosList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selRadio.Id,
                                                l_selRadio.Title)
                Next
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub


    Public Sub setRadioShTitlesToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setRadioShTitlesToCBO()"
        Dim l_radiosList As New List(Of TblStrRadios)
        Try

            Application.GlobalVariables.RadiosRs.Refresh()
            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For Each l_radios As TblStrRadios In Application.GlobalVariables.RadiosRs.Records.Values
                If l_radios.Valid = True Then
                    l_radiosList.Add(l_radios)
                End If
            Next

            ''order by name
            l_radiosList = (From word In l_radiosList
                            Order By word.ShTitle
                            Select word).ToList()

            If l_radiosList.Count > 0 Then
                For Each l_selRadio As TblStrRadios In l_radiosList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selRadio.Id,
                                                l_selRadio.ShTitle)
                Next
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub setShowsToCBO(p_cbo As ComboBox,
                             Optional p_needAllShowsOptins As Boolean = False)

        Dim l_fName As String = "setShowsToCBO()"
        Dim l_showsList As New List(Of TblStrShow)
        Try

            Application.GlobalVariables.ShowsRs.Refresh()
            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For Each l_show As TblStrShow In Application.GlobalVariables.ShowsRs.Records.Values
                If l_show.TDeleted = 0 Then
                    l_showsList.Add(l_show)
                End If
            Next
            ''order by title
            l_showsList = (From word In l_showsList
                           Order By word.Title
                           Select word).ToList()
            If l_showsList.Count > 0 Then
                For Each l_selShow As TblStrShow In l_showsList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selShow.Id,
                                                l_selShow.Title)
                Next
            End If

            If p_needAllShowsOptins = True Then
                AddListBoxElementToComboBox(p_cbo,
                                        0,
                                        Application.GetLanguageString("edi_con_155"))
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub

    Public Sub setVoiceGroupsToCBO(p_cbo As ComboBox)
        Dim l_fName As String = "setVoiceGoupsToCBO()"
        Dim l_voiceGroupList As New List(Of TblStrVoiceGroup)
        Try

            Application.GlobalVariables.voiceGroupsRs.Refresh()
            p_cbo.Items.DispatchNow(Sub(p) p.Clear())
            For Each l_voiceGroup As TblStrVoiceGroup In Application.GlobalVariables.voiceGroupsRs.Records.Values
                If l_voiceGroup.TDeleted = 0 Then
                    l_voiceGroupList.Add(l_voiceGroup)
                End If
            Next
            ''order by title
            l_voiceGroupList = (From word In l_voiceGroupList
                                Order By word.Title
                                Select word).ToList()
            If l_voiceGroupList.Count > 0 Then
                For Each l_selVoiceGroup As TblStrVoiceGroup In l_voiceGroupList
                    AddListBoxElementToComboBox(p_cbo,
                                                l_selVoiceGroup.Id,
                                                l_selVoiceGroup.Title)
                Next
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try

    End Sub


#Region "CREATE ELEMENT If Not EXIST"
    ''' <summary>
    '''   This function checks that the performer is exist in db then get that id or creating new performer 
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getPerformerIdOrCreateOne(p_selTitle As String) As Integer
        Dim l_fName As String = "getPerformerIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newPerformer As New TblPerformer()
        Dim l_titleList As New List(Of TblPerformer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newPerformer.DbName))
                    l_sqlConnection.Open()
                    l_titleList = Application.GlobalVariables.performersDict.Values.Where(Function(performer) performer.Title = p_selTitle).ToList()

                    If l_titleList.Count > 0 Then
                        l_returnSelID = l_titleList(0).Id
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower()

                        l_titleList = Application.GlobalVariables.performersDict.Values.Where(Function(performer) makeSimpleFile(performer.Title, String.Empty).ToLower().Trim() = l_foundTitle).ToList()

                        If l_titleList.Count > 0 Then
                            l_returnSelID = l_titleList(0).Id
                        Else
                            l_newPerformer = New TblPerformer()
                            l_newPerformer.Title = p_selTitle
                            l_newPerformer.Modified = CLng((DateTime.UtcNow - New DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalMilliseconds)
                            l_newPerformer.Valid = True

                            l_newPerformer.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            Application.GlobalVariables.performersDict(l_newPerformer.Id) = l_newPerformer
                            l_returnSelID = l_newPerformer.Id

                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New performer was added to database with ID: " & l_returnSelID)
                        End If
                    End If

                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function

    ''' <summary>
    '''   This function checks that the Authors is exist in db then get that id or creating new  
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getAuthorsIdOrCreateOne(p_selTitle As String) As Integer
        Dim l_fName As String = "getAuthorsIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newAuthor As New TblAuthor()
        Dim keysWithMatchingValue As New List(Of Integer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newAuthor.DbName))
                    l_sqlConnection.Open()
                    keysWithMatchingValue = Application.GlobalVariables.authorsDict.Where(Function(publisher) publisher.Value = p_selTitle).Select(Function(publisher) publisher.Key).ToList()

                    If keysWithMatchingValue.Count > 0 Then
                        l_returnSelID = keysWithMatchingValue(0)
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower()
                        keysWithMatchingValue = Application.GlobalVariables.authorsDict.Where(Function(publisher) makeSimpleFile(publisher.Value, String.Empty).ToLower().Trim() = l_foundTitle).Select(Function(publisher) publisher.Key).ToList()
                        If keysWithMatchingValue.Count > 0 Then
                            l_returnSelID = keysWithMatchingValue(0)
                        Else
                            l_newAuthor = New TblAuthor()
                            l_newAuthor.Title = p_selTitle
                            l_newAuthor.Modified = CLng((DateTime.UtcNow - New DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalMilliseconds)
                            l_newAuthor.Valid = True

                            l_newAuthor.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            Application.GlobalVariables.authorsDict(l_newAuthor.Id) = p_selTitle
                            l_returnSelID = l_newAuthor.Id
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New Author was added to database with ID: " & l_returnSelID)
                        End If
                    End If
                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function

    ''' <summary>
    '''   This function checks that the Publisher is exist in db then get that id or creating new  
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getPublisherIdOrCreateOne(p_selTitle As String) As Integer
        Dim l_fName As String = "getPublisherIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newPublisher As New TblPublisher()
        Dim keysWithMatchingValue As New List(Of Integer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newPublisher.DbName))
                    l_sqlConnection.Open()
                    keysWithMatchingValue = Application.GlobalVariables.publishersDict.Where(Function(publisher) publisher.Value = p_selTitle).Select(Function(publisher) publisher.Key).ToList()

                    If keysWithMatchingValue.Count > 0 Then
                        l_returnSelID = keysWithMatchingValue(0)
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower()
                        keysWithMatchingValue = Application.GlobalVariables.publishersDict.Where(Function(publisher) makeSimpleFile(publisher.Value, String.Empty).ToLower().Trim() = l_foundTitle).Select(Function(publisher) publisher.Key).ToList()
                        If keysWithMatchingValue.Count > 0 Then
                            l_returnSelID = keysWithMatchingValue(0)
                        Else
                            l_newPublisher = New TblPublisher()
                            l_newPublisher.Title = p_selTitle
                            l_newPublisher.Valid = True
                            l_newPublisher.Modified = CLng((DateTime.UtcNow - New DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalMilliseconds)

                            l_newPublisher.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            Application.GlobalVariables.publishersDict(l_newPublisher.Id) = p_selTitle
                            l_returnSelID = l_newPublisher.Id
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New Publisher was added to database with ID: " & l_returnSelID)
                        End If
                    End If
                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function


    ''' <summary>
    '''   This function checks that the Medias is exist in db then get that id or creating new  
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getMediasIdOrCreateOne(p_selTitle As String,
                                             ByRef p_mediaRS As TblRecordSet(Of TblMedia)) As Integer
        Dim l_fName As String = "getMediasIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newMedia As New TblMedia()
        Dim keysWithMatchingValue As New List(Of Integer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newMedia.DbName))
                    l_sqlConnection.Open()
                    keysWithMatchingValue = p_mediaRS.Records.Where(Function(madia) madia.Value.Title.Trim() = p_selTitle).Select(Function(media) media.Key).ToList()

                    If keysWithMatchingValue.Count > 0 Then
                        l_returnSelID = keysWithMatchingValue(0)
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower().Trim()
                        keysWithMatchingValue = p_mediaRS.Records.Where(Function(madia) makeSimpleFile(madia.Value.Title, String.Empty).ToLower().Trim() = l_foundTitle).Select(Function(media) media.Key).ToList()
                        If keysWithMatchingValue.Count > 0 Then
                            l_returnSelID = keysWithMatchingValue(0)
                        Else
                            l_newMedia = New TblMedia()
                            l_newMedia.Title = p_selTitle
                            l_newMedia.Valid = True
                            l_newMedia.Modified = CLng((DateTime.UtcNow - New DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalMilliseconds)

                            l_newMedia.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            p_mediaRS.Records.Add(l_newMedia.Id, l_newMedia)
                            l_returnSelID = l_newMedia.Id
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New Media was added to database with ID: " & l_returnSelID)
                        End If
                    End If
                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function

    ''' <summary>
    '''   This function checks that the Languge is exist in db then get that id or creating new  
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getLanguageIdOrCreateOne(p_selTitle As String,
                                             ByRef p_languagesRS As TblRecordSet(Of TblLanguage)) As Integer
        Dim l_fName As String = "getLanguageIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newLanguage As New TblLanguage()
        Dim keysWithMatchingValue As New List(Of Integer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newLanguage.DbName))
                    l_sqlConnection.Open()
                    keysWithMatchingValue = p_languagesRS.Records.Where(Function(publisher) publisher.Value.Title = p_selTitle).Select(Function(publisher) publisher.Key).ToList()

                    If keysWithMatchingValue.Count > 0 Then
                        l_returnSelID = keysWithMatchingValue(0)
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower()
                        keysWithMatchingValue = p_languagesRS.Records.Where(Function(language) makeSimpleFile(language.Value.Title, String.Empty).ToLower().Trim() = l_foundTitle).Select(Function(language) language.Key).ToList()
                        If keysWithMatchingValue.Count > 0 Then
                            l_returnSelID = keysWithMatchingValue(0)
                        Else
                            l_newLanguage = New TblLanguage()
                            l_newLanguage.Title = p_selTitle
                            l_newLanguage.Valid = True
                            l_newLanguage.Modified = CLng((DateTime.UtcNow - New DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalMilliseconds)

                            l_newLanguage.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            p_languagesRS.Records.Add(l_newLanguage.Id, l_newLanguage)
                            l_returnSelID = l_newLanguage.Id
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New Language was added to database with ID: " & l_returnSelID)
                        End If
                    End If
                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function


    ''' <summary>
    '''   This function checks that the Style is exist in db then get that id or creating new Publisher 
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getStyleIdOrCreateOne(p_selTitle As String) As Integer
        Dim l_fName As String = "getStyleIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newSongStyle As New TblSongStyle()
        Dim keysWithMatchingValue As New List(Of Integer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newSongStyle.DbName))
                    l_sqlConnection.Open()
                    keysWithMatchingValue = Application.GlobalVariables.SongStyleRs.Records.Where(Function(publisher) publisher.Value.Title = p_selTitle).Select(Function(publisher) publisher.Key).ToList()

                    If keysWithMatchingValue.Count > 0 Then
                        l_returnSelID = keysWithMatchingValue(0)
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower()

                        keysWithMatchingValue = Application.GlobalVariables.SongStyleRs.Records.Where(Function(publisher) makeSimpleFile(publisher.Value.Title, String.Empty).ToLower().Trim() = l_foundTitle).Select(Function(publisher) publisher.Key).ToList()
                        If keysWithMatchingValue.Count > 0 Then
                            l_returnSelID = keysWithMatchingValue(0)
                        Else
                            l_newSongStyle = New TblSongStyle()
                            l_newSongStyle.Title = p_selTitle
                            l_newSongStyle.Valid = True

                            l_newSongStyle.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            Application.GlobalVariables.SongStyleRs.Records.Add(l_newSongStyle.Id, l_newSongStyle)
                            l_returnSelID = l_newSongStyle.Id
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New Style was added to database with ID: " & l_returnSelID)
                        End If
                    End If
                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function


    ''' <summary>
    '''   This function checks that the Tempo is exist in db then get that id or creating new  
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getTempoIdOrCreateOne(p_selTitle As String) As Integer
        Dim l_fName As String = "getTempoIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newSongTempo As New TblSongTempo()
        Dim keysWithMatchingValue As New List(Of Integer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newSongTempo.DbName))
                    l_sqlConnection.Open()
                    keysWithMatchingValue = Application.GlobalVariables.SongTempoRs.Records.Where(Function(publisher) publisher.Value.Title = p_selTitle).Select(Function(publisher) publisher.Key).ToList()

                    If keysWithMatchingValue.Count > 0 Then
                        l_returnSelID = keysWithMatchingValue(0)
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower()
                        keysWithMatchingValue = Application.GlobalVariables.SongTempoRs.Records.Where(Function(Tempo) makeSimpleFile(Tempo.Value.Title, String.Empty).ToLower().Trim() = l_foundTitle).Select(Function(Tempo) Tempo.Key).ToList()
                        If keysWithMatchingValue.Count > 0 Then
                            l_returnSelID = keysWithMatchingValue(0)
                        Else
                            l_newSongTempo = New TblSongTempo()
                            l_newSongTempo.Title = p_selTitle
                            l_newSongTempo.Valid = True

                            l_newSongTempo.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            Application.GlobalVariables.SongTempoRs.Records.Add(l_newSongTempo.Id, l_newSongTempo)
                            l_returnSelID = l_newSongTempo.Id
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New Tempo was added to database with ID: " & l_returnSelID)
                        End If
                    End If
                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function

    ''' <summary>
    '''   This function checks that the Category is exist in db then get that id or creating new  
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getCategoryIdOrCreateOne(p_selTitle As String) As Integer
        Dim l_fName As String = "getTempoIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newSongCategory As New TblSongCategory()
        Dim keysWithMatchingValue As New List(Of Integer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newSongCategory.DbName))
                    l_sqlConnection.Open()
                    keysWithMatchingValue = Application.GlobalVariables.SongCategoriesRs.Records.Where(Function(publisher) publisher.Value.Title = p_selTitle).Select(Function(publisher) publisher.Key).ToList()

                    If keysWithMatchingValue.Count > 0 Then
                        l_returnSelID = keysWithMatchingValue(0)
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower()
                        keysWithMatchingValue = Application.GlobalVariables.SongCategoriesRs.Records.Where(Function(Tempo) makeSimpleFile(Tempo.Value.Title, String.Empty).ToLower().Trim() = l_foundTitle).Select(Function(Tempo) Tempo.Key).ToList()
                        If keysWithMatchingValue.Count > 0 Then
                            l_returnSelID = keysWithMatchingValue(0)
                        Else
                            l_newSongCategory = New TblSongCategory()
                            l_newSongCategory.TDeleted = 0
                            l_newSongCategory.HourDiff = 3600
                            l_newSongCategory.MaxFreq = 3600
                            l_newSongCategory.MaxFreqPerf = 3600

                            ''megprobalunk a default szinekbol valsztani egyet ami meg nicns haznsalva az adatbazisban.
                            ''azok a szinek melyek szerepelnek mar a songcategry adatbazisban
                            Dim usedColours As New List(Of Integer)
                            For Each l_songCategory As TblSongCategory In Application.GlobalVariables.SongCategoriesRs.Records.Values
                                usedColours.Add(l_songCategory.Else01)
                            Next

                            ''azok a szinek, melyek nem szerepelnek a songcategory osztalyban
                            Dim availableColours As List(Of Integer) = Application.GlobalVariables.categoryColoursDictinary.Values.
                                                                        Where(Function(color) Not usedColours.Contains(color)).ToList()
                            ''elso haznalhato szin kivalasztasa
                            If availableColours.Count > 0 Then
                                l_newSongCategory.Else01 = availableColours(0)
                            End If

                            l_newSongCategory.Title = p_selTitle
                            l_newSongCategory.Valid = True

                            l_newSongCategory.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            Application.GlobalVariables.SongCategoriesRs.Records.Add(l_newSongCategory.Id, l_newSongCategory)
                            l_returnSelID = l_newSongCategory.Id
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New Category was added to database with ID: " & l_returnSelID)
                        End If
                    End If
                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function

    ''' <summary>
    '''   This function checks that the Genre is exist in db then get that id or creating new  
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getGenreIdOrCreateOne(p_selTitle As String,
                                             ByRef p_genresRS As TblRecordSet(Of TblGenre)) As Integer
        Dim l_fName As String = "getGenreIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newGenre As New TblGenre()
        Dim keysWithMatchingValue As New List(Of Integer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newGenre.DbName))
                    l_sqlConnection.Open()
                    keysWithMatchingValue = p_genresRS.Records.Where(Function(publisher) publisher.Value.Title = p_selTitle).Select(Function(publisher) publisher.Key).ToList()

                    If keysWithMatchingValue.Count > 0 Then
                        l_returnSelID = keysWithMatchingValue(0)
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower()
                        keysWithMatchingValue = p_genresRS.Records.Where(Function(language) makeSimpleFile(language.Value.Title, String.Empty).ToLower().Trim() = l_foundTitle).Select(Function(language) language.Key).ToList()
                        If keysWithMatchingValue.Count > 0 Then
                            l_returnSelID = keysWithMatchingValue(0)
                        Else
                            l_newGenre = New TblGenre()
                            l_newGenre.Title = p_selTitle
                            l_newGenre.Valid = True
                            l_newGenre.Modified = CLng((DateTime.UtcNow - New DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalMilliseconds)

                            l_newGenre.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            p_genresRS.Records.Add(l_newGenre.Id, l_newGenre)
                            l_returnSelID = l_newGenre.Id
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New Genre was added to database with ID: " & l_returnSelID)
                        End If
                    End If
                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function

    ''' <summary>
    '''   This function checks that the PerfRole is exist in db then get that id or creating new  
    ''' </summary>
    ''' <param name="p_selTitle"></param>
    ''' <returns></returns>'''
    Public Function getPerfRoleIdOrCreateOne(p_selTitle As String,
                                             ByRef p_perfRolesRS As TblRecordSet(Of TblPerformerRole)) As Integer
        Dim l_fName As String = "getPerfRoleIdOrCreateOne()"

        Dim l_returnSelID As Integer = 0
        Dim l_foundTitle As String = String.Empty
        Dim l_dbhelper As MSSQLDatabaseHelper = Application.GlobalVariables.DBHelper
        Dim l_newPerfRole As New TblPerformerRole()
        Dim keysWithMatchingValue As New List(Of Integer)
        Try

            If String.IsNullOrWhiteSpace(p_selTitle) = False AndAlso
                p_selTitle.ToLower <> Application.GetLanguageString("com_exp_006") Then
                Using l_sqlConnection As New SqlConnection(l_dbhelper.GetConnectionString(l_newPerfRole.DbName))
                    l_sqlConnection.Open()
                    keysWithMatchingValue = p_perfRolesRS.Records.Where(Function(publisher) publisher.Value.Title = p_selTitle).Select(Function(publisher) publisher.Key).ToList()

                    If keysWithMatchingValue.Count > 0 Then
                        l_returnSelID = keysWithMatchingValue(0)
                    Else

                        l_foundTitle = makeSimpleFile(p_selTitle, String.Empty).ToLower()
                        keysWithMatchingValue = p_perfRolesRS.Records.Where(Function(language) makeSimpleFile(language.Value.Title, String.Empty).ToLower().Trim() = l_foundTitle).Select(Function(language) language.Key).ToList()
                        If keysWithMatchingValue.Count > 0 Then
                            l_returnSelID = keysWithMatchingValue(0)
                        Else
                            l_newPerfRole = New TblPerformerRole()
                            l_newPerfRole.Title = p_selTitle
                            l_newPerfRole.Modified = CLng((DateTime.UtcNow - New DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalMilliseconds)

                            l_newPerfRole.CommitChangesToDb(l_dbhelper, l_sqlConnection)
                            p_perfRolesRS.Records.Add(l_newPerfRole.Id, l_newPerfRole)
                            l_returnSelID = l_newPerfRole.Id
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel, l_fName, "New Performer Role was added to database with ID: " & l_returnSelID)
                        End If
                    End If
                End Using
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnSelID
    End Function

#End Region

End Module