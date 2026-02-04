Module modComStartup
    Public Sub readIniDefaultLanguage()

        Try
            defCommonSettingsLanguage = defCommonPath & "\data\42SettingsLanguage.ini"
            defSelectedLanguageCode = Trim$(clsComIni.sReadIniPath("Language", "Default", defCommonSettingsLanguage, False))

            If Len(defSelectedLanguageCode) = 0 Then
                defSelectedLanguageCode = "hu"
                clsComIni.sWriteINIPath("Language", "Default", defSelectedLanguageCode, defCommonSettingsLanguage)
            End If

            If defSelectedLanguageCode = "hu" Then
                defLanguage = 0
                setLanguage(defLanguage)
            Else
                defLanguage = 1
                setLanguage(defLanguage)
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "readIniDefaultLanguage: " & ex.tostring)
        End Try
    End Sub

    Public Sub readIniStartup(ByVal callerIS As String)
        Try
            defApplicationPath = Trim$(clsComIni.sReadIniPath("App", "Path", INIFileNameCommon, False))
            If defShowBetaAndAlphaVersions Then
                If Right$(defApplicationPath, 1) <> "\" Then defApplicationPath = defApplicationPath & "\"
            Else
                If Right$(defApplicationPath, 1) <> "\" Then defApplicationPath = defApplicationPath & "\"
            End If

            defCommonPath = Trim$(clsComIni.sReadIniPath("App", "CommonPath", INIFileNameCommon, False))
            If Right$(defCommonPath, 1) <> "\" Then defCommonPath = defCommonPath & "\"

            defLocalDumpPath = Trim$(clsComIni.sReadIniPath("App", "LocalFilePath", INIFileNameCommon))
            If Right(defLocalDumpPath, 1) <> "\" Then defLocalDumpPath = defLocalDumpPath & "\"

        Catch ex As Exception
            clsComLog.ErrorLogWrite("ERR", "readIniStartup: " & ex.ToString())
        End Try
    End Sub

    Public Function checkRegionalSettings() As Boolean

        Dim blnReturn As Boolean
        Dim stringValue As String
        Dim dateValue As Date
        Dim lngValue As Long

        Try
            blnReturn = True

            stringValue = "2010.05.12"
            dateValue = CDate(stringValue)

            lngValue = NormalToUnix(Format(dateValue, "yyyy.MM.dd") & " " & "00:00:00", "checkRegionalSettings")

            If lngValue > 0 Then blnReturn = True
            Return blnReturn

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkRegionalSettings: " & ex.ToString)
            Return False
        End Try
    End Function
End Module

Module modComSettings 'UPGRADE_NOTE: DefObj A-Z statement was removed. Variables were explicitly declared as type Object. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="92AFD3E3-440D-4D49-A8BF-580D74A8C9F2"'

    Public defApplicationData_Common As String
    Public defDocumentsData_Common As String

    Public defCommonSettingsPath As String
    Public defApplicationSettingsPath As String

    Public defLocalSettingsPath As String '"C:\42Player\initial\42Player.ini" and stations
    Public defLocalTMPPath As String
    Public defLocalLogPath As String
    Public defLocalDataPath As String ' used by now only in mirror

    Public defLocalDocumentsPath As String 'c:\documents and settings\all users\documents

    Public defErrorLogPath As String

    Private Const CSIDL_COMMON_APPDATA As Integer = &H23
    Private Const CSIDL_COMMON_DOCUMENTS As Integer = &H2E



    '	'### Declarations - place this part in the Declarations section of a code file (at the very top of the code)
    '	Public Enum eSpecialFolders
    '		SpecialFolder_AppData = &H1A 'for the current Windows user, on any computer on the network [Windows 98 or later]
    '		SpecialFolder_CommonAppData = &H23 'for all Windows users on this computer [Windows 2000 or later]
    '		SpecialFolder_LocalAppData = &H1C 'for the current Windows user, on this computer only [Windows 2000 or later]
    '		SpecialFolder_Documents = &H5 'the Documents folder for the current Windows user
    '		SpecialFolder_DocumentsAllUsers = &H2E 'the Documents folder for all users
    '	End Enum

    Private Declare Function SHGetFolderPath Lib "shfolder.dll" Alias "SHGetFolderPathA" (ByVal hwndOwner As Integer, ByVal nFolder As Integer, ByVal hToken As Integer, ByVal dwReserved As Integer, ByVal lpszPath As String) As Integer


    '	'### The routine - place this part before/after any other rotuine
    '	Public Function SpecialFolder(ByRef pFolder As eSpecialFolders) As String
    '		'Returns the path to the specified special folder (AppData etc)

    '		Dim objShell As Object
    '		Dim objFolder As Object

    '		objShell = CreateObject("Shell.Application")
    '		'UPGRADE_WARNING: Couldn't resolve default property of object objShell.namespace. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		objFolder = objShell.namespace(CInt(pFolder))

    '		'UPGRADE_WARNING: Couldn't resolve default property of object objFolder.Self. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		If (Not objFolder Is Nothing) Then SpecialFolder = objFolder.Self.Path

    '		'UPGRADE_NOTE: Object objFolder may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		objFolder = Nothing
    '		'UPGRADE_NOTE: Object objShell may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		objShell = Nothing

    '		If SpecialFolder = "" Then Err.Raise(513, "SpecialFolder", "The folder path could not be detected")

    '	End Function

    Public Function strGetCommonAppDataPath() As String
        Dim strPath As String

        strPath = Space(512)
        Call SHGetFolderPath(0, CSIDL_COMMON_APPDATA, 0, 0, strPath)
        strPath = Left(strPath, InStr(strPath, vbNullChar))

        strGetCommonAppDataPath = Trim(strPath)
    End Function

    Public Function strGetCommonDocumentsPath() As String
        Dim strPath As String

        strPath = Space(512)
        Call SHGetFolderPath(0, CSIDL_COMMON_DOCUMENTS, 0, 0, strPath)
        strPath = Left(strPath, InStr(strPath, vbNullChar))

        strGetCommonDocumentsPath = Trim(strPath)
    End Function

    '**************************************************************************************************
    '**************************************************************************************************
    '*** LOCAL SETTINGS (42Player.ini)
    '**************************************************************************************************
    '**************************************************************************************************
    Public Sub checkAndCreateLocalSettings(ByRef thisApp As String)

        Dim oldFile As String
        Dim oldAppPath As String

        Try
            defApplicationData_Common = strGetCommonAppDataPath() & "\42net\" 'SpecialFolder(SpecialFolder_CommonAppData) & "\42net\"
            defDocumentsData_Common = strGetCommonDocumentsPath() & "\42net\" 'SpecialFolder(SpecialFolder_DocumentsAllUsers) & "\42net\"
            defApplicationData_Common = Replace(defApplicationData_Common, vbNullChar, "")
            defDocumentsData_Common = Replace(defDocumentsData_Common, vbNullChar, "")

            defLocalSettingsPath = defApplicationData_Common & "localsettings\"
            Call MakeSureDirectoryPathExists(defLocalSettingsPath)

            defLocalTMPPath = defApplicationData_Common & "data-tmp\"
            MakeSureDirectoryPathExists(defLocalTMPPath)

            defLocalDocumentsPath = defDocumentsData_Common & thisApp & "\"
            Call MakeSureDirectoryPathExists(defLocalDocumentsPath)

            defLocalLogPath = defApplicationData_Common & "log\" & thisApp & "\"
            Call MakeSureDirectoryPathExists(defLocalLogPath)

            defLocalDataPath = defApplicationData_Common & "data\"
            Call MakeSureDirectoryPathExists(defLocalDataPath)


            defErrorLogPath = defApplicationData_Common & "error\" & thisApp & "\"
            Call MakeSureDirectoryPathExists(defErrorLogPath)

            INIFileNameCommon = defLocalSettingsPath & "42Player.ini"



            ' if not found, obviously is on old space (C:\42Player\initial\"
            If sFileExist2(INIFileNameCommon) = False Then
                oldFile = "C:\42Player\initial\42Player.ini"
                If sFileExist2(oldFile) = True Then
                    Call moveOldFileToLocalSettings(oldFile, INIFileNameCommon)
                    oldAppPath = LCase(clsComIni.sReadIniPath("App", "Path", INIFileNameCommon))
                    If oldAppPath = "c:\42net" Or oldAppPath = "c:\42net\" Then
                        Call clsComIni.sWriteINIPath("App", "Path", "c:\program files\42net\", INIFileNameCommon)
                    End If
                Else
                    ' not found
                    Call MsgBox("Can't find main system file!" & vbNewLine & "Please contact system administrator!", MsgBoxStyle.Critical, "")
                    End
                End If
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkAndCreateLocalSettings: " & ex.tostring)
        End Try
    End Sub

    Public Sub moveOldFileToLocalSettings(ByVal sourceFile As String, ByVal targetFile As String)
        Try
            If sFileExist2(targetFile) = False Then
                movethisfiLE("moveOldFileToLocalSettings", sourceFile, targetFile)
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "moveOldFileToLocalSettings: " & ex.tostring)
        End Try
    End Sub

    ' allways called after "readIniStartup"
    Public Function checkApplicationPath(ByRef toContinue As Boolean) As Boolean

        Dim blnReturn As Boolean
        Dim errString1 As String
        Dim errString2 As String

        errString1 = ""
        errString2 = ""

        Try
            If DirExists(defApplicationPath) = False Then
                errString1 = Application.Current.FindResource("com_wrn_016") & vbNewLine & "Please contact system administrator!" & vbNewLine & defApplicationPath
            End If

            If DirExists(defCommonPath) = False Then
                errString2 = Application.Current.FindResource("com_wrn_017") & vbNewLine & "Please contact system administrator!" & vbNewLine & defCommonPath
            End If

            'MsgBox defApplicationPath & " " & DirExists(defApplicationPath) & vbNewLine & defCommonPath & " " & DirExists(defCommonPath)

            If Len(errString1 & errString2) = 0 Then
                blnReturn = True
            Else
                If toContinue = False Then
                    Call MsgBox(errString1 & vbNewLine & errString2, MsgBoxStyle.Critical, defApplicationName)
                    End
                End If
                blnReturn = False
            End If

            Return blnReturn
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkApplicationPath: " & ex.tostring)
            Return (False)
        End Try
    End Function

    '**************************************************************************************************
    '**************************************************************************************************
    '*** SETTINGS
    '**************************************************************************************************
    '**************************************************************************************************
    Public Sub checkAndCreateSettings(ByRef computerName As String, ByRef thisApplicationIs As String)
        Try
            defCommonSettingsPath = defCommonPath & "settings\"
            defApplicationSettingsPath = defCommonPath & "settings\" & computerName & "\"

            If DirExists(defApplicationSettingsPath) = False Then
                Call MakeSureDirectoryPathExists(defApplicationSettingsPath)
            End If

            If Len(thisApplicationIs) > 0 Then
                Call moveSettingsFileFromLocalToServer(thisApplicationIs, defApplicationSettingsPath)
            End If

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "checkAndCreateSettings: " & ex.tostring)
        End Try
    End Sub

    Private Sub moveSettingsFileFromLocalToServer(ByRef applicationIS As String, ByRef settingsPathOnServer As String)

        Dim settingsFile As String
        Dim sourceFile As String
        Dim targetFile As String

        'MsgBox(applicationIS & " " & settingsPathOnServer)
        Try
            Select Case applicationIS
                Case "admintools"
                    settingsFile = "42AdminTools.ini"
                Case "news", "booster"
                    settingsFile = "42News.ini"
                Case "copyvoice"
                    settingsFile = "42Encoder.ini"
                Case "switchout"
                    settingsFile = "42SwitchOut.ini"
                Case "commercials"
                    settingsFile = "42Ads.ini"
                Case "multiplayer"
                    settingsFile = "42Multi.ini"
                Case "newmedia"
                    settingsFile = "42NewMedia.ini"
                Case "playlisteditor"
                    settingsFile = "42Editor.ini"
                Case "receditor"
                    settingsFile = "42Recorder.ini"
                Case "reporter"
                    settingsFile = "42Reporter.ini"
                Case "simpleclx"
                    settingsFile = "42simpledispo.ini"
                Case "stationcheck"
                    settingsFile = "42StationCheck.ini"
                Case "streamcastermc"
                    settingsFile = "42StreamCaster.ini"
                Case "streamin"
                    'MsgBox("streamin")
                    settingsFile = "42StreamIn.ini"
                Case "surfer"
                    settingsFile = "42Surfer.ini"
                Case "uploadimages"
                    settingsFile = "42Images.ini"
                Case "selector"
                    settingsFile = "42selector.ini"
                Case "importdatabase"
                    settingsFile = "42import.ini" ' nau
                Case "importdatabase2"
                    settingsFile = "42import2.ini" 'dcm
                Case "cartswall"
                    settingsFile = "42CartsWall.ini" 'dcm
                Case Else
                    settingsFile = ""
            End Select

            sourceFile = "C:\42Player\initial\" & settingsFile
            targetFile = settingsPathOnServer & settingsFile

            If sFileExist2(targetFile) = False Then
                If sFileExist2(sourceFile) = True Then
                    Movethisfile("moveSettingsFileFromLocalToServer", sourceFile, targetFile)
                End If
            End If

            INIFileNameThisApp = targetFile

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "moveSettingsFileFromLocalToServer: " & ex.tostring)
        End Try
    End Sub

    '	Public Sub initAppSettingsOnComputer(ByRef drlBox As Microsoft.VisualBasic.Compatibility.VB6.DirListBox, ByRef cbo As System.Windows.Forms.ComboBox, ByRef whichApp As String)
    '		On Error GoTo ErrorHandler

    '		Dim selInitialFile As String
    '		Dim selAppDirectory As String
    '		Dim i As Short

    '		cbo.Items.Clear()

    '		With drlBox
    '			.Path = defCommonSettingsPath

    '			For i = 0 To .DirListCount - 1
    '				selAppDirectory = .DirList(i)
    '				cbo.Items.Add(Replace(selAppDirectory, defCommonSettingsPath, ""))
    '			Next i
    '		End With

    '		Exit Sub
    'ErrorHandler: 
    '		Call ErrorLogWrite("SETTINGS - ERR", "initAppSettingsOnComputer: " & Err.Number & "  " & Err.Description & "  " & Erl() & " caller: " & whichApp)
    '	End Sub
End Module

Module monComPaths
    Public Sub Definitions_Paths()

        Dim thisCommonPath As String
        Dim thisApplicationPath As String

        Dim thisVoicePathLCase As String
        Dim thisImagesPath As String

        Try
            thisCommonPath = Trim$(defCommonPath)
            If Right$(thisCommonPath, 1) <> "\" Then thisCommonPath = thisCommonPath & "\"

            thisApplicationPath = Trim$(defApplicationPath)
            If Right$(thisApplicationPath, 1) <> "\" Then thisApplicationPath = thisApplicationPath & "\"

            defCommonDataPath = thisCommonPath & "data\"

            defLogPath = thisCommonPath & "log\"

            defLogo = thisCommonPath & "resources\logo\radio_ID_1.jpg"

            defArtistPicturePath = thisCommonPath & "resources\imagesartist\"
            defSongPicturePath = thisCommonPath & "resources\imagessong\"
            defVoicePicturePath = thisCommonPath & "resources\imagesvoice\"
            defLanguagesXMLPath = thisCommonPath & "resources\languages\"

            defLPSettingsPath = thisCommonPath & "resources\lpsettings\"

            defCurrentVersionPath = thisCommonPath & "42ver\"

            defPlaylistPath = thisCommonPath & "program\"

            defPlaylistUpdatePath = thisCommonPath & "upd-prg\"
            defNewsUpdatePath = thisCommonPath & "upd-nws\"

            defPrepPlaylistPath = thisCommonPath & "program\prep\"

            defPlaylistTemplatePath = thisCommonPath & "program\templates\"
            defPlaylistTMPlistPath = thisCommonPath & "program\tmplist\"
            defPlaylistBackupPath = thisCommonPath & "program\backup\"

            defTimingFile = thisCommonPath & "data\timing.dat"
            defTimingIndexFile = thisCommonPath & "data\tindex.dat"

            defShedulePath = thisCommonPath & "commertials\"
            defSheduleExt = "ad"

            defCommercialsTemplatePath = thisCommonPath & "commertials\templates\"
            defCommercialsPlayerLogPath = thisCommonPath & "commertials\playerlog\"

            defCommonSettingsCommercials = thisCommonPath & "data\42SettingsAds.ini"

            ' selection
            defDatabaseResourcesPath = thisCommonPath & "resources\database\"


            defCommonSettingsBackup = thisCommonPath & "data\42SettingsBackup.ini"
            defCommonSettingsArchiving = thisCommonPath & "data\42SettingsArchiving.ini"

            defCommonSettingsSurfer = thisCommonPath & "data\42SettingsSurfer.ini"

            defCommonSettingsMode = thisCommonPath & "data\42SettingsMode.ini"

            defCommonSettingsEditor = thisCommonPath & "data\42SettingsEditor.ini"

            defCommonSettingsSelector = thisCommonPath & "data\42SettingsMScheduler.ini"

            defCommonSettingsNews = thisCommonPath & "data\42SettingsNews.ini"

            defCommonSettingsRDS = thisCommonPath & "data\42SettingsRDS.ini"

            defCommonSettingsNMHH = thisCommonPath & "data\42SettingsNMHH.ini"

            defCommonSettingsDatabase = thisCommonPath & "data\42SettingsDatabase.ini"

            defCommonSettingsSwitchOut = thisCommonPath & "data\42SettingsSwitchOut.ini"

            defCommonSettingsPlayoutChange = thisCommonPath & "data\42SettingsPlayOut.ini"

            defCommonSettingsStreamer = thisCommonPath & "data\42SettingsStreamer.ini"


            defNewsSchedulePath = thisCommonPath & "news\"
            defNewsScheduleExt = "ne"

            defNewsImagesPathOld = thisCommonPath & "resources\" & "imagesnews"
            defNewsBackupPath = thisCommonPath & "backups\news\"

            defCommonSettingsNewMedia = thisCommonPath & "data\42SettingsNewMedia_Net.ini"
            defCommonSettingsNewMediaTMP = thisCommonPath & "data\42SettingsNewMediaTMP.ini"

            defCommonSettingsStationCheck = thisCommonPath & "data\42SettingsStationCheck.ini"

            defCommonSettingsPlayer = thisCommonPath & "data\42SettingsPlayer.ini"

            defStructureDatabase = thisCommonPath & "database\42Structure.mdb"


            defSongDatabase = thisCommonPath & "database\42Database.mdb"
            defCommercialDatabase = thisCommonPath & "database\42Database.mdb"

            defAdMainDatabase = thisCommonPath & "database\42Commertials.mdb"

            defNewsMainDatabase = thisCommonPath & "database\42News.mdb"

            defPlaylistDatabase = thisCommonPath & "database\42Playlist.mdb"
            defAirLogDatabase = thisCommonPath & "database\42AirLog.mdb"

            defSelectorLogPath = thisApplicationPath & "selector\"                   '*

            defSelectorDatabase = thisCommonPath & "database\42Selector.mdb"
            defSelectorDatabaseLocalSelection = defApplicationPath & "selector\42Selector.mdb"

            'defNewMediaDatabase = thisCommonPath & "database\42NewMedia.mdb"

            ' external voice
            'defExtVoiceDatabase = Replace$(defExtAppPath & "\JbData\Db\Jb.mdb", "\\", "\")

            defProfilesDatabase = thisApplicationPath & "database\42Profiles.mdb"

            defSongExt = "rad"
            defSignalExt = "rad"
            defCommercialExt = "rad"
            defVoiceExt = "rad"

            defDatabaseBackupPath = thisCommonPath & "backups\database\"

            'Dim WF_WIDTH_ As Integer

            WF_WIDTH_ = 3072 '1000

            defListenPortLog = 3800

            defCheckHKey = True

            defSongNextFadeOutDiff = 0.2

            defDuckTime = 600

            defSignalCollision = 600 '1000

            If Right$(defMp3Path, 1) <> "\" Then defMp3Path = defMp3Path & "\"
            If Right$(defSignalPath, 1) <> "\" Then defSignalPath = defSignalPath & "\"
            If Right$(defCommercialPath, 1) <> "\" Then defCommercialPath = defCommercialPath & "\"
            If Right$(defVoicePath, 1) <> "\" Then defVoicePath = defVoicePath & "\"
            If Right$(defTeaserPath, 1) <> "\" Then defTeaserPath = defTeaserPath & "\"

            thisVoicePathLCase = LCase(defVoicePath)
            thisImagesPath = Replace$(thisVoicePathLCase, "data-voices", "data-images")
            If Right$(thisImagesPath, 1) <> "\" Then thisImagesPath = thisImagesPath & "\"

            defCustomerPictureFolder = thisImagesPath & "commercials-customers\"
            defUserPicturePath = thisImagesPath & "users\"
            defShowsPicturePath = thisImagesPath & "shows\"
            defSchedulesPicturePath = thisImagesPath & "schedules\"
            defItvPicturePath = thisImagesPath & "itvpersons\"




        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "Definitions_Paths: " & ex.ToString())
        End Try
    End Sub
End Module

Module modComCheckVersion

    Public Function checkVersion(ByRef appName As String, ByRef selVersion As String) As String

        Dim l_fName As String = "checkVersion()"

        Dim file_name As String = String.Empty
        Dim currentVersion As String = String.Empty
        Dim thisVersion As String = String.Empty
        Dim currentVersionArray() As String
        Dim thisVersionArray() As String
        Dim currentVersionContString As String = String.Empty
        Dim thisVersionContString As String = String.Empty
        Dim lngCurrentVersion As Long = 0
        Dim lngThisVersion As Long = 0
        Dim l_returnValue As String = String.Empty

        Dim I As Integer

        Try
            file_name = defCurrentVersionPath & "\" & appName & ".ver"

            If sFileExist2(file_name) = True Then
                currentVersion = ReadFileContentsString(file_name)
            End If

            'Debug.Print(appName)
            Select Case appName

                Case "Booster"
                    If InStr(currentVersion, "Version 4") > 0 Then
                        currentVersion = "Version 3.0.0.0"
                    End If
                Case "42Player", "SimpleCLX"
                    If InStr(currentVersion, "Version 3") > 0 Then
                        currentVersion = "Version 3.0.0.0"
                    End If
            End Select

            currentVersion = Replace(currentVersion, "Version", "")
            currentVersion = Replace(currentVersion, "n", "")
            currentVersion = Trim(currentVersion)

            thisVersion = Replace(selVersion, "Version", "")
            thisVersion = Trim(thisVersion)

            currentVersionArray = Split(currentVersion, ".")
            thisVersionArray = Split(thisVersion, ".")

            WriteVersion(appName, $"Version {selVersion}")
            'Debug.Print(currentVersion & " " & thisVersion)

            If (currentVersionArray Is Nothing) = True Then

            Else
                For I = 0 To UBound(currentVersionArray)
                    currentVersionContString = currentVersionContString & Format(checkNumeric(currentVersionArray(I)), "000")
                Next I
            End If

            If (thisVersionArray Is Nothing) = True Then

            Else
                For I = 0 To UBound(thisVersionArray)
                    thisVersionContString = thisVersionContString & Format(checkNumeric(thisVersionArray(I)), "000")
                Next I
            End If

            lngCurrentVersion = checkLongNumeric(currentVersionContString)
            lngThisVersion = checkLongNumeric(thisVersionContString)

            If lngCurrentVersion > lngThisVersion Then
                l_returnValue = currentVersion
            ElseIf lngCurrentVersion < lngThisVersion Then
                WriteNewVersion(appName, selVersion)
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite(l_fName, ex)
        End Try
        Return l_returnValue
    End Function

    Public Sub WriteNewVersion(ByVal appName As String, ByVal thisVersion As String)

        Dim file_name As String = String.Empty
        Dim iFile As Integer = 0

        Dim appVersionPath As String = String.Empty

        Try
            appVersionPath = defCurrentVersionPath
            System.IO.Directory.CreateDirectory(appVersionPath)
            'If DirExists(appVersionPath) = False Then
            '    If CreateDir(appVersionPath) = False Then

            '        Exit Sub
            '    End If
            'End If

            file_name = appVersionPath & "\" & appName & ".ver"

            iFile = FreeFile()

            If sFileExist2(file_name) = True Then
                'removeFileAttr((file_name))
                Kill((file_name))
            End If

            FileOpen(iFile, file_name, OpenMode.Binary)

            'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FilePut(iFile, thisVersion)

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "WriteNewVersion: " & ex.tostring)
        Finally
            FileClose(iFile)
        End Try

    End Sub

    Public Sub WriteVersion(ByRef appName As String, ByRef thisVersion As String)

        Dim file_name As String = String.Empty
        Dim iFile As Integer = 0

        Dim appVersionPath As String = String.Empty
        Dim useComputername As String = String.Empty

        Try
            appVersionPath = defCurrentVersionPath & appName
            System.IO.Directory.CreateDirectory(appVersionPath)
            'If DirExists(appVersionPath) = False Then
            '    If CreateDir(appVersionPath) = False Then

            '        Exit Sub
            '    End If
            'End If

            useComputername = Replace(Application.GlobalVariables.UserInfo.ComputerName, "[", "")
            useComputername = Replace(useComputername, "]", "")
            useComputername = Trim(useComputername)
            file_name = appVersionPath & "\" & useComputername & ".ver"


            iFile = FreeFile()

            If sFileExist2(file_name) = True Then
                'removeFileAttr((file_name))
                Kill((file_name))
            End If

            FileOpen(iFile, file_name, OpenMode.Binary)

            'UPGRADE_WARNING: Put was upgraded to FilePut and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FilePut(iFile, thisVersion)

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "WriteVersion: " & ex.tostring)
        Finally
            FileClose(iFile)
        End Try
    End Sub

    Public Function ReadFileContentsString(ByRef FileName As String) As String

        Dim file_name As String = String.Empty
        Dim lFileLen As Integer = 0
        Dim iFile As Integer = 0
        Dim fileString As String = String.Empty

        Try
20:         file_name = FileName

30:         If sFileExist2(file_name) = False Then
40:             ReadFileContentsString = ""
50:             clsComLog.ErrorLogWrite("", "ReadFileContentsString: cant find file " & FileName)
                Return ""
60:             Exit Function
70:         End If

80:         iFile = FreeFile()
90:         FileOpen(iFile, file_name, OpenMode.Binary, OpenAccess.Read)
100:        lFileLen = LOF(iFile)

110:        fileString = New String(" ", lFileLen)

120:        'UPGRADE_WARNING: Get was upgraded to FileGet and has a new behavior. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="9B7D5ADD-D8FE-4819-A36C-6DEDAF088CC7"'
            FileGet(iFile, fileString)

            Return fileString
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "ReadFileContentsString: " & ex.tostring)
            Return ""
        Finally
            FileClose(iFile)
        End Try

    End Function
End Module