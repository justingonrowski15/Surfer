Option Strict Off
Option Explicit On
Module modComDB_MetaData_Archiving
	
    '	Public Function cloneOrCopyToAnotherTable_AnyTable(ByRef selFlag As String, ByRef selOriginalTable As String, ByRef selTargetTable As String, ByRef selSourceIDField As String, ByRef selTargetIDField As String, ByRef selID As Integer, ByRef actionIs As String) As Integer
    '		On Error GoTo ErrorHandler

    '		Dim insertQuery As String
    '		Dim fieldString As String
    '		Dim deleteQuery As String

    '		' if clone
    '		Dim newID As Integer

    '		'Debug.Print "cloneOrCopyToAnotherTable_AnyTable"

    '		insertQuery = "INSERT INTO " & selTargetTable & " ("
    '		If actionIs <> "clone" Then insertQuery = insertQuery & selTargetIDField & ", "

    '		fieldString = fieldString & def_00_Title & ", " & def_00_TitleType & ", " & def_00_MSLength & ", " & def_00_Format & ", " & def_00_Volume & ", " & def_00_Editor1 & ", " & def_00_Editor2 & ", " & def_00_Author1 & ", " & def_00_Author2 & ", " & def_00_Author3 & ", " & def_00_AuthorRole & ", " & def_00_FileLength & ", " & def_00_FirstDay & ", " & def_00_LastDay & ", " & def_00_DayOfDeletion & ", " & def_00_IsTaken & ", " & def_00_RadioID & ", " & def_00_NewMediaGroup & ", " & def_00_NewMediaStatus & ", "
    '		fieldString = fieldString & def_00_Language & ", " & def_00_Publisher & ", "
    '		fieldString = fieldString & def_00_Media & ", " & def_00_MediaTrackOrder & ", " & def_00_Year & ", " & def_00_HasBeenModified & ", "
    '		fieldString = fieldString & def_01_Text & ", " & def_01_ShortInfo & ", " & def_01_Description & ", " & def_01_Genre & ", " & def_01_KeyWords & ", "
    '		fieldString = fieldString & def_02_Contributor & ", " & def_02_ContributorRole & ", " & def_02_Cast & ", "
    '		fieldString = fieldString & def_03_RecordDate & ", " & def_03_RecordComputer & ", " & def_03_RecordMode & ", " & def_03_RecordUser & ", "
    '		fieldString = fieldString & def_03_RecordModifyDate & ", " & def_03_RecordModifyComputer & ", " & def_03_RecordModifyMode & ", " & def_03_RecordModifyUser & ", "
    '		fieldString = fieldString & def_03_DataCreationDate & ", " & def_03_DataCreationComputer & ", " & def_03_DataCreationMode & ", " & def_03_DataCreationUser & ", "
    '		fieldString = fieldString & def_03_DataModifyDate & ", " & def_03_DataModifyComputer & ", " & def_03_DataModifyMode & ", " & def_03_DataModifyUser & ", "
    '		fieldString = fieldString & def_03_ValidityDate & ", " & def_03_CopyrightExpirationDate & ", " & def_03_Source & ", " & def_03_SourceHolder & ", " & def_03_MFNID & ", " & def_03_Quality & ", " & def_03_ArchiveRecorder & ", " & def_03_Reviewer & ", "
    '		fieldString = fieldString & def_04_OnAirFirstDate & ", " & def_04_OnAirFirstTime & ", " & def_04_OnAirFirstRadio & ", " & def_04_OnAirLastDate & ", " & def_04_OnAirLastTime & ", " & def_04_OnAirLastRadio & ", " & def_04_OnAirFurtherDate & ", " & def_04_OnAirFurtherTime & ", " & def_04_OnAirFurtherRadio & ", "
    '		fieldString = fieldString & def_05_ContactType & ", " & def_05_OriginPlace & ", " & def_05_OriginTime & ", " & def_05_Rights & ", " & def_05_PermissionInternal & ", " & def_05_PermissionExternal & ", "
    '		fieldString = fieldString & def_06_JobNumber & ", " & def_06_AdditionalInformation & ", " & def_06_EventsLog & ", "

    '		fieldString = fieldString & def_00_M_Ages & ", " & def_00_M_CommunityMediaServiceType & ", " & def_00_M_Mttv & ", "
    '		fieldString = fieldString & def_00_M_PublicService & ", " & def_00_M_ProgramType & ", " & def_00_M_Genre & ", "
    '		fieldString = fieldString & def_00_M_Origin & ", " & def_00_M_OwnProduction & ", "
    '		fieldString = fieldString & def_00_TitleAlt & ", " & def_00_TitleTranslated & ", " & def_00_TitleItem & ", "

    '		fieldString = fieldString & def_00_OpusNr & ", " & def_00_Classification & ", " & def_00_AdditAuthors & ", "
    '		fieldString = fieldString & def_00_Month & ", " & def_00_Theme & ", " & def_00_Version & ", "
    '		fieldString = fieldString & def_00_Perf1ID & ", " & def_00_Perf2ID & ", " & def_00_Perf3ID & ", " & def_00_PerfRole & ", " & def_00_AdditPerformers & ", " & def_00_CollabMode & ", "
    '		fieldString = fieldString & def_07_Style & ", "
    '		fieldString = fieldString & def_00_ExtID & ", "

    '		Select Case selFlag
    '			Case "D"
    '				'fieldString = fieldString & def_00_DataID & ", "
    '				fieldString = fieldString & def_07_Intro1 & ", " & def_07_NextCue & ", " & def_07_FadeCue & ", "
    '				fieldString = fieldString & def_07_StartCue & ", " & def_07_Intro2 & ", " & def_07_Intro3 & ", " & def_07_Intro4 & ", " & def_07_EndCue & ", " & def_07_FadeIn1 & ", " & def_07_FadeIn2 & ", " & def_07_Extro & ", " & def_07_LoopStart & ", " & def_07_LoopEnd & ", " & def_07_HookStart & ", " & def_07_HookEnd & ", " & def_07_Era & ", " & def_07_Bpm & ", " & def_07_Fit & ", " & def_07_PrimCat & ", " & def_07_HighCat & ", " & def_07_Tempo & ", " & def_07_Mood & ", " & def_07_Texture & ", " & def_07_OpeningMode & ", " & def_07_ClosingMode & ", "
    '				fieldString = fieldString & def_07_StartTempo & ", " & def_07_EndTempo & ", "
    '				fieldString = fieldString & def_07_CanOpen & ", " & def_07_NoPlay & ", " & def_07_NotInList & ", "
    '				fieldString = fieldString & def_07_FilterCommand & ", "
    '				fieldString = fieldString & def_07_FTimeMin & ", " & def_07_FTimeMax & ", " & def_07_RotValue & ", " & def_07_SeTempo & ", " & def_07_Appr & ", " & def_07_WebID & ", "
    '				fieldString = fieldString & def_07_PowerIntroID & ", " & def_07_PowerIntroPos & ", " & def_07_PowerIntroDuck & ", " & def_07_PowerIntroTitle
    '			Case "S"
    '				fieldString = fieldString & def_07_Intro1 & ", " & def_07_NextCue & ", " & def_07_FadeCue & ", "
    '				fieldString = fieldString & def_07_InAutomatic & ", "
    '				fieldString = fieldString & def_07_StartTempo & ", " & def_07_EndTempo & ", "
    '				fieldString = fieldString & def_07_FilterCommand & ", "
    '				fieldString = fieldString & def_00_JingleGroup
    '			Case "V"
    '				fieldString = fieldString & def_00_VoiceGroup
    '			Case "R"
    '				fieldString = fieldString & def_08_VoiceCommand
    '		End Select

    '		insertQuery = insertQuery & fieldString & ")"
    '		insertQuery = insertQuery & " SELECT "
    '		If actionIs <> "clone" Then insertQuery = insertQuery & selSourceIDField & ", "
    '		insertQuery = insertQuery & fieldString

    '		insertQuery = insertQuery & " FROM " & selOriginalTable
    '		insertQuery = insertQuery & " WHERE " & selSourceIDField & " = " & selID

    '		executeQuery_SQL("songs", insertQuery)

    '		If actionIs <> "clone" Then
    '			deleteQuery = "DELETE FROM " & selOriginalTable & " WHERE " & selSourceIDField & " = " & selID
    '			executeQuery_SQL("songs", deleteQuery)
    '		Else
    '			newID = getMaxIDOfTable("", (frm42NETDatabase.conSQLSongs), selTargetTable)
    '			cloneOrCopyToAnotherTable_AnyTable = newID
    '		End If


    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("SETTINGS - ERR", "cloneOrCopyToAnotherTable_AnyTable: " & Err.Number & "  " & Err.Description & "  " & Erl())
    '	End Function

    '	Public Function getArchivingPathByFlag(ByRef selFlag As String) As String
    '		On Error GoTo ErrorHandler

    '		Dim thisArchivingPath As String

    '		Select Case selFlag
    '			Case "D"
    '				If DirExists(defArchivingPath_Songs) = True Then
    '					thisArchivingPath = defArchivingPath_Songs
    '				Else
    '					thisArchivingPath = Replace(defSongPath, "data-songs", "data-songs-trash")
    '					defArchivingPath_Songs = thisArchivingPath
    '					Call MakeSureDirectoryPathExists(defArchivingPath_Songs)
    '					Call sWriteINI2("Songs", "SoundPath", defArchivingPath_Songs, defCommonSettingsArchiving)
    '				End If
    '			Case "S"
    '				If DirExists(defArchivingPath_Jingles) = True Then
    '					thisArchivingPath = defArchivingPath_Jingles
    '				Else
    '					If InStr(defSignalPath, "data-signals") > 0 Then
    '						thisArchivingPath = Replace(defSignalPath, "data-signals", "data-signals-trash")
    '					ElseIf InStr(defSignalPath, "data-jingles") > 0 Then 
    '						thisArchivingPath = Replace(defSignalPath, "data-jingles", "data-jingles-trash")
    '					End If

    '					defArchivingPath_Jingles = thisArchivingPath
    '					Call MakeSureDirectoryPathExists(defArchivingPath_Jingles)
    '					Call sWriteINI2("Jingles", "SoundPath", defArchivingPath_Jingles, defCommonSettingsArchiving)
    '				End If
    '			Case "V"
    '				If DirExists(defArchivingPath_Voices) = True Then
    '					thisArchivingPath = defArchivingPath_Voices
    '				Else
    '					thisArchivingPath = Replace(defVoicePath, "data-voices", "data-voices-trash")

    '					defArchivingPath_Voices = thisArchivingPath
    '					Call MakeSureDirectoryPathExists(defArchivingPath_Voices)
    '					Call sWriteINI2("Voices", "SoundPath", defArchivingPath_Voices, defCommonSettingsArchiving)
    '				End If

    '			Case "R"
    '				If DirExists(defArchivingPath_Commercials) = True Then
    '					thisArchivingPath = defArchivingPath_Commercials
    '				Else
    '					thisArchivingPath = Replace(defVoicePath, "data-commercials", "data-commercials-trash")

    '					defArchivingPath_Commercials = thisArchivingPath
    '					Call MakeSureDirectoryPathExists(defArchivingPath_Commercials)
    '					Call sWriteINI2("Commercials", "SoundPath", defArchivingPath_Commercials, defCommonSettingsArchiving)
    '				End If
    '		End Select

    '		getArchivingPathByFlag = thisArchivingPath

    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("CATCH-ERR", "getArchivingPathByFlag: " & Err.Description & " " & Erl())
    '	End Function

    '	Public Function getSoundPathByFlag(ByRef selFlag As String) As String
    '		On Error GoTo ErrorHandler

    '		Dim thisSoundPath As String

    '		Select Case selFlag
    '			Case "D"
    '				thisSoundPath = defSongPath
    '			Case "S"
    '				thisSoundPath = defSignalPath
    '			Case "V"
    '				thisSoundPath = defVoicePath
    '			Case "R"
    '				thisSoundPath = defCommercialPath
    '		End Select

    '		getSoundPathByFlag = thisSoundPath

    '		Exit Function
    'ErrorHandler: 
    '		Call ErrorLogWrite("CATCH-ERR", "getSoundPathByFlag: " & Err.Description & " " & Erl())
    '	End Function


    '	Public Sub moveFile(ByRef caller As String, ByVal sourceFile As String, ByVal targetFile As String)
    '		On Error GoTo ErrorHandler

    '		Dim fso As Object
    '		Dim selTargetPath As String

    '		If sFileExist2(sourceFile) = False Then Exit Sub
    '		If sFileExist2(targetFile) = True Then
    '			Call removeFileAttr(targetFile)
    '			Kill((targetFile)) 'checks if destination file exists. if it does, delete it
    '		Else
    '			selTargetPath = ExtractPath(targetFile)
    '			If Right(selTargetPath, 1) <> "\" Then selTargetPath = selTargetPath & "\"
    '			Call MakeSureDirectoryPathExists(selTargetPath)
    '		End If

    '		fso = CreateObject("Scripting.FileSystemObject")
    '		'UPGRADE_WARNING: Couldn't resolve default property of object fso.moveFile. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
    '		fso.moveFile(sourceFile, targetFile)

    '		'UPGRADE_NOTE: Object fso may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		fso = Nothing

    '		Exit Sub
    'ErrorHandler: 
    '		'UPGRADE_NOTE: Object fso may not be destroyed until it is garbage collected. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6E35BFF6-CD74-4B09-9689-3E1A43DF8969"'
    '		fso = Nothing
    '		Call ErrorLogWrite("ERR", "moveFile: " & " " & caller & " " & Err.Number & " " & Err.Description & " " & Erl())
    '	End Sub
End Module