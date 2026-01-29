Option Strict On

Imports System.Data.SqlClient

Module modComDef_DB_Connections

    '*******************************************************************************************
    '*** Native SQL Server
    '*******************************************************************************************
    ' connections
    Public conSQLSongsNative As SqlConnection = New SqlConnection()
    Public conSQLStructuresNative As SqlConnection = New SqlConnection()
    Public conSQLCommercialsNative As SqlConnection = New SqlConnection()
    Public conSQLNewsNative As SqlConnection = New SqlConnection()
    Public conSQLPlaylistNative As SqlConnection = New SqlConnection()
    Public conSQLAirlogNative As SqlConnection = New SqlConnection()

    ' databases
    Public Const dbSongsSQLNative As String = "native-songs"
    Public Const dbStructuresNative As String = "native-structure"
    Public Const dbCommercialsNative As String = "native-commercials"
    Public Const dbNewsNative As String = "native-news"
    Public Const dbPlaylistNative As String = "native-playlist"
    Public Const dbAirlogNative As String = "native-airlog"

    ' connection type
    Public Const dbConnectionTypeSQLNative As String = "native-mssql"

End Module

Module modComDefinitions

    Public defRadioIDByPlayerINI As Integer = 0
    Public defUseRadioIDByPlayerINI As Boolean = False
    Public defUseRadioIDByPlayerINIWithPermission As Boolean = False

    Public defMAMVisibility As Boolean = False
    Public defDeleteFilters As Boolean = False

    Public Const defDoEventsFrequency As Integer = 100 ' setting the DoEvents() call frequency

    Public defCheckHKey As Boolean
    ' TODO: remove this variable
    Public defComputerName As String = Application.GlobalVariables.UserInfo.ComputerName
    Public IsWindow As Boolean = False
    Public thisHostNameOrIP As String

    Public defLanguage As Integer
    Public defSelectedLanguageCode As String ' added 20120901

    Public defTemplateRadioID As Integer

    Public programLoginLoaded As Boolean
    Public programIsLoaded As Boolean

    Public defPlaylistIsLoaded As Boolean = False
    Public defTemplateLoaded As Boolean = False
    Public defPlaylistRegenerated As Boolean = False

    ' prevent updating if alredy updates
    Public isUpdating As Boolean

    Public defApplicationPath As String
    Public defCommonPath As String

    ' TODO: add this to the Application.GlobalVariables
    Public defCommonSelectorPath As String
    Public defShowBetaAndAlphaVersions As Boolean
    Public commonPathFailed As Boolean

    Public AdSoundAddNew As Boolean ' commercials

    Public defLocalDumpPath As String

    Public defApplicationName As String
    Public defApplicationID As Integer
    Public defApplicationShortName As String

    Public defAppBuild As String

    ' TODO: this setting is not in any .ini file. Why do we have this here?
    Public defEnableLocalPlay As Integer = 0

    Public defLocalPlayPath As String
    Public defIsInLocalPathMode As Boolean

    Public localPathModeTime As Long
    Public serverPathModeTime As Long

    Public defCommonRemotePath As String

    Public defVolumeCoeff_50_100 As Integer

    Public defAutoLogin As String
    Public defIsAutoStarted As Boolean ' survserver


    ' TODO: remove this variable and replace it with Application.UserInfo values
    Public currentUserID As Long
    ' TODO: remove this variable and replace it with Application.UserInfo values
    Public currentUser As String
    ' TODO: remove this variable and replace it with Application.UserInfo values
    Public currentLogin As String

    Public currentVoiceGroupID As Long ' added 20101222 for friss

    Public currentLoginSessionID As Long  ' added 20120128 for administraing current logins
    Public currentLoginServerPort As String

    ' TODO: remove this variable an move it to UserInformtion
    Public currentUserRadioOwner As Long

    Public defAutoBackupOnExit As Integer
    Public defEnabledSyncHost As String


    Public defLogo As String


    Public defListenPortLog As Integer

    Public WF_WIDTH_ As Long


    '***********************************************************************************
    '** PATHS
    '***********************************************************************************
    Public defCommonDataPath As String
    Public defLogPath As String
    Public defCommonSettingsLanguage As String

    ' ARCH
    Public defArchivingPath_Songs As String
    Public defArchivingPath_Jingles As String
    Public defArchivingPath_Voices As String
    Public defArchivingPath_Commercials As String


    Public defArtistPicturePath As String
    Public defSongPicturePath As String
    Public defVoicePicturePath As String



    Public defUserPicturePath As String
    Public defUserPictureSourcePath As String


    Public defCustomerPictureFolder As String
    Public defCustomerPictureSourcePath As String

    Public defShowsPicturePath As String
    Public defShowsPictureSourcePath As String

    Public defSchedulesPicturePath As String
    Public defSchedulesPictureSourcePath As String

    Public defItvPictureSourcePath As String
    Public defItvPicturePath As String


    Public defLanguagesXMLPath As String

    Public defLPSettingsPath As String

    Public defCurrentVersionPath As String

    ' log
    Public defSaveFileLogPath As String



    Public defPlaylistPath As String
    Public defPlaylistExtension As String

    Public defPlaylistUpdatePath As String
    Public defNewsUpdatePath As String

    Public defPrepPlaylistPath As String

    Public defPlaylistTemplatePath As String
    Public defPlaylistTMPlistPath As String
    Public defPlaylistBackupPath As String

    Public defTimingFile As String
    Public defTimingIndexFile As String

    Public defShedulePath As String
    Public defSheduleExt As String

    Public defCommercialsTemplatePath As String
    Public defCommercialsPlayerLogPath As String
    Public defCommonSettingsCommercials As String
    Public defAdTemplateFixed As Integer

    Public defCommonSettingsNewMedia As String
    Public defCommonSettingsNewMediaTMP As String

    Public defCommonSettingsPlayer As String
    Public defCommonSettingsSelector As String

    Public defCommonSettingsBackup As String
    Public defCommonSettingsArchiving As String
    Public defCommonSettingsSurfer As String

    Public defCommonSettingsStationCheck As String

    'Public defCommonSettingsRecording As String
    Public defCommonSettingsMode As String

    Public defCommonSettingsEditor As String

    Public defCommonSettingsNews As String

    Public defCommonSettingsRDS As String

    Public defCommonSettingsNMHH As String

    Public defCommonSettingsDatabase As String

    Public defCommonSettingsSwitchOut As String

    Public defCommonSettingsPlayoutChange As String

    Public defCommonSettingsStreamer As String


    Public defDatabaseResourcesPath As String

    Public defNewsSchedulePath As String
    Public defNewsScheduleExt As String

    Public defNewsBackupPath As String

    Public defProfilesDatabase As String

    Public defDatabaseBackupPath As String


    ' sound browser initial path
    Public defSoundBrowserPath As String


    Public defMp3Path As String

    ' playing paths
    Public defSongPath As String
    Public defSignalPath As String
    Public defCommercialPath As String
    Public defVoicePath As String
    Public defTeaserPath As String
    Public defExportPath As String
    Public defImportPath As String

    Public defExportPlaylistPath As String  ' added 20110506 for export to mru, xml and 42net files

    Public defNewsImagesPath As String
    Public defNewsImagesPathOld As String
    Public defNewsVideoPath As String

    Public defVoiceShowItemCount As Integer

    ' playing extensions
    Public defSongExt As String
    Public defSignalExt As String
    Public defCommercialExt As String
    Public defVoiceExt As String

    ' external voice
    Public defExtAppPath As String
    Public defExtSoundPath As String
    Public defExtVoiceDatabase As String
    Public defExtVoicePath As String
    Public defExtVoiceExt As String

    Public defExtVoiceExist As Boolean

    'Provys
    Public defProvysImportPath As String
    Public defProvsyImportPatheisForRadios As New List(Of ProvysXMLIntegration)


    Public Class ProvysXMLIntegration
        Public Property RadioID As Integer
            Get
                Return _radioID
            End Get
            Set(value As Integer)
                _radioID = value
            End Set
        End Property
        Private _radioID As Integer

        Public Property RadioShortName As String
            Get
                Return _radioShortName
            End Get
            Set(value As String)
                _radioShortName = value
            End Set
        End Property
        Private _radioShortName As String

        Public Property RadioTitle As String
            Get
                Return _radioTitle
            End Get
            Set(value As String)
                _radioTitle = value
            End Set
        End Property
        Private _radioTitle As String

        Public Property XMLImportPath As String
            Get
                Return _xMLImportPath
            End Get
            Set(value As String)
                _xMLImportPath = value
            End Set
        End Property
        Private _xMLImportPath As String

        Public Property ProvysChanelID As String
            Get
                Return _provysChanelID
            End Get
            Set(value As String)
                _provysChanelID = value
            End Set
        End Property
        Private _provysChanelID As String

    End Class

    '***********************************************************************************
    '** OPTIONS
    '***********************************************************************************
    Public defSndCrd1 As Integer
    Public defSndCrd2 As Integer

    Public defSndCrdPFL As Integer
    Public defMainVolume As Integer
    Public defSetTracksVolumeTo0dB As Integer   ' added 201104 for digital 0db output

    Public defEnhanceAds As Integer ' added 20110901 for plaza
    Public defEnhanceAdsVolume As Integer '0-100=max
    Public defEnhanceOtherVolume As Integer '0-100=max

    Public defSndCrdJingles As Integer

    Public defCheckExisting As Integer
    Public defScrollable As Integer
    Public defPeekShow As Integer
    Public defDisableVolumeControl As Integer
    Public defEnablePFL As Integer
    Public defDisablePlayButtons As Integer
    Public defFixStartWithFadeOut As Integer
    Public defDisableSurfer As Integer



    '***********************************************************************************
    '** OPTIONS - PLAYER COMMON: BUTTONS, JINGLES LINKED TO
    '***********************************************************************************

    Public defButton_CrossFade As Integer
    Public defButton_Play As Integer
    Public defButton_DisablePlayB As Integer

    Public defDeviceDepedsOfPreviousTrackInFlowMode As Integer

    Public defCommercialsAccessMode As Integer

    Public defJinglesLinkTo As String

    Public defIPMode As Integer

    '************************************************************************************
    '**  values
    '************************************************************************************
    Public defSongFadeout As Integer        '3000'
    Public defSongFadeoutOnStoppedXPlay As Integer ' may be 500

    Public defSongNextFadeOutDiff As Double ' 0.2'


    ' first CLX item after beginning
    Public defCLXInTime As Integer
    ' next CLX item
    Public Const defNextCLXInTime As Integer = 100
    Public Const defCLXOutTime = 200            ' will help clear clx track at the end of track
    Public CLXOutTimeSec As Double
    Public defDuckTime As Long
    Public Const defTrackElseTime As Long = 2000

    Public defSignalCollision As Integer


    'Public CLXInTime As Double
    'Public NextCLXInTime As Double

    '*************************************************************************
    '*************************************************************************
    Public defArchVoiceGroup As Long
    '*************************************************************************
    '*************************************************************************
    Public defSelectorLogPath As String

    ' selected CLX group
    Public defSelectedAdCLXGroup As Long
    Public isNewsStructureNew As Boolean
    Public defRefreshAds As Boolean = False

End Module

Module modComDefinitions_Recording
    Public defEncoderType As String
    Public defEncoderBitrate As Integer
    Public defEncoderSampleRate As Long
    Public defEncoderMode As Integer
End Module



Module modComDefinitions_NewMedia
    ' Web
    Public defWebUrl As String
    Public defWebScriptsDirectory As String

    ' MySQL
    Public defMySQL_Host As String
    Public defMySQL_User As String
    Public defMySQL_Password As String
    Public defMySQL_Database As String

    ' use MySQL in programs
    Public defMySQL_UseIn_News As Integer   ' update news from News

    ' MySQL tables news
    Public defMySQL_NewsTableField_TableName As String

    Public defMySQL_NewsTableField_ID As String
    Public defMySQL_NewsTableField_NewsID As String
    Public defMySQL_NewsTableField_Created As String
    Public defMySQL_NewsTableField_Updated As String
    Public defMySQL_NewsTableField_ValidFrom As String
    Public defMySQL_NewsTableField_ValidTo As String
    Public defMySQL_NewsTableField_NewsGroup As String
    Public defMySQL_NewsTableField_NewsCategory As String
    Public defMySQL_NewsTableField_Editor As String

    Public defMySQL_NewsTableField_NewsTitle As String
    Public defMySQL_NewsTableField_NewsLead As String
    Public defMySQL_NewsTableField_NewsText As String
    Public defMySQL_NewsTableField_NewsExtendedText As String
    Public defMySQL_NewsTableField_NewsPermitted As String
    Public defMySQL_NewsTableField_NewsIsTopNews As String

    Public defMySQL_NewsTableField_NewsInterviewTitle As String
    Public defMySQL_NewsTableField_NewsInterviewID As String


End Module

Module modComDefinitions_Reporter
    Public Const defTblReportTasks = "strReportTasks"
    Public Const defReportTaskID = "ID"
    Public Const defReportTaskTitle = "taskTitle"
    Public Const defReportTaskTime = "taskTime"
    Public Const defReportTaskCreated = "created"
    Public Const defReportTaskUpdated = "updated"
    Public Const defReportTaskCreaUser = "cEditor"
    Public Const defReportTaskUpdUser = "uEditor"
    Public Const defReportTaskFreq = "taskFreq"
    Public Const defReportTaskType = "taskType"
    Public Const defReportTaskContent = "taskContent"
    Public Const defReportTaskEnabled = "taskEnabled"

    Public Const defTblReportUploadLoginData = "strReportUploadPlaylist"
    Public Const defReportUploadLoginRadioID = "radioID"
    Public Const defReportUploadLoginListWithRadio1 = "radio1"
    Public Const defReportUploadLoginListWithRadio2 = "radio2"
    Public Const defReportUploadLoginListWithRadio3 = "radio3"
    Public Const defReportUploadLoginListWithRadio4 = "radio4"
    Public Const defReportUploadLoginDataUserValue = "uploadUser"
    Public Const defReportUploadLoginDataPasswordValue = "uploadPassword"
    Public Const defReportUploadLoginDataCreated = "created"
    Public Const defReportUploadLoginDataUpdated = "updated"
    Public Const defReportUploadLoginDataCreaUser = "cEditor"
    Public Const defReportUploadLoginDataUpdUser = "uEditor"

    ' custom lists like artisjus added 20101211
    Public Const defTblReportCustomList = "strReportCustomList"
    Public Const defReportCustomListID = "ID"
    Public Const defReportCustomListTitle = "title"
    Public Const defReportCustomListHeader = "headerCommand"
    Public Const defReportCustomListEnabled = "enabledCommand"
    Public Const defReportCustomListOrder = "orderCommand"
    Public Const defReportCustomListLength = "lengthCommand"
    Public Const defReportCustomListAirCode = "airCode"
    Public Const defReportCustomListSettingsOutputFormat = "outputFormat"
    Public Const defReportCustomListSettingsEditable = "isEditable"

    Public Const defReportCustomListDayFormat = "dayFormat" ' added 20110503  display different if not hu
    Public Const defReportCustomListPlayTimeFormat = "playTimeFormat"   ' added 20110503  display different if not hu

    Public Const defReportCustomListLengthFormat = "lengthFormat"   ' added 20111222  display lengths in nn:ss, hh:nn:ss both

    Public Const defReportCustomListCaseFormat = "caseFormat"   ' added 20110503  display different if not hu


    Public Const defReportCustomListCreated = "created"
    Public Const defReportCustomListUpdated = "updated"
    Public Const defReportCustomListCreaUser = "cEditor"
    Public Const defReportCustomListUpdUser = "uEditor"

End Module

Module modComDefINI
    Public INIFileNameCommon As String

    Public INIFileNameThisApp As String
End Module

Module modComDef_Security
    ' variables
    Public secOldMode As Boolean
    Public allowNewStuffs As Boolean

    Public Const regKeyPath As String = "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\SysRun"
    Public Const regTitle_Setup As String = "service"

    Public Const regKeyPath_CustomerNR As String = "HKEY_LOCAL_MACHINE\SOFTWARE\42NET\User\NR"
    Public Const regTitle_CustomerNR As String = "nr"

    Public lccEndDate As String
    Public lccDaysRemain As Short
    Public lccNowTime As String

    Public lccNextCheckTime_Web As String
    Public lccNextCheckTime_Local As String

    Public selSecurityNotifyForm As System.Windows.Window
End Module

Module modComDef_DB_Common
    Public defForceDisableDatabaseActions As Boolean
    Public settingsIsLocal As Boolean = False

    Public Const dbpStructures As String = "erutcurts"
    Public Const dbpMain As String = "esabatad"
    Public Const dbpNews As String = "swen"
    Public Const dbpCommercials As String = "slaitremmoc"
    Public Const dbpNewMedia As String = "aidemwen"
    Public Const dbpErrors As String = "srorre"
    Public Const dbpAirLog As String = "golria"
    Public Const dbpProgram As String = "margorp"
    Public Const dbpPlayer As String = "reyalp"
    Public Const dbpProfiles As String = "seliforpoidar"

End Module

Module modComDef_DB_Sounds
    Public defOnlyLast1000_Voice As Integer


    Public defSongDatabase As String

    ' jingles specific
    'TODO: remove this and use the TblJingles definitions
    Public Const defTblJingle As String = "dt42Jingle"
    Public Const defTblJingle_Archive As String = "dt42JingleArchive"

    ' commercials specific
    Public Const defTblCommercialsSound As String = "dt42Commercials"
    Public Const defTblCommercialsSound_Archive As String = "dt42CommercialsArchive"

    ' songs specific
    'TODO: remove this and use the TblSongs definitions
    Public Const defTblSong As String = "t42Song"
    Public Const defTblSong_Archive As String = "t42SongArchive"

    ' 00_basic
    Public Const def_00_ID As String = "ID"
    Public Const def_00_ID_arch As String = "IDarch"

    ' songs
    Public Const def_00_DataID As String = "dataID"

    ' songs and jingles
    Public Const def_00_ExtID As String = "md_00_ExtID"
    Public Const def_00_DAID As String = "md_00_DAID"



    Public Const def_00_Title As String = "md_00_Title"
    Public Const def_00_TitleType As String = "md_00_TitleType"


    Public Const def_00_TitleAlt As String = "md_00_TitleAlt"
    Public Const def_00_Theme As String = "md_00_Theme"
    Public Const def_00_Version As String = "md_00_Version"

    '***************************************************************************
    '***************************************************************************
    Public Const def_00_Perf1ID As String = "md_00_Perf1ID"
    Public Const def_00_Perf2ID As String = "md_00_Perf2ID"
    Public Const def_00_Perf3ID As String = "md_00_Perf3ID"
    Public Const def_00_AdditPerformers As String = "md_00_AdditPerformers"

    Public Const def_00_Author1 As String = "md_00_Author1" '!author data
    Public Const def_00_Author2 As String = "md_00_Author2" '!author data
    Public Const def_00_Author3 As String = "md_00_Author3" '!author data
    Public Const def_00_AdditAuthors As String = "md_00_AdditAuthors"   ' longtext

    Public Const def_00_AuthorRole As String = "md_00_AuthorRole"

    Public Const def_00_Publisher As String = "md_00_Publisher"

    Public Const def_00_Language As String = "md_00_Language" '!language description


    '***************************************************************************
    '***************************************************************************


    Public Const def_00_PerfRole As String = "md_00_PerfRole"

    Public Const def_00_CollabMode As String = "md_00_CollabMode"

    Public Const def_00_Editor1 As String = "md_00_Editor1"
    Public Const def_00_Editor2 As String = "md_00_Editor2"



    ' songs
    Public Const def_00_Media As String = "md_00_Media"
    Public Const def_00_MediaTrackOrder As String = "md_00_MediaTrackOrder"
    Public Const def_00_Year As String = "md_00_Year"





    Public Const def_00_MSLength As String = "md_00_MSLength"
    Public Const def_00_Format As String = "md_00_Format"
    Public Const def_00_Volume As String = "md_00_Volume"
    'Public Const def_00_Path As String = "md_00_Path"
    Public Const def_00_FileLength As String = "md_00_FileLength"

    Public Const def_00_FirstDay As String = "md_00_FirstDay"
    Public Const def_00_LastDay As String = "md_00_LastDay"
    Public Const def_00_DayOfDeletion As String = "md_00_DayOfDeletion"

    ' voices
    Public Const def_00_VoiceGroup As String = "md_00_VoiceGroup"

    ' jingles
    Public Const def_00_JingleGroup As String = "md_00_JingleGroup"

    Public Const def_00_IsTaken As String = "md_00_IsTaken"
    Public Const def_00_HasBeenModified As String = "md_00_hbModified"
    Public Const def_00_RadioID As String = "md_00_RadioID"
    Public Const def_00_NewMediaGroup As String = "md_00_nmGroup"
    Public Const def_00_NewMediaStatus As String = "md_00_nmStatus"



    '*******************************************************************************************************************
    '*******************************************************************************************************************
    '*** new columns 20120515   NMHH
    '*******************************************************************************************************************
    '*******************************************************************************************************************
    Public Const def_00_M_Ages As String = "md_00_M_Ages"   'ok                                            'korhatar besorolas (1-6) integer1
    Public Const def_00_M_CommunityMediaServiceType As String = "md_00_M_CommunityMediaServiceType"     'kozossegi mediaszolgaltatas tipusa A/B/C"  integer1

    Public Const def_00_M_Mttv As String = "md_00_M_Mttv"                                               'besorolhato mttv (I/N) integer1

    Public Const def_00_M_PublicService As String = "md_00_M_PublicService"                             'közszolgálat (T/H/F)  integer1
    Public Const def_00_M_ProgramType As String = "md_00_M_ProgramType"                                 'musorszam-tipus (A/B/C/D/E/F/G/H/I) integer1

    Public Const def_00_M_Genre As String = "md_00_M_Genre"      'ok                                       'nmhh: zsaner, artisjus: mufaj (1-17) integer1

    Public Const def_00_M_Origin As String = "md_00_M_Origin"                                           'szarmazas = nemzetiseg? (M/K)  integer1
    Public Const def_00_M_OwnProduction As String = "md_00_M_OwnProduction"                             'sajat gyartas  (I/N)   integer1

    '*******************************************************************************************************************
    '*******************************************************************************************************************
    '*** new columns 20120515   Artisjus
    '*******************************************************************************************************************
    '*******************************************************************************************************************
    'Public Const def_00_TitleAlt As String = "md_00_TitleAlt"  'alternativ cim                     text(100)
    Public Const def_00_TitleTranslated As String = "md_00_TitleTranslated" 'forditott cim          text(100)
    Public Const def_00_TitleItem As String = "md_00_TitleItem" 'tetelcim                           text(100)
    Public Const def_00_OpusNr As String = "md_00_OpusNr"       'opuszszam textual                         text(40)

    Public Const def_00_Classification = "md_00_Classification" 'minosites (Eredeti/Valtozat/Tobb mubol allo mix) integer1

    'Public Const def_00_PerformingMode = "md_00_PerformingMode"  'eloadas modja (Instrumentalis, acapella, duett, vegyeskar, zongora stb.) integer2


    '*******************************************************************************************************************
    '*******************************************************************************************************************
    '*** new columns 20120515   other
    '*******************************************************************************************************************
    '*******************************************************************************************************************
    Public Const def_00_Month As String = "md_00_Month"


    ' 01_contents
    Public Const def_01_Text As String = "md_01_Text"   ' voices: news text, songs: lyrics
    Public Const def_01_Description As String = "md_01_Description"     ' songs: song info
    Public Const def_01_ShortInfo As String = "md_01_ShortInfo"
    Public Const def_01_Genre As String = "md_01_Genre"
    Public Const def_01_KeyWords As String = "md_01_KeyWords"

    ' 02_msm
    Public Const def_02_Contributor As String = "md_02_Contributor" '!!!ContributorData
    Public Const def_02_ContributorRole As String = "md_02_ContributorRole"
    Public Const def_02_Cast As String = "md_02_Cast"

    ' 03_production
    ' create record
    Public Const def_03_RecordDate As String = "md_03_RecordDate"
    Public Const def_03_RecordComputer As String = "md_03_RecordComputer"
    Public Const def_03_RecordMode As String = "md_03_RecordMode"
    Public Const def_03_RecordUser As String = "md_03_RecorderUser"


    ' modify record
    Public Const def_03_RecordModifyDate As String = "md_03_RecordModifyDate"   'new
    Public Const def_03_RecordModifyComputer As String = "md_03_RecordModifyComputer" 'new"
    Public Const def_03_RecordModifyMode As String = "md_03_RecordModifyMode" 'new"
    Public Const def_03_RecordModifyUser As String = "md_03_RecordModifyUser"

    ' create data
    Public Const def_03_DataCreationDate As String = "md_03_DataCreationDate"
    Public Const def_03_DataCreationComputer As String = "md_03_DataCreationComputer"
    Public Const def_03_DataCreationMode As String = "md_03_DataCreationMode"
    Public Const def_03_DataCreationUser As String = "md_03_DataCreationUser"

    ' modify data
    Public Const def_03_DataModifyDate As String = "md_03_DataModifyDate"   'new
    Public Const def_03_DataModifyComputer As String = "md_03_DataModifyComputer" 'new"
    Public Const def_03_DataModifyMode As String = "md_03_DataModifyMode" 'new"
    Public Const def_03_DataModifyUser As String = "md_03_DataModifyUser"

    Public Const def_03_ValidityDate As String = "md_03_ValidityDate"
    Public Const def_03_CopyrightExpirationDate As String = "md_03_CopyrightExpirationDate"
    'Public Const def_03_LanguageDescription As String = "md_03_LanguageDescription"
    Public Const def_03_Source As String = "md_03_Source"
    Public Const def_03_SourceHolder As String = "md_03_SourceHolder"
    Public Const def_03_MFNID As String = "md_03_MFNID"
    Public Const def_03_Quality As String = "md_03_Quality"
    Public Const def_03_ArchiveRecorder As String = "md_03_ArchiveRecorder"
    Public Const def_03_Reviewer As String = "md_03_Reviewer"

    ' 04_ontheair
    Public Const def_04_OnAirFirstDate As String = "md_04_OnAirFirstDate"
    Public Const def_04_OnAirFirstTime As String = "md_04_OnAirFirstTime"
    Public Const def_04_OnAirFirstRadio As String = "md_04_OnAirFirstRadio"
    Public Const def_04_OnAirLastDate As String = "md_04_OnAirLastDate"
    Public Const def_04_OnAirLastTime As String = "md_04_OnAirLastTime"
    Public Const def_04_OnAirLastRadio As String = "md_04_OnAirLastRadio"
    Public Const def_04_OnAirFurtherDate As String = "md_04_OnAirFurtherDate"
    Public Const def_04_OnAirFurtherTime As String = "md_04_OnAirFurtherTime"
    Public Const def_04_OnAirFurtherRadio As String = "md_04_OnAirFurtherRadio"

    ' 05_contact
    Public Const def_05_ContactType As String = "md_05_ContactType"
    Public Const def_05_OriginPlace As String = "md_05_OriginPlace"
    Public Const def_05_OriginTime As String = "md_05_OriginTime"
    Public Const def_05_Rights As String = "md_05_Rights"
    Public Const def_05_PermissionInternal As String = "md_05_PermissionInternal"
    Public Const def_05_PermissionExternal As String = "md_05_PermissionExternal"

    ' 06_remark
    Public Const def_06_JobNumber As String = "md_06_JobNumber"
    Public Const def_06_AdditionalInformation As String = "md_06_AdditionalInformation"
    Public Const def_06_EventsLog As String = "md_06_EventsLog"

    ' 07_songs and jingles specific
    Public Const def_07_Intro1 As String = "md_07_Intro1"
    Public Const def_07_NextCue As String = "md_07_NextCue"
    Public Const def_07_FadeCue As String = "md_07_FadeCue"



    ' 07_jingle specific
    Public Const def_07_InAutomatic As String = "md_07_InAutomatic"

    ' TODO: delete song specific constants
    ' 07_songs specific
    Public Const def_07_StartCue As String = "md_07_StartCue"
    Public Const def_07_Intro2 As String = "md_07_Intro2"
    Public Const def_07_Intro3 As String = "md_07_Intro3"
    Public Const def_07_Intro4 As String = "md_07_Intro4"
    Public Const def_07_EndCue As String = "md_07_EndCue"
    Public Const def_07_FadeIn1 As String = "md_07_FadeIn1"
    Public Const def_07_FadeIn2 As String = "md_07_FadeIn2"
    Public Const def_07_Extro As String = "md_07_Extro"
    Public Const def_07_LoopStart As String = "md_07_LoopStart"
    Public Const def_07_LoopEnd As String = "md_07_LoopEnd"
    Public Const def_07_HookStart As String = "md_07_HookStart"
    Public Const def_07_HookEnd As String = "md_07_HookEnd"
    Public Const def_07_Era As String = "md_07_Era"
    Public Const def_07_Bpm As String = "md_07_Bpm"
    Public Const def_07_Fit As String = "md_07_Fit"
    Public Const def_07_Style As String = "md_07_Style"
    Public Const def_07_PrimCat As String = "md_07_PrimCat"
    Public Const def_07_HighCat As String = "md_07_HighCat"
    Public Const def_07_Tempo As String = "md_07_Tempo"
    Public Const def_07_Mood As String = "md_07_Mood"
    Public Const def_07_Texture As String = "md_07_Texture"
    Public Const def_07_OpeningMode As String = "md_07_OpeningMode"
    Public Const def_07_ClosingMode As String = "md_07_ClosingMode"

    ' 07_songs and jingles specific
    Public Const def_07_StartTempo As String = "md_07_StartTempo"
    Public Const def_07_EndTempo As String = "md_07_EndTempo"

    ' 07_songs specific
    Public Const def_07_CanOpen As String = "md_07_CanOpen"
    Public Const def_07_NoPlay As String = "md_07_NoPlay"
    Public Const def_07_NotInList As String = "md_07_NotInList"


    ' 07_songs and jingles specific
    Public Const def_07_FilterCommand As String = "md_07_FilterCommand"

    ' 07_songs specific
    Public Const def_07_FTimeMin As String = "md_07_FTimeMin"
    Public Const def_07_FTimeMax As String = "md_07_FTimeMax"
    Public Const def_07_RotValue As String = "md_07_RotValue"
    Public Const def_07_SeTempo As String = "md_07_SeTempo"
    Public Const def_07_Appr As String = "md_07_Appr"
    Public Const def_07_WebID As String = "md_07_WebID"

    Public Const def_07_PowerIntroID As String = "md_07_PowerIntroID"
    Public Const def_07_PowerIntroPos As String = "md_07_PowerIntroPos"
    Public Const def_07_PowerIntroDuck As String = "md_07_PowerIntroDuck"
    Public Const def_07_PowerIntroTitle As String = "md_07_PowerIntroTitle"


    ' 08_commercials specific
    Public Const def_08_VoiceCommand As String = "md_08_VoiceCommand"



    '**********************************************************************************************************
    '**********************************************************************************************************
    '*** foreign key tables
    '**********************************************************************************************************
    '**********************************************************************************************************
    ' foreign keys
    Public Const defMetaDataForeignKeyTable_ID As String = "ID"
    Public Const defMetaDataForeignKeyTable_Title As String = "title"
    Public Const defMetaDataForeignKeyTable_SourceIS As String = "sourceIS"
    Public Const defMetaDataForeignKeyTable_Data As String = "t_data"
    Public Const defMetaDataForeignKeyTable_RadioID As String = "t_radioID"

    Public Const defMetaDataForeignKeyTable_Deleted As String = "t_deleted"
    Public Const defMetaDataForeignKeyTable_DeletedUser As String = "t_delUser"
    Public Const defMetaDataForeignKeyTable_DeletedComputer As String = "t_delComputer"
    Public Const defMetaDataForeignKeyTable_DeletedInfo As String = "t_delInfo"



    Public Const defMetaDataForeignKeyTable_Created As String = "t_created"
    Public Const defMetaDataForeignKeyTable_Updated As String = "t_updated"
    Public Const defMetaDataForeignKeyTable_CreaUser As String = "t_creaUser"
    Public Const defMetaDataForeignKeyTable_UpdUser As String = "t_updUser"



    ' 00_basic
    Public Const defTblMetaDataTitleType As String = "tblMDTitleType"
    Public Const defTblMetaDataLanguage As String = "tblMDLanguage" ' t42Lang
    Public Const defTblMetaDataPerformer As String = "tblMDPerformer"   ' t42Performer
    Public Const defTblMetaDataPerformerGroup As String = "tblMDPerformerGroup" 't42PerformerGroup
    Public Const defTblMetaDataPerformerRole As String = "tblMDPerformerRole" 't42Role
    Public Const defTblMetaDataMedia As String = "tblMDMedia"   't42Media
    Public Const defTblMetaDataPublisher As String = "tblMDPublisher" 't42Publisher
    Public Const defTblMetaDataAuthor As String = "tblMDAuthor" 't42Author

    'performer group additioonal fields
    Public Const defMetaDataPerfGroupPerformers As String = "performers"
    Public Const defMetaDataSongPerfGroupElse01 As String = "else01"
    Public Const defMetaDataSongPerfGroupElse02 As String = "else02"
    Public Const defMetaDataSongPerfGroupElse03 As String = "else03"
    Public Const defMetaDataSongPerfGroupElse04 As String = "else04"
    Public Const defMetaDataSongPerfGroupComment As String = "comment"


    Public Const defTblMetaDataExtMeta As String = "tblMDExtMeta"


    ' 01_contents
    Public Const defTblMetaDataGenre As String = "tblMDGenre"

    ' 02_msm
    Public Const defTblMetaDataContributor As String = "tblMDContributor"

    ' 03_production

    Public Const defTblMetaDataSource As String = "tblMDSource"
    Public Const defTblMetaDataSourceHolder As String = "tblMDSourceHolder"
    Public Const defTblMetaDataQuality As String = "tblMDQuality"

    ' 05_contact
    Public Const defTblMetaDataContactType As String = "tblMDContactType"
    Public Const defTblMetaDataOriginPlace As String = "tblMDOriginPlace"
    Public Const defTblMetaDataOriginTime As String = "tblMDOriginTime"
    Public Const defTblMetaDataRights As String = "tblMDRights"
    Public Const defTblMetaDataPermissionInternal As String = "tblMDPermissionInternal"
    Public Const defTblMetaDataPermissionExternal As String = "tblMDPermissionExternal"

    ' 07_songs
    Public Const defTblMetaDataSongCategory As String = "tblMDSongCategory" 't42Category
    Public Const defTblMetaDataSongStyle As String = "tblMDSongStyle"       't42Style
    Public Const defTblMetaDataSongEra As String = "tblMDSongEra"           't42Era
    Public Const defTblMetaDataSongMood As String = "tblMDSongMood"         't42Mood
    Public Const defTblMetaDataSongTempo As String = "tblMDSongTempo"         't42Tempo
    Public Const defTblMetaDataSongTexture As String = "tblMDSongTexture"   't42Texture


    Public Const defSongCategoryID As String = "ID"
    Public Const defSongCategoryShortTitle As String = "ShortTitle"
    Public Const defSongCategoryMaxFreq As String = "maxFreq"
    Public Const defSongCategoryMaxFreqPerformer As String = "maxFreqPerf"
    Public Const defSongCategoryHourDifference As String = "hourDiff"
    Public Const defSongCategoryTitle As String = "title"
    Public Const defSongCategoryColor As String = "else01"
    Public Const defSongCategoryElse02 As String = "else02"
    Public Const defSongCategoryElse03 As String = "else03"
    Public Const defSongCategoryElse04 As String = "else04"
    Public Const defSongCategoryMaxnum As String = "MaxNum"     ' not used


    ' signal groups
    Public Const defTblSignalGroups As String = "strSignalGroup"
    Public Const defSignalGroupsID As String = "ID"
    Public Const defSignalGroupsTitle As String = "title"
    Public Const defSignalGroupsOrder As String = "gOrder"
    Public Const defSignalGroupsOwnRadio As String = "ownRadio"
    Public Const defSignalGroupsValid As String = "valid"

    ' clx groups
    Public Const defTblCLXGroups As String = "strCLXGroup"
    Public Const defCLXGroupsID As String = "ID"
    Public Const defCLXGroupsTitle As String = "title"
    Public Const defCLXGroupsOrder As String = "gOrder"
    Public Const defCLXGroupsPicture As String = "gPicture"
    Public Const defCLXGroupsRdsText As String = "rdsText"
    Public Const defCLXGroupsOwnRadio As String = "ownRadio"
    Public Const defCLXGroupsElse01 As String = "else01"
    Public Const defCLXGroupsElse02 As String = "else02"
    Public Const defCLXGroupsElse03 As String = "else03"
    Public Const defCLXGroupsElse04 As String = "else04"
    Public Const defCLXGroupsElse05 As String = "else05"
    Public Const defCLXGroupsElse06 As String = "else06"
    Public Const defCLXGroupsElse07 As String = "else07"
    Public Const defCLXGroupsElse08 As String = "else08"
    Public Const defCLXGroupsElse09 As String = "else09"
    Public Const defCLXGroupsElse10 As String = "else10"



    ' cxl compositions
    Public Const defTblCLXCompositions As String = "strCLXComp"
    Public Const defCLXCompID As String = "ID"
    Public Const defCLXCompTitle As String = "title"

    Public Const defCLXCompGroupID As String = "groupID"
    Public Const defCLXCompGroupTitle As String = "groupTitle"

    Public Const defCLXCompBeginningID1 As String = "beginningID1"
    Public Const defCLXCompBeginningID2 As String = "beginningID2"
    Public Const defCLXCompEndingID1 As String = "endingID1"
    Public Const defCLXCompEndingID2 As String = "endingID2"
    Public Const defCLXCompUnderlayID As String = "underlayID"
    Public Const defCLXCompBreakID As String = "breakID"

    Public Const defCLXCompBeginningTitle1 As String = "beginningTitle1"
    Public Const defCLXCompBeginningTitle2 As String = "beginningTitle2"
    Public Const defCLXCompEndingTitle1 As String = "endingTitle1"
    Public Const defCLXCompEndingTitle2 As String = "endingTitle2"
    Public Const defCLXCompUnderlayTitle As String = "underlayTitle"
    Public Const defCLXCompBreakTitle As String = "breakTitle"
    Public Const defCLXCompUnderlayVolume As String = "undervol"

    Public Const defCLXCompOwnRadio As String = "ownRadio"
    Public Const defCLXCompCode As String = "compCode"      ' 1=headline,

    Public Const defCLXCompAges As String = "ages"

    Public Const defCLXCommunityMediaServiceType As String = "communityMediaServiceType"
    Public Const defCLXMttv As String = "mttv"
    Public Const defCLXPublicService As String = "publicService"
    Public Const defClxProgramType As String = "programType"
    Public Const defClxOwnProduction As String = "ownProduction"

    Public Const defCLXCompReferenceLength As String = "refLength"


    ' voice groups
    Public Const defTblVoiceGroups As String = "strVoiceGroup"
    Public Const defVoiceGroupsID As String = "ID"
    Public Const defVoiceGroupsTitle As String = "title"
    Public Const defVoiceGroupsOrder As String = "gOrder"
    Public Const defVoiceGroupsOwnRadio As String = "ownRadio"

    Public Const defVoiceGroupsMinQuota As String = "gMinQuota"         'added 20111128
    Public Const defVoiceGroupsMaxQuota As String = "gMaxQuota"         'added 20111128
    Public Const defVoiceGroupsNotifyIsOn As String = "gNotifyIsOn"
    Public Const defVoiceGroupsNotifyRecipientUser As String = "gNotifyRecipient"



    ' added 20111025
    Public Const defVoiceGroupsSource As String = "gSource"     ' receditor, news
    Public Const defVoiceGroupsGroupInSource As String = "gGroupInSource"   '

    ' author table
    Public Const defSongAuthWebID As String = "webID"
    Public Const defSongAuthElse01 As String = "else01"
    Public Const defSongAuthElse02 As String = "else02"
    Public Const defSongAuthElse03 As String = "else03"
    Public Const defSongAuthElse04 As String = "else04"

    Public Const defSongAuthComment As String = "comment"               '!!! NEW


    ' media table
    Public Const defSongMediaTableStockID As String = "stockID"
    Public Const defSongMediaTableType As String = "mediaType"
    Public Const defSongMediaPerformer1 As String = "performer1ID"
    Public Const defSongMediaPerformer2 As String = "performer2ID"
    Public Const defSongMediaYear As String = "pYear"
    Public Const defSongMediaPublisher As String = "publisher"
    Public Const defSongMediaWebID As String = "webID"
    Public Const defSongMediaElse01 As String = "else01"
    Public Const defSongMediaElse02 As String = "else02"
    Public Const defSongMediaElse03 As String = "else03"
    Public Const defSongMediaElse04 As String = "else04"
    Public Const defSongMediaComment As String = "comment"

    '' publisher table
    Public Const defSongPublWebID As String = "webID"
    Public Const defSongPublElse01 As String = "else01"
    Public Const defSongPublElse02 As String = "else02"
    Public Const defSongPublElse03 As String = "else03"
    Public Const defSongPublElse04 As String = "else04"
    Public Const defSongPublComment As String = "comment"


    ' performer table
    'Public Const defSongPerfTable As String = "t42Performer"
    'Public Const defMetaDataForeignKeyTable_id As String = "ID"
    'Public Const defSongPerformer As String = "Name"
    Public Const defSongPerfSelected As String = "selected"
    Public Const defSongPerfOntheAir As String = "ontheair"
    Public Const defSongPerfOntheAirTime As String = "onairtime"
    Public Const defSongPerfWebID As String = "webID"
    Public Const defSongPerfElse01 As String = "else01"
    Public Const defSongPerfElse02 As String = "else02"
    Public Const defSongPerfElse03 As String = "else03"
    Public Const defSongPerfElse04 As String = "else04"
    Public Const defSongPerfComment As String = "comment"                   '!!! NEW
    Public Const defSongPerfGroup As String = "groupID"   ' not used from 20110127, groups are stored in defTblMetaDataPerformerGroup defSongPerfGroupCommand


    ' preformer group   ' added 20110125
    'Public Const defSongPerfGroupTable As String = "t42PerformerGroup"
    'Public Const defSongPerfGroupTableID As String = "ID"
    'Public Const defSongPerfGroupName As String = "Name"
    Public Const defSongPerfGroupCommand As String = "performers"
    Public Const defSongPerfGroupElse01 As String = "else01"
    Public Const defSongPerfGroupElse02 As String = "else02"
    Public Const defSongPerfGroupElse03 As String = "else03"
    Public Const defSongPerfGroupElse04 As String = "else04"
    Public Const defSongPerfGroupComment As String = "comment"




End Module

Module modComDef_DB_Structure

    '**********************************************************************************************************
    '**********************************************************************************************************
    '*** licence info
    '**********************************************************************************************************
    '**********************************************************************************************************

    Public Const defLicenceInfoDatabase As String = "strLicenceInfo"
    Public Const defLicenceInfoCustomerNR As String = "customerNR"
    Public Const defLicenceInfoCreated As String = "t_created"
    Public Const defLicenceInfoComputerName As String = "t_computer"

    Public defStructureDatabase As String

    ' structures
    ' radio
    Public Const defTblRadios As String = "strRadios"
    Public Const defRadioPrmID As String = "ID"
    Public Const defRadioID As String = "radioID"
    Public Const defRadioTitle As String = "title"
    Public Const defRadioShTitle As String = "shTitle"

    Public Const defRadioPlayerHost As String = "playerHost"
    Public Const defRadioPlayerPort As String = "playerPort"
    Public Const defRadioComment As String = "comment"

    ' users table
    Public Const defUserTable As String = "strUsers"
    Public Const defUserTableID As String = "ID"
    Public Const defUserName As String = "uName"
    Public Const defUserLogin As String = "uLogin"
    Public Const defUserPassword As String = "userpwd" '"password"
    Public Const defUserCreated As String = "created"
    Public Const defUserCurrent As String = "isCurrent"
    Public Const defUserComment As String = "comment"

    ' new fields 20111213
    Public Const defUserUpdated As String = "updated"
    Public Const defUserCreaUser As String = "creaUser"
    Public Const defUserUpdUser As String = "updser"

    Public Const defUserAccountExpires As String = "uExpires"
    Public Const defUserAccountExpirationDate As String = "uExpirationDate"


    Public Const defUserFirstName As String = "uFirstName"
    Public Const defUserMiddleName As String = "uMiddleName"
    Public Const defUserLastName As String = "uLastName"
    Public Const defUserJobClassification As String = "uJobClassification"
    Public Const defUserPrincipal As String = "uPrincipal"
    Public Const defUserEmail As String = "uEmail"
    Public Const defUserPhone As String = "uPhone"
    Public Const defUserPhoneInternalExt As String = "uPhoneIntExt"
    Public Const defUserMobilePhone As String = "uMobilePhone"
    Public Const defUserCompanyMobilePhone As String = "uCompanyMobilePhone"
    Public Const defUserStation As String = "uStation"
    Public Const defUserOrganizationSection As String = "uOrgSection"
    Public Const defUserOrganizationBuilding As String = "uOrgBuilding"
    Public Const defUserOrganizationFloor As String = "uOrgFloor"
    Public Const defUserOrganizationDoor As String = "uOrgDoor"
    Public Const defUserUserGroupCommand As String = "uUserGroupCommand"

    ' new tables 20111213 (fields from meta data foreign keys
    Public Const defTblUserJobClassifications As String = "strUserJobClassifications"
    Public Const defTblUserOrganizationSections As String = "strUserOrganizationSections"
    Public Const defTblUserOrganizationBuildings As String = "strUserOrganizationBuildings"

    Public Const defUserForeignID As String = "foreignID" ' added 20130613
    Public Const defUserNewsID As String = "newsID" ' added 20130613
    Public Const defUserPictureExtension As String = "pictureExtension" ' added 20130613
    Public Const defUserDeleted As String = "t_deleted" ' added 20130613

    ' firstname Keresztnév
    ' middlename
    ' lastname Vezetéknév
    ' jobtitle
    ' email
    ' phone
    ' internalExtension
    ' mobile
    ' companyMobile
    ' station
    ' organization section
    ' building (epulet)
    ' floor (emelet)
    ' door (ajtó)

    ' usergroup
    ' principal (felettes)

    '
    Public Const defTblUserGroups As String = "strUserGroups"
    Public Const defUserGroupID As String = "ID"
    Public Const defUserGroupTitle As String = "title"
    Public Const defUserGroupIsReadOnly As String = "isReadOnly"
    Public Const defUserGroupCreated As String = "created"
    Public Const defUserGroupCreaUser As String = "creaUser"
    Public Const defUserGroupUpdated As String = "updated"
    Public Const defUserGroupUpdUser As String = "updUser"
    Public Const defUserGroupAuthMode As String = "authMode"

    '
    Public Const defTblPermissions As String = "strPermissions"
    Public Const defPermissionID As String = "ID"
    Public Const defPermissionSource As String = "pSource"  ' group or user
    Public Const defPermissionSourceID As String = "pSourceID"  ' group or user ID



    ' new table 20120128 administrate current users
    Public Const defTblCurrentLogins As String = "strCurrentLogins"
    Public Const defCurrentLoginsTableID As String = "ID"
    Public Const defCurrentLoginUserID As String = "cLoginID"
    Public Const defCurrentLoginAppID As String = "cAppID"
    Public Const defCurrentLoginComputer As String = "cComputer"

    Public Const defCurrentLoginIP As String = "cIP"
    Public Const defCurrentLoginPort As String = "cPort"
    Public Const defCurrentLoginEnvUserName As String = "cEnvUserName"
    Public Const defCurrentLoginEnvDomain As String = "cEnvDomain"
    Public Const defCurrentLoginEnvElse1 As String = "cEnvElse1"
    Public Const defCurrentLoginEnvElse2 As String = "cEnvElse2"

    Public Const defCurrentLoginTime As String = "cLoginTime"
    Public Const defCurrentLoginLastActionTime As String = "cLastAction"
    Public Const defCurrentLoginLastActionDescription As String = "cLastDescription"

    Public Const defCurrentLoginStatus As String = "cStatus"
    Public Const defCurrentLoginAdminAction As String = "cAdminAction"



    Public defSelectorDatabase As String
    Public defSelectorDatabaseLocalSelection As String

    '**********************************************************
    '*** selector
    '**********************************************************
    Public Const defSelectorStructureTable As String = "strSelStructures"
    Public Const defSelectorStructureID As String = "ID"
    Public Const defSelectorStructureName As String = "strName"
    Public Const defSelectorStructureTableName As String = "strTable"
    Public Const defSelectorStructureCreaUser As String = "cEditor"
    Public Const defSelectorStructureUpdUser As String = "uEditor"
    Public Const defSelectorStructureCreated As String = "created"
    Public Const defSelectorStructureUpdated As String = "updated"

    ' jingles palette
    Public Const defTblJinglePalette As String = "strJinglePalette"
    Public Const defJinglePaletteOwnRadio As String = "jingleOwnRadio"
    Public Const defJinglePalette As String = "jinglePalette"
    Public Const defJinglePaletteBankTitle As String = "jinglePaletteBank"
    Public Const defJinglePaletteOrder As String = "jinglePaletteOrder"
    Public Const defJinglePaletteFlag As String = "jingleFlag"
    Public Const defJinglePaletteSoundID As String = "jingleID"
    Public Const defJinglePaletteTitle As String = "jingleTitle"
    Public Const defJinglePalettePath As String = "jinglePath"
    Public Const defJinglePaletteMSLength As String = "jingleMSLength"
    Public Const defJinglePaletteVolume As String = "jingleVolume"

    'table structure for the selector details table. The name of these table come from field [d42Structure].[dbo].[strSelStructures].[strTable]
    Public Const defSelectorStructureDetailsSelHour As String = "selHour"
    Public Const defSelectorStructureDetailsMCategory As String = "m_category"
    Public Const defSelectorStructureDetailsMStyle As String = "m_style"
    Public Const defSelectorStructureDetailsMTempo As String = "m_tempo"
    Public Const defSelectorStructureDetailsMLanguage As String = "m_language"
    Public Const defSelectorStructureDetailsMBpm As String = "m_bpm"
    Public Const defSelectorStructureDetailsMFit As String = "m_fit"
    Public Const defSelectorStructureDetailsMJingleOrder As String = "m_jingleOrder"
    Public Const defSelectorStructureDetailsMJingleGroup As String = "m_jingleGroup"
    Public Const defSelectorStructureDetailsMPlusFrom As String = "m_plusFrom"

    ' CLX import codes
    Public Const defTblCLXImportCodes As String = "strCLXImportCodes"
    Public Const defCLXImportCodeID As String = "ID"
    Public Const defCLXImportCode As String = "importCode"
    Public Const defCLXImportCodeRepeat As String = "importCodeRepeat"


    '**********************************************************************************
    '**********************************************************************************
    '*** import custom files by pattern
    '**********************************************************************************
    '**********************************************************************************
    Public Const defTblImportCustomFiles As String = "strImportCustomFiles"
    Public Const defImportCustomFileID As String = "ID"
    Public Const defImportCustomFileInput As String = "inputFile"
    Public Const defImportCustomFileOutputType As String = "outputType"
    Public Const defImportCustomFileOutput As String = "outputFile"
    Public Const defImportCustomFileDayFilter As String = "dayFilter"
    Public Const defImportCustomFileFrequency As String = "frequency"
    Public Const defImportCustomFileDeleteOriginal As String = "deleteOriginal"
    Public Const defImportCustomFileIsEnabled As String = "isEnabled"


    ' added 20130614
    Public Const defTblShows As String = "strShow"
    Public Const defCLXShowID As String = "ID"
    Public Const defCLXShowForeignID As String = "foreignID"
    Public Const defCLXShowTitle As String = "title"
    Public Const defCLXShow_ownRadio As String = "ownRadio"

    Public Const defCLXShowCreated As String = "created"
    Public Const defCLXShowUpdated As String = "updated"
    Public Const defCLXShowCreaEditor As String = "creaEditor"
    Public Const defCLXShowUpdEditor As String = "updEditor"
    Public Const defCLXShowPresenterEditor As String = "presenter"
    Public Const defCLXShowNewsID As String = "newsID"
    Public Const defCLXShowCustomerID As String = "customerID"
    Public Const defCLXShowPictureExtension As String = "pictureExtension"
    Public Const defCLXShowInRecommendation As String = "inRecommendation"
    Public Const defCLXShowhouseID As String = "houseID"
    Public Const defCLXShowDeleted As String = "t_deleted"

    ' added 20130615
    Public Const defTblSchedules As String = "tblSchedules"
    Public Const defSchedulesID As String = "ID"
    Public Const defSchedulesForeignID As String = "foreignID"
    Public Const defSchedulesRadioID As String = "radioID"
    Public Const defSchedulesTitle As String = "title"
    Public Const defSchedulesCreated As String = "created"
    Public Const defSchedulesUpdated As String = "updated"
    Public Const defSchedulesCreaEditor As String = "creaEditor"
    Public Const defSchedulesUpdEditor As String = "updEditor"

    Public Const defSchedulesStartTime As String = "startTime"
    Public Const defSchedulesEndTime As String = "endTime"

    Public Const defSchedulesPresenter As String = "presenter"
    Public Const defSchedulesShowID As String = "showID"
    Public Const defSchedulesCustomerID As String = "customerID"
    Public Const defSchedulesItvPersonID As String = "itvPerson"
    Public Const defSchedulesPictureExtension As String = "pictureExtension"
    Public Const defSchedulesInRecommendation As String = "inRecommendation"
    Public Const defSchedulesAsTopStory As String = "isTopStory"
    Public Const defSchedulesSummary As String = "summaryText"
    Public Const defSchedulesPlaylistGroupingID As String = "playlistGroupingID"
    Public Const defSchedulesDeleted As String = "t_deleted"
    Public Const defSchedulesHouseID As String = "HouseID"
    Public Const defSchedulesEditors As String = "Editors"

End Module

Module modComDef_DB_Commercials
    Public defCommercialDatabase As String
    Public defAdMainDatabase As String

    '**********************************************************************************
    '**********************************************************************************
    '*** COMMERCIALS
    '**********************************************************************************
    '**********************************************************************************

    Public Const defTblCommercial_old = "42AdOrders"
    Public Const defTblCommercial = "t42AdOrders"
    Public Const defCommercialID As String = "ID"


    Public Const defCommercialAdCustomersTable As String = "t42Customers"
    Public Const defCommercialAdCustomersTableID As String = "ID"
    Public Const defCommercialAdCustomer As String = "Title"
    Public Const defCommercialAdDetailDeleted = "t_deleted" ' added 20130613

    ' talents table
    Public Const defTblAdTalents As String = "t42AdTalents"
    Public Const defAdTalentID As String = "ID"
    Public Const defAdTalent As String = "Title"

End Module

Module modComDef_DB_News
    Public defNewsMainDatabase As String

    Public Const defNewsID As String = "ID"
    Public Const defNewsUserIDNR As String = "userIDNR"
    Public Const defNewsUserID As String = "userID"
    Public Const defNewsGroupID As String = "newsGroupID"
    Public Const defNewsTitle As String = "title"
    Public Const defNewsInList As String = "inList"
    Public Const defNewsOnTV As String = "onTV"
    Public Const defNewsIsPlanned As String = "isPlanned"
    Public Const defNewsValidFrom As String = "validFrom"
    Public Const defNewsValidTo As String = "validTo"
    Public Const defNewsCreated As String = "created"
    Public Const defNewsUpdated As String = "updated"
    Public Const defNewsCreaUser As String = "creaEditor"
    Public Const defNewsUpdUser As String = "updEditor"
    Public Const defNewsCategory As String = "newsCatID"
    Public Const defNewsSubCategory As String = "newsSubCatID"
    Public Const defNewsKey As String = "newsKey"
    Public Const defNewsRadioID As String = "radioID"


    ' news dispo
    Public Const defTblNewsDispo_old As String = "42NewsDispo"
    Public Const defTblNewsDispo As String = "t42NewsDispo"
    Public Const defNewsDispoID As String = "ID"
    Public Const defNewsDispoDay As String = "DispoDay"
    Public Const defNewsDispoRadio As String = "Radio"
    Public Const defNewsDispoBlockID As String = "BlockID"     ' is uniqID
    Public Const defNewsDispoBlockTime As String = "BlockTime"  ' new column
    Public Const defNewsDispoBlockTitle As String = "BlockTitle"  ' new column
    Public Const defNewsDispoTitle As String = "n_Title"
    Public Const defNewsDispoNewsID As String = "n_newsID"
    Public Const defNewsDispoCategory As String = "n_Category"
    Public Const defNewsDispoSoundID As String = "n_SoundID"
    Public Const defNewsDispoHeadlineSoundID As String = "n_HeadlineSoundID"
    Public Const defNewsDispoReaderID As String = "n_SoundReader"
    Public Const defNewsDispoCommand As String = "n_Command"
    Public Const defNewsDispoOrder As String = "n_Order"

    ' news dispo archive
    Public Const defTblNewsDispo_Archive_old As String = "42NewsDispoArchive"
    Public Const defTblNewsDispo_Archive As String = "t42NewsDispoArchive"
    Public Const defNewsDispoID_Archive As String = "ID"
    Public Const defNewsDispoDay_Archive As String = "DispoDay"
    Public Const defNewsDispoRadio_Archive As String = "Radio"
    Public Const defNewsDispoBlockID_Archive As String = "BlockID"     ' is uniqID
    Public Const defNewsDispoBlockTime_Archive As String = "BlockTime"  ' new column
    Public Const defNewsDispoBlockTitle_Archive As String = "BlockTitle"  ' new column
    Public Const defNewsDispoTitle_Archive As String = "n_Title"
    Public Const defNewsDispoNewsID_Archive As String = "n_newsID"
    Public Const defNewsDispoCategory_Archive As String = "n_Category"
    Public Const defNewsDispoSoundID_Archive As String = "n_SoundID"
    Public Const defNewsDispoHeadlineSoundID_Archive As String = "n_HeadlineSoundID"
    Public Const defNewsDispoReaderID_Archive As String = "n_SoundReader"
    Public Const defNewsDispoCommand_Archive As String = "n_Command"
    Public Const defNewsDispoOrder_Archive As String = "n_Order"


    ' news options
    Public Const defTblNewsOptions_old As String = "42NewsOptions"
    Public Const defTblNewsOptions As String = "t42NewsOptions"
    Public Const defNewsOptionsID As String = "ID"
    Public Const defNewsOptionsTitle As String = "Title"
    Public Const defNewsOptionsCLXGroupID As String = "CLXGroupID"
    Public Const defNewsOptionsCLXGroupTitle As String = "CLXGroupTitle"
    Public Const defNewsOptionsVoiceGroupID As String = "VoiceGroupID"
    Public Const defNewsOptionsVoiceGroupTitle As String = "VoiceGroupTitle"
    Public Const defNewsOptionsIntVoiceGroupID As String = "IntVoiceGroupID"
    Public Const defNewsOptionsIntVoiceGroupTitle As String = "IntVoiceGroupTitle"
    Public Const defNewsOptionsRadioID As String = "RadioID"


    Public Const defNewsOptionsPrefix As String = "Prefix"
    Public Const defNewsOptionsCurrent As String = "IsCurrent"

    ' news categories
    Public Const defTblNewsCategories_old As String = "42NewsCategories"
    Public Const defTblNewsCategories As String = "t42NewsCategories"
    Public Const defNewsCategoryID As String = "ID"
    Public Const defNewsCategoryTitle As String = "Category"
    Public Const defNewsCategoryNewsGroupID As String = "newsGroupID"
    Public Const defNewsCategoryCreated As String = "created"
    Public Const defNewsCategoryUpdated As String = "updated"
    Public Const defNewsCategoryCreaUser As String = "creaUser"
    Public Const defNewsCategoryUpdUser As String = "updUser"
    Public Const defNewsCategoryColor As String = "color"
    Public Const defNewsCategoryColorID As String = "color"

    ' news sub categories
    Public Const defTblNewsSubCategories_old As String = "42NewsSubCategories"
    Public Const defTblNewsSubCategories As String = "t42NewsSubCategories"
    Public Const defNewsSubCategoryID As String = "ID"
    Public Const defNewsSubCategoryTitle As String = "SubCategory"
    Public Const defNewsSubCategoryCreated As String = "created"
    Public Const defNewsSubCategoryUpdated As String = "updated"
    Public Const defNewsSubCategoryCreaUser As String = "creaUser"
    Public Const defNewsSubCategoryUpdUser As String = "updUser"
    Public Const defNewsSubCategoryColor As String = "color"
    Public Const defNewsSubCategoryMainCategoryID As String = "mainCatID"


    ' news options readers
    Public Const defTblNewsOptionsReaders_old As String = "42Readers"
    Public Const defTblNewsOptionsReaders As String = "t42Readers"
    Public Const defNewsOptionsReaderPrmID As String = "ID"
    Public Const defNewsOptionsReaderID As String = "UserID"

    ' news options else
    Public Const defTblNewsOptionsElse_old As String = "42NewsOptionsElse"
    Public Const defTblNewsOptionsElse As String = "t42NewsOptionsElse"
    Public Const defNewsOptionsElseID As String = "ID"
    Public Const defNewsOptionsElseTitle As String = "opt_title"
    Public Const defNewsOptionsElseValue As String = "opt_value"

    ' news itv persons
    Public Const defTblNewsItvPerson_old As String = "42NewsItvPersons"
    Public Const defTblNewsItvPerson As String = "t42NewsItvPersons"
    Public Const defNewsItvPersonID As String = "ID"
    Public Const defNewsItvPerson As String = "Title"
    Public Const defNewsItvPersonInfo As String = "Info"
    Public Const defNewsItvPersonCreated As String = "created"
    Public Const defNewsItvPersonUpdated As String = "updated"
    Public Const defNewsItvPersonCreaUser As String = "creaUser"
    Public Const defNewsItvPersonUpdUser As String = "updUser"


    Public Const defItvPersonPictureExtension As String = "pictureExtension" ' added 20130613
    Public Const defItvPersonCustomerName As String = "customerName" ' added 20130613
    Public Const defItvPersonDeleted As String = "t_deleted" ' added 20130613


    ' news source
    Public Const defTblNewsSource_old As String = "42NewsSources"
    Public Const defTblNewsSource As String = "t42NewsSources"
    Public Const defNewsSourceID As String = "ID"
    Public Const defNewsSourceName As String = "Title"
    Public Const defNewsSourceInfo As String = "Info"
    Public Const defNewsSourceCreated As String = "created"
    Public Const defNewsSourceUpdated As String = "updated"
    Public Const defNewsSourceCreaUser As String = "creaUser"
    Public Const defNewsSourceUpdUser As String = "updUser"


    ' news keys
    Public Const defTblNewsKeys As String = "NewsKeys"
    Public Const defNewsKeyID As String = "ID"
    Public Const defNewsKeyTitle As String = "Title"
    Public Const defNewsKeyCreated As String = "created"
    Public Const defNewsKeyUpdated As String = "updated"
    Public Const defNewsKeyCreaEditor As String = "creaEditor"
    Public Const defNewsKeyUpdEditor As String = "updEditor"

    Public Const defTblNewsKeysInUse As String = "NewsKeysInUse"
    Public Const defNewsKeyInUseID As String = "ID"
    Public Const defNewsKeyInUseNewsID As String = "NewsID"
    Public Const defNewsKeyInUseKeyID As String = "KeyID"

End Module

Module modComDefinitions_News
    ' new fields
    ' news main table
    Public Const defTblNewsOld As String = "t42NewsFeeds"
    Public Const defTblNews As String = "t42News"
    Public Const defNewsMigrationID As String = "migrationID"   'ID from old table
    Public Const defNewsInDispo As String = "inDispo"

    'news items
    Public Const defTblNewsItems As String = "t42NewsItems"
    Public Const defNewsItemID As String = "ID"
    Public Const defNewsItemNewsID As String = "newsID"     ' ID in news table
    Public Const defNewsItemSourceType As String = "sourceType"     ' type: text, voice, gallery, video
    Public Const defNewsItemSourceID As String = "sourceID"           ' foreign key ID in source table
    Public Const defNewsItemOrder As String = "itemOrder"   ' order in news table

    ' news texts
    '.rtfTextOther(2).text = hatter, .rtfTextOther(3).text = forras, .rtfTextOther(4).text = bovebben,
    Public Const defTblNewsTexts As String = "t42NewsTexts"
    Public Const defNewsTextID As String = "ID"
    Public Const defNewsTextType As String = "textType"  ' 1=lead 2=headline, 3=text, 4=hatter, 5=source, 6=more
    Public Const defNewsText As String = "newsText"

    ' news voices
    Public Const defTblNewsVoices As String = "t42NewsVoices"
    Public Const defNewsVoiceID As String = "ID"
    Public Const defNewsVoiceDatabaseID As String = "voiceID"   ' ID in d42Database t42Voices
    Public Const defNewsVoiceTextID As String = "textID"        ' ID in items or texts?
    Public Const defNewsVoiceUserID As String = "userID"      ' reader ID

    ' news soundbytes
    Public Const defTblNewsSoundbytes As String = "t42NewsSoundbytes"
    Public Const defNewsSoundByteID As String = "ID"
    Public Const defNewsSoundByteDescription As String = "description"
    Public Const defNewsSoundByteDatabaseID As String = "voiceID"   ' ID in d42Database t42Voices

    ' news contributors
    Public Const defTblNewsContributors As String = "t42NewsContributors"
    Public Const defNewsContributorID As String = "ID"
    Public Const defNewsContributorName As String = "title"
    Public Const defNewsContributorDescription As String = "description"

    ' news contributors in use
    Public Const defTblNewsContributorUse As String = "t42NewsContributorUse"
    Public Const defNewsContributorUseID As String = "ID"
    Public Const defNewsContributionType As String = "contributionType"
    Public Const defNewsContributionSourceID As String = "sourceID"

    ' news source in use
    Public Const defTblNewsSourceUse As String = "t42NewsSourceUse"
    Public Const defNewsSourceUseID As String = "ID"
    Public Const defNewsSourceType As String = "sourceType"
    Public Const defNewsSourceSourceID As String = "sourceID"

    ' news internet use
    Public Const defTblNewsInternetUse As String = "t42NewsInternetUse"
    Public Const defNewsInternetUseID As String = "ID"
    Public Const defNewsInternetUseRadio As String = "radioID"
    Public Const defNewsInternetUseMode As String = "useMode"   ' 1 = interval, 2 = dispo
    Public Const defNewsInternetUseNewsID As String = "newsID"

    ' new internet relation use
    Public Const defTblNewsRelationUse As String = "t42NewsRelationUse"
    Public Const defNewsRelationUseID As String = "ID"
    Public Const defNewsRelationNewsID As String = "newsID"
    Public Const defNewsRelationRelatedNewsID As String = "relatedNewsID"

    ' social media
    Public Const defTblNewsSocialMedia As String = "t42NewsSocialMedia"
    Public Const defNewsSocialMediaID As String = "ID"
    Public Const defNewsSocialMediaName As String = "title"
    Public Const defNewsSocialMediaDescription As String = "description"
    Public Const defNewsSocialMediaLngFree1 As String = "lngFree1"
    Public Const defNewsSocialMediaLngFree2 As String = "lngFree2"
    Public Const defNewsSocialMediaLngFree3 As String = "lngFree3"
    Public Const defNewsSocialMediaStrFree1 As String = "strFree1"
    Public Const defNewsSocialMediaStrFree2 As String = "strFree2"
    Public Const defNewsSocialMediaStrFree3 As String = "strFree3"

    Public Const defTblNewsSocialMediaUse As String = "t42NewsSocialMediaUse"
    Public Const defNewsSocialMediaUseID As String = "ID"
    Public Const defNewsSocialMediaType As String = "socialMediaID"
    Public Const defNewsSocialMediaSourceType As String = "sourceType" ' lead, headline, text, soundbyte
    Public Const defNewsSocialMediaSourceID As String = "sourceID"

    ' news video
    Public Const defTblNewsVideo As String = "t42NewsVideo"
    Public Const defNewsVideoID As String = "ID"
    Public Const defNewsVideoDescription As String = "description"
    Public Const defNewsVideoUrl As String = "videoUrl"

    Public Const defNewsVideoTitle As String = "videoTitle"
    Public Const defNewsVideoExtension As String = "videoExtension"
    Public Const defNewsVideoSharingSite As String = "videoSharingSite"
    Public Const defNewsVideoSiteChannel As String = "videoSiteChannel"
    Public Const defNewsVideoSiteCategory As String = "videoSiteCategory"
    Public Const defNewsVideoSiteTags As String = "videoSiteTags"


    ' news picture
    Public Const defTblNewsPictures As String = "t42NewsPictures"
    Public Const defNewsPictureID As String = "ID"
    Public Const defNewsPictureDescription = "description"
    Public Const defNewsPictureExtension As String = "extension"

    ' news in blocks
    Public Const defTblNewsInBlocks As String = "t42NewsInBlocks"
    Public Const defTblNewsInBlocksArchive As String = "t42NewsInBlocksArchive"

    Public Const defNewsInBlockTableID As String = "ID"
    Public Const defNewsInBlockDay As String = "blockDay"
    Public Const defNewsInBlockRadio As String = "blockRadio"
    Public Const defNewsInBlockTime As String = "blockTime"
    Public Const defNewsInBlockClxUniqID As String = "clxUniqID"
    Public Const defNewsInBlockClxHeadlineUniqID As String = "clxHeadlineUniqID" ' added 20130511

    Public Const defNewsInBlockNewsID As String = "newsID"
    Public Const defNewsInBlockNewsTitle As String = "newsTitle"
    Public Const defNewsInBlockNewsCategory As String = "newsCategory"
    Public Const defNewsInBlockReaderUserID As String = "readerUserID"
    Public Const defNewsInBlockHeadlineEnabled As String = "headlineEnabled"
    Public Const defNewsInBlockItemsEnabled As String = "itemsEnabled"
    Public Const defNewsInBlockOrder As String = "newsOrder"

    ' news in block items
    Public Const defTblNewsInBlocksItems As String = "t42NewsInBlockItems"
    Public Const defTblNewsInBlocksItemsArchive As String = "t42NewsInBlockItemsArchive"

    Public Const defNewsInBlockItemID As String = "ID"
    Public Const defNewsInBlockID As String = "newsInBlockID"
    Public Const defNewsInBlockUniqID As String = "newsInBlockUniqID"
    Public Const defNewsInBlockItemType As String = "itemType"
    Public Const defNewsInBlockItemSourceID As String = "itemSourceID"
    Public Const defNewsInBlockItemTitle As String = "itemTitle"
    Public Const defNewsInBlockItemVoiceID As String = "itemVoiceID"
    Public Const defNewsInBlockItemOrder As String = "itemOrder"
    Public Const defNewsInBlockItemGUID As String = "itemGUID"

End Module

Module modComDef_DB_AirLog
    Public defAirLogDatabase As String

    ' rest selection field are then same !!!
    Public Const defSelTblID = "ID"
    Public Const defSelID = "selID"
    Public Const defSelTime = "selTime"
End Module

Module modComDef_DB_Playlist
    Public defPlaylistDatabase As String
End Module

Module modComDef_Log
    Public appLogEventGlobal_self As Boolean
    Public appLogEventGlobal As String

    Public clickLogEventGlobal As String ' yet used in Player
End Module