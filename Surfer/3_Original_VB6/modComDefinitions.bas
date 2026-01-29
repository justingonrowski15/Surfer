Attribute VB_Name = "modComDefinitions"
Option Explicit: DefObj A-Z

Public defCheckHKey As Boolean
Public defComputerName As String
Public defComputerNameNormal_LowCase As String ' thisComputerName_Normal_LowCase

Public thisHostNameOrIP As String

Public defLanguage As Integer
Public defSelectedLanguageCode As String ' added 20120901

' prevent updating if alredy updates
Public isUpdating As Boolean

Public defApplicationPath As String
Public defCommonPath As String
Public commonPathFailed As Boolean

Public AdSoundAddNew As Boolean ' commercials

Public defButton_DisableAeroplane As Integer ' added 20150215
Public defButton_DisableFlowChange As Integer

Public defLocalDumpPath As String

Public defApplicationName As String
Public defApplicationID As Integer
Public defApplicationShortName As Integer

Public defAppBuild As String

Public defEnableLocalPlay As Integer

Public defLocalPlayPath As String
Public defIsInLocalPathMode As Boolean

Public localPathModeTime As Long
Public serverPathModeTime As Long

Public defCommonRemotePath As String

Public defVolumeCoeff_50_100 As Integer

Public adminUser As Boolean
Public adminPasswordUsed As Boolean

Public defAutoLogin As String
Public defIsAutoStarted As Boolean ' survserver


Public currentUserID As Long
Public currentUser As String
Public currentLogin As String
Public currentVoiceGroupID As Long ' added 20101222 for friss

Public currentLoginSessionID As Long  ' added 20120128 for administraing current logins
Public currentLoginServerPort As String

Public currentUserRadioOwner As Long

Public defAutoBackupOnExit As Integer
Public defEnabledSyncHost As String

Public defEncoderSampleRate As Long
Public defEncoderBitrate As Integer
Public defEncoderMode As Integer
Public defEncoderType As String


Public defLogo As String


Public defListenPortLog As Integer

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

'***********************************************************************************
'** OPTIONS
'***********************************************************************************
Public defSndCrd1 As Integer
Public defSndCrd2 As Integer
Public defSndCrd3 As Integer
Public defSndCrdPFL As Integer
Public defMainVolume As Integer
Public defSetTracksVolumeTo0dB As Integer   ' added 201104 for digital 0db output

Public defEnhanceAds As Integer ' added 20110901 for plaza
Public defEnhanceAdsVolume As Integer '0-100=max
Public defEnhanceOtherVolume As Integer '0-100=max

Public defSndCrdJingles As Integer

Public defCheckExisting As Integer
Public defScrollable As Integer
'Public defShowError As Integer

Public defEnablePFL As Integer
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
Public defNextCLXInTime As Integer
Public Const defCLXOutTime = 200            ' will help clear clx track at the end of track
Public CLXOutTimeSec As Double
Public defDuckTime As Long

Public defSignalCollision As Integer


'Public CLXInTime As Double
'Public NextCLXInTime As Double

'*************************************************************************
'*************************************************************************
Public defArchVoiceGroup As Long
'*************************************************************************
'*************************************************************************


'*************************************************************************
'*************************************************************************
'** database
'*************************************************************************
'*************************************************************************
Public defPlayerDatabase As String
Public defStructureDatabase As String

Public defSongDatabase As String
Public defCommercialDatabase As String

Public defAdMainDatabase As String

Public defNewsMainDatabase As String

Public defPlaylistDatabase As String
Public defAirLogDatabase As String

Public defSongDatabaseLocalSelection As String
Public defSelectorLogPath As String

Public defSelectorDatabase As String
Public defSelectorDatabaseLocalSelection As String

'Public defNewMediaDatabase As String


' selected CLX group
Public defSelectedAdCLXGroup As Long
Public defDisableRefreshAds As Integer

' news from 2013.05.01
Public isNewsStructureNew As Boolean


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





'*************************
'** sound database
'*************************

' signal stuffs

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


'**********************************************************************************
'**********************************************************************************
'*** COMMERCIALS
'**********************************************************************************
'**********************************************************************************

Public Const defTblCommercial_old = "42AdOrders"
Public Const defTblCommercial = "t42AdOrders"
Public Const defCommercialID As String = "ID"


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


    Public Const defUserForeignID As String = "foreignID" ' added 20130613
    Public Const defUserNewsID As String = "newsID" ' added 20130613
    Public Const defUserPictureExtension As String = "pictureExtension" ' added 20130613
    Public Const defUserDeleted As String = "t_deleted" ' added 20130613



' new tables 20111213 (fields from meta data foreign keys
Public Const defTblUserJobClassifications As String = "strUserJobClassifications"
Public Const defTblUserOrganizationSections As String = "strUserOrganizationSections"
Public Const defTblUserOrganizationBuildings As String = "strUserOrganizationBuildings"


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
Public Const defUserGroupAuthMode As String = "AuthMode"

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



' jingles palette
'Public Const defTblJingleCompositions As String = "strJingleComp"
'Public Const defJingleCompPalette As String = "jinglePalette"
'Public Const defJingleCompPaletteOrder As String = "jinglePaletteOrder"
'Public Const defJingleCompFlag As String = "jingleFlag"
'Public Const defJingleCompTitle As String = "jingleTitle"
'Public Const defJingleCompPath As String = "jinglePath"
'Public Const defJingleCompMSLength As String = "jingleMSLength"
'Public Const defJingleCompVolume As String = "jingleVolume"
'Public Const defJingleCompSoundID As String = "jingleID"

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




' external voice
Public Const defExtTblVoice As String = "tblVTX"
Public Const defExtVoiceID As String = "ID"
Public Const defExtVoiceTitle As String = "Title"
Public Const defExtVoiceLength As String = "Length"
Public Const defExtVoiceCreated As String = "RecDate"
Public Const defExtVoiceMSLength As String = "LengthMS"
Public Const defExtVoiceVolume As String = "DefLevel"

        
Public Const defTblNewsDispo_old As String = "42NewsDispo"
Public Const defTblNewsDispo As String = "t42NewsDispo"
Public Const defNewsDispoID As String = "ID"
Public Const defNewsDispoDay As String = "DispoDay"
Public Const defNewsDispoRadio As String = "Radio"
Public Const defNewsDispoBlockID As String = "BlockID"     ' is uniqID
Public Const defNewsDispoBlockTime As String = "BlockTime"  ' new column, check on start and update it
Public Const defNewsDispoBlockTitle As String = "BlockTitle"  ' new column, check on start and update it
Public Const defNewsDispoTitle As String = "n_Title"
Public Const defNewsDispoNewsID As String = "n_newsID"
Public Const defNewsDispoCategory As String = "n_Category"
Public Const defNewsDispoSoundID As String = "n_SoundID"
Public Const defNewsDispoHeadlineSoundID As String = "n_HeadlineSoundID"
Public Const defNewsDispoReaderID As String = "n_SoundReader"
Public Const defNewsDispoCommand As String = "n_Command"
Public Const defNewsDispoOrder As String = "n_Order"


' new media

Public Const defNewMediaDefaultVoiceGroupTable = "DefaultVoiceGroup"
Public Const defNewMediaDefaultVoiceGroup As String = "vGroup"

Public Const defNewMediaDefaultNMGroupTable = "DefaultNMGroup"
Public Const defNewMediaDefaultNMGroup As String = "nmGroup"

Public Const defNewMediaGroupTable As String = "Recordgroups"
Public Const defNewMediaGroupID As String = "ID"
Public Const defNewMediaGroup As String = "recGroup"
Public Const defNewMediaGroupTmpPath As String = "TMPpath"
Public Const defNewMediaGroupFtpPath As String = "FTPpath"

Public Const defNewMediaRemoteUserTable As String = "RemoteUser"
Public Const defNewMediaRemoteUserID As String = "ID"
Public Const defNewMediaRemoteUserName As String = "rUser"
Public Const defNewMediaRemoteHostIP As String = "HostIP"

Public Const defNewMediaUrlTable As String = "songURL"
Public Const defNewMediaUrlPrmID As String = "ID"
Public Const defNewMediaUrlIS As String = "w_IS"
Public Const defNewMediaUrlID As String = "w_ID"
Public Const defNewMediaUrlDecription As String = "w_description"
Public Const defNewMediaUrlLink As String = "w_url"
Public Const defNewMediaUrlNotice As String = "w_notice"
Public Const defNewMediaUrlPicture As String = "w_picture"
Public Const defNewMediaUrlCreated As String = "w_created"
Public Const defNewMediaUrlUpdated As String = "w_updated"
Public Const defNewMediaUrlCreaUser As String = "w_creauser"
Public Const defNewMediaUrlUpdUser As String = "w_upduser"
Public Const defNewMediaUrlEnabled As String = "w_enabled"
Public Const defNewMediaUrlLyrics As String = "w_lyrics"



' FTP settings
Public Const defNewMediaFTPTable As String = "FTP"
Public Const defNewMediaFTPID As String = "ID"
Public Const defNewMediaFTPHost As String = "FTPHost"
Public Const defNewMediaFTPUserName As String = "FTPUserName"
Public Const defNewMediaFTPPassword As String = "FTPPwd"
Public Const defNewMediaFTPPath As String = "FTPPath"
Public Const defNewMediaFTPPort As String = "FTPPort"
Public Const defNewMediaFTPTimeOut As String = "FTPTimeOut"

' selector
'Public Const defTblSelPerformer = "selPerformer"
'Public Const defTblSelSong = "selSong"
'Public Const defTblAirPerformer = "selPerformer"
'Public Const defTblAirSong = "selSong"

' rest selection field are then same !!!
Public Const defSelTblID = "ID"
Public Const defSelID = "selID"
Public Const defSelTime = "selTime"

'Public Const defTblAirCommercials = "selCommertials"
'Public Const defTblAirVoices = "selVoices"
'Public Const defTblAirSignals = "selSignals"

'Public Const defSelStructure = "selStructure"
'Public Const defSelHour = "selHour"
'Public Const defSelItem = "selItem"


Public Sub Definitions_Paths()
On Error GoTo ErrorHandler

    Dim thisCommonPath As String
    Dim thisApplicationPath As String
    
    
    Dim thisVoicePathLCase As String
    Dim thisImagesPath As String
   
    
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
    
    defCommonSettingsNewMedia = thisCommonPath & "data\42SettingsNewMedia.ini"
    defCommonSettingsNewMediaTMP = thisCommonPath & "data\42SettingsNewMediaTMP.ini"
    
    defCommonSettingsPlayer = thisCommonPath & "data\42SettingsPlayer.ini"

    defStructureDatabase = thisCommonPath & "database\42Structure.mdb"
    

    defSongDatabase = thisCommonPath & "database\42Database.mdb"
    defCommercialDatabase = thisCommonPath & "database\42Database.mdb"
    
    defAdMainDatabase = thisCommonPath & "database\42Commertials.mdb"
    
    defNewsMainDatabase = thisCommonPath & "database\42News.mdb"
    
    defPlaylistDatabase = thisCommonPath & "database\42Playlist.mdb"
    defAirLogDatabase = thisCommonPath & "database\42AirLog.mdb"
    
    defSongDatabaseLocalSelection = thisApplicationPath & "selector\42Database.mdb"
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
    If Right$(defSongPath, 1) <> "\" Then defSongPath = defSongPath & "\"
    If Right$(defSignalPath, 1) <> "\" Then defSignalPath = defSignalPath & "\"
    If Right$(defCommercialPath, 1) <> "\" Then defCommercialPath = defCommercialPath & "\"
    If Right$(defVoicePath, 1) <> "\" Then defVoicePath = defVoicePath & "\"
    If Right$(defTeaserPath, 1) <> "\" Then defTeaserPath = defTeaserPath & "\"
    
    
    thisVoicePathLCase = LCase(defVoicePath)
    thisImagesPath = Replace$(thisVoicePathLCase, "data-voices", "data-images")
    If Right$(thisImagesPath, 1) <> "\" Then thisImagesPath = thisImagesPath & "\"
    defUserPicturePath = thisImagesPath & "users\"
    
    
Exit Sub
ErrorHandler:
    Call MsgBox("Definitions_Paths: " & Err.Number & "  " & Err.Description)
    Resume Next
End Sub
