Attribute VB_Name = "modDefinitionsNews"
Option Explicit



Public defEnableLocalPlay As Integer
Public defLocalPlayPath As String

Public defOnlyLast1000_Voice As Integer
Public defCompactJingleGroup(1 To 4) As Long
Public defCompactJinglesEnabled As Integer
Public defCompactJingleCommand As String

Public defCommonSettingsLanguage As String
Public defSelectedLanguageCode As String

Public defDisableCueEditorPeak As Integer

Public currentUserRadioOwner As Long

Public defAutoLogin As String
Public defIsAutoStarted As Boolean

Public AdSoundAddNew As Boolean ' for Commercials
Public defRecordEncodeMode As Integer ' for Recorder


Public sSourceUnSelectedBgColor As Long
Public sSourceSelectedBgColor As Long

Public newsAppLoaded As Boolean
Public appLoginLoaded As Boolean

Public defVolumeCoeff_50_100 As Integer   ' added 20110113 as fm, by deafult is 50, in vojvodina is 100

Public defCheckHKey As Boolean

Public isUpdating As Boolean
Public programIsLoaded As Boolean


Public Const defCLXOutTime = 200            ' will help clear clx track at the end of track

Public defCommonSettingsPlayer As String
Public defCommonSettingsEditor As String
Public defCommonSettingsSelector As String

Public defCommonSettingsPath As String
Public defApplicationSettingsPath As String

Public defCommonRemotePath As String

Public defArtistPicturePath As String
Public defSongPicturePath As String
Public defVoicePicturePath As String

' ARCH
Public defArchivingPath_Songs As String
Public defArchivingPath_Jingles As String
Public defArchivingPath_Voices As String
Public defArchivingPath_Commercials As String

Public defDebugmode As Integer


Public defSongPath As String
Public defSongExt As String
Public defSignalPath As String
Public defSignalExt As String
Public defCommercialPath As String
Public defCommercialExt As String
Public defMp3Path As String
Public defTeaserPath As String

Public defLanguage As Integer
Public defPlaylistSize As Integer


Public defComputerName As String
Public defApplicationName As String
Public defAppBuild As String
Public defApplicationID As Integer


Public defAccessViaInternet As Integer
Public defAccessRemotehost As String

Public defRemoteAccess As Integer
Public defCopyInterviewPath As String
Public defDisableOnAir As Integer

Public Const defRadioPlayerHost As String = "playerHost"
Public Const defRadioPlayerPort As String = "playerPort"

Public defReader(3) As Long
Public defReaderVowelRatio(3) As Double

Public defAutoBackupOnExit As Integer
Public defCommonSettingsBackup As String
Public defCommonSettingsArchiving As String

Public defNewsListFontSize As Integer ' added 20110104
Public fontNewsSizeWidthCoeff As Double



Public defExternalXMLPath As String ' added 20100511 mti xml path
Public defExternalFontSize As Integer ' added 20100511 mti xml fontsize
Public defExternalXMLFilter As String ' added 20100511 mti xml filter

Public defShowMtiImages As Integer ' added 20100526 mti xml images

Public defMaxFreq As Long

Public disableCBOclick As Boolean ' prevent cbo click during selectitemdata

Public adminUser As Boolean
Public adminDebugUser As Boolean

Public currentUserID As Long
Public currentUser As String
Public currentLogin As String

Public currentLoginSessionID As Long

Public currentLoginServerPort As String

Public defApplicationPath As String
Public defCommonPath As String

' external voice
Public defExtAppPath As String


Public defExtSoundPath As String
Public defExtVoiceDatabase As String
Public defExtVoicePath As String
Public defExtVoiceExt As String

' if true, load ini and enable load external database
Public defExtVoiceExist As Boolean

Public defCommonDataPath As String

Public defCurrentVersionPath As String

Public defLogPath As String

Public defCommonSettingsMode As String

Public defCommonSettingsNewMedia As String

Public defCommonSettingsNews As String


' selected CLX group
Public defSelectedAdCLXGroup As Long

Public defSndCrdPFL As Integer

Public defRecorderSndCrd As Integer
Public defRecorderInput As Integer
Public defRecorderInputVolume As Integer

Public defEncoderType As String
Public defEncoderBitrate As Integer
Public defEncoderSampleRate As Long
Public defEncoderMode As Integer

' fader start news
Public defFadeStartNews As Integer
Public defFadeStartInverseNews As Integer
Public defFadeStartPortNews As Integer

Public defFadeStartInRecordNews As Integer
Public defFadeStartInPlayNews As Integer
Public defFadeStartInPflNews As Integer

Public defFadeStartOutPflNews As Integer
Public defFadeStartOutRecordNews As Integer

Public defFadeStartDisableNewsRecord As Integer


' options
Public defCheckExisting As Integer
Public defScrollable As Integer
Public defShowError As Integer
Public defPlaylistMode As Integer


' enviroment settings
Public selNewsPrefix As String

Public selCLXGroup As Long

Public selCatID As Long

'Public defRecordEnabled As Integer
Public defShowPrefix As Integer ' show userID in dispo
Public defShowUserID As Integer ' show userID in newslist

Public defNoFNServer As Integer   ' added 20100930 disable FN server and player update

Public defEditSound As Integer   '

'Public defNewslistSize As Integer

Public defUseSpellCheck As Integer
Public defLockAllHeadlines As Integer

Public defNewsTextFontType As Integer

Public defReadEnabled As Integer
Public defNewsReadFontType As Integer
Public defNewsReadFontSize As Integer



Public defRecordFormLeftPosition As Long
Public defRecordFormTopPosition As Long
Public defRecordFormWidth As Long
Public defRecordFormHeight As Long

Public defStatisticInDispoFormLeftPosition As Long
Public defStatisticInDispoFormTopPosition As Long

Public defStatisticOnAirFormLeftPosition As Long
Public defStatisticOnAirFormTopPosition As Long


Public selVoiceGroupForRecord As Long
Public selVoiceGroupForInterviews As Long

Public defShowNewsItemCount As Long
Public defShowVoiceItemCount As Long

Public defShowActualNews As Integer
Public defShowPlannedNews As Integer
Public defShowLaterNews As Integer
Public defShowDispoUse As Integer

Public defShowActualVoices As Integer

Public defBlocksOpened As Integer
Public defDetailsOpened As Integer

Public defNewsOrderBy As Integer

Public defPrintDispoTopInfo  As String
Public defPrintDispoBottomInfo As String

Public defPrintDispoShowBlockTitle As Integer
Public defPrintDispoShowBlockTime As Integer
Public defPrintDispoShowUserID As Integer
Public defPrintDispoShowNewsTitle As Integer
Public defPrintDispoShowNewsEditor As Integer

Public defSaveDispoDocPath As String

Public defPrintTMPPath As String

Public defSoundBrowserPath As String


' common settings
Public defNewsValidity As Integer

' database stuffs
Public defNewsMainDatabase As String
Public defSongDatabase As String
Public defVoiceDatabase As String
Public defAdMainDatabase As String
Public defPlaylistDatabase As String
Public defAirLogDatabase As String
Public defPlayerDatabase As String

Public defCommonSettingsDatabase As String ' ini in server/data ado mode

Public defDatabaseBackupPath As String
Public defNewsBackupPath As String

Public defNewsCreateFilePath As String

' sound stuffs
Public defVoiceHead As String, defVoicePath As String, defVoiceExt As String

' shedule stuffs
Public defNewsSchedulePath As String, defNewsScheduleExt As String

Public defNewsUpdatePath As String
Public defNewsUsePath As String ' added 90424
Public defNewsChangePath As String ' added 90504

Public defPlaylistTemplatePath As String

' program file for new dispo
Public defPlaylistPath As String
Public defPlaylistExtension As String

' structure
Public defStructureHead As String
Public defStructureDatabase As String


' first CLX item after beginning
Public defCLXInTime As Integer
' next CLX item
Public defNextCLXInTime As Integer

Public defVUplayerSndCrd As Integer
Public defVUSwitchSndCrd As Integer
Public defVUPflSndCrd As Integer
Public defVUVoiceSndCrd As Integer
Public defVURecordSndCrd As Integer

Public defVUplayerSndCrdInput As Integer
Public defVUSwitchSndCrdInput As Integer
Public defVUPflSndCrdInput As Integer
Public defVUVoiceSndCrdInput As Integer
Public defVURecordSndCrdInput As Integer

Public defVuPositionX As Long
Public defVuPositionY As Long

' news images
Public defNewsImagesPath As String

' images
Public defCommonSettingsImages As String

'**********************************************************************************
'**********************************************************************************
'*** TABLES
'**********************************************************************************
'**********************************************************************************
' old names that was replaced due sql server compliance
'defTblCommercial_old = "42AdOrders"
'defTblCommercial = "t42AdOrders"

'defTblNews_old As String = "42NewsFeeds"
'defTblNews As String = "t42NewsFeeds"

'defTblNewsDispo_old As String = "42NewsDispo"
'defTblNewsDispo As String = "t42NewsDispo"

'defTblNewsDispo_Archive_old As String = "42NewsDispoArchive"
'defTblNewsDispo_Archive As String = "t42NewsDispoArchive"

'defTblNewsSubCategories_old As String = "42NewsSubCategories"
'defTblNewsSubCategories As String = "t42NewsSubCategories"

'defTblNewsItvPerson_old As String = "42NewsItvPersons"
'defTblNewsItvPerson As String = "t42NewsItvPersons"

'defTblNewsSource_old As String = "42NewsSources"
'defTblNewsSource As String = "t42NewsSources"

'Public Const defTblNewsOptionsElse_old As String = "42NewsOptionsElse"
'Public Const defTblNewsOptionsElse As String = "t42NewsOptionsElse"

'Public Const defTblNewsOptionsReaders_old As String = "42Readers"
'Public Const defTblNewsOptionsReaders As String = "t42Readers"



' news feeds
 Public Const defTblNews_old As String = "42NewsFeeds"
 Public Const defTblNews As String = "t42NewsFeeds"
 Public Const defNewsID As String = "ID"
 Public Const defNewsUserIDNR As String = "userIDNR"
 Public Const defNewsUserID As String = "userID"
 Public Const defNewsGroupID As String = "newsGroupID"
 Public Const defNewsTitle As String = "title"
 Public Const defNewsHeadlineText As String = "textHeadline"
 Public Const defNewsLeadText As String = "textLead"
 Public Const defNewsText1 As String = "text1plain"
 Public Const defNewsText2 As String = "text2plain"
 Public Const defNewsText3 As String = "text3plain"
 Public Const defNewsText4 As String = "text4plain"
 Public Const defVoiceGroupID As String = "voiceGroupID"
 Public Const defNewsSoundID1 As String = "soundID1"
 Public Const defNewsSoundID2 As String = "soundID2"
 Public Const defNewsSoundID3 As String = "soundID3"
 Public Const defNewsSoundID4 As String = "soundID4"
 Public Const defSoundAdded1 As String = "soundAdded1"
 Public Const defSoundAdded2 As String = "soundAdded2"
 Public Const defSoundAdded3 As String = "soundAdded3"
 Public Const defSoundAdded4 As String = "soundAdded4"
 Public Const defSoundReaderID1 As String = "readerID1"
 Public Const defSoundReaderID2 As String = "readerID2"
 Public Const defSoundReaderID3 As String = "readerID3"
 Public Const defSoundReaderID4 As String = "readerID4"
 Public Const defNewsInList As String = "inList"
 Public Const defNewsOnInternet As String = "onInternet"
 Public Const defNewsOnInternetFromDispo As String = "onInternetFromDispo"
 Public Const defNewsOnTV As String = "onTV"
 Public Const defNewsOnTVFromDispo As String = "onTVFromDispo"
 Public Const defNewsIsPlanned As String = "isPlanned"
 Public Const defNewsLastInDispo As String = "lastDispo"        ' is actually is readed 090702
 Public Const defNewsImageThumbnail As String = "imageThumb"
 Public Const defNewsImageMain As String = "imageMain"
 Public Const defNewsValidFrom As String = "validFrom"
 Public Const defNewsValidTo As String = "validTo"
 Public Const defNewsCreated As String = "created"
 Public Const defNewsUpdated As String = "updated"
 Public Const defNewsCreaUser As String = "creaEditor"
 Public Const defNewsUpdUser As String = "updEditor"
 
 Public Const defNewsCategory As String = "newsCatID"
 Public Const defNewsSubCategory As String = "newsSubCatID"
 
 Public Const defNewsKey As String = "newsKey"
 
 Public Const defNewsHeadlineSoundID1 As String = "headlineID1"
 Public Const defNewsHeadlineSoundID2 As String = "headlineID2"
 Public Const defNewsHeadlineSoundID3 As String = "headlineID3"
 Public Const defNewsHeadlineSoundID4 As String = "headlineID4"
 
 Public Const defNewsInterview  As String = "itvSoundID"
 Public Const defNewsInterviewTitle  As String = "itvTitle"
 Public Const defNewsInterviewPerson As String = "itvPerson"
 Public Const defNewsSource As String = "newsSource"
 
 Public Const defHeadlineSoundAdded1 As String = "headlineAdded1"
 Public Const defHeadlineSoundAdded2 As String = "headlineAdded2"
 Public Const defHeadlineSoundAdded3 As String = "headlineAdded3"
 Public Const defHeadlineSoundAdded4 As String = "headlineAdded4"
 
 Public Const defHeadlineSoundReaderID1 As String = "headlineReader1"
 Public Const defHeadlineSoundReaderID2 As String = "headlineReader2"
 Public Const defHeadlineSoundReaderID3 As String = "headlineReader3"
 Public Const defHeadlineSoundReaderID4 As String = "headlineReader4"
 
 Public Const defNewsRelSource As String = "refSource"
 
 Public Const defNewsContID As String = "contID"
 Public Const defNewsContUserID As String = "contUserID"
 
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

 
 ' structures
 Public Const defTblRadios As String = "strRadios"
 Public Const defRadioPrmID As String = "ID"
 Public Const defRadioID As String = "radioID"
 Public Const defRadioTitle As String = "title"
 Public Const defRadioshTitle As String = "shTitle"
 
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
Public Const defUserMiddleName  As String = "uMiddleName"
Public Const defUserLastName  As String = "uLastName"
Public Const defUserJobClassification  As String = "uJobClassification"
Public Const defUserPrincipal  As String = "uPrincipal"
Public Const defUserEmail  As String = "uEmail"
Public Const defUserPhone  As String = "uPhone"
Public Const defUserPhoneInternalExt  As String = "uPhoneIntExt"
Public Const defUserMobilePhone  As String = "uMobilePhone"
Public Const defUserCompanyMobilePhone  As String = "uCompanyMobilePhone"
Public Const defUserStation  As String = "uStation"
Public Const defUserOrganizationSection  As String = "uOrgSection"
Public Const defUserOrganizationBuilding  As String = "uOrgBuilding"
Public Const defUserOrganizationFloor  As String = "uOrgFloor"
Public Const defUserOrganizationDoor  As String = "uOrgDoor"
Public Const defUserUserGroupCommand  As String = "uUserGroupCommand"

' new tables 20111213 (fields from meta data foreign keys
Public Const defTblUserJobClassifications As String = "strUserJobClassifications"
Public Const defTblUserOrganizationSections As String = "strUserOrganizationSections"
Public Const defTblUserOrganizationBuildings As String = "strUserOrganizationBuildings"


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


' author table
Public Const defSongAuthWebID As String = "webID"
Public Const defSongAuthElse01 As String = "else01"
Public Const defSongAuthElse02 As String = "else02"
Public Const defSongAuthElse03 As String = "else03"
Public Const defSongAuthElse04 As String = "else04"

Public Const defSongAuthComment As String = "comment"               '!!! NEW

' preformer group   ' added 20110125

Public Const defSongPerfGroupCommand As String = "performers"
Public Const defSongPerfGroupElse01 As String = "else01"
Public Const defSongPerfGroupElse02 As String = "else02"
Public Const defSongPerfGroupElse03 As String = "else03"
Public Const defSongPerfGroupElse04 As String = "else04"
Public Const defSongPerfGroupComment As String = "comment"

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

Public Const defPermissionApp01 As String = "pApp01"
Public Const defPermissionApp02 As String = "pApp02"
Public Const defPermissionApp03 As String = "pApp03"
Public Const defPermissionApp04 As String = "pApp04"
Public Const defPermissionApp05 As String = "pApp05"
Public Const defPermissionApp06 As String = "pApp06"
Public Const defPermissionApp07 As String = "pApp07"
Public Const defPermissionApp08 As String = "pApp08"
Public Const defPermissionApp09 As String = "pApp09"
Public Const defPermissionApp10 As String = "pApp10"
 
' external voice
Public Const defExtTblVoice As String = "tblVTX"
Public Const defExtVoiceID As String = "ID"
Public Const defExtVoiceTitle As String = "Title"
Public Const defExtVoiceLength As String = "Length"
Public Const defExtVoiceCreated As String = "RecDate"
Public Const defExtVoiceMSLength As String = "LengthMS"
Public Const defExtVoiceVolume As String = "DefLevel"

'***************************************************************************************'
'*
'*
'*         DEFINITIONS
'*
'*
'***************************************************************************************'



Public Sub Definitions_Paths()
        
        defCommonDataPath = defCommonPath & "data\"
        
        'defEncoderPath = "C:\DATA-TMP\"
        
        defStructureDatabase = defCommonPath & "database\42Structure.mdb"
        defCommonSettingsImages = defCommonPath & "data\42SettingsImages.ini"
        
        defCurrentVersionPath = defCommonPath & "42ver\"
        
        defLogPath = defCommonPath & "log\"
        
        
        ' news stuffs
        defNewsMainDatabase = defCommonPath & "database\42News.mdb"
        defSongDatabase = defCommonPath & "database\42Database.mdb"
        defVoiceDatabase = defCommonPath & "database\42Database.mdb"
        
        defNewsSchedulePath = defCommonPath & "news\"
        defNewsScheduleExt = "ne"
        defPlaylistTemplatePath = defCommonPath & "program\templates\"
        
        defNewsUpdatePath = defCommonPath & "upd-nws\"
        defNewsUsePath = defCommonPath & "use-nws\"
        defNewsChangePath = defCommonPath & "uch-nws\"
        
        defNewsImagesPath = defCommonPath & "resources\" & "imagesnews"
        
        defCommonSettingsPlayer = defCommonPath & "data\42SettingsPlayer.ini"
        
        defCommonSettingsNewMedia = defCommonPath & "data\42SettingsNewMedia.ini"
        
        defCommonSettingsEditor = defCommonPath & "data\42SettingsEditor.ini"
        
        defCommonSettingsSelector = defCommonPath & "data\42SettingsMScheduler.ini"
        
        'defCommonSettingsRecording = defCommonPath & "data\42SettingsRecording.ini"
        defCommonSettingsMode = defCommonPath & "data\42SettingsMode.ini"
        
        defCommonSettingsNews = defCommonPath & "data\42SettingsNews.ini"
        
        defCommonSettingsBackup = defCommonPath & "data\42SettingsBackup.ini"
        defCommonSettingsArchiving = defCommonPath & "data\42SettingsArchiving.ini"
        
        defCommonSettingsDatabase = defCommonPath & "data\42SettingsDatabase.ini"
        
        defPlaylistPath = defCommonPath & "program\"
        
        defDatabaseBackupPath = defCommonPath & "backups\database\"
        defNewsBackupPath = defCommonPath & "backups\news\"
        
        defMp3Path = LCase(defMp3Path)
        defNewsCreateFilePath = Replace$(defMp3Path, "data-mp3", "data-export")
        
        If defPlaylistMode = 0 Then
            defPlaylistExtension = "prg"
        Else
            defPlaylistExtension = "mdb"
        End If
        'tempEncFile = defLocalTMPPath & "\tempEnc.tmp"
        
        ' external voice
        defExtVoiceDatabase = defExtAppPath & "\JbData\Db\Jb.mdb"
        defExtVoicePath = defExtSoundPath & "\Jukebox"
        
        defCheckHKey = True
        
        WF_WIDTH_ = 3072
End Sub



