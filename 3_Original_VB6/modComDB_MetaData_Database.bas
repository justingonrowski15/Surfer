Attribute VB_Name = "modComDB_MetaData_Database"
Option Explicit

' new tables and fields 20121206
'Public Const def_00_ExtMetaID As String = "md_00_extMetaID"
'Public Const def_00_ExtMetaID As String = "md_00_extMetaID"



'Public Const defTblMetaDataExtMeta As String = "tblMDExtMeta"
'Public Const defTblMetaDataContributorRoles As String = "tblMDContributorRoles"
'Public Const defTblMetaDataAuthorRoles As String = "tblMDAuthorRoles"

'contributors
'creationdates
'authors,creators
'languages
'publishers
'references
'rights
'sources
'keywords
'genre
'titles

'contributors
'(existing) defTblMetaDataContributor title exist, needed:, bio (longstring), external: ContributorRoles

'creationdates
'all needed: table=defTblMetaDataCreationDates, creationDate (long), creationSite (str 100), creationDateType (long), creationYear (int)

'authors
'(existing) table=tblMDAuthor, title=creator, t_data=bio, else03=role

'languages
'(existing) table=tblMDLanguages

'publishers
'(existing) table=tblMDPublishers





' voice specific
Public Const defTblVoice As String = "dt42Voice"
Public Const defTblVoice_Archive As String = "dt42VoiceArchive"

' jingles specific
Public Const defTblJingle As String = "dt42Jingle"
Public Const defTblJingle_Archive As String = "dt42JingleArchive"

' commercials specific
Public Const defTblCommercialsSound As String = "dt42Commercials"
Public Const defTblCommercialsSound_Archive As String = "dt42CommercialsArchive"

' songs specific
Public Const defTblSong As String = "t42Song"
Public Const defTblSong_Archive As String = "t42SongArchive"

Public Const def_00_ExtMetaID As String = "md_00_extMetaID"

' 00_basic
Public Const def_00_ID As String = "ID"
Public Const def_00_ID_arch As String = "IDarch"


    Public Const def_00_Ages As String = "md_00_Ages"
    Public Const def_00_Mttv As String = "md_00_Mttv"
    Public Const def_00_PublicService As String = "md_00_PublicService"
    Public Const def_00_Origin As String = "md_00_Origin"

    ' songs
    Public Const def_00_DataID As String = "dataID"
    
    ' songs and jingles
    Public Const def_00_ExtID As String = "md_00_ExtID"
    
    
    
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

Public Const defMetaDataForeignKeyTable_Computer As String = "t_Computer"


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



Public Const defSongCategoryShortTitle As String = "ShortTitle"
Public Const defSongCategoryMaxFreq As String = "maxFreq"
Public Const defSongCategoryMaxFreqPerformer As String = "maxFreqPerf"
Public Const defSongCategoryHourDifference As String = "hourDiff"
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

' shows added 20130614
Public Const defTblShows As String = "strShow"
Public Const defCLXShowID As String = "ID"
Public Const defCLXShowForeignID As String = "foreignID"
Public Const defCLXShowTitle As String = "title"

Public Const defCLXShowCreated As String = "created"
Public Const defCLXShowUpdated As String = "updated"
Public Const defCLXShowCreaEditor As String = "creaEditor"
Public Const defCLXShowUpdEditor As String = "updEditor"
Public Const defCLXShowPresenterEditor As String = "presenter"
Public Const defCLXShowNewsID As String = "newsID"
Public Const defCLXShowCustomerID As String = "customerID"
Public Const defCLXShowPictureExtension As String = "pictureExtension"
Public Const defCLXShowInRecommendation As String = "inRecommendation"
Public Const defCLXShowDeleted As String = "t_deleted"

'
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
    
    Public Const defSchedulesPlaylistGroupingID As String = "playlistGroupingID"
    Public Const defSchedulesSummary As String = "summaryText"
    Public Const defSchedulesDeleted As String = "t_deleted"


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


'***********************************************************************************************************
'***********************************************************************************************************
'*** ADD NEW DIFFERENT FROM METADATA FORM
'***********************************************************************************************************
'***********************************************************************************************************
Public Function getLastDayByFlag(selFlag As String, ByVal fromDay As Date) As Long
On Error GoTo ErrorHandler
    
    Select Case selFlag
        Case "V"
            getLastDayByFlag = NormalToUnix(fromDay + 21, "getLastDayByFlag")    ' 7 changed to 21
        Case Else
            getLastDayByFlag = NormalToUnix("2030.01.01", "getLastDayByFlag")
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getLastDayByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Function getDeletedDayByFlag(selFlag As String, ByVal fromDay As Date) As Long
On Error GoTo ErrorHandler
    
    Select Case selFlag
        Case "V"
            getDeletedDayByFlag = NormalToUnix(fromDay + 35, "getDeletedDayByFlag") ' 14 changed to 21+14=35
        Case Else
            getDeletedDayByFlag = NormalToUnix("2030.01.01", "getDeletedDayByFlag")
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getDeletedDayByFlag: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Function AddNewSound_Song(selInfo As String, dataID As Long, stockID As String, title As String, _
                                                  startCue As Long, intro1 As Long, intro2 As Long, intro3 As Long, _
                                                  fadeCue As Long, nextCue As Long, totalLength As Long, endCue As Long, _
                                                  sYear As Integer, sBPM As Integer, tempo As Long, startTempo As Integer, endTempo As Integer, openingMode As Integer, closingmode As Integer, fit As Integer, style As Long, _
                                                  created As Long, current As Integer, perfID1 As Long, perfID2 As Long, perfID3 As Long, collabCommand As String, language As Long, _
                                                  author1 As Long, author2 As Long, author3 As Long, publisher As Long, media As Long, category As Long, sVolume As Integer, songVersion As String, shortInfo As String, _
                                                  sTrackOrder As String, sComment As String, sRole As Integer, _
                                                  loopStart As Long, loopEnd As Long, selStart As Long, selEnd As Long, _
                                                  radioOwn As Long, metaDataCreationModeIs As String, fadeIn As Long, extro As Long, Optional onlyUpdate As Boolean, Optional extID As String) As Long
On Error GoTo ErrorHandler

    Dim rs As ADODB.Recordset
    Dim query As String
    
    Dim recordID As Long
    
    ' check frm42netdatabase.conSQLsongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
     
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    
    If onlyUpdate = False Then
        rs.Open defTblSong, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
        rs.AddNew
        
        rs(def_00_DataID) = dataID
    Else
        query = "SELECT * FROM " & defTblSong & " WHERE " & def_01_ShortInfo & "='" & stockID & "'"
        rs.Open query, frm42NETDatabase.conSQLSongs, adOpenDynamic, adLockOptimistic
    End If
    
       
    ' 00_
    rs(def_00_Title) = setDatabaseTextFieldNews(title, 60)
    rs(def_00_TitleType) = 0
    rs(def_00_TitleAlt) = " "
    rs(def_00_Version) = setDatabaseTextFieldNews(songVersion, 60)
    rs(def_00_ExtID) = setDatabaseTextFieldNews(extID, 0)

    rs(def_00_Editor1) = currentUserID
    rs(def_00_Editor2) = 0
        
   ' 00_ right
    rs(def_00_Perf1ID) = perfID1
    rs(def_00_Perf2ID) = perfID2
    rs(def_00_Perf3ID) = perfID3
    
    rs(def_00_CollabMode) = collabCommand   ' added 20110204
    rs(def_00_PerfRole) = sRole
    rs(def_00_AdditPerformers) = " "
        
    rs(def_00_Language) = language
    rs(def_00_Media) = media
    rs(def_00_MediaTrackOrder) = setDatabaseTextFieldNews(sTrackOrder, 0)
    
    If sYear > 0 Then
        rs(def_00_Year) = sYear
        rs(def_00_Month) = 0
    Else
        rs(def_00_Year) = year(Now)
        rs(def_00_Month) = month(Now)
    End If
        
    rs(def_00_Publisher) = publisher
    
    'Debug.Print "author1: " & author1
    
    rs(def_00_Author1) = author1
    rs(def_00_Author2) = author2
    rs(def_00_Author3) = author3
    rs(def_00_AuthorRole) = " "

    rs(def_00_FirstDay) = NormalToUnix(Now, "AddNewSound_Song")
    rs(def_00_LastDay) = getLastDayByFlag("D", Date)
    rs(def_00_DayOfDeletion) = getDeletedDayByFlag("D", Date)
    
    rs(def_00_MSLength) = totalLength
    rs(def_00_Volume) = sVolume
    
    rs(def_00_FileLength) = 0
    rs(def_00_IsTaken) = 0
    rs(def_00_RadioID) = radioOwn
    rs(def_00_NewMediaGroup) = 0
    rs(def_00_NewMediaStatus) = 0
    rs(def_00_HasBeenModified) = 0
    
    ' 01_contents
    rs(def_01_Text) = " "
    rs(def_01_ShortInfo) = setDatabaseTextFieldNews(stockID, 0) 'setDatabaseTextFieldNews(shortInfo, 0)
        
    rs(def_01_Description) = setDatabaseTextFieldNews(sComment, 0)
    rs(def_01_Genre) = 0
    rs(def_01_KeyWords) = " "

    ' 02_msm
    rs(def_02_Contributor) = 0
    rs(def_02_ContributorRole) = " "
    rs(def_02_Cast) = " "
       
    ' create record
    rs(def_03_RecordDate) = NormalToUnix(Now, "AddNewSound_Song")
    rs(def_03_RecordComputer) = setDatabaseTextFieldNews(defComputerName, 0)
    rs(def_03_RecordMode) = metaDataCreationModeIs
    rs(def_03_RecordUser) = currentUserID

    ' modify record
    rs(def_03_RecordModifyDate) = NormalToUnix(Now, "AddNewSound_Song")
    rs(def_03_RecordModifyComputer) = setDatabaseTextFieldNews(defComputerName, 0)
    rs(def_03_RecordModifyMode) = metaDataCreationModeIs
    rs(def_03_RecordModifyUser) = currentUserID
        
    ' Create data
    rs(def_03_DataCreationDate) = 0
    rs(def_03_DataCreationComputer) = " "
    rs(def_03_DataCreationMode) = " "
    rs(def_03_DataCreationUser) = 0

    ' modify data
    rs(def_03_DataModifyDate) = 0
    rs(def_03_DataModifyComputer) = " "
    rs(def_03_DataModifyMode) = " "
    rs(def_03_DataModifyUser) = 0

    rs(def_03_ValidityDate) = getLastDayByFlag("D", Date)
    rs(def_03_CopyrightExpirationDate) = getDeletedDayByFlag("D", Date)
        
    rs(def_03_Source) = 0
    rs(def_03_SourceHolder) = 0

    rs(def_03_MFNID) = " "
        
    rs(def_03_Quality) = 0
    rs(def_03_ArchiveRecorder) = 0
    rs(def_03_Reviewer) = 0

    ' 04_ontheair
    rs(def_04_OnAirFirstDate) = NormalToUnix(Now, "AddNewSound_Song")
    rs(def_04_OnAirFirstTime) = " "
    rs(def_04_OnAirFirstRadio) = 0
    rs(def_04_OnAirLastDate) = NormalToUnix(Now, "AddNewSound_Song")
    rs(def_04_OnAirLastTime) = " "
    rs(def_04_OnAirLastRadio) = 0
    rs(def_04_OnAirFurtherDate) = NormalToUnix(Now, "AddNewSound_Song")
    rs(def_04_OnAirFurtherTime) = " "
    rs(def_04_OnAirFurtherRadio) = 0

    ' 05_contact
    rs(def_05_ContactType) = 0
    rs(def_05_OriginPlace) = 0
    rs(def_05_OriginTime) = 0
    rs(def_05_Rights) = 0
    rs(def_05_PermissionInternal) = 0
    rs(def_05_PermissionExternal) = 0

    ' 06_remark
    rs(def_06_JobNumber) = " "
    rs(def_06_AdditionalInformation) = " "
    rs(def_06_EventsLog) = " "
    
    ' 07_songs specific
    rs(def_07_PrimCat) = category
    rs(def_07_HighCat) = 0
              
    rs(def_07_Fit) = fit
    rs(def_07_Style) = style
    rs(def_07_Tempo) = tempo
    rs(def_07_Bpm) = sBPM
        
    rs(def_07_OpeningMode) = openingMode
    rs(def_07_ClosingMode) = closingmode
      
    rs(def_07_Intro1) = intro1
    rs(def_07_NextCue) = nextCue
    rs(def_07_FadeCue) = fadeCue
        
    rs(def_07_StartTempo) = startTempo
    rs(def_07_EndTempo) = endTempo
            
    rs(def_07_FilterCommand) = " "
            
    rs(def_00_MSLength) = totalLength
    rs(def_00_Volume) = sVolume
            
    rs(def_07_StartCue) = startCue
    rs(def_07_EndCue) = endCue
    
    rs(def_07_LoopStart) = loopStart
    rs(def_07_LoopEnd) = loopEnd
    rs(def_07_HookStart) = selStart
    rs(def_07_HookEnd) = selEnd
    
    rs(def_07_NotInList) = 0
    rs(def_07_NoPlay) = current
         
    ' 07_songs specific not yet used
    rs(def_07_FadeIn1) = fadeIn
    rs(def_07_FadeIn2) = 0
    rs(def_07_Intro2) = intro2
    rs(def_07_Intro3) = intro3
    rs(def_07_Intro4) = 0
    rs(def_07_Extro) = extro
    rs(def_07_Era) = 0
    rs(def_07_Mood) = 0
    rs(def_07_Texture) = 0
    rs(def_07_CanOpen) = 0
    rs(def_07_FTimeMin) = 0
    rs(def_07_FTimeMax) = 0
    rs(def_07_RotValue) = 0
    rs(def_07_SeTempo) = " "
    rs(def_07_Appr) = 0
    rs(def_07_WebID) = 0
    
    rs(def_07_PowerIntroID) = 0
    rs(def_07_PowerIntroPos) = 0
    rs(def_07_PowerIntroDuck) = 0
    rs(def_07_PowerIntroTitle) = " "
    
    'nmhh
    rs(def_00_TitleTranslated) = " "
    rs(def_00_TitleItem) = " "
    
    If Len(Trim$(songVersion)) > 0 Then
        rs(def_00_Classification) = 1
    Else
        rs(def_00_Classification) = 0
    End If
    
    rs(def_00_OpusNr) = " "
    rs(def_00_M_Genre) = 0
    rs(def_00_M_Origin) = 0
    rs(def_00_M_Ages) = 1
    rs(def_00_M_Mttv) = 0
    rs(def_00_M_PublicService) = 0
    rs(def_00_M_OwnProduction) = 0
    rs(def_00_M_ProgramType) = 0
    rs(def_00_M_CommunityMediaServiceType) = 0
    rs(def_00_AdditAuthors) = " "
    
    'If sFileExist(selFile) = True Then
    rs(def_00_Format) = setDatabaseTextFieldNews(selInfo, 58) 'GetInfosWithAttention_Short_Universal(-1, selFile)
    'End If
   
    rs.update
    
    recordID = rs(def_00_ID)
    
    AddNewSound_Song = recordID

    rs.close
    Set rs = Nothing
    

ExitFromSub:
    Exit Function
ErrorHandler:
    Set rs = Nothing
    
    If Err.Number = -2147217887 Then
        'importSongsPleaseCheck = importSongsPleaseCheck & title & " " & songVersion & vbNewLine
        Call ErrorLogWrite("ERR", "AddNewSound_Song: " & Err.Number & "  " & Err.Description & Erl)
  Resume ExitFromSub
    Else
        Call ErrorLogWrite("ERR", "AddNewSound_Song: " & Err.Number & "  " & Err.Description)
        CloseConnection "songs", False
    End If
End Function

Public Function AddNewSound_OtherSound(selInfo As String, soundFlag As String, _
                                                           stockID As String, title As String, extID As String, _
                                                           msLength As Long, volume As Integer, _
                                                           intro As Long, nextCue As Long, fadeCue As Long, _
                                                           startTempo As Integer, endTempo As Integer, _
                                                           inAutomatic As Integer, sFilterCommand As String, _
                                                           voiceGroup As Long, voiceCommand As String, _
                                                           radioOwn As Long, metaDataCreationModeIs As String, _
                                                           Optional voiceText As String) As Long

On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim soundID As Long
    Dim thisTable As String
    
    
    ' check frm42netdatabase.conSQLsongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Select Case soundFlag
        Case "S"
            thisTable = defTblJingle
        Case "R"
            thisTable = defTblCommercialsSound
        Case "V"
            thisTable = defTblVoice
    End Select
                        
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open thisTable, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
    rs.AddNew
    
    ' 00_
    rs(def_00_Title) = setDatabaseTextFieldNews(title, 94)
    rs(def_00_TitleType) = 0

    rs(def_00_Editor1) = currentUserID
    rs(def_00_Editor2) = 0
        
    ' 00_ right
    rs(def_00_Language) = 0
    rs(def_00_Media) = 0
    rs(def_00_Year) = year(Now)
    rs(def_00_Month) = month(Now)
        
    rs(def_00_Publisher) = 0
        
    rs(def_00_Author1) = 0
    rs(def_00_Author2) = 0
    rs(def_00_Author3) = 0
    rs(def_00_AuthorRole) = " "

    rs(def_00_FirstDay) = NormalToUnix(Now, "AddNewSound_OtherSound")
    rs(def_00_LastDay) = getLastDayByFlag(soundFlag, Date)
    rs(def_00_DayOfDeletion) = getDeletedDayByFlag(soundFlag, Date)
    
    rs(def_00_MSLength) = msLength
    rs(def_00_Volume) = volume
    
    rs(def_00_FileLength) = 0
    rs(def_00_IsTaken) = 0
    rs(def_00_RadioID) = radioOwn
    rs(def_00_NewMediaGroup) = 0
    rs(def_00_NewMediaStatus) = 0
    rs(def_00_HasBeenModified) = 0

     ' 01_contents
     If Len(voiceText) > 0 Then
        rs(def_01_Text) = setDatabaseTextFieldNews(voiceText, 0)
     Else
        rs(def_01_Text) = " "
     End If
    
     rs(def_01_ShortInfo) = " "
     
     rs(def_01_Description) = " "
     rs(def_01_Genre) = 0
     rs(def_01_KeyWords) = " "

     ' 02_msm
     rs(def_02_Contributor) = 0
     rs(def_02_ContributorRole) = " "
     rs(def_02_Cast) = " "
    
     ' create record
     rs(def_03_RecordDate) = NormalToUnix(Now, "AddNewSound_OtherSound")
     rs(def_03_RecordComputer) = setDatabaseTextFieldNews(defComputerName, 0)
     rs(def_03_RecordMode) = metaDataCreationModeIs
     rs(def_03_RecordUser) = currentUserID

     ' modify record
     rs(def_03_RecordModifyDate) = NormalToUnix(Now, "AddNewSound_OtherSound")
     rs(def_03_RecordModifyComputer) = setDatabaseTextFieldNews(defComputerName, 0)
     rs(def_03_RecordModifyMode) = metaDataCreationModeIs
     rs(def_03_RecordModifyUser) = currentUserID
     
     ' Create data
     ' detect, if first
     rs(def_03_DataCreationDate) = 0
     rs(def_03_DataCreationComputer) = " "
     rs(def_03_DataCreationMode) = " "
     rs(def_03_DataCreationUser) = 0

     ' modify data
     rs(def_03_DataModifyDate) = 0
     rs(def_03_DataModifyComputer) = " "
     rs(def_03_DataModifyMode) = " "
     rs(def_03_DataModifyUser) = 0

     rs(def_03_ValidityDate) = getLastDayByFlag(soundFlag, Date)
     rs(def_03_CopyrightExpirationDate) = getDeletedDayByFlag(soundFlag, Date)
     
     rs(def_03_Source) = 0
     rs(def_03_SourceHolder) = 0

     rs(def_03_MFNID) = " "
      
     rs(def_03_Quality) = 0
     rs(def_03_ArchiveRecorder) = 0
     rs(def_03_Reviewer) = 0

     ' 04_ontheair
     rs(def_04_OnAirFirstDate) = NormalToUnix(Now, "AddNewSound_OtherSound")
     rs(def_04_OnAirFirstTime) = " "
     rs(def_04_OnAirFirstRadio) = 0
     rs(def_04_OnAirLastDate) = NormalToUnix(Now, "AddNewSound_OtherSound")
     rs(def_04_OnAirLastTime) = " "
     rs(def_04_OnAirLastRadio) = 0
     rs(def_04_OnAirFurtherDate) = NormalToUnix(Now, "AddNewSound_OtherSound")
     rs(def_04_OnAirFurtherTime) = " "
     rs(def_04_OnAirFurtherRadio) = 0

     ' 05_contact
     rs(def_05_ContactType) = 0
     rs(def_05_OriginPlace) = 0
     rs(def_05_OriginTime) = 0
     rs(def_05_Rights) = 0
     rs(def_05_PermissionInternal) = 0
     rs(def_05_PermissionExternal) = 0

     ' 06_remark
     rs(def_06_JobNumber) = " "
     rs(def_06_AdditionalInformation) = " "
     rs(def_06_EventsLog) = " "
     
     ' flag specific
     Select Case soundFlag
        Case "V"
           rs(def_00_VoiceGroup) = voiceGroup
        Case "S"
            rs(def_00_JingleGroup) = voiceGroup
            
            rs(def_07_Intro1) = intro
            rs(def_07_NextCue) = nextCue
            rs(def_07_FadeCue) = fadeCue
        
            rs(def_07_StartTempo) = startTempo
            rs(def_07_EndTempo) = endTempo
            
            rs(def_07_FilterCommand) = sFilterCommand
            
            rs(def_07_InAutomatic) = inAutomatic
        
        Case "R"
            rs(def_08_VoiceCommand) = setDatabaseTextField_DoNotReplaceSystemChars(voiceCommand)
     End Select
     
     'nmhh
    rs(def_00_Theme) = " "
    rs(def_00_TitleTranslated) = " "
    rs(def_00_TitleItem) = " "
    rs(def_00_Classification) = 0
    rs(def_00_OpusNr) = " "
    rs(def_00_M_Genre) = 0
    rs(def_00_M_Origin) = 1
    rs(def_00_M_Ages) = 1
    rs(def_00_M_Mttv) = 0
    rs(def_00_M_PublicService) = 0
    rs(def_00_M_OwnProduction) = 1
    rs(def_00_M_ProgramType) = 0
    rs(def_00_M_CommunityMediaServiceType) = 0
    rs(def_00_AdditAuthors) = " "
    rs(def_00_MediaTrackOrder) = " "
    
    ' previously not used
    rs(def_00_ExtID) = setDatabaseTextFieldNews(stockID, 0)
    
    rs(def_00_TitleAlt) = " "
    rs(def_00_Version) = " "
    rs(def_00_Perf1ID) = 0
    rs(def_00_Perf2ID) = 0
    rs(def_00_Perf3ID) = 0
    rs(def_00_PerfRole) = 0
    rs(def_00_AdditPerformers) = " "
    rs(def_00_CollabMode) = " "
    rs(def_07_Style) = 0
    
    rs(def_00_Format) = setDatabaseTextFieldNews(selInfo, 58) 'GetInfosWithAttention_Short_Universal(-1, selFile)
    
    '****************************************************************************************
    ' not used
    '****************************************************************************************
'    rs(def_00_TitleAlt) = ""
'    rs(def_00_Version) = ""
'    rs(def_00_Perf1ID) = 0
'    rs(def_00_Perf2ID) = 0
'    rs(def_00_Perf3ID) = 0
'    rs(def_00_PerfRole) = 0
'    rs(def_00_AdditPerformers) = ""
'    rs(def_07_PrimCat) = 0
'    rs(def_07_HighCat) = 0
'    rs(def_07_Fit) = 0
'    rs(def_07_Style) = 0
'    rs(def_07_Tempo) = 0
'    rs(def_07_Bpm) = 0
'    rs(def_07_OpeningMode) = 0
'    rs(def_07_ClosingMode) = 0
'    rs(def_07_StartCue) = 0
'    rs(def_07_EndCue) = 0
'    rs(def_07_LoopStart) = 0
'    rs(def_07_LoopEnd) = 0
'    rs(def_07_HookStart) = 0
'    rs(def_07_HookEnd) = 0
'    rs(def_07_NotInList) = 0
'    rs(def_07_NoPlay) = 0
'    rs(def_07_FadeIn1) = 0
'    rs(def_07_FadeIn2) = 0
'    rs(def_07_Intro2) = 0
'    rs(def_07_Intro3) = 0
'    rs(def_07_Intro4) = 0
'    rs(def_07_Extro) = 0
'    rs(def_07_Era) = 0
'    rs(def_07_Mood) = 0
'    rs(def_07_Texture) = 0
'    rs(def_07_CanOpen) = 0
'    rs(def_07_FTimeMin) = 0
'    rs(def_07_FTimeMax) = 0
'    rs(def_07_RotValue) = 0
'    rs(def_07_SeTempo) = ""
'    rs(def_07_Appr) = 0
'    rs(def_07_WebID) = 0
'    rs(def_07_PowerIntroID) = 0
'    rs(def_07_PowerIntroPos) = 0
'    rs(def_07_PowerIntroDuck) = 0
'    rs(def_07_PowerIntroTitle) = ""
        
    '****************************************************************************************
    '****************************************************************************************
   
    rs.update
    soundID = rs(def_00_ID)
    AddNewSound_OtherSound = soundID
    
    rs.close
    Set rs = Nothing

ExitFromSub:
    Exit Function
ErrorHandler:
    Set rs = Nothing
    If Err.Number = -2147217887 Then
        'Call addFieldText(selRow, "EXIST")
        Call ErrorLogWrite("ERR", "AddNewSound_OtherSound exist: " & title & " info: " & selInfo & " len: " & Len(selInfo) & " " & Err.Number & "  " & Err.Description & " " & Erl)
        Resume ExitFromSub
    Else
        Call ErrorLogWrite("ERR", "AddNewSound_OtherSound: " & Err.Number & "  " & Err.Description & " " & Erl)
        CloseConnection "songs", False
    End If
End Function

Public Function AddNewSound_OtherSound_MaybeModify(selInfo As String, soundFlag As String, _
                                                           stockID As String, title As String, extID As String, _
                                                           msLength As Long, volume As Integer, _
                                                           intro As Long, nextCue As Long, fadeCue As Long, _
                                                           startTempo As Integer, endTempo As Integer, _
                                                           inAutomatic As Integer, sFilterCommand As String, _
                                                           voiceGroup As Long, voiceCommand As String, _
                                                           radioOwn As Long, metaDataCreationModeIs As String, _
                                                           onlyUpdate As Boolean, Optional voiceText As String) As Long

On Error GoTo ErrorHandler
    
    Dim rs As ADODB.Recordset
    Dim soundID As Long
    Dim thisTable As String
    
    
    ' check frm42netdatabase.conSQLsongs
    If checkSQLDatabase("songs") = False Then
        Set rs = Nothing
        Exit Function
    End If
    
    Select Case soundFlag
        Case "S"
            thisTable = defTblJingle
        Case "R"
            thisTable = defTblCommercialsSound
        Case "V"
            thisTable = defTblVoice
    End Select
                        
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    
    If onlyUpdate = False Then
        rs.Open thisTable, frm42NETDatabase.conSQLSongs, adOpenKeyset, adLockOptimistic, adCmdTable
        rs.AddNew
        
    Else
        rs.Open "SELECT * FROM " & thisTable & " WHERE " & def_01_ShortInfo & "='" & stockID & "'", frm42NETDatabase.conSQLSongs, adOpenDynamic, adLockOptimistic
    End If
    
    
    ' 00_
    rs(def_00_Title) = setDatabaseTextFieldNews(title, 94)
    rs(def_00_TitleType) = 0

    rs(def_00_Editor1) = currentUserID
    rs(def_00_Editor2) = 0
        
    ' 00_ right
    rs(def_00_Language) = 0
    rs(def_00_Media) = 0
    rs(def_00_Year) = 0
        
    rs(def_00_Publisher) = 0
        
    rs(def_00_Author1) = 0
    rs(def_00_Author2) = 0
    rs(def_00_Author3) = 0
    rs(def_00_AuthorRole) = " "

    rs(def_00_FirstDay) = NormalToUnix(Now, "AddNewSound_OtherSound_MaybeModify")
    rs(def_00_LastDay) = getLastDayByFlag(soundFlag, Date)
    rs(def_00_DayOfDeletion) = getDeletedDayByFlag(soundFlag, Date)
    
    rs(def_00_MSLength) = msLength
    rs(def_00_Volume) = volume
    
    rs(def_00_FileLength) = 0
    rs(def_00_IsTaken) = 0
    rs(def_00_RadioID) = radioOwn
    rs(def_00_NewMediaGroup) = 0
    rs(def_00_NewMediaStatus) = 0
    rs(def_00_HasBeenModified) = 0

     ' 01_contents
     If Len(voiceText) > 0 Then
        rs(def_01_Text) = setDatabaseTextFieldNews(voiceText, 0)
     Else
        rs(def_01_Text) = " "
     End If
    
     rs(def_01_ShortInfo) = setDatabaseTextFieldNews(stockID, 0)
     
     rs(def_01_Description) = " "
     rs(def_01_Genre) = 0
     rs(def_01_KeyWords) = " "

     ' 02_msm
     rs(def_02_Contributor) = 0
     rs(def_02_ContributorRole) = " "
     rs(def_02_Cast) = " "
    
     ' create record
     rs(def_03_RecordDate) = NormalToUnix(Now, "AddNewSound_OtherSound_MaybeModify")
     rs(def_03_RecordComputer) = setDatabaseTextFieldNews(defComputerName, 0)
     rs(def_03_RecordMode) = metaDataCreationModeIs
     rs(def_03_RecordUser) = currentUserID

     ' modify record
     rs(def_03_RecordModifyDate) = NormalToUnix(Now, "AddNewSound_OtherSound_MaybeModify")
     rs(def_03_RecordModifyComputer) = setDatabaseTextFieldNews(defComputerName, 0)
     rs(def_03_RecordModifyMode) = metaDataCreationModeIs
     rs(def_03_RecordModifyUser) = currentUserID
     
     ' Create data
     ' detect, if first
     rs(def_03_DataCreationDate) = 0
     rs(def_03_DataCreationComputer) = " "
     rs(def_03_DataCreationMode) = " "
     rs(def_03_DataCreationUser) = 0

     ' modify data
     rs(def_03_DataModifyDate) = 0
     rs(def_03_DataModifyComputer) = " "
     rs(def_03_DataModifyMode) = " "
     rs(def_03_DataModifyUser) = 0

     rs(def_03_ValidityDate) = getLastDayByFlag(soundFlag, Date)
     rs(def_03_CopyrightExpirationDate) = getDeletedDayByFlag(soundFlag, Date)
     
     rs(def_03_Source) = 0
     rs(def_03_SourceHolder) = 0

     rs(def_03_MFNID) = " "
      
     rs(def_03_Quality) = 0
     rs(def_03_ArchiveRecorder) = 0
     rs(def_03_Reviewer) = 0

     ' 04_ontheair
     rs(def_04_OnAirFirstDate) = NormalToUnix(Now, "AddNewSound_OtherSound_MaybeModify")
     rs(def_04_OnAirFirstTime) = " "
     rs(def_04_OnAirFirstRadio) = 0
     rs(def_04_OnAirLastDate) = NormalToUnix(Now, "AddNewSound_OtherSound_MaybeModify")
     rs(def_04_OnAirLastTime) = " "
     rs(def_04_OnAirLastRadio) = 0
     rs(def_04_OnAirFurtherDate) = NormalToUnix(Now, "AddNewSound_OtherSound_MaybeModify")
     rs(def_04_OnAirFurtherTime) = " "
     rs(def_04_OnAirFurtherRadio) = 0

     ' 05_contact
     rs(def_05_ContactType) = 0
     rs(def_05_OriginPlace) = 0
     rs(def_05_OriginTime) = 0
     rs(def_05_Rights) = 0
     rs(def_05_PermissionInternal) = 0
     rs(def_05_PermissionExternal) = 0

     ' 06_remark
     rs(def_06_JobNumber) = " "
     rs(def_06_AdditionalInformation) = " "
     rs(def_06_EventsLog) = " "
     
     ' flag specific
     Select Case soundFlag
        Case "V"
           rs(def_00_VoiceGroup) = voiceGroup
        
        Case "S"
            
            rs(def_00_JingleGroup) = voiceGroup
            
            rs(def_07_Intro1) = intro
            rs(def_07_NextCue) = nextCue
            rs(def_07_FadeCue) = fadeCue
        
            rs(def_07_StartTempo) = startTempo
            rs(def_07_EndTempo) = endTempo
            
            rs(def_07_FilterCommand) = sFilterCommand
            
            rs(def_07_InAutomatic) = inAutomatic
        
        Case "R"
            rs(def_08_VoiceCommand) = setDatabaseTextField_DoNotReplaceSystemChars(voiceCommand)
     End Select
     
     'nmhh
    rs(def_00_Theme) = " "
    rs(def_00_TitleTranslated) = " "
    rs(def_00_TitleItem) = " "
    rs(def_00_Classification) = 0
    rs(def_00_OpusNr) = " "
    rs(def_00_M_Genre) = 0
    rs(def_00_M_Origin) = 1
    rs(def_00_M_Ages) = 1
    rs(def_00_M_Mttv) = 0
    rs(def_00_M_PublicService) = 0
    rs(def_00_M_OwnProduction) = 1
    rs(def_00_M_ProgramType) = 0
    rs(def_00_M_CommunityMediaServiceType) = 0
    rs(def_00_AdditAuthors) = " "
    rs(def_00_MediaTrackOrder) = " "
    
    ' previously not used
    rs(def_00_ExtID) = setDatabaseTextFieldNews(extID, 0)
    
    rs(def_00_TitleAlt) = " "
    rs(def_00_Version) = " "
    rs(def_00_Perf1ID) = 0
    rs(def_00_Perf2ID) = 0
    rs(def_00_Perf3ID) = 0
    rs(def_00_PerfRole) = 0
    rs(def_00_AdditPerformers) = " "
    rs(def_00_CollabMode) = " "
    rs(def_07_Style) = 0
     
     rs(def_00_Format) = setDatabaseTextFieldNews(selInfo, 58) 'GetInfosWithAttention_Short_Universal(-1, selFile)
   
    
    '****************************************************************************************
    ' not used
    '****************************************************************************************
'    rs(def_00_TitleAlt) = ""
'    rs(def_00_Version) = ""
'    rs(def_00_Perf1ID) = 0
'    rs(def_00_Perf2ID) = 0
'    rs(def_00_Perf3ID) = 0
'    rs(def_00_PerfRole) = 0
'    rs(def_00_AdditPerformers) = ""
'    rs(def_07_PrimCat) = 0
'    rs(def_07_HighCat) = 0
'    rs(def_07_Fit) = 0
'    rs(def_07_Style) = 0
'    rs(def_07_Tempo) = 0
'    rs(def_07_Bpm) = 0
'    rs(def_07_OpeningMode) = 0
'    rs(def_07_ClosingMode) = 0
'    rs(def_07_StartCue) = 0
'    rs(def_07_EndCue) = 0
'    rs(def_07_LoopStart) = 0
'    rs(def_07_LoopEnd) = 0
'    rs(def_07_HookStart) = 0
'    rs(def_07_HookEnd) = 0
'    rs(def_07_NotInList) = 0
'    rs(def_07_NoPlay) = 0
'    rs(def_07_FadeIn1) = 0
'    rs(def_07_FadeIn2) = 0
'    rs(def_07_Intro2) = 0
'    rs(def_07_Intro3) = 0
'    rs(def_07_Intro4) = 0
'    rs(def_07_Extro) = 0
'    rs(def_07_Era) = 0
'    rs(def_07_Mood) = 0
'    rs(def_07_Texture) = 0
'    rs(def_07_CanOpen) = 0
'    rs(def_07_FTimeMin) = 0
'    rs(def_07_FTimeMax) = 0
'    rs(def_07_RotValue) = 0
'    rs(def_07_SeTempo) = ""
'    rs(def_07_Appr) = 0
'    rs(def_07_WebID) = 0
'    rs(def_07_PowerIntroID) = 0
'    rs(def_07_PowerIntroPos) = 0
'    rs(def_07_PowerIntroDuck) = 0
'    rs(def_07_PowerIntroTitle) = ""
        
    '****************************************************************************************
    '****************************************************************************************
   
    rs.update
    soundID = rs(def_00_ID)
    AddNewSound_OtherSound_MaybeModify = soundID
    
    rs.close
    Set rs = Nothing

ExitFromSub:
    Exit Function
ErrorHandler:
    Set rs = Nothing
    If Err.Number = -2147217887 Then
        'Call addFieldText(selRow, "EXIST")
        Call ErrorLogWrite("ERR", "AddNewSound_OtherSound_MaybeModify: " & title & " " & Err.Number & "  " & Err.Description)
        Resume ExitFromSub
    Else
        Call ErrorLogWrite("ERR", "AddNewSound_OtherSound_MaybeModify: " & Err.Number & "  " & Err.Description)
        CloseConnection "songs", False
    End If
End Function

Public Function Query_GroupDeletion(tableIs As String, ID As Long, deleteMode As String) As String
    
    Dim query As String
    
    Dim thisTable As String
    Dim thisIDField As String
    
    Select Case tableIs
        Case "songs"
            thisTable = defTblMetaDataSongCategory
            thisIDField = defMetaDataForeignKeyTable_ID
            
        Case "jingles"
            thisTable = defTblSignalGroups
            thisIDField = defSignalGroupsID
            
        Case "clx"
            thisTable = defTblCLXGroups
            thisIDField = defCLXGroupsID
            
        Case "voice"
            thisTable = defTblVoiceGroups
            thisIDField = defVoiceGroupsID
    End Select
    
    query = "UPDATE " & thisTable & " SET " & defMetaDataForeignKeyTable_Deleted & " = " & NormalToUnix(Now, "Query_GroupDeletion") & ", " & _
                defMetaDataForeignKeyTable_DeletedUser & " = " & currentUserID & ", " & _
                defMetaDataForeignKeyTable_DeletedComputer & " = '" & thisComputerName & "', " & _
                defMetaDataForeignKeyTable_DeletedInfo & " = '" & deleteMode & "'" & _
                " WHERE " & thisIDField & " = " & ID
    
    Query_GroupDeletion = query
    
End Function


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
Public Function Query_Select_Table_Performer()
    Dim query As String
        query = "select " & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_ID & " AS IDF " _
                & ", " & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_Title & " AS TIF " _
                & " From " _
                & defTblMetaDataPerformer _
                & " Order By " _
                & defTblMetaDataPerformer & "." & defMetaDataForeignKeyTable_Title
                
    Query_Select_Table_Performer = query
End Function

' select from main table: Performer groups
Public Function Query_Select_Table_PerformerGroup() As String
    Dim query As String
        query = "select " & defTblMetaDataPerformerGroup & "." & defMetaDataForeignKeyTable_ID & " AS IDF " _
                & ", " & defTblMetaDataPerformerGroup & "." & defMetaDataForeignKeyTable_Title & " AS TIF " _
                & ", " & defTblMetaDataPerformerGroup & "." & defSongPerfGroupCommand _
                & " From " _
                & defTblMetaDataPerformerGroup _
                & " Order By " _
                & defTblMetaDataPerformerGroup & "." & defMetaDataForeignKeyTable_Title
                
    Query_Select_Table_PerformerGroup = query
End Function

Public Function Query_Select_Table_Category(selectOnlyOneRadio As Boolean, selRadioOwnerID As Long) As String
    Dim query As String
        
    query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongCategory
    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
    
    If selectOnlyOneRadio = False Then
        If selRadioOwnerID > 0 Then query = query & " AND " & defMetaDataForeignKeyTable_RadioID & " = " & selRadioOwnerID & " OR " & defMetaDataForeignKeyTable_RadioID & " = 0"
    Else
        If selRadioOwnerID > 0 Then query = query & " AND " & defMetaDataForeignKeyTable_RadioID & " = " & selRadioOwnerID
    End If
    
    query = query & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC"
        
    
    Query_Select_Table_Category = query
End Function

Public Function Query_Select_Table_Category_ByPermission() As String
    
    Dim query As String
        
    query = "SELECT " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF FROM " & defTblMetaDataSongCategory
    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
    If Len(QUERY_songCategory_CAT_VIS) > 0 Then query = query & " AND " & defMetaDataForeignKeyTable_ID & " NOT IN (" & QUERY_songCategory_CAT_VIS & ")"
    
    query = query & " ORDER BY " & defMetaDataForeignKeyTable_Title & " ASC"
    
    
    
    Query_Select_Table_Category_ByPermission = query
End Function

'******************************************
'* language
'******************************************
' select from main table: Language
Public Function Query_Select_Table_Language() As String
    Dim query As String
        query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF " _
                & ", " & defMetaDataForeignKeyTable_Title & " AS TIF " _
                & " From " _
                & defTblMetaDataLanguage _
                & " Order By " _
                & defMetaDataForeignKeyTable_Title & " ASC"
                
    Query_Select_Table_Language = query
End Function

'******************************************
'* style
'******************************************
' select from main table: Style
Public Function Query_Select_Table_Style() As String
    Dim query As String
    
        query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF" _
                & " From " & defTblMetaDataSongStyle _
                & " Order By " _
                & defMetaDataForeignKeyTable_Title & " ASC"
    
    Query_Select_Table_Style = query
End Function

'******************************************
'* tempo
'******************************************
' select from main table: Tempo
Public Function Query_Select_Table_Tempo() As String
    Dim query As String
    
        query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF" _
                & " From " & defTblMetaDataSongTempo _
                & " Order By " _
                & defMetaDataForeignKeyTable_Title & " ASC"
    
    Query_Select_Table_Tempo = query
End Function

'******************************************
'* media
'******************************************
' select from main table: Media
Public Function Query_Select_Table_Media() As String
    Dim query As String
          
          query = "select " _
                & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF" _
                & " From " & defTblMetaDataMedia _
                & " Order By " & defMetaDataForeignKeyTable_Title
    
    Query_Select_Table_Media = query
End Function

'******************************************
'* publisher
'******************************************
' select from main table: Publisher
Public Function Query_Select_Table_Publisher() As String
    Dim query As String
    
       query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF" _
                & " From " & defTblMetaDataPublisher _
                & " Order By " & defMetaDataForeignKeyTable_Title
                
    
    Query_Select_Table_Publisher = query
End Function

'******************************************
'* author
'******************************************
' select from main table: Author
Public Function Query_Select_Table_Author() As String
    Dim query As String
    
        query = "select " & defMetaDataForeignKeyTable_ID & " AS IDF, " & defMetaDataForeignKeyTable_Title & " AS TIF" _
                & " From " & defTblMetaDataAuthor _
                & " Order By " _
                & defMetaDataForeignKeyTable_Title & " ASC"
    
    Query_Select_Table_Author = query
End Function


'***********************************************************************************************************
'***********************************************************************************************************
'*** PLAYLISTEDITOR
'***********************************************************************************************************
'***********************************************************************************************************





' for selector
Public Function songFlxQueryThisSong_PlaylistEditor(ID As Long)
On Error GoTo ErrorHandler
    
    Dim query As String
    
        query = "select " & def_00_Title & " AS sysPerformer" _
                          & ", " & def_00_Title & " AS sysTitle" _
                          & ", " & def_00_Title & " AS sysLength" _
                          & ", " & def_00_ID _
                          & ", " & def_00_DataID _
                          & ", " & def_00_Perf1ID & ", " & def_00_Perf2ID _
                          & ", " & def_07_StartCue _
                          & ", " & def_07_Intro1 & ", " & def_07_Intro2 & ", " & def_07_Intro3 & ", " & def_07_FadeCue _
                          & ", " & def_07_NextCue _
                          & ", " & def_07_EndCue _
                          & ", " & def_00_MSLength _
                          & ", " & def_03_RecordDate & ", " & def_03_RecordUser & ", " & def_03_RecordModifyUser _
                          & ", " & def_07_PrimCat & ", " & def_00_Year & ", " & def_00_Language & ", " & def_07_NoPlay & ", " & def_07_Style _
                          & ", " & def_07_Tempo & ", " & def_07_StartTempo & ", " & def_07_EndTempo & ", " & def_07_OpeningMode & ", " & def_07_ClosingMode _
                          & ", " & def_07_Fit & ", " & def_07_Bpm _
                          & ", " & def_00_Media & ", " & def_00_Publisher _
                          & ", " & def_00_Author1 & ", " & def_00_Author2 & ", " & def_00_Author3 _
                          & ", " & def_00_Volume _
                          & ", " & def_07_LoopStart & ", " & def_07_LoopEnd & ", " & def_07_HookStart & ", " & def_07_HookEnd _
                          & ", " & def_07_HighCat & ", " & def_03_DataCreationDate & ", " & def_03_DataModifyDate & ", " & def_00_PerfRole & ", " & def_07_FilterCommand & ", " & def_00_ExtID & ", " & def_00_AdditPerformers & ", " & def_00_Version & ", " & def_01_Description & ", " & def_01_ShortInfo & ", " & def_00_MediaTrackOrder & ", " & def_07_PowerIntroID & ", " & def_07_PowerIntroPos & ", " & def_07_PowerIntroDuck & ", " & def_07_PowerIntroTitle _
                          & ", " & def_00_Perf3ID & ", " & def_00_CollabMode _
                          & " From " & defTblSong

                          query = query & " WHERE " & def_00_ID & " = " & ID
                          query = query & " Order By " & def_00_ID & " DESC"
                          
    songFlxQueryThisSong_PlaylistEditor = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options songFlxQueryThisSong_PlaylistEditor " & Err.Number & "  " & Err.Description)
End Function

' for selector and from playlist dblclicking
Public Function songFlxQuerySelected_PlaylistEditor(ID As Long)
On Error GoTo ErrorHandler
    
    Dim query As String
    
        query = "select " & def_00_Title & " AS sysPerformer" _
                          & ", " & def_00_Title & " AS sysTitle" _
                          & ", " & def_00_Title & " AS sysLength" _
                          & ", " & def_00_ID _
                          & ", " & def_00_DataID _
                          & ", " & def_00_Perf1ID _
                          & ", " & def_00_Perf2ID _
                          & ", " & def_07_StartCue _
                          & ", " & def_07_Intro1 & ", " & def_07_Intro2 & ", " & def_07_Intro3 & ", " & def_07_FadeCue _
                          & ", " & def_07_NextCue _
                          & ", " & def_07_EndCue _
                          & ", " & def_00_MSLength _
                          & ", " & def_03_RecordDate & ", " & def_03_RecordUser & ", " & def_03_RecordModifyUser _
                          & ", " & def_07_PrimCat & ", " & def_00_Year & ", " & def_00_Language & ", " & def_07_NoPlay & ", " & def_07_Style _
                          & ", " & def_07_Tempo & ", " & def_07_StartTempo & ", " & def_07_EndTempo & ", " & def_07_OpeningMode & ", " & def_07_ClosingMode _
                          & ", " & def_07_Fit & ", " & def_07_Bpm _
                          & ", " & def_00_Media & ", " & def_00_Publisher _
                          & ", " & def_00_Author1 & ", " & def_00_Author2 & ", " & def_00_Author3 _
                          & ", " & def_00_Volume _
                          & ", " & def_07_LoopStart & ", " & def_07_LoopEnd & ", " & def_07_HookStart & ", " & def_07_HookEnd _
                          & ", " & def_07_HighCat & ", " & def_03_DataCreationDate & ", " & def_03_DataModifyDate & ", " & def_00_PerfRole & ", " & def_07_FilterCommand & ", " & def_00_ExtID & ", " & def_00_AdditPerformers & ", " & def_00_Version & ", " & def_01_Description & ", " & def_01_ShortInfo & ", " & def_00_MediaTrackOrder & ", " & def_07_PowerIntroID & ", " & def_07_PowerIntroPos & ", " & def_07_PowerIntroDuck & ", " & def_07_PowerIntroTitle _
                          & ", " & def_00_Perf3ID & ", " & def_00_CollabMode _
                          & " From " & defTblSong
                          
                          query = query & " WHERE " & def_00_DataID & " = " & ID
                          
    songFlxQuerySelected_PlaylistEditor = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "Options songFlxQuerySelected_PlaylistEditor " & Err.Number & "  " & Err.Description)
End Function



'***********************************************************************************************************
'***********************************************************************************************************
'*** VOICE QUERY
'***********************************************************************************************************
'***********************************************************************************************************
Public Function voiceQueryNews(feltetel As String, items As Long, showActalVoices As Integer, actualDateLong As Long) As String
On Error GoTo ErrorHandler
    
    Dim query As String
    
    Dim limitString As String
    
    'limit = defShowVoiceItemCount
    'defShowActualVoices
    'actualDateLong=normaltounix(frm42NewsEditor.dtpActualDateVoices.value)
    
    If items > 0 Then
        limitString = "top " & items & " "
    Else
        limitString = ""
    End If
    
    query = "select " & limitString & def_00_ID & " AS itsID" _
            & ", " & def_00_ID & " AS ID" _
            & ", " & def_00_Title & " AS sysVoice" _
            & ", " & def_00_Title & " AS sysHossz" _
            & ", " & def_00_MSLength & " AS itsMSlength" _
            & ", " & def_00_IsTaken & " AS isTaken" _
            & ", " & def_03_RecordModifyDate & " AS sysFelveve" _
            & ", " & def_03_RecordModifyUser & " AS sysCreator" _
            & ", " & def_00_Volume & " AS itsvolume" _
            & ", " & def_00_Volume & " AS Dátum" _
            & ", " & def_00_FirstDay _
            & ", " & def_00_LastDay _
            & ", " & def_00_DayOfDeletion _
            & " From " & defTblVoice
     
    If feltetel <> "norecords" Then
        query = query & " Where " & feltetel
    Else
        query = query & " Where " & def_00_ID & " = 0"
        voiceQueryNews = query
        Exit Function
    End If
     
    If showActalVoices = 1 Then
        query = query & " AND " & def_00_FirstDay & " <= " & actualDateLong
        query = query & " AND " & def_00_LastDay & " >= " & actualDateLong
    End If
          
     query = query & " Order By " & def_00_ID & " DESC"
    
    voiceQueryNews = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceQueryNews: " & Err.Number & "  " & Err.Description)
End Function


Public Function voiceQueryReceditor(groupID As Long, itemsToShow As Integer) As String
On Error GoTo ErrorHandler

    Dim query As String
    
    If itemsToShow < 10 Then itemsToShow = 50
    
    query = "select top " & itemsToShow & " " & def_00_Title & " AS Button" _
            & ", " & def_00_Title & " AS sysVoice" _
            & ", " & def_00_Title & " AS sysIdo" _
            & ", " & def_00_ID _
            & ", " & def_00_MSLength _
            & ", " & def_00_FirstDay _
            & ", " & def_00_LastDay _
            & ", " & def_00_DayOfDeletion _
            & " From " & defTblVoice
            
            If groupID > 0 Then query = query & " Where " & def_00_VoiceGroup & " = " & groupID
            
            query = query & " Order By " & def_00_ID & " DESC"
    
    voiceQueryReceditor = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceQueryReceditor: " & Err.Number & "  " & Err.Description)
End Function


Public Function voiceQueryPlayer(ID As Long, feltetel As String, itemCount As Integer)
On Error GoTo ErrorHandler

    Dim query As String
    
    query = "select top " & itemCount & " " & def_00_Title & " AS sysTitle" _
            & ", " & def_00_Title & " AS sysRecorded" _
            & ", " & def_00_Title & " AS sysLength" _
            & ", " & def_00_MSLength & " AS itsMSlength" _
            & ", " & def_00_ID & " AS itsID" _
            & ", " & def_00_IsTaken & " AS isTaken" _
            & ", " & def_00_Volume & " AS itsvolume" _
            & ", " & def_03_RecordDate & " AS itcreated" _
            & ", " & def_03_RecordModifyDate & " AS itupdated" _
            & ", " & def_00_FirstDay _
            & ", " & def_00_LastDay _
            & ", " & def_00_DayOfDeletion _
            & " From " & defTblVoice
            
            query = query & feltetel
            query = query & " Order By " & def_00_ID & " DESC"
            
    voiceQueryPlayer = query
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceQueryPlayer: " & Err.Number)
End Function

' used in surfer and playlistEditor
'*** SimpleCLX: GetVoiceGroups, PlaylistEditor: GetVoiceGroups
'***
'***

Public Function voiceGroupQuery() As String
On Error GoTo ErrorHandler

    Dim query As String
        
        query = "SELECT " & defVoiceGroupsID & ", "
        query = query & defVoiceGroupsTitle & ", "
        query = query & defVoiceGroupsOrder & ", "
        query = query & defVoiceGroupsOwnRadio
        query = query & " FROM " & defTblVoiceGroups
        query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
        'query = query & " WHERE (" & defVoiceGroupsOwnRadio & " = 0 OR " & defVoiceGroupsOwnRadio & " = " & metaDataRadioOwnerIsMain & ")"
        
        If Len(QUERY_voiceGroup_CAT_VIS) > 0 Then query = query & " AND " & defVoiceGroupsID & " NOT IN (" & QUERY_voiceGroup_CAT_VIS & ")"
        
        query = query & " ORDER BY " & defVoiceGroupsTitle & " ASC"
                
    voiceGroupQuery = query
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceGroupQuery: " & Err.Number)
End Function

Public Function voiceGroupQueryAdminMode() As String
On Error GoTo ErrorHandler

    Dim query As String
        
        query = "SELECT " & defVoiceGroupsID & ", "
        query = query & defVoiceGroupsTitle & ", "
        query = query & defVoiceGroupsOrder & ", "
        query = query & defVoiceGroupsOwnRadio
        query = query & " FROM " & defTblVoiceGroups
        If Len(QUERY_voiceGroup_CAT_VIS) > 0 Then query = query & " AND " & defVoiceGroupsID & " NOT IN (" & QUERY_voiceGroup_CAT_VIS & ")"
        
        query = query & " ORDER BY " & defVoiceGroupsOwnRadio & " ASC, " & defVoiceGroupsTitle & " ASC"
                
    voiceGroupQueryAdminMode = query
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceGroupQueryAdminMode: " & Err.Number)
End Function

Public Function voiceQuerySurfer()
On Error GoTo ErrorHandler

    Dim query As String
    
    If defOnlyLast1000_Voice = 1 Then
        query = "select top 1000 "
    Else
        query = "select "
    End If
    
    query = query & def_00_Title & " AS sysSound" _
            & ", " & def_00_Title & " AS sysRecorded" _
            & ", " & def_00_Title & " AS sysLength" _
            & ", " & def_00_MSLength & " AS itsMSlength" _
            & ", " & def_00_ID & " AS itsID" _
            & ", " & def_00_IsTaken & " AS isTaken" _
            & ", " & def_00_Volume & " AS itsvolume" _
            & ", " & def_03_RecordDate & " AS itcreated" _
            & ", " & def_03_RecordModifyDate & " AS itupdated" _
            & ", " & def_00_FirstDay _
            & ", " & def_00_LastDay _
            & ", " & def_00_DayOfDeletion _
            & ", " & def_00_Title & " AS srch" _
            & ", " & def_00_Title & " AS sele" _
            & ", " & def_00_VoiceGroup _
            & ", " & def_00_Volume & " AS fkStartCue" _
            & ", " & def_00_Volume & " AS fkEndCue" _
            & ", " & def_00_Volume & " AS fkNextCue" _
            & ", " & def_00_Volume & " AS fkFadeCue" _
            & ", " & def_00_Format _
            & " From " & defTblVoice _
            & " WHERE " & def_00_ID & " > 0"
            
            ' 12=search
            ' 13=select
            
            ' 19=sound format ' added 20120611
            
    voiceQuerySurfer = query
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceQuerySurfer: " & Err.Number)
End Function




Public Function voiceQueryJinglesPalette(groupID As Long, radioID As Integer)
On Error GoTo ErrorHandler
    
    Dim query As String
    
    query = "select top 20 " & def_00_Title _
            & ", " & def_00_MSLength _
            & ", " & def_00_ID _
            & ", " & def_00_Volume _
            & " From " & defTblVoice
            If groupID > 0 Then
                query = query & " Where " & def_00_VoiceGroup & " = " & groupID
                query = query & " AND (" & def_00_RadioID & " = " & radioID & " OR " & def_00_RadioID & " = 0)"
            Else
                query = query & " WHERE (" & def_00_RadioID & " = " & radioID & " OR " & def_00_RadioID & " = 0)"
                If Len(QUERY_voiceGroup_CAT_VIS) > 0 Then query = query & " AND " & def_00_VoiceGroup & " NOT IN (" & QUERY_voiceGroup_CAT_VIS & ")"
            End If
                
            query = query & " Order By " & def_00_ID & " DESC"
    
    voiceQueryJinglesPalette = query
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "voiceQueryJinglesPalette: " & Err.Number)
End Function





'***********************************************************************************************************
'***********************************************************************************************************
'*** VOICE MODIFY
'***********************************************************************************************************
'***********************************************************************************************************
Public Sub voiceUpdateVoiceDatabase(dataID As Long, v_00_Title As String, v_00_MSLength As Long, v_03_RecordModifyMode As String, Optional voiceText As String)
On Error GoTo ErrorHandler
    
    Dim query As String
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Exit Sub
    End If
    
    query = "UPDATE " & defTblVoice & " SET "
    If Len(v_00_Title) > 0 Then query = query & def_00_Title & " = '" & v_00_Title & "', "
    If v_00_MSLength <> -1 Then query = query & def_00_MSLength & " = " & v_00_MSLength & ", "
    query = query & def_03_RecordModifyDate & " = " & NormalToUnix(Now, "voiceUpdateVoiceDatabase") & ", "
    query = query & def_03_RecordModifyComputer & " = '" & setDatabaseTextFieldNews(defComputerName, 0) & "', "
    query = query & def_03_RecordModifyMode & " = '" & v_03_RecordModifyMode & "', "
    query = query & def_03_RecordModifyUser & " = " & currentUserID
    
    If Len(voiceText) > 0 Then query = query & ", " & def_01_Text & " = '" & setDatabaseTextFieldNews(voiceText, 0) & "'"
    
    query = query & " where " & def_00_ID & " = " & dataID
    
    executeQuery_SQL "songs", query
           '
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("recorder", "voiceUpdateVoiceDatabase: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub


Public Sub updateSelectedDatabase(selFlag As String, selTable As String, selIDField As String, dataID As Long, v_00_Title As String, v_00_MSLength As Long, v_03_RecordModifyMode As String, Optional voiceText As String)
On Error GoTo ErrorHandler
    
    Dim query As String
    
    ' check frm42NETDatabase.conSQLSongs
    If checkSQLDatabase("songs") = False Then
        Exit Sub
    End If
    
    query = "UPDATE " & selTable & " SET "
    If Len(v_00_Title) > 0 Then query = query & def_00_Title & " = '" & v_00_Title & "', "
    If v_00_MSLength <> -1 Then query = query & def_00_MSLength & " = " & v_00_MSLength & ", "
    query = query & def_03_RecordModifyDate & " = " & NormalToUnix(Now, "updateSelectedDatabase") & ", "
    query = query & def_03_RecordModifyComputer & " = '" & setDatabaseTextFieldNews(defComputerName, 0) & "', "
    query = query & def_03_RecordModifyMode & " = '" & v_03_RecordModifyMode & "', "
    query = query & def_03_RecordModifyUser & " = " & currentUserID
    
    If Len(voiceText) > 0 Then query = query & ", " & def_01_Text & " = '" & setDatabaseTextFieldNews(voiceText, 0) & "'"
    
    query = query & " where " & selIDField & " = " & dataID
   
    'Debug.Print query
    executeQuery_SQL "songs", query
           '
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("recorder", "updateSelectedDatabase: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub



'**********************************************************************************************************
'**********************************************************************************************************
'***
'**********************************************************************************************************
'**********************************************************************************************************


'**********************************************************************************************************
'**********************************************************************************************************
'*** CLX
'**********************************************************************************************************
'**********************************************************************************************************
'*** used in Surfer, PlaylistEditor, SimpleCLX: GetCLXGroups
'***
Public Function clxGroupQuery() As String
    Dim query As String
        
    query = "SELECT " & defCLXGroupsID & ", "
    query = query & defCLXGroupsTitle & ", "
    query = query & defCLXGroupsOrder & ", "
    query = query & defCLXGroupsPicture & ", "
    query = query & defCLXGroupsRdsText & ", "
    query = query & defCLXGroupsOwnRadio '& ", "
    query = query & " FROM " & defTblCLXGroups
    query = query & " WHERE " & defMetaDataForeignKeyTable_Deleted & " = 0"
    
    If Len(QUERY_clxGroup_CAT_VIS) > 0 Then query = query & " AND " & defCLXGroupsID & " NOT IN (" & QUERY_clxGroup_CAT_VIS & ")"
        
    query = query & " ORDER BY " & defCLXGroupsTitle & " ASC"
    clxGroupQuery = query
    
End Function


'Public Const defTblCLXGroups As String = "strCLXGroup"
'Public Const defCLXGroupsID As String = "ID"
'Public Const defCLXGroupsTitle As String = "title"
'Public Const defCLXGroupsOrder As String = "gOrder"
'Public Const defCLXGroupsPicture As String = "gPicture"
'Public Const defCLXGroupsRdsText As String = "rdsText"
'Public Const defCLXGroupsOwnRadio As String = "ownRadio"
'Public Const defCLXGroupsElse01 As String = "else01"
'Public Const defCLXGroupsElse02 As String = "else02"
'Public Const defCLXGroupsElse03 As String = "else03"
'Public Const defCLXGroupsElse04 As String = "else04"
'Public Const defCLXGroupsElse05 As String = "else05"
'Public Const defCLXGroupsElse06 As String = "else06"
'Public Const defCLXGroupsElse07 As String = "else07"
'Public Const defCLXGroupsElse08 As String = "else08"
'Public Const defCLXGroupsElse09 As String = "else09"
'Public Const defCLXGroupsElse10 As String = "else10"

Public Function clxQuerySurfer() As String
On Error GoTo ErrorHandler
    
    Dim query As String
        
        query = "select " _
                & defCLXCompID & ", " _
                & defCLXCompTitle & " AS sysCompilation, " _
                & defCLXCompGroupID & ", " _
                & defCLXCompGroupTitle & ", " _
                & defCLXCompBeginningID1 & ", " & defCLXCompBeginningTitle1 & ", " _
                & defCLXCompBeginningID2 & ", " & defCLXCompBeginningTitle2 & ", " _
                & defCLXCompUnderlayID & ", " & defCLXCompUnderlayTitle & ", " _
                & defCLXCompEndingID1 & ", " & defCLXCompEndingTitle1 & ", " _
                & defCLXCompEndingID2 & ", " & defCLXCompEndingTitle2 & ", " _
                & defCLXCompBreakID & ", " & defCLXCompBreakTitle & ", " _
                & defCLXCompUnderlayVolume & ", " _
                & defCLXCompID & " as F_LEN_BEG1, " & defCLXCompID & " as F_LEN_BEG2, " _
                & defCLXCompID & " as F_LEN_UND, " _
                & defCLXCompID & " as F_LEN_END1, " & defCLXCompID & " as F_LEN_END2, " _
                & defCLXCompID & " as F_LEN_BRE, " & defCLXCompID & " AS sysLength, " _
                & defCLXCompTitle & " AS fk1FirstDay, " _
                & defCLXCompTitle & " AS fk2LastDay, " _
                & defCLXCompTitle & " AS fk3DeleteDay, " _
                & defCLXCompTitle & " AS fk4Searched, " _
                & defCLXCompTitle & " AS fk5Selected, " _
                & defCLXCompReferenceLength _
                & " FROM " & defTblCLXCompositions _
                & " WHERE " & defCLXCompID & " > 0 AND (" & defCLXCompCode & " NOT LIKE '%DEL|%' OR compCode IS NULL)"
               
                '24 fistday
                '25 lastday
                '26 deleteday
                '27 searched
                '28 selected
                '29 reference length
        
         '5=beg title
         '9=und title
         '11=ending title
         '15=breking title
         '16=volume
         
        ' fake columns are 17-23, beg(17), und(19), end(20), short time total(23)
        
    clxQuerySurfer = query

Exit Function
ErrorHandler:
    Call ErrorLogWrite("recorder", "clxQuerySurfer: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function


'**********************************************************************************************************
'**********************************************************************************************************
'*** RADIO CBO
'**********************************************************************************************************
'**********************************************************************************************************
'*** SimpleCLX: Calendar load
'*** PlaylistEditor
'*** AdminTools: initNewsSettings_Common_1, frmOptions_Archiving load, initAdDayStructuresRadios, frmSettings_RDS load, frm42Archiver load
'*** Player: startPlayer

Public Function getRadiosToCBO(cbo As ComboBox) As Integer
10    On Error GoTo ErrorHandler
         
          Dim i As Long
          Dim thisRadio As String
          Dim thisID As Integer
          Dim radioCount As Integer
           
20        With cbo
30            .Clear
40            For i = 1 To UBound(radioTitleArray)
50                thisRadio = getAvailableElementString(radioTitleArray, CLng(i))
60                If Len(thisRadio) > 0 Then
70                    If getAvailableElementBoolean(radioArray_VIS, i) = True Then
80                        .AddItem thisRadio
90                        .ItemData(.newIndex) = i
100                       radioCount = radioCount + 1
110                   End If
120               End If
130           Next i
140       End With
          
150       getRadiosToCBO = radioCount

160   Exit Function
ErrorHandler:
170       Call ErrorLogWrite("ERR", "getRadiosToCBO: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function
