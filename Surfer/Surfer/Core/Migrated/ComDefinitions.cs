```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComDefinitions
    {
        public static bool defCheckHKey;
        public static string defComputerName;
        public static string defComputerNameNormal_LowCase; // thisComputerName_Normal_LowCase

        public static string thisHostNameOrIP;

        public static int defLanguage;
        public static string defSelectedLanguageCode; // added 20120901

        // prevent updating if alredy updates
        public static bool isUpdating;

        public static string defApplicationPath;
        public static string defCommonPath;
        public static bool commonPathFailed;

        public static bool AdSoundAddNew; // commercials

        public static int defButton_DisableAeroplane; // added 20150215
        public static int defButton_DisableFlowChange;

        public static string defLocalDumpPath;

        public static string defApplicationName;
        public static int defApplicationID;
        public static int defApplicationShortName;

        public static string defAppBuild;

        public static int defEnableLocalPlay;

        public static string defLocalPlayPath;
        public static bool defIsInLocalPathMode;

        public static long localPathModeTime;
        public static long serverPathModeTime;

        public static string defCommonRemotePath;

        public static int defVolumeCoeff_50_100;

        public static bool adminUser;
        public static bool adminPasswordUsed;

        public static string defAutoLogin;
        public static bool defIsAutoStarted; // survserver

        public static long currentUserID;
        public static string currentUser;
        public static string currentLogin;
        public static long currentVoiceGroupID; // added 20101222 for friss

        public static long currentLoginSessionID; // added 20120128 for administraing current logins
        public static string currentLoginServerPort;

        public static long currentUserRadioOwner;

        public static int defAutoBackupOnExit;
        public static string defEnabledSyncHost;

        public static long defEncoderSampleRate;
        public static int defEncoderBitrate;
        public static int defEncoderMode;
        public static string defEncoderType;

        public static string defLogo;

        public static int defListenPortLog;

        //***********************************************************************************
        //** PATHS
        //***********************************************************************************
        public static string defCommonDataPath;
        public static string defLogPath;
        public static string defCommonSettingsLanguage;

        // ARCH
        public static string defArchivingPath_Songs;
        public static string defArchivingPath_Jingles;
        public static string defArchivingPath_Voices;
        public static string defArchivingPath_Commercials;

        public static string defArtistPicturePath;
        public static string defSongPicturePath;
        public static string defVoicePicturePath;

        public static string defUserPicturePath;
        public static string defUserPictureSourcePath;
        public static string defLanguagesXMLPath;

        public static string defLPSettingsPath;

        public static string defCurrentVersionPath;

        // log
        public static string defSaveFileLogPath;

        public static string defPlaylistPath;
        public static string defPlaylistExtension;

        public static string defPlaylistUpdatePath;
        public static string defNewsUpdatePath;

        public static string defPrepPlaylistPath;

        public static string defPlaylistTemplatePath;
        public static string defPlaylistTMPlistPath;
        public static string defPlaylistBackupPath;

        public static string defTimingFile;
        public static string defTimingIndexFile;

        public static string defShedulePath;
        public static string defSheduleExt;

        public static string defCommercialsTemplatePath;
        public static string defCommercialsPlayerLogPath;
        public static string defCommonSettingsCommercials;
        public static int defAdTemplateFixed;

        public static string defCommonSettingsNewMedia;
        public static string defCommonSettingsNewMediaTMP;

        public static string defCommonSettingsPlayer;
        public static string defCommonSettingsSelector;

        public static string defCommonSettingsBackup;
        public static string defCommonSettingsArchiving;
        public static string defCommonSettingsSurfer;

        public static string defCommonSettingsMode;

        public static string defCommonSettingsEditor;

        public static string defCommonSettingsNews;

        public static string defCommonSettingsRDS;

        public static string defCommonSettingsNMHH;

        public static string defCommonSettingsDatabase;

        public static string defCommonSettingsSwitchOut;

        public static string defCommonSettingsPlayoutChange;

        public static string defCommonSettingsStreamer;

        public static string defDatabaseResourcesPath;

        public static string defNewsSchedulePath;
        public static string defNewsScheduleExt;

        public static string defProfilesDatabase;

        public static string defDatabaseBackupPath;

        // sound browser initial path
        public static string defSoundBrowserPath;

        public static string defMp3Path;

        // playing paths
        public static string defSongPath;
        public static string defSignalPath;
        public static string defCommercialPath;
        public static string defVoicePath;
        public static string defTeaserPath;
        public static string defExportPath;

        public static int defVoiceShowItemCount;

        // playing extensions
        public static string defSongExt;
        public static string defSignalExt;
        public static string defCommercialExt;
        public static string defVoiceExt;

        // external voice
        public static string defExtAppPath;
        public static string defExtSoundPath;
        public static string defExtVoiceDatabase;
        public static string defExtVoicePath;
        public static string defExtVoiceExt;

        public static bool defExtVoiceExist;

        //***********************************************************************************
        //** OPTIONS
        //***********************************************************************************
        public static int defSndCrd1;
        public static int defSndCrd2;
        public static int defSndCrd3;
        public static int defSndCrdPFL;
        public static int defMainVolume;
        public static int defSetTracksVolumeTo0dB; // added 201104 for digital 0db output

        public static int defEnhanceAds; // added 20110901 for plaza
        public static int defEnhanceAdsVolume; //0-100=max
        public static int defEnhanceOtherVolume; //0-100=max

        public static int defSndCrdJingles;

        public static int defCheckExisting;
        public static int defScrollable;

        public static int defEnablePFL;

        //***********************************************************************************
        //** OPTIONS - PLAYER COMMON: BUTTONS, JINGLES LINKED TO
        //***********************************************************************************

        public static int defButton_CrossFade;
        public static int defButton_Play;
        public static int defButton_DisablePlayB;

        public static int defDeviceDepedsOfPreviousTrackInFlowMode;

        public static int defCommercialsAccessMode;

        public static string defJinglesLinkTo;

        public static int defIPMode;

        //************************************************************************************
        //**  values
        //************************************************************************************
        public static int defSongFadeout; //3000
        public static int defSongFadeoutOnStoppedXPlay; // may be 500

        public static double defSongNextFadeOutDiff; // 0.2

        // first CLX item after beginning
        public static int defCLXInTime;
        // next CLX item
        public static int defNextCLXInTime;
        public const int defCLXOutTime = 200; // will help clear clx track at the end of track
        public static double CLXOutTimeSec;
        public static long defDuckTime;

        public static int defSignalCollision;

        //*************************************************************************
        //*************************************************************************
        public static long defArchVoiceGroup;
        //*************************************************************************
        //*************************************************************************

        //*************************************************************************
        //*************************************************************************
        //** database
        //*************************************************************************
        //*************************************************************************
        public static string defPlayerDatabase;
        public static string defStructureDatabase;

        public static string defSongDatabase;
        public static string defCommercialDatabase;

        public static string defAdMainDatabase;

        public static string defNewsMainDatabase;

        public static string defPlaylistDatabase;
        public static string defAirLogDatabase;

        public static string defSongDatabaseLocalSelection;
        public static string defSelectorLogPath;

        public static string defSelectorDatabase;
        public static string defSelectorDatabaseLocalSelection;

        // selected CLX group
        public static long defSelectedAdCLXGroup;
        public static int defDisableRefreshAds;

        // news from 2013.05.01
        public static bool isNewsStructureNew;

        // author table
        public const string defSongAuthWebID = "webID";
        public const string defSongAuthElse01 = "else01";
        public const string defSongAuthElse02 = "else02";
        public const string defSongAuthElse03 = "else03";
        public const string defSongAuthElse04 = "else04";
        public const string defSongAuthComment = "comment"; //!!! NEW

        // media table
        public const string defSongMediaTableStockID = "stockID";
        public const string defSongMediaTableType = "mediaType";
        public const string defSongMediaPerformer1 = "performer1ID";
        public const string defSongMediaPerformer2 = "performer2ID";
        public const string defSongMediaYear = "pYear";
        public const string defSongMediaPublisher = "publisher";
        public const string defSongMediaWebID = "webID";
        public const string defSongMediaElse01 = "else01";
        public const string defSongMediaElse02 = "else02";
        public const string defSongMediaElse03 = "else03";
        public const string defSongMediaElse04 = "else04";
        public const string defSongMediaComment = "comment";

        // publisher table
        public const string defSongPublWebID = "webID";
        public const string defSongPublElse01 = "else01";
        public const string defSongPublElse02 = "else02";
        public const string defSongPublElse03 = "else03";
        public const string defSongPublElse04 = "else04";
        public const string defSongPublComment = "comment";

        // performer table
        public const string defSongPerfSelected = "selected";
        public const string defSongPerfOntheAir = "ontheair";
        public const string defSongPerfOntheAirTime = "onairtime";
        public const string defSongPerfWebID = "webID";
        public const string defSongPerfElse01 = "else01";
        public const string defSongPerfElse02 = "else02";
        public const string defSongPerfElse03 = "else03";
        public const string defSongPerfElse04 = "else04";
        public const string defSongPerfComment = "comment"; //!!! NEW
        public const string defSongPerfGroup = "groupID"; // not used from 20110127, groups are stored in defTblMetaDataPerformerGroup defSongPerfGroupCommand

        // preformer group   // added 20110125
        public const string defSongPerfGroupCommand = "performers";
        public const string defSongPerfGroupElse01 = "else01";
        public const string defSongPerfGroupElse02 = "else02";
        public const string defSongPerfGroupElse03 = "else03";
        public const string defSongPerfGroupElse04 = "else04";
        public const string defSongPerfGroupComment = "comment";

        //*************************
        //** sound database
        //*************************

        // signal stuffs

        //**********************************************************
        //*** selector
        //**********************************************************
        public const string defSelectorStructureTable = "strSelStructures";
        public const string defSelectorStructureID = "ID";
        public const string defSelectorStructureName = "strName";
        public const string defSelectorStructureTableName = "strTable";
        public const string defSelectorStructureCreaUser = "cEditor";
        public const string defSelectorStructureUpdUser = "uEditor";
        public const string defSelectorStructureCreated = "created";
        public const string defSelectorStructureUpdated = "updated";

        //**********************************************************************************
        //**********************************************************************************
        //*** COMMERCIALS
        //**********************************************************************************
        //**********************************************************************************

        public const string defTblCommercial_old = "42AdOrders";
        public const string defTblCommercial = "t42AdOrders";
        public const string defCommercialID = "ID";

        // structures
        // radio
        public const string defTblRadios = "strRadios";
        public const string defRadioPrmID = "ID";
        public const string defRadioID = "radioID";
        public const string defRadioTitle = "title";
        public const string defRadioShTitle = "shTitle";

        public const string defRadioPlayerHost = "playerHost";
        public const string defRadioPlayerPort = "playerPort";
        public const string defRadioComment = "comment";

        // users table
        public const string defUserTable = "strUsers";
        public const string defUserTableID = "ID";
        public const string defUserName = "uName";
        public const string defUserLogin = "uLogin";
        public const string defUserPassword = "userpwd";
        public const string defUserCreated = "created";
        public const string defUserCurrent = "isCurrent";
        public const string defUserComment = "comment";

        // new fields 20111213
        public const string defUserUpdated = "updated";
        public const string defUserCreaUser = "creaUser";
        public const string defUserUpdUser = "updser";

        public const string defUserAccountExpires = "uExpires";
        public const string defUserAccountExpirationDate = "uExpirationDate";

        public const string defUserFirstName = "uFirstName";
        public const string defUserMiddleName = "uMiddleName";
        public const string defUserLastName = "uLastName";
        public const string defUserJobClassification = "uJobClassification";
        public const string defUserPrincipal = "uPrincipal";
        public const string defUserEmail = "uEmail";
        public const string defUserPhone = "uPhone";
        public const string defUserPhoneInternalExt = "uPhoneIntExt";
        public const string defUserMobilePhone = "uMobilePhone";
        public const string defUserCompanyMobilePhone = "uCompanyMobilePhone";
        public const string defUserStation = "uStation";
        public const string defUserOrganizationSection = "uOrgSection";
        public const string defUserOrganizationBuilding = "uOrgBuilding";
        public const string defUserOrganizationFloor = "uOrgFloor";
        public const string defUserOrganizationDoor = "uOrgDoor";
        public const string defUserUserGroupCommand = "uUserGroupCommand";

        public const string defUserForeignID = "foreignID"; // added 20130613
        public const string defUserNewsID = "newsID"; // added 20130613
        public const string defUserPictureExtension = "pictureExtension"; // added 20130613
        public const string defUserDeleted = "t_deleted"; // added 20130613

        // new tables 20111213 (fields from meta data foreign keys
        public const string defTblUserJobClassifications = "strUserJobClassifications";
        public const string defTblUserOrganizationSections = "strUserOrganizationSections";
        public const string defTblUserOrganizationBuildings = "strUserOrganizationBuildings";

        public const string defTblUserGroups = "strUserGro
