```csharp
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class ModDefinitionsNews
    {
        // Globális változók
        public static int defEnableLocalPlay;
        public static string defLocalPlayPath;

        public static int defOnlyLast1000_Voice;
        public static long[] defCompactJingleGroup = new long[4];
        public static int defCompactJinglesEnabled;
        public static string defCompactJingleCommand;

        public static string defCommonSettingsLanguage;
        public static string defSelectedLanguageCode;

        public static int defDisableCueEditorPeak;

        public static long currentUserRadioOwner;

        public static string defAutoLogin;
        public static bool defIsAutoStarted;

        public static bool AdSoundAddNew;
        public static int defRecordEncodeMode;

        public static long sSourceUnSelectedBgColor;
        public static long sSourceSelectedBgColor;

        public static bool newsAppLoaded;
        public static bool appLoginLoaded;

        public static int defVolumeCoeff_50_100;

        public static bool defCheckHKey;

        public static bool isUpdating;
        public static bool programIsLoaded;

        public const int defCLXOutTime = 200;

        public static string defCommonSettingsPlayer;
        public static string defCommonSettingsEditor;
        public static string defCommonSettingsSelector;

        public static string defCommonSettingsPath;
        public static string defApplicationSettingsPath;

        public static string defCommonRemotePath;

        public static string defArtistPicturePath;
        public static string defSongPicturePath;
        public static string defVoicePicturePath;

        // ARCH
        public static string defArchivingPath_Songs;
        public static string defArchivingPath_Jingles;
        public static string defArchivingPath_Voices;
        public static string defArchivingPath_Commercials;

        public static int defDebugmode;

        public static string defSongPath;
        public static string defSongExt;
        public static string defSignalPath;
        public static string defSignalExt;
        public static string defCommercialPath;
        public static string defCommercialExt;
        public static string defMp3Path;
        public static string defTeaserPath;

        public static int defLanguage;
        public static int defPlaylistSize;

        public static string defComputerName;
        public static string defApplicationName;
        public static string defAppBuild;
        public static int defApplicationID;

        public static int defAccessViaInternet;
        public static string defAccessRemotehost;

        public static int defRemoteAccess;
        public static string defCopyInterviewPath;
        public static int defDisableOnAir;

        public const string defRadioPlayerHost = "playerHost";
        public const string defRadioPlayerPort = "playerPort";

        public static long[] defReader = new long[3];
        public static double[] defReaderVowelRatio = new double[3];

        public static int defAutoBackupOnExit;
        public static string defCommonSettingsBackup;
        public static string defCommonSettingsArchiving;

        public static int defNewsListFontSize;
        public static double fontNewsSizeWidthCoeff;

        public static string defExternalXMLPath;
        public static int defExternalFontSize;
        public static string defExternalXMLFilter;

        public static int defShowMtiImages;

        public static long defMaxFreq;

        public static bool disableCBOclick;

        public static bool adminUser;
        public static bool adminDebugUser;

        public static long currentUserID;
        public static string currentUser;
        public static string currentLogin;

        public static long currentLoginSessionID;

        public static string currentLoginServerPort;

        public static string defApplicationPath;
        public static string defCommonPath;

        // external voice
        public static string defExtAppPath;

        public static string defExtSoundPath;
        public static string defExtVoiceDatabase;
        public static string defExtVoicePath;
        public static string defExtVoiceExt;

        public static bool defExtVoiceExist;

        public static string defCommonDataPath;

        public static string defCurrentVersionPath;

        public static string defLogPath;

        public static string defCommonSettingsMode;

        public static string defCommonSettingsNewMedia;

        public static string defCommonSettingsNews;

        public static long defSelectedAdCLXGroup;

        public static int defSndCrdPFL;

        public static int defRecorderSndCrd;
        public static int defRecorderInput;
        public static int defRecorderInputVolume;

        public static string defEncoderType;
        public static int defEncoderBitrate;
        public static long defEncoderSampleRate;
        public static int defEncoderMode;

        // fader start news
        public static int defFadeStartNews;
        public static int defFadeStartInverseNews;
        public static int defFadeStartPortNews;

        public static int defFadeStartInRecordNews;
        public static int defFadeStartInPlayNews;
        public static int defFadeStartInPflNews;

        public static int defFadeStartOutPflNews;
        public static int defFadeStartOutRecordNews;

        public static int defFadeStartDisableNewsRecord;

        // options
        public static int defCheckExisting;
        public static int defScrollable;
        public static int defShowError;
        public static int defPlaylistMode;

        // enviroment settings
        public static string selNewsPrefix;

        public static long selCLXGroup;

        public static long selCatID;

        public static int defShowPrefix;
        public static int defShowUserID;

        public static int defNoFNServer;

        public static int defEditSound;

        public static int defUseSpellCheck;
        public static int defLockAllHeadlines;

        public static int defNewsTextFontType;

        public static int defReadEnabled;
        public static int defNewsReadFontType;
        public static int defNewsReadFontSize;

        public static long defRecordFormLeftPosition;
        public static long defRecordFormTopPosition;
        public static long defRecordFormWidth;
        public static long defRecordFormHeight;

        public static long defStatisticInDispoFormLeftPosition;
        public static long defStatisticInDispoFormTopPosition;

        public static long defStatisticOnAirFormLeftPosition;
        public static long defStatisticOnAirFormTopPosition;

        public static long selVoiceGroupForRecord;
        public static long selVoiceGroupForInterviews;

        public static long defShowNewsItemCount;
        public static long defShowVoiceItemCount;

        public static int defShowActualNews;
        public static int defShowPlannedNews;
        public static int defShowLaterNews;
        public static int defShowDispoUse;

        public static int defShowActualVoices;

        public static int defBlocksOpened;
        public static int defDetailsOpened;

        public static int defNewsOrderBy;

        public static string defPrintDispoTopInfo;
        public static string defPrintDispoBottomInfo;

        public static int defPrintDispoShowBlockTitle;
        public static int defPrintDispoShowBlockTime;
        public static int defPrintDispoShowUserID;
        public static int defPrintDispoShowNewsTitle;
        public static int defPrintDispoShowNewsEditor;

        public static string defSaveDispoDocPath;

        public static string defPrintTMPPath;

        public static string defSoundBrowserPath;

        // common settings
        public static int defNewsValidity;

        // database stuffs
        public static string defNewsMainDatabase;
        public static string defSongDatabase;
        public static string defVoiceDatabase;
        public static string defAdMainDatabase;
        public static string defPlaylistDatabase;
        public static string defAirLogDatabase;
        public static string defPlayerDatabase;

        public static string defCommonSettingsDatabase;

        public static string defDatabaseBackupPath;
        public static string defNewsBackupPath;

        public static string defNewsCreateFilePath;

        // sound stuffs
        public static string defVoiceHead;
        public static string defVoicePath;
        public static string defVoiceExt;

        // shedule stuffs
        public static string defNewsSchedulePath;
        public static string defNewsScheduleExt;

        public static string defNewsUpdatePath;
        public static string defNewsUsePath;
        public static string defNewsChangePath;

        public static string defPlaylistTemplatePath;

        // program file for new dispo
        public static string defPlaylistPath;
        public static string defPlaylistExtension;

        // structure
        public static string defStructureHead;
        public static string defStructureDatabase;

        // first CLX item after beginning
        public static int defCLXInTime;
        // next CLX item
        public static int defNextCLXInTime;

        public static int defVUplayerSndCrd;
        public static int defVUSwitchSndCrd;
        public static int defVUPflSndCrd;
        public static int defVUVoiceSndCrd;
        public static int defVURecordSndCrd;

        public static int defVUplayerSndCrdInput;
        public static int defVUSwitchSndCrdInput;
        public static int defVUPflSndCrdInput;
        public static int defVUVoiceSndCrdInput;
        public static int defVURecordSndCrdInput;

        public static long defVuPositionX;
        public static long defVuPositionY;

        // news images
        public static string defNewsImagesPath;

        // images
        public static string defCommonSettingsImages;

        // TABLES
        // news feeds
        public const string defTblNews_old = "42NewsFeeds";
        public const string defTblNews = "t42NewsFeeds";
        public const string defNewsID = "ID";
        public const string defNewsUserIDNR = "userIDNR";
        public const string defNewsUserID = "userID";
        public const string defNewsGroupID = "newsGroupID";
        public const string defNewsTitle = "title";
        public const string defNewsHeadlineText = "textHeadline";
        public const string defNewsLeadText = "textLead";
        public const string defNewsText1 = "text1plain";
        public const string defNewsText2 = "text2plain";
        public const string defNewsText3 = "text3plain";
        public const string defNewsText4 = "text4plain";
        public const string defVoiceGroupID = "voiceGroupID";
        public const string defNewsSoundID1 = "soundID1";
        public const string defNewsSoundID2 = "soundID2";
        public const string defNewsSoundID3 = "soundID3";
        public const string defNewsSoundID4 = "soundID4";
        public const string defSoundAdded1 = "soundAdded1";
        public const string defSoundAdded2 = "soundAdded2";
        public const string defSoundAdded3 = "soundAdded3";
        public const string defSoundAdded4 = "soundAdded4";
        public const string defSoundReaderID1 = "readerID1";
        public const string defSoundReaderID2 = "readerID2";
        public const string defSoundReaderID3 = "readerID3";
        public const string defSoundReaderID4 = "readerID4";
        public const string defNewsInList = "inList";
        public const string defNewsOnInternet = "onInternet";
        public const string defNewsOnInternetFromDispo = "onInternetFromDispo";
        public const string defNewsOnTV = "onTV";
        public const string defNewsOnTVFromDispo = "onTVFromDispo";
        public const string defNewsIsPlanned = "isPlanned";
        public const string defNewsLastInDispo = "lastDispo";
        public const string defNewsImageThumbnail = "imageThumb";
        public const string defNewsImageMain = "imageMain";
        public const string defNewsValidFrom = "validFrom";
        public const string defNewsValidTo = "validTo";
        public const string defNewsCreated = "created";
        public const string defNewsUpdated = "updated";
        public const string defNewsCreaUser = "creaEditor";
        public const string defNewsUpdUser = "updEditor";

        public const string defNewsCategory = "newsCatID";
        public const string defNewsSubCategory = "newsSubCatID";

        public const string defNewsKey = "newsKey";

        public const string defNewsHeadlineSoundID1 = "headlineID1";
        public const string defNewsHeadlineSoundID2 = "headlineID2";
        public const string defNewsHeadlineSoundID3 = "headlineID3";
        public const string defNewsHeadlineSoundID4 = "headlineID4";

        public const string defNewsInterview = "itvSoundID";
        public const string defNewsInterviewTitle = "itvTitle";
        public const string defNewsInterviewPerson = "itvPerson";
        public const string defNewsSource = "newsSource";

        public const string defHeadlineSoundAdded1 = "headlineAdded1";
        public const string defHeadlineSoundAdded2 = "headlineAdded2";
        public const string defHeadlineSoundAdded3 = "headlineAdded3";
        public const string defHeadlineSoundAdded4 = "headlineAdded4";

        public const string defHeadlineSoundReaderID1 = "headlineReader1";
        public const string defHeadlineSoundReaderID2 = "headlineReader2";
        public const string defHeadlineSoundReaderID3 = "headlineReader3";
        public const string defHeadlineSoundReaderID4 = "headlineReader4";

        public const string defNewsRelSource = "refSource";

        public const string defNewsContID = "contID";
        public const string defNewsContUserID = "contUserID";

        public const string defNewsRadioID = "radioID";

        // news dispo
        public const string defTblNewsDispo_old = "42NewsDispo";
        public const string defTblNewsDispo = "t42NewsDispo";
        public const string defNewsDispoID = "ID";
        public const string defNewsDispoDay = "DispoDay";
        public const string defNewsDispoRadio = "Radio";
        public const string defNewsDispoBlockID = "BlockID";
        public const string defNewsDispoBlockTime = "BlockTime";
        public const string defNewsDispoBlockTitle = "BlockTitle";
        public const string defNewsDispoTitle = "n_Title";
        public const string defNewsDispoNewsID = "n_newsID";
        public const string defNewsDispoCategory = "n_Category";
        public const string defNewsDispoSoundID = "n_SoundID";
        public const string defNewsDispoHeadlineSoundID = "n_HeadlineSoundID";
        public const string defNewsDispoReaderID = "n_SoundReader";
        public const string defNewsDispoCommand = "n_Command";
        public const string defNewsDispoOrder = "n_Order";

        // news dispo archive
        public const string defTblNewsDispo_Archive_old = "42NewsDispoArchive";
        public const string defTblNewsDispo_Archive = "t42NewsDispoArchive";
        public const string defNewsDispoID_Archive = "ID";
        public const string defNewsDispoDay_Archive = "DispoDay";
        public const string defNewsDispoRadio_Archive = "Radio";
        public const string defNewsDispoBlockID_Archive = "BlockID";
        public const string defNewsDispoBlockTime_Archive = "BlockTime";
        public const string defNewsDispoBlockTitle_Archive = "BlockTitle";
        public const string defNewsDispoTitle_Archive
