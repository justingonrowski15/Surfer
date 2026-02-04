
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComDefinitionsNewMedia
    {
        // ftp
        public static bool m_GettingDir;

        // ftp common
        public static int defFTPRadioID;
        public static string defFTPRadio;

        public static string defFTPHost;
        public static string defFTPUserName;
        public static string defFTPPassword;

        public static int defFTPPort;
        public static int defFTPTimeout;

        public static int defFTPpassiveMode;

        public static int defFTPSetDirectoryTimer;
        public static int defFTPUploadTimer;

        // ftp orm common
        public static string defFTPHost_ORM;
        public static string defFTPUserName_ORM;
        public static string defFTPPassword_ORM;

        public static int defFTPPort_ORM;
        public static int defFTPTimeout_ORM;

        public static int defFTPpassiveMode_ORM;

        public static int defFTPSetDirectoryTimer_ORM;
        public static int defFTPUploadTimer_ORM;

        public static int defDefaultNMVoiceGroup;
        public static int defDefaultNMRecordGroup;

        // enabled
        public static int defFTPOnAirEnabled;
        public static int defFTPNewsEnabled;
        public static int defFTPTVNewsEnabled;
        public static int defFTPCommercialsEnabled;

        public static int defFTPMePicPerfEnabled;

        // update period
        public static int defFTPOnAirUpdatePeriod;
        public static int defFTPNewsUpdatePeriod;
        public static int defFTPTVNewsUpdatePeriod;
        public static int defFTPCommercialsUpdatePeriod;

        public static string defFTPMePicPerfUpdateTime;

        public static string defRemoteNewsListPath;
        public static string defRemoteNewsThumbnailImagesPath;
        public static string defRemoteNewsMainImagesPath;

        // on air
        public static string defRemoteOnAirFilePath;
        public static string defRemoteOnAirPresentersImagesPath;
        public static string defRemoteOnAirShowsImagesPath;
        public static string defRemoteOnAirPerformersImagesPath;

        public static int defFTPOnAirShowSignals;
        public static int defFTPOnAirShowVoices;
        public static int defFTPOnAirShowCLX;
        public static int defFTPOnAirShowMp3;

        public static string defOnAirNowFile;
        public static string defOnAirUpload10;

        // tv news
        public static string defTVNewsFilesPath;

        // orm
        public static string defRemoteXmlPath_ORM;

        // Web
        public static string defWebUrl;
        public static string defWebScriptsDirectory;

        public static string defWebSoundStreamUrl;   // added 090726, represents remote path of interviews.... path+year

        // MySQL
        public static string defMySQL_Host;
        public static string defMySQL_User;
        public static string defMySQL_Password;
        public static string defMySQL_Database;

        // use MySQL in programs
        public static int defMySQL_UseIn_News;   // update news from News

        // MySQL tables news
        public static string defMySQL_NewsTableField_TableName;
        
        public static string defMySQL_NewsTableField_ID;
        public static string defMySQL_NewsTableField_NewsID;
        public static string defMySQL_NewsTableField_Created;
        public static string defMySQL_NewsTableField_Updated;
        public static string defMySQL_NewsTableField_ValidFrom;
        public static string defMySQL_NewsTableField_ValidTo;
        public static string defMySQL_NewsTableField_NewsGroup;
        public static string defMySQL_NewsTableField_NewsCategory;
        public static string defMySQL_NewsTableField_Editor;
        
        public static string defMySQL_NewsTableField_NewsTitle;
        public static string defMySQL_NewsTableField_NewsLead;
        public static string defMySQL_NewsTableField_NewsText;
        public static string defMySQL_NewsTableField_NewsExtendedText;
        public static string defMySQL_NewsTableField_NewsPermitted;
        public static string defMySQL_NewsTableField_NewsIsTopNews;
        
        public static string defMySQL_NewsTableField_NewsInterviewTitle;
        public static string defMySQL_NewsTableField_NewsInterviewID;
    }
}

