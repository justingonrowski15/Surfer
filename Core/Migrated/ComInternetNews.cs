
using System;
using System.Data;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComInternetNews
    {
        // ftp
        public static bool m_GettingDir;

        public static bool Enabled;

        public static string defFTPHost;
        public static string defFTPUserName;
        public static string defFTPPassword;
        public static string defLocalNewsListFile;
        public static string defRemoteNewsListFile;

        public static string defRemoteNewsThumbnailImagesPath;
        public static string defRemoteNewsMainImagesPath;

        public static int defFTPRadioID;
        public static string defFTPRadio;

        public static int defFTPNewsEnabled;

        public static int defFTPNewsLast;
    }
}

