```csharp
using System;
using System.Data;
using System.Data.Common;
using Microsoft.Data.SqlClient;
using System.IO;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComDB
    {
        public static string defAdoMode;
        public static string defAdoServer;
        public static string defAdoInstance;
        public static int defAdoServerAltenative;
        public static string defAdoMasterLogin;
        public static string defAdoMasterPassword;
        public static bool defForceDisableDatabaseActions;
        public static bool settingsIsLocal;

        public static string dbpStructures;
        public static string dbpMain;
        public static string dbpNews;
        public static string dbpCommercials;
        public static string dbpNewMedia;
        public static string dbpErrors;
        public static string dbpAirLog;
        public static string dbpProgram;
        public static string dbpPlayer;
        public static string dbpProfiles;

        public static string defAccountNumber;

        public const string defLicenceInfoDatabase = "strLicenceInfo";
        public const string defLicenceInfoCustomerNR = "customerNR";
        public const string defLicenceInfoCreated = "t_created";
        public const string defLicenceInfoComputerName = "t_computer";

        public static void SetDBP()
        {
            try
            {
                dbpStructures = "erutcurts";
                dbpMain = "esabatad";
                dbpNews = "swen";
                dbpCommercials = "slaitremmoc";
                dbpNewMedia = "aidemwen";
                dbpErrors = "srorre";
                dbpAirLog = "golria";
                dbpProgram = "margorp";
                dbpPlayer = "reyalp";
                dbpProfiles = "seliforpoidar";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setDBP: {ex.Message}");
            }
        }

        public static void ReadIniDefaultLanguage()
        {
            try
            {
                // defCommonSettingsLanguage = defCommonPath & "\data\42SettingsLanguage.ini"
                // defSelectedLanguageCode = Trim$(sReadINI("Language", "Default", defCommonSettingsLanguage))
                
                // if (string.IsNullOrEmpty(defSelectedLanguageCode))
                // {
                //     defSelectedLanguageCode = "en";
                //     sWriteINI2("Language", "Default", defSelectedLanguageCode, defCommonSettingsLanguage);
                // }
                
                // if (defSelectedLanguageCode == "hu")
                // {
                //     defLanguage = 0;
                //     setLanguage(defLanguage);
                // }
                // else
                // {
                //     defLanguage = 1;
                //     setLanguage(defLanguage);
                // }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"readIniDefaultLanguage: {ex.Message}");
            }
        }

        public static void ReadIniDatabase()
        {
            try
            {
                // if (!sFileExist2(defCommonSettingsDatabase))
                // {
                //     MessageBox.Show(sysCaptions_common_warning[9], "42NET", MessageBoxButtons.OK, MessageBoxIcon.Critical);
                //     Environment.Exit(0);
                // }
                
                // defAdoMode = sReadINI("Database", "Mode", defCommonSettingsDatabase).Trim();
                if (defAdoMode != "mssql" && defAdoMode != "access")
                    defAdoMode = "access";
                
                // defAdoServerAltenative = checkNumeric(sReadINI("Database", "Server", INIFileNameCommon));
               
                if (defAdoServerAltenative > 1)
                {
                    // defAdoServer = sReadINI("Database", $"Server{defAdoServerAltenative}", defCommonSettingsDatabase).Trim();
                    // defAdoInstance = sReadINI("Database", $"Instance{defAdoServerAltenative}", defCommonSettingsDatabase).Trim();
                }
                else
                {
                    // defAdoServer = sReadINI("Database", "Server", defCommonSettingsDatabase).Trim();
                    // defAdoInstance = sReadINI("Database", "Instance", defCommonSettingsDatabase).Trim();
                }
                
                // defAdoMasterLogin = sReadINI("Database", "MasterLogin", defCommonSettingsDatabase).Trim();
                // defAdoMasterPassword = sReadINI("Database", "MasterPassword", defCommonSettingsDatabase).Trim();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"readIniDatabase: {ex.Message}");
            }
        }

        public static string ShowAdoError(long selErrorNR, string selErrorString)
        {
            try
            {
                string str = "";
                bool disableDatabaseActions = false;
                
                switch (selErrorNR)
                {
                    case 3706:
                        str = "SQL SERVER: Please check Native Client Options (Provider not found)";
                        disableDatabaseActions = true;
                        break;
                    case -2147467259:
                        if (defAdoMode == "access")
                        {
                            str = "Database is corrupted. Please contact system administrator!";
                        }
                        else
                        {
                            str = "SQL SERVER: Error Locating SQL Server/Instance";
                        }
                        disableDatabaseActions = true;
                        break;
                    case -2147217843:
                        str = "SQL SERVER: sikertelen hitelesítése";
                        break;
                    default:
                        str = $"AdoError: {selErrorNR}  {selErrorString}";
                        break;
                }
                
                // if (defApplicationName == "AdminTools")
                // {
                //     var ans = MessageBox.Show(str, "AdminTools", MessageBoxButtons.OK, MessageBoxIcon.Critical);
                //     
                //     if (ans == DialogResult.OK)
                //     {
                //         CloseConnection("songs", true);
                //         CloseConnection("structure", true);
                //         CloseConnection("commercials", true);
                //         CloseConnection("news", true);
                //         CloseConnection("playlist", true);
                //         CloseConnection("airlog", true);
                //     }
                //     settingsIsLocal = true;
                //     defForceDisableDatabaseActions = disableDatabaseActions;
                // }
                
                ErrorLogWrite("ERR", str);
                return str;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"showAdoError: {ex.Message}");
                return "";
            }
        }

        public static void RollBackSelectedTransaction(string databaseIS)
        {
            try
            {
                // switch (databaseIS)
                // {
                //     case "structure":
                //         frm42NETDatabase.conSQLStructures.RollbackTrans();
                //         break;
                //     case "playlist":
                //         frm42NETDatabase.conSQLPlaylist.RollbackTrans();
                //         break;
                // }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"rollBackSelectedTransaction: {ex.Message}");
            }
        }

        public static void InitThisAdoConnection(string databaseIS)
        {
            try
            {
                // switch (databaseIS)
                // {
                //     case "master":
                //         frm42NETDatabase.conSQLMaster = new SqlConnection();
                //         break;
                //     case "songs":
                //         frm42NETDatabase.conSQLSongs = new SqlConnection();
                //         break;
                //     case "structure":
                //         frm42NETDatabase.conSQLStructures = new SqlConnection();
                //         break;
                //     case "commercials":
                //         frm42NETDatabase.conSQLCommercials = new SqlConnection();
                //         break;
                //     case "news":
                //         frm42NETDatabase.conSQLNews = new SqlConnection();
                //         break;
                //     case "playlist":
                //         frm42NETDatabase.conSQLPlaylist = new SqlConnection();
                //         break;
                //     case "airlog":
                //         frm42NETDatabase.conSQLAirLog = new SqlConnection();
                //         break;
                //     case "player":
                //         frm42NETDatabase.conSQLPlayer = new SqlConnection();
                //         break;
                //     case "local":
                //         frm42NETDatabase.conSQLLocal = new SqlConnection();
                //         break;
                //     case "songs-remote":
                //         frm42NETDatabase.conSQLSongsRemote = new SqlConnection();
                //         break;
                //     case "structure-remote":
                //         frm42NETDatabase.conSQLStructuresRemote = new SqlConnection();
                //         break;
                //     case "commercials-remote":
                //         frm42NETDatabase.conSQLCommercialsRemote = new SqlConnection();
                //         break;
                //     case "news-remote":
                //         frm42NETDatabase.conSQLNewsRemote = new SqlConnection();
                //         break;
                //     case "playlist-remote":
                //         frm42NETDatabase.conSQLPlaylistRemote = new SqlConnection();
                //         break;
                //     case "airlog-remote":
                //         frm42NETDatabase.conSQLAirLogRemote = new SqlConnection();
                //         break;
                // }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"initThisAdoConnection: {ex.Message}");
            }
        }

        public static void CloseAdoConnections(bool toCloseMaster, bool toCloseSongs, 
            bool toCloseStructures, bool toCloseCommercials, bool toCloseNews, 
            bool toClosePlaylist, bool toCloseAirLog, bool toDestroy)
        {
            try
            {
                if (toCloseMaster) CloseConnection("master", toDestroy);
                if (toCloseSongs) CloseConnection("songs", toDestroy);
                if (toCloseStructures) CloseConnection("structure", toDestroy);
                if (toCloseCommercials) CloseConnection("commercials", toDestroy);
                if (toCloseNews) CloseConnection("news", toDestroy);
                if (toClosePlaylist) CloseConnection("playlist", toDestroy);
                if (toCloseAirLog) CloseConnection("airlog", toDestroy);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"closeAdoConnections: {ex.Message}");
            }
        }

        public static void CloseConnection(string databaseIS, bool toDestroy)
        {
            try
            {
                // switch (databaseIS)
                // {
                //     case "master":
                //         if (frm42NETDatabase.conSQLMaster?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLMaster.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLMaster = null;
                //         break;
                //     case "songs":
                //         if (frm42NETDatabase.conSQLSongs?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLSongs.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLSongs = null;
                //         break;
                //     case "structure":
                //         if (frm42NETDatabase.conSQLStructures?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLStructures.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLStructures = null;
                //         break;
                //     case "commercials":
                //         if (frm42NETDatabase.conSQLCommercials?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLCommercials.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLCommercials = null;
                //         break;
                //     case "news":
                //         if (frm42NETDatabase.conSQLNews?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLNews.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLNews = null;
                //         break;
                //     case "playlist":
                //         if (frm42NETDatabase.conSQLPlaylist?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLPlaylist.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLPlaylist = null;
                //         break;
                //     case "airlog":
                //         if (frm42NETDatabase.conSQLAirLog?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLAirLog.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLAirLog = null;
                //         break;
                //     case "player":
                //         if (frm42NETDatabase.conSQLPlayer?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLPlayer.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLPlayer = null;
                //         break;
                //     case "local":
                //         if (frm42NETDatabase.conSQLLocal?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLLocal.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLLocal = null;
                //         break;
                //     case "songs-remote":
                //         if (frm42NETDatabase.conSQLSongsRemote?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLSongsRemote.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLSongsRemote = null;
                //         break;
                //     case "structure-remote":
                //         if (frm42NETDatabase.conSQLStructuresRemote?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLStructuresRemote.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLStructuresRemote = null;
                //         break;
                //     case "commercials-remote":
                //         if (frm42NETDatabase.conSQLCommercialsRemote?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLCommercialsRemote.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLCommercialsRemote = null;
                //         break;
                //     case "news-remote":
                //         if (frm42NETDatabase.conSQLNewsRemote?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLNewsRemote.Close();
                //         if (toDestroy) frm42NETDatabase.conSQLNewsRemote = null;
                //         break;
                //     case "playlist-remote":
                //         if (frm42NETDatabase.conSQLPlaylistRemote?.State == ConnectionState.Open)
                //             frm42NETDatabase.conSQLPlaylistRemote.Close();
                //         if (toDestroy) frm42NETDatabase
