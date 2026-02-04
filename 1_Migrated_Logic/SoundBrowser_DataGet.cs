
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modSoundBrowser_DataGet
    {
        public static long lastUpdated_Offset;
        public static long lastUpdated_UAC;
        public static long lastUpdated_Songs;
        public static long lastUpdated_Jingles;
        public static long lastUpdated_CLX;
        public static long lastUpdated_Voices;
        public static string QUERY_FastSearch;

        public static void GetRadiosToCBO()
        {
            try
            {
                // Kihagyva: UI logika (ComboBox)
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player getRadiosToCBO: {ex.Message}");
            }
        }

        public static void ImportAll()
        {
            try
            {
                // Üres implementáció
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player importSongs: {ex.Message}");
            }
        }

        public static void SetTableArray_Performers()
        {
            try
            {
                // performersArray = getAngleArray_Main("perf table", defTblMetaDataPerformer, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player setTableArray_Performers: {ex.Message}");
            }
        }

        public static void SetTableArray_Style()
        {
            try
            {
                // styleArray = getAngleArray_Main("style table", defTblMetaDataSongStyle, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player setTableArrays_Style: {ex.Message}");
            }
        }

        public static void SetTableArray_Category()
        {
            try
            {
                // songCategoryArray = getAngleArray_Main("cat table", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title);
                // catShortTitleArray = getAngleArray_Main("cat shorts", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defSongCategoryShortTitle);
                // catColorArray = getAngleArray_Main_Long("cat color", defTblMetaDataSongCategory, defMetaDataForeignKeyTable_ID, defSongCategoryColor);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player setTableArrays_Category: {ex.Message}");
            }
        }

        public static void SetTableArray_Language()
        {
            try
            {
                // langArray = getAngleArray_Main("lang table", defTblMetaDataLanguage, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player setTableArrays_Language: {ex.Message}");
            }
        }

        public static void SetTableArray_Tempo()
        {
            try
            {
                // tempoArray = getAngleArray_Main("tempo table", defTblMetaDataSongTempo, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player setTableArrays_Tempo: {ex.Message}");
            }
        }

        public static void SetArray_sYear()
        {
            try
            {
                // SQL query futtatás SqlConnection használatával
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player setArray_sYear: {ex.Message}");
            }
        }

        public static void SetArray_BPM()
        {
            try
            {
                // BPM tömb inicializálás
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player setArray_BPM: {ex.Message}");
            }
        }

        public static void SetTableArray_Publisher()
        {
            try
            {
                // publArray = getAngleArray_Main("publisher table", defTblMetaDataPublisher, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player setTableArrays_Publisher: {ex.Message}");
            }
        }

        public static void SetTableArray_Author()
        {
            try
            {
                // authorArray = getAngleArray_Main("author table", defTblMetaDataAuthor, defMetaDataForeignKeyTable_ID, defMetaDataForeignKeyTable_Title);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player setTableArrays_Author: {ex.Message}");
            }
        }

        public static string GetThisCollab(string collabCommand, long index)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(collabCommand))
                    return string.Empty;

                string[] collabCommandArray = collabCommand.Split('~');
                string resultString = string.Empty; // getAvailableElementString(collabCommandArray, index);
                
                if (string.IsNullOrEmpty(resultString))
                    resultString = "/";
                
                return resultString;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player getThisCollab: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetThisPerformer(long id)
        {
            try
            {
                // return getAvailableElementString(performersArray, id);
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player getThisPerformer: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetThisAuthor(long id)
        {
            try
            {
                // return getAvailableElementString(authorArray, id);
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player getThisAuthor: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetThisPublisher(long id)
        {
            try
            {
                // return getAvailableElementString(publArray, id);
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player getThisPublisher: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetThisCategory(int id)
        {
            try
            {
                // return getAvailableElementString(songCategoryArray, (long)id);
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player getThisCategory: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetThisStyle(int id)
        {
            try
            {
                // return getAvailableElementString(styleArray, (long)id);
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player getThisStyle: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetThisTempo(int id)
        {
            try
            {
                // return getAvailableElementString(tempoArray, (long)id);
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player getThisTempo: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetThisLanguage(int id)
        {
            try
            {
                // return getAvailableElementString(langArray, (long)id);
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Player getThisLanguage: {ex.Message}");
                return string.Empty;
            }
        }

        public static void GetSongCategory()
        {
            try
            {
                // if (getNrOfRadios == 1)
                //     GetSongCategory_NormalUser();
                // else
                //     GetSongCategory_AdminUser();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("OPT - ERR", $"GetSongCategory: {ex.Message}");
            }
        }

        private static void GetSongCategory_NormalUser()
        {
            try
            {
                // Kategória megjelenítés normal user számára
            }
            catch (Exception ex)
            {
                ErrorLogWrite("OPT - ERR", $"GetSongCategory_NormalUser: {ex.Message}");
            }
        }

        private static void GetSongCategory_AdminUser()
        {
            try
            {
                // Kategória megjelenítés admin user számára
            }
            catch (Exception ex)
            {
                ErrorLogWrite("OPT - ERR", $"GetSongCategory_AdminUser: {ex.Message}");
            }
        }

        public static string SongFlxQuery_Player()
        {
            try
            {
                string query = "SELECT md_00_Title AS Előadó, md_00_Title AS Dalcím, md_00_Version AS Verzió, " +
                               "md_01_ShortInfo AS Info, md_00_Title AS Hossz, md_00_Title AS Intro, " +
                               "md_00_Title AS Bpm, md_00_DataID, md_00_Perf1ID, md_00_Perf2ID, " +
                               "md_07_StartCue, md_07_Intro1, md_07_Intro2, md_00_ID, " +
                               "md_07_FadeCue, md_07_NextCue, md_07_EndCue, md_00_MSLength, " +
                               "md_03_RecordDate, md_03_RecordUser, md_03_RecordModifyUser, " +
                               "md_07_PrimCat, md_00_Year, md_00_Language, md_07_NoPlay, md_07_Style, " +
                               "md_07_Tempo, md_07_StartTempo, md_07_EndTempo, md_07_OpeningMode, " +
                               "md_07_ClosingMode, md_07_Fit, md_07_Bpm, md_00_Media, md_00_Publisher, " +
                               "md_00_Author1, md_00_Author2, md_00_Author3, md_00_Volume, " +
                               "md_07_LoopStart, md_07_LoopEnd, md_07_HookStart, md_07_HookEnd, " +
                               "md_07_HighCat, md_03_RecordDate as rd, md_03_RecordModifyDate, " +
                               "md_00_Title AS Lp, md_00_Title AS Te, md_00_Version as fksearch, " +
                               "md_01_Description, md_01_ShortInfo, md_07_PowerIntroID, " +
                               "md_07_PowerIntroPos, md_07_PowerIntroDuck, md_07_PowerIntroTitle, " +
                               "md_00_Perf3ID, md_00_CollabMode, md_00_Version as fkselected, " +
                               "md_00_FirstDay, md_00_LastDay, md_00_DayOfDeletion, md_00_Format, " +
                               "md_00_TitleTranslated, md_00_TitleAlt, md_00_TitleItem, " +
                               "md_00_Title AS fkAuthor, md_00_ExtID, md_00_DataID " +
                               "FROM dt42song WHERE md_00_DataID > 0";
                
                return query;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"songFlxQuery_Player {ex.Message}");
                return string.Empty;
            }
        }

        public static long InitCLXLength(long beginLength, long endLength)
        {
            try
            {
                if (beginLength > 0 && endLength > 0)
                    return (beginLength + endLength) - 2 * 2000; // defNextCLXInTime
                if (beginLength > 0 && endLength <= 0)
                    return beginLength - 2000;
                if (beginLength <= 0 && endLength > 0)
                    return endLength - 2000;
                
                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER - ERR", $"initCLXLength: {ex.Message}");
                return 0;
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Log implementáció
            Console.WriteLine($"[{level}] {message}");
        }
    }
}

