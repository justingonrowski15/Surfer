```csharp
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using System.Collections.Generic;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComDB_MetaData_Database_Functions
    {
        // ******************************************************************************************************
        // *** common
        // ******************************************************************************************************
        public static string[] radioArray;
        public static long[] clxTimeArray;

        // main
        public static string[] userArray;
        public static string[] userShortNameArray;
        public static string[] userEmailArray;

        public static string[] radioTitleArray;
        public static string[] radioHostArray;
        public static string[] radioPortArray;

        public static int nrOfRadiosPublic;

        // ******************************************************************************************************
        // *** songs
        // ******************************************************************************************************
        public static string[] catShortTitleArray;
        public static long[] catColorArray;
        public static string[] catColorArrayString;
        public static string[] highCatArray;

        public static string[] performersArray;
        public static string[] styleArray;
        public static string[] songCategoryArray;
        public static long[] songCategoryRadioIDArray;
        public static long[] songCategoryDeletedArray;

        public static string[] performerGroupsIDArray;
        public static string[] performerMembersInGroupsArray;

        public static string[] langArray;
        public static string[] tempoArray;
        public static string[] publArray;
        public static string[] authorArray;
        public static int[] yearArray;
        public static string[] bpmArray;

        public static string[] extIDArray_Songs;
        public static string[] extIDArray_Jingles;

        // ******************************************************************************************************
        // *** news
        // ******************************************************************************************************
        public static string[] jingleGroupArray;
        public static long[] jingleGroupRadioIDArray;
        public static long[] jingleGroupDeletedArray;

        public static string[] clxGroupArray;
        public static long[] clxGroupRadioIDArray;
        public static long[] clxGroupDeletedArray;

        public static string[] voiceGroupArray;
        public static long[] voiceGroupRadioIDArray;
        public static long[] voiceGroupDeletedArray;

        public static object[] voiceGroupMainGroupArray;

        public static string[] newsGroupArray;
        public static long[] newsGroupRadioIDArray;
        public static string[] newsGroupPrefixArray;
        public static long[] newsGroupVoiceGroupArray;
        public static long[] newsGroupVoiceGroupInterviewArray;
        public static long[] newsJobArray;

        public static string[] newsCatArray;
        public static long[] newsCatColorArray;
        public static long[] newsCatColorIDArray;
        public static long[] newsCatGroupIDArray;

        public static string[] newsSubCatArray;
        public static long[] newsSubCatMainCatIDArray;

        public static long[] voiceGroupMinQuotaArray;
        public static long[] voiceGroupMaxQuotaArray;
        public static long[] voiceGroupNotifyIsOnArray;
        public static long[] voiceGroupNotifyUserIDArray;

        // ******************************************************************************************************
        // *** arrays SET
        // ******************************************************************************************************

        public static void SetUserArray()
        {
            try
            {
                userArray = null;
                userShortNameArray = null;
                userEmailArray = null;

                userArray = GetAngleArray_Structures("userArray", DatabaseDefinitions.defUserTable, DatabaseDefinitions.defUserTableID, DatabaseDefinitions.defUserName);
                userShortNameArray = GetAngleArray_Structures("usershortname", DatabaseDefinitions.defUserTable, DatabaseDefinitions.defUserTableID, DatabaseDefinitions.defUserLogin);
                userEmailArray = GetAngleArray_Structures("useremail", DatabaseDefinitions.defUserTable, DatabaseDefinitions.defUserTableID, DatabaseDefinitions.defUserEmail);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setUserArray: {ex.Message}");
            }
        }

        public static void SetRadioArray()
        {
            try
            {
                radioArray = null;
                radioArray = GetAngleArray_Structures("radioarray", DatabaseDefinitions.defTblRadios, DatabaseDefinitions.defRadioID, DatabaseDefinitions.defRadioShTitle);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setRadioArray: {ex.Message}");
            }
        }

        public static void SetRadioTitleArray()
        {
            try
            {
                radioTitleArray = null;
                radioTitleArray = GetAngleArray_Structures("radiotitle", DatabaseDefinitions.defTblRadios, DatabaseDefinitions.defRadioID, DatabaseDefinitions.defRadioTitle);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setRadioTitleArray: {ex.Message}");
            }
        }

        public static void SetRadioHostArray()
        {
            try
            {
                radioHostArray = GetAngleArray_Structures("radioArray", DatabaseDefinitions.defTblRadios, DatabaseDefinitions.defRadioID, DatabaseDefinitions.defRadioPlayerHost);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"Selector setRadioHostArray: {ex.Message}");
            }
        }

        public static void SetRadioPortArray()
        {
            try
            {
                radioPortArray = GetAngleArray_Structures("radioArray", DatabaseDefinitions.defTblRadios, DatabaseDefinitions.defRadioID, DatabaseDefinitions.defRadioPlayerPort);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"Selector setRadioPortArray: {ex.Message}");
            }
        }

        public static int GetNrOfRadios()
        {
            try
            {
                int nrOfRadios = 0;

                if (radioArray != null)
                {
                    for (int i = 0; i < radioArray.Length; i++)
                    {
                        if (!string.IsNullOrEmpty(GetAvailableElementString(radioArray, i)))
                        {
                            nrOfRadios++;
                        }
                    }
                }

                return nrOfRadios;
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"getNrOfRadios: {ex.Message}");
                return 0;
            }
        }

        public static void SetSongCategoryArray()
        {
            try
            {
                songCategoryArray = null;
                songCategoryArray = GetAngleArray_Main("setSongCategoryArray", DatabaseDefinitions.defTblMetaDataSongCategory, DatabaseDefinitions.defMetaDataForeignKeyTable_ID, DatabaseDefinitions.defMetaDataForeignKeyTable_Title);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setSongCategoryArray: {ex.Message}");
            }
        }

        public static void SetSongCategoryRadioIDArray()
        {
            try
            {
                songCategoryRadioIDArray = null;
                songCategoryRadioIDArray = GetAngleArray_Main_Long("setSongCategoryRadioIDArray", DatabaseDefinitions.defTblMetaDataSongCategory, DatabaseDefinitions.defMetaDataForeignKeyTable_ID, DatabaseDefinitions.defMetaDataForeignKeyTable_RadioID);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setSongCategoryRadioIDArray: {ex.Message}");
            }
        }

        public static void SetSongCategoryDeletedArray()
        {
            try
            {
                songCategoryDeletedArray = null;
                songCategoryDeletedArray = GetAngleArray_Main_Long("setSongCategoryDeletedArray", DatabaseDefinitions.defTblMetaDataSongCategory, DatabaseDefinitions.defMetaDataForeignKeyTable_ID, DatabaseDefinitions.defMetaDataForeignKeyTable_Deleted);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setSongCategoryDeletedArray: {ex.Message}");
            }
        }

        public static void SetCatShortTitleArray()
        {
            catShortTitleArray = null;
            catShortTitleArray = GetAngleArray_Main("setCatShortTitleArray", DatabaseDefinitions.defTblMetaDataSongCategory, DatabaseDefinitions.defMetaDataForeignKeyTable_ID, DatabaseDefinitions.defSongCategoryShortTitle);
        }

        public static void SetHighCatArray()
        {
            highCatArray = null;
            highCatArray = GetAngleArray_WithQuery_Main("setHighCatArray", DatabaseDefinitions.def_00_DataID, DatabaseDefinitions.def_07_HighCat, $"SELECT {DatabaseDefinitions.def_00_DataID}, {DatabaseDefinitions.def_07_HighCat} FROM {DatabaseDefinitions.defTblSong} WHERE {DatabaseDefinitions.def_07_HighCat} > 0 ORDER BY {DatabaseDefinitions.def_00_DataID} ASC");
        }

        public static void SetPerformer_GroupsID_Array()
        {
            try
            {
                performerGroupsIDArray = null;

                if (!DatabaseConnection.CheckSQLDatabase("songs"))
                {
                    return;
                }

                using (SqlConnection conn = DatabaseConnection.GetConnection("songs"))
                using (SqlCommand cmd = new SqlCommand($"SELECT * FROM {DatabaseDefinitions.defTblMetaDataPerformerGroup} ORDER BY {DatabaseDefinitions.defMetaDataForeignKeyTable_ID} ASC", conn))
                using (SqlDataReader rs = cmd.ExecuteReader())
                {
                    while (rs.Read())
                    {
                        long selGroupID = Convert.ToInt64(rs[DatabaseDefinitions.defMetaDataForeignKeyTable_ID]);
                        string selCommand = rs[DatabaseDefinitions.defSongPerfGroupCommand].ToString().Trim();

                        if (!string.IsNullOrEmpty(selCommand))
                        {
                            string[] commandArray = selCommand.Split('|');
                            for (int i = 0; i < commandArray.Length; i++)
                            {
                                long selPerfID = Utilities.CheckLongNumeric(commandArray[i]);
                                if (selPerfID > 0)
                                {
                                    InsertPerformerGroupsIDToArray(selPerfID, selGroupID);
                                    InsertPerformerGroupMembersCommandToArray(selPerfID, selCommand);
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setPerformer_GroupsID_Array: {ex.Message}");
                DatabaseConnection.CloseConnection("songs", false);
            }
        }

        private static void InsertPerformerGroupsIDToArray(long performerID, long groupID)
        {
            try
            {
                int lastIndex = performerGroupsIDArray?.Length ?? 0;

                if (performerID >= lastIndex)
                {
                    Array.Resize(ref performerGroupsIDArray, (int)performerID + 1);
                }

                performerGroupsIDArray[performerID] = (performerGroupsIDArray[performerID] ?? "") + groupID + "|";
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"insertPerformerGroupsIDToArray: {ex.Message}");
            }
        }

        public static void InsertPerformerGroupMembersCommandToArray(long performerID, string memberCommand)
        {
            try
            {
                int lastIndex = performerMembersInGroupsArray?.Length ?? 0;

                if (performerID >= lastIndex)
                {
                    Array.Resize(ref performerMembersInGroupsArray, (int)performerID + 1);
                }

                performerMembersInGroupsArray[performerID] = (performerMembersInGroupsArray[performerID] ?? "") + memberCommand + "|";
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"insertPerformerGroupMembersCommandToArray: {ex.Message}");
            }
        }

        public static void SetJingleGroupArray()
        {
            try
            {
                jingleGroupArray = null;
                jingleGroupArray = GetAngleArray_Structures("setJingleGroupArray", DatabaseDefinitions.defTblSignalGroups, DatabaseDefinitions.defSignalGroupsID, DatabaseDefinitions.defSignalGroupsTitle);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setJingleGroupArray: {ex.Message}");
            }
        }

        public static void SetJingleGroupRadioIDArray()
        {
            try
            {
                jingleGroupRadioIDArray = null;
                jingleGroupRadioIDArray = GetAngleArrayLong_Structures("setJingleGroupRadioIDArray", DatabaseDefinitions.defTblSignalGroups, DatabaseDefinitions.defSignalGroupsID, DatabaseDefinitions.defSignalGroupsOwnRadio);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setCLXGroupRadioIDArray: {ex.Message}");
            }
        }

        public static void SetJingleGroupDeletedArray()
        {
            try
            {
                jingleGroupDeletedArray = null;
                jingleGroupDeletedArray = GetAngleArrayLong_Structures("setJingleGroupDeletedArray", DatabaseDefinitions.defTblSignalGroups, DatabaseDefinitions.defSignalGroupsID, DatabaseDefinitions.defMetaDataForeignKeyTable_Deleted);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setJingleGroupDeletedArray: {ex.Message}");
            }
        }

        public static void SetCLXGroupArray()
        {
            try
            {
                clxGroupArray = null;
                clxGroupArray = GetAngleArray_Structures("setCLXGroupArray", DatabaseDefinitions.defTblCLXGroups, DatabaseDefinitions.defCLXGroupsID, DatabaseDefinitions.defCLXGroupsTitle);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setCLXGroupArray: {ex.Message}");
            }
        }

        public static void SetCLXGroupRadioIDArray()
        {
            try
            {
                clxGroupRadioIDArray = null;
                clxGroupRadioIDArray = GetAngleArrayLong_Structures("setCLXGroupRadioIDArray", DatabaseDefinitions.defTblCLXGroups, DatabaseDefinitions.defCLXGroupsID, DatabaseDefinitions.defCLXGroupsOwnRadio);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setCLXGroupRadioIDArray: {ex.Message}");
            }
        }

        public static void SetCLXGroupDeletedArray()
        {
            try
            {
                clxGroupDeletedArray = null;
                clxGroupDeletedArray = GetAngleArrayLong_Structures("setCLXGroupDeletedArray", DatabaseDefinitions.defTblCLXGroups, DatabaseDefinitions.defCLXGroupsID, DatabaseDefinitions.defMetaDataForeignKeyTable_Deleted);
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", $"setCLXGroupDeletedArray: {ex.Message}");
            }
        }

        public static void SetExtIDArray_Songs()
        {
            try
            {
                extIDArray_Songs = null;
                extIDArray_Songs = GetAngleArray_Main("setExtIDArray_Songs", DatabaseDefinitions.defTbl
