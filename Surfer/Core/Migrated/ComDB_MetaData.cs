```csharp
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public class ComDBMetaData
    {
        public bool metaDataAddNew;
        public bool metaDataEdit;
        public bool metaDataChangeSound;

        public string metaDataFlagIs;
        public string metaDataTableIs;
        public string metaDataCreationModeIs;

        public long metaDataRadioOwnerIsMain;
        public long[] metaDataRadioOwnerIs = new long[6];

        public long[] metaDataActualCategory = new long[6];
        public string[] metaDataActualCategoryTitle = new string[6];
        public long[] metaDataActualRadioOwner = new long[6];

        public long metaDataActualID_Song;
        public long metaDataActualID_Song_DataID;
        public long metaDataActualID_Jingle;
        public long metaDataActualID_CLX;
        public long metaDataActualID_Voice;
        public long metaDataActualID_Ads;

        public int metaDataLogObjectID;

        public void SetFormBackAsActual()
        {
            try
            {
                // Form manipulation logic removed - UI handling
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setFormBackAsActual: {ex.Message}");
            }
        }

        public void InitMetaDataAtStart()
        {
            try
            {
                // Combo box initialization logic removed - UI handling
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"initMetaData_AtStart: {ex.Message}");
            }
        }

        public long GetMainGroupIDByFlag(string selFlag)
        {
            try
            {
                switch (selFlag)
                {
                    case "D":
                        return metaDataActualCategory[0];
                    case "S":
                        return metaDataActualCategory[2];
                    case "C":
                        return metaDataActualCategory[3];
                    case "V":
                        return metaDataActualCategory[4];
                    default:
                        return 0;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"getMainGroupIDByFlag: {ex.Message}");
                return 0;
            }
        }

        public void OpenMainGroupByFlag(string calledFrom, string selFlag, long selCategory, long selRadioFilter)
        {
            try
            {
                string query = "";

                switch (selFlag)
                {
                    case "D":
                        query = $"SELECT {DefConstants.defMetaDataForeignKeyTable_ID} AS IDF, {DefConstants.defMetaDataForeignKeyTable_Title} AS TIF FROM {DefConstants.defTblMetaDataSongCategory}";
                        query += $" WHERE {DefConstants.defMetaDataForeignKeyTable_Deleted} = 0";
                        
                        if (!string.IsNullOrEmpty(QueryConstants.QUERY_songCategory_CAT_VIS))
                            query += $" AND {DefConstants.defMetaDataForeignKeyTable_ID} NOT IN ({QueryConstants.QUERY_songCategory_CAT_VIS})";
                        
                        if (selRadioFilter != -1)
                            query += $" AND {DefConstants.defMetaDataForeignKeyTable_RadioID} = {selRadioFilter}";
                        
                        query += $" ORDER BY {DefConstants.defMetaDataForeignKeyTable_Title} ASC";
                        break;

                    case "S":
                        query = $"SELECT {DefConstants.defSignalGroupsID} AS IDF, {DefConstants.defSignalGroupsTitle} AS TIF FROM {DefConstants.defTblSignalGroups}";
                        query += $" WHERE {DefConstants.defMetaDataForeignKeyTable_Deleted} = 0";
                        
                        if (!string.IsNullOrEmpty(QueryConstants.QUERY_jingleGroup_CAT_VIS))
                            query += $" AND {DefConstants.defSignalGroupsID} NOT IN ({QueryConstants.QUERY_jingleGroup_CAT_VIS})";
                        
                        if (selRadioFilter != -1)
                            query += $" AND {DefConstants.defSignalGroupsOwnRadio} = {selRadioFilter}";
                        
                        query += $" ORDER BY {DefConstants.defSignalGroupsTitle} ASC";
                        break;

                    case "C":
                        query = $"SELECT {DefConstants.defCLXGroupsID} AS IDF, {DefConstants.defCLXGroupsTitle} AS TIF FROM {DefConstants.defTblCLXGroups}";
                        query += $" WHERE {DefConstants.defMetaDataForeignKeyTable_Deleted} = 0";
                        
                        if (!string.IsNullOrEmpty(QueryConstants.QUERY_clxGroup_CAT_VIS))
                            query += $" AND {DefConstants.defCLXGroupsID} NOT IN ({QueryConstants.QUERY_clxGroup_CAT_VIS})";
                        
                        if (selRadioFilter != -1)
                            query += $" AND {DefConstants.defCLXGroupsOwnRadio} = {selRadioFilter}";
                        
                        query += $" ORDER BY {DefConstants.defCLXGroupsTitle} ASC";
                        break;

                    case "V":
                        query = $"SELECT {DefConstants.defVoiceGroupsID} AS IDF, {DefConstants.defVoiceGroupsTitle} AS TIF FROM {DefConstants.defTblVoiceGroups}";
                        query += $" WHERE {DefConstants.defMetaDataForeignKeyTable_Deleted} = 0";
                        
                        if (!string.IsNullOrEmpty(QueryConstants.QUERY_voiceGroup_CAT_VIS))
                            query += $" AND {DefConstants.defVoiceGroupsID} NOT IN ({QueryConstants.QUERY_voiceGroup_CAT_VIS})";
                        
                        if (selRadioFilter != -1)
                            query += $" AND {DefConstants.defVoiceGroupsOwnRadio} = {selRadioFilter}";
                        
                        query += $" ORDER BY {DefConstants.defVoiceGroupsTitle} ASC";
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"openMainGroupByFlag: {ex.Message}");
            }
        }

        public void ActMetaDataButton(string buttonAction, bool isEnabled)
        {
            try
            {
                // UI button manipulation removed
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"actMetaDataButton: {ex.Message}");
            }
        }

        private bool EnableDeleteByFlag(long selCategory)
        {
            try
            {
                switch (metaDataFlagIs)
                {
                    case "D":
                        return PermissionArrays.songCategoryArray_ITEM_DEL[selCategory];
                    case "S":
                        return PermissionArrays.jingleGroupArray_ITEM_DEL[selCategory];
                    case "C":
                        return PermissionArrays.clxGroupArray_ITEM_DEL[selCategory];
                    case "V":
                        return PermissionArrays.voiceGroupArray_ITEM_DEL[selCategory];
                    case "R":
                        return false;
                    default:
                        return false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"enableDeleteByFlag: {ex.Message}");
                return false;
            }
        }

        private bool EnableNewButtonByFlag()
        {
            try
            {
                switch (metaDataFlagIs)
                {
                    case "D":
                        return PermissionConstants.CAN_ADD_NEW_SONG;
                    case "S":
                        return PermissionConstants.CAN_ADD_NEW_JINGLE;
                    case "C":
                        return PermissionConstants.CAN_ADD_NEW_CLX;
                    case "V":
                        return PermissionConstants.CAN_ADD_NEW_VOICE;
                    case "R":
                        return PermissionConstants.CAN_ADD_NEW_AD;
                    default:
                        return false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"enableNewButtonByFlag: {ex.Message}");
                return false;
            }
        }

        private bool EnableEditButtonByFlag(long selCategory)
        {
            try
            {
                switch (metaDataFlagIs)
                {
                    case "D":
                        return PermissionArrays.songCategoryArray_ITEM_MOD[selCategory];
                    case "S":
                        return PermissionArrays.jingleGroupArray_ITEM_MOD[selCategory];
                    case "C":
                        return PermissionArrays.clxGroupArray_ITEM_MOD[selCategory];
                    case "V":
                        return PermissionArrays.voiceGroupArray_ITEM_MOD[selCategory];
                    case "R":
                        return PermissionArrays.songCategoryArray_ITEM_MOD[selCategory];
                    default:
                        return false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"enableModifyButtonByFlag: {ex.Message}");
                return false;
            }
        }

        private bool EnableChangeButtonByFlag(long selCategory)
        {
            try
            {
                switch (metaDataFlagIs)
                {
                    case "D":
                        return PermissionArrays.songCategoryArray_ITEM_MOD[selCategory];
                    case "S":
                        return PermissionArrays.jingleGroupArray_ITEM_MOD[selCategory];
                    case "C":
                        return false;
                    case "V":
                        return PermissionArrays.voiceGroupArray_ITEM_MOD[selCategory];
                    case "R":
                        return false;
                    default:
                        return false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"enableModifyButtonByFlag: {ex.Message}");
                return false;
            }
        }

        private bool EnableDeleteButtonByFlag()
        {
            try
            {
                switch (metaDataFlagIs)
                {
                    case "D":
                    case "S":
                    case "V":
                    case "C":
                        return true;
                    case "R":
                        return false;
                    default:
                        return false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"enableDeleteButtonByFlag: {ex.Message}");
                return false;
            }
        }

        public void PerformMetaDataAction(string buttonAction)
        {
            try
            {
                long ID = 0;
                long dataID = 0;

                switch (buttonAction)
                {
                    case "open-noid":
                        // UI handling
                        break;

                    case "open":
                        // UI handling
                        break;

                    case "new":
                        metaDataAddNew = true;
                        metaDataEdit = false;
                        metaDataChangeSound = false;
                        break;

                    case "cancel":
                        metaDataAddNew = false;
                        metaDataEdit = false;
                        metaDataChangeSound = false;
                        break;

                    case "save":
                        if (metaDataEdit)
                        {
                            // Save logic
                            if (metaDataFlagIs != "C")
                            {
                                // Save sound
                            }
                            else
                            {
                                // Save CLX
                            }
                        }
                        break;

                    case "change":
                        metaDataAddNew = false;
                        metaDataEdit = true;
                        metaDataChangeSound = true;
                        break;

                    case "edit":
                        metaDataAddNew = false;
                        metaDataEdit = true;
                        metaDataChangeSound = false;
                        break;

                    case "delete":
                        // Delete logic
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"performMetaDataAction: {ex.Message}");
            }
        }

        public void OpenThisSound(long ID, long dataID)
        {
            SqlDataReader rs = null;
            
            try
            {
                if (!DatabaseHelper.CheckSQLDatabase("songs"))
                {
                    return;
                }

                string query = $"SELECT * FROM {metaDataTableIs} WHERE {DefConstants.def_00_ID}={ID}";
                
                using (SqlConnection conn = DatabaseHelper.GetSongsConnection())
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    conn.Open();
                    rs = cmd.ExecuteReader();

                    if (!rs.HasRows)
                    {
                        return;
                    }

                    rs.Read();

                    string thisTitle = DatabaseHelper.SetDatabaseTextFieldSingleLineDisplay(rs[DefConstants.def_00_Title].ToString());
                    
                    long soundID = (metaDataFlagIs == "D") ? dataID : ID;
                    string thisFile = FileHelper.GetTotalPath(metaDataFlagIs, soundID);

                    // További adatok beolvasása az rs-ből
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"openThisSound: {ex.Message} at line {ex.StackTrace}");
            }
            finally
            {
                rs?.Close();
            }
        }

        public string DoGetAuthorName(string strAuthorName)
        {
            string result = "";
            
            try
            {
                if (int.TryParse(strAuthorName, out int authorID))
                {
                    if (!DatabaseHelper.CheckSQLDatabase("songs"))
                    {
                        return "";
                    }

                    using (SqlConnection conn = DatabaseHelper.GetSongsConnection())
                    using (SqlCommand cmd = new SqlCommand($"SELECT TOP 1 title FROM tblMDAuthor WHERE ID = {authorID}", conn))
                    {
                        conn.Open();
                        object titleObj = cmd.ExecuteScalar();
                        result = titleObj?.ToString() ?? "";
                    }
                }
                else
                {
                    result = strAuthorName;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"DoGetAuthorName: {ex.Message}");
            }

            return result;
        }

        private void ExtractCollabCommand(string selCommand)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(selCommand))
                    return;

                string[] collabArray = selCommand.Split('~');
                
                // UI combo box handling removed
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"extractCollabCommand: {ex.Message}");
            }
        }

        public long SaveThisSound(long ID, long dataID)
        {
            SqlDataReader rs = null;
            long recordID = 0;

            try
            {
                if (!DatabaseHelper.CheckSQLDatabase("songs"))
                {
                    return 0;
                }

                using (SqlConnection conn = DatabaseHelper.GetSongsConnection())
                {
                    conn.Open();
                    
                    SqlCommand cmd;
                    if (metaDataAddNew)
                    {
