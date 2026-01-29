```csharp
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Grouping_Database
    {
        public static string songCategoryQuery_Grouping(int onlyOwnRadio)
        {
            try
            {
                string query = "SELECT ";

                query += defMetaDataForeignKeyTable_ID + ", ";
                
                // color
                query += defSongCategoryColor + ", ";
                query += defMetaDataForeignKeyTable_Title + " as fkColor, ";
                
                // title
                query += defMetaDataForeignKeyTable_Title + " as realtitle, ";
                
                // short title
                query += defSongCategoryShortTitle + ", ";
                
                // short info
                query += defSongCategoryElse02 + ", ";    // added 20120718, does it shows in Playlist in short info
                query += defMetaDataForeignKeyTable_Title + " as fkShortInfo, ";
                
                // song max max freq
                query += defSongCategoryMaxFreq + ", ";
                query += defMetaDataForeignKeyTable_Title + " as fkMaxFreq, ";
                
                // pref. max freq
                query += defSongCategoryMaxFreqPerformer + ", ";
                query += defMetaDataForeignKeyTable_Title + " as fkMaxFreqPerformer, ";
                
                // difference
                query += defSongCategoryHourDifference + ", ";
                query += defMetaDataForeignKeyTable_Title + " as fkHourDifference, ";
                
                // radio
                query += defMetaDataForeignKeyTable_RadioID + " as fk1radio, ";
                query += defMetaDataForeignKeyTable_Title + " as fk2radio, ";
                query += defMetaDataForeignKeyTable_Title + " as fkCompacting";
                query += " FROM " + defTblMetaDataSongCategory;
                query += " WHERE " + defMetaDataForeignKeyTable_Deleted + " = 0";
                
                if (groupingRadioIs(0) > 0)
                {
                    if (onlyOwnRadio == 1)
                    {
                        query += " AND " + defMetaDataForeignKeyTable_RadioID + " = " + groupingRadioIs(0);
                    }
                    else
                    {
                        query += " AND (" + defMetaDataForeignKeyTable_RadioID + " = 0 OR " + defMetaDataForeignKeyTable_RadioID + " = " + groupingRadioIs(0) + ")";
                    }
                }
                else
                {
                    if (onlyOwnRadio == 1) query += " AND " + defMetaDataForeignKeyTable_RadioID + " = 0";
                }
                
                query += " ORDER BY " + defMetaDataForeignKeyTable_Title + " ASC";
                        
                return query;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "songCategoryQuery_Grouping: " + ex.Message);
                return string.Empty;
            }
        }

        public static string jingleGroupQuery_Grouping(int onlyOwnRadio)
        {
            try
            {
                string query = "SELECT ";

                query += defSignalGroupsID + ", ";
                query += defSignalGroupsTitle + " as realtitle, ";
                query += defSignalGroupsOrder + ", ";
                query += defSignalGroupsOwnRadio + " as fk1radio, ";
                query += defSignalGroupsTitle + ", ";
                query += defSignalGroupsTitle + " as fk1compacting";
                query += " FROM " + defTblSignalGroups;
                query += " WHERE " + defMetaDataForeignKeyTable_Deleted + " = 0";
                
                if (groupingRadioIs(2) > 0)
                {
                    if (onlyOwnRadio == 1)
                    {
                        query += " AND " + defSignalGroupsOwnRadio + " = " + groupingRadioIs(2);
                    }
                    else
                    {
                        query += " AND (" + defSignalGroupsOwnRadio + " = 0 OR " + defSignalGroupsOwnRadio + " = " + groupingRadioIs(2) + ")";
                    }
                }
                else
                {
                    if (onlyOwnRadio == 1) query += " AND " + defSignalGroupsOwnRadio + " = 0";
                }
                
                query += " ORDER BY " + defSignalGroupsTitle + " ASC";
                        
                return query;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "jingleGroupQuery_Grouping: " + ex.Message);
                return string.Empty;
            }
        }

        public static string clxGroupQuery_Grouping(int onlyOwnRadio)
        {
            try
            {
                string query = "SELECT ";
                query += defCLXGroupsID + ", ";
                query += defCLXGroupsTitle + " as realtitle, ";
                query += defCLXGroupsOrder + ", ";
                query += defCLXGroupsOwnRadio + ", ";
                query += defVoiceGroupsTitle + " as fk1radio, ";
                query += defCLXGroupsPicture + ", ";
                query += defVoiceGroupsTitle + " as fk2picture, ";
                query += defCLXGroupsRdsText;
                query += " FROM " + defTblCLXGroups;
                query += " WHERE " + defMetaDataForeignKeyTable_Deleted + " = 0";
                
                if (groupingRadioIs(3) > 0)
                {
                    if (onlyOwnRadio == 1)
                    {
                        query += " AND " + defCLXGroupsOwnRadio + " = " + groupingRadioIs(3);
                    }
                    else
                    {
                        query += " AND (" + defCLXGroupsOwnRadio + " = 0 OR " + defCLXGroupsOwnRadio + " = " + groupingRadioIs(3) + ")";
                    }
                }
                else
                {
                    if (onlyOwnRadio == 1) query += " AND " + defCLXGroupsOwnRadio + " = 0";
                }
                
                query += " ORDER BY " + defCLXGroupsTitle + " ASC";
                
                return query;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "clxGroupQuery_Grouping: " + ex.Message);
                return string.Empty;
            }
        }

        public static string voiceGroupQuery_Grouping(int onlyOwnRadio)
        {
            try
            {
                string query = "SELECT ";

                query += defVoiceGroupsID + ", ";
                query += defVoiceGroupsTitle + " as realtitle, ";
                query += defVoiceGroupsOrder + ", ";
                query += defVoiceGroupsOwnRadio + ", ";
                query += defVoiceGroupsTitle + " as fk1radio, ";
                query += defVoiceGroupsTitle + " as fk2nrofvoicesingroup, ";
                query += defVoiceGroupsTitle + " as fk3lenghtofvoicesingroup, ";
                query += defVoiceGroupsMinQuota + ", ";
                query += defVoiceGroupsTitle + " as fk4minquota, ";
                query += defVoiceGroupsMaxQuota + ", ";
                query += defVoiceGroupsTitle + " as fk5maxquota, ";
                query += defVoiceGroupsNotifyIsOn + ", ";
                query += defVoiceGroupsTitle + " as fk6notify, ";
                query += defVoiceGroupsNotifyRecipientUser + ", ";
                query += defVoiceGroupsTitle + " as fk7recipientuser, ";
                query += defVoiceGroupsTitle + " as fk8markproblem";
                
                query += " FROM " + defTblVoiceGroups;
                
                query += " WHERE " + defMetaDataForeignKeyTable_Deleted + " = 0";
                
                if (groupingRadioIs(4) > 0)
                {
                    if (onlyOwnRadio == 1)
                    {
                        query += " AND " + defVoiceGroupsOwnRadio + " = " + groupingRadioIs(4);
                    }
                    else
                    {
                        query += " AND (" + defVoiceGroupsOwnRadio + " = 0 OR " + defVoiceGroupsOwnRadio + " = " + groupingRadioIs(4) + ")";
                    }
                }
                else
                {
                    if (onlyOwnRadio == 1) query += " AND " + defVoiceGroupsOwnRadio + " = 0";
                }
                
                query += " ORDER BY " + defVoiceGroupsTitle + " ASC";
                        
                return query;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "voiceGroupQuery_Grouping: " + ex.Message);
                return string.Empty;
            }
        }

        public static long AddNewSongCategoryToDatabase(string title, int ownRadio)
        {
            SqlDataReader rs = null;
            try
            {
                if (!checkSQLDatabase("songs"))
                {
                    return 0;
                }
                
                long recordID = 0;
                
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = frm42NETDatabase.conSQLSongs;
                    cmd.CommandText = "INSERT INTO " + defTblMetaDataSongCategory + " (" +
                        defMetaDataForeignKeyTable_Title + ", " +
                        defMetaDataForeignKeyTable_SourceIS + ", " +
                        defMetaDataForeignKeyTable_RadioID + ", " +
                        defMetaDataForeignKeyTable_Data + ", " +
                        defSongCategoryShortTitle + ", " +
                        defSongCategoryMaxFreq + ", " +
                        defSongCategoryMaxFreqPerformer + ", " +
                        defSongCategoryHourDifference + ", " +
                        defSongCategoryColor + ", " +
                        defSongCategoryElse02 + ", " +
                        defSongCategoryElse03 + ", " +
                        defSongCategoryElse04 + ", " +
                        defSongCategoryMaxnum + ", " +
                        defMetaDataForeignKeyTable_Deleted + ", " +
                        defMetaDataForeignKeyTable_DeletedUser + ", " +
                        defMetaDataForeignKeyTable_DeletedComputer + ", " +
                        defMetaDataForeignKeyTable_DeletedInfo + 
                        ") OUTPUT INSERTED." + defMetaDataForeignKeyTable_ID + " VALUES (" +
                        "@Title, @SourceIS, @RadioID, @Data, @ShortTitle, @MaxFreq, @MaxFreqPerformer, " +
                        "@HourDifference, @Color, @Else02, @Else03, @Else04, @Maxnum, @Deleted, " +
                        "@DeletedUser, @DeletedComputer, @DeletedInfo)";
                    
                    cmd.Parameters.AddWithValue("@Title", title.Replace("'", "`").Substring(0, Math.Min(60, title.Length)));
                    cmd.Parameters.AddWithValue("@SourceIS", 0);
                    cmd.Parameters.AddWithValue("@RadioID", ownRadio);
                    cmd.Parameters.AddWithValue("@Data", "");
                    cmd.Parameters.AddWithValue("@ShortTitle", "");
                    cmd.Parameters.AddWithValue("@MaxFreq", 0);
                    cmd.Parameters.AddWithValue("@MaxFreqPerformer", 0);
                    cmd.Parameters.AddWithValue("@HourDifference", 0);
                    cmd.Parameters.AddWithValue("@Color", 0);
                    cmd.Parameters.AddWithValue("@Else02", 0);
                    cmd.Parameters.AddWithValue("@Else03", "");
                    cmd.Parameters.AddWithValue("@Else04", "");
                    cmd.Parameters.AddWithValue("@Maxnum", 0);
                    cmd.Parameters.AddWithValue("@Deleted", 0);
                    cmd.Parameters.AddWithValue("@DeletedUser", 0);
                    cmd.Parameters.AddWithValue("@DeletedComputer", "");
                    cmd.Parameters.AddWithValue("@DeletedInfo", "");
                    
                    recordID = (long)cmd.ExecuteScalar();
                }
                
                modifyPermissionCommandOnCreatingNewCategory("D", recordID);
                
                return recordID;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "AddNewSongCategoryToDatabase: " + ex.Message);
                CloseConnection("songs", false);
                return 0;
            }
        }

        public static long AddNewJingleGroupToDatabase(string title, int ownRadio)
        {
            try
            {
                if (!checkSQLDatabase("structure"))
                {
                    return 0;
                }
                
                long recordID = 0;
                
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = frm42NETDatabase.conSQLStructures;
                    cmd.CommandText = "INSERT INTO " + defTblSignalGroups + " (" +
                        defSignalGroupsTitle + ", " +
                        defSignalGroupsOrder + ", " +
                        defSignalGroupsOwnRadio + ", " +
                        defMetaDataForeignKeyTable_Deleted + ", " +
                        defMetaDataForeignKeyTable_DeletedUser + ", " +
                        defMetaDataForeignKeyTable_DeletedComputer + ", " +
                        defMetaDataForeignKeyTable_DeletedInfo + 
                        ") OUTPUT INSERTED." + defSignalGroupsID + " VALUES (" +
                        "@Title, @Order, @OwnRadio, @Deleted, @DeletedUser, @DeletedComputer, @DeletedInfo)";
                    
                    cmd.Parameters.AddWithValue("@Title", title.Replace("'", "`").Substring(0, Math.Min(60, title.Length)));
                    cmd.Parameters.AddWithValue("@Order", 0);
                    cmd.Parameters.AddWithValue("@OwnRadio", ownRadio);
                    cmd.Parameters.AddWithValue("@Deleted", 0);
                    cmd.Parameters.AddWithValue("@DeletedUser", 0);
                    cmd.Parameters.AddWithValue("@DeletedComputer", "");
                    cmd.Parameters.AddWithValue("@DeletedInfo", "");
                    
                    recordID = (long)cmd.ExecuteScalar();
                }
                
                modifyPermissionCommandOnCreatingNewCategory("S", recordID);
                
                return recordID;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "AddNewJingleGroupToDatabase: " + ex.Message);
                CloseConnection("structure", false);
                return 0;
            }
        }

        public static long AddNewCLXGroupToDatabase(string title, int ownRadio)
        {
            try
            {
                if (!checkSQLDatabase("structure"))
                {
                    return 0;
                }
                
                long recordID = 0;
                
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection =
