
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Database_Actions
    {
        public static long AddNewVoiceToDatabase(string title, long length, long groupID, long validFrom, long validTo)
        {
            try
            {
                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"AddNewVoiceToDatabase: {ex.Message}");
                return 0;
            }
        }

        public static long AddNewMetaDataSongData(string callerIS, string selTable, string selIDField, string selTitleField, string newValue)
        {
            SqlDataReader rs = null;
            SqlConnection conn = null;
            
            try
            {
                long recordID = 0;

                if (!checkSQLDatabase("songs"))
                {
                    return 0;
                }

                conn = frm42NETDatabase.conSQLSongs;
                
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = conn;
                    cmd.CommandText = $"INSERT INTO {selTable} ({selTitleField}";
                    
                    string additionalFields = "";
                    string additionalValues = "";

                    switch (selTable)
                    {
                        case var _ when selTable == defTblMetaDataPerformer:
                            additionalFields = $", {defSongPerfSelected}, {defSongPerfOntheAir}, {defSongPerfOntheAirTime}, " +
                                             $"{defSongPerfWebID}, {defSongPerfElse01}, {defSongPerfElse02}, {defSongPerfGroup}, {defMetaDataForeignKeyTable_SourceIS}";
                            additionalValues = ", 0, 0, 0, 0, 0, 0, 0, 0";
                            break;

                        case var _ when selTable == defTblMetaDataPerformerGroup:
                            additionalFields = $", else01, else02, else03, else04, comment, {defMetaDataForeignKeyTable_SourceIS}";
                            additionalValues = ", 0, 0, ' ', ' ', ' ', 0";
                            break;

                        case var _ when selTable == defTblMetaDataAuthor:
                            additionalFields = $", {defSongAuthWebID}, {defSongAuthElse01}, {defSongAuthElse02}, {defMetaDataForeignKeyTable_SourceIS}";
                            additionalValues = ", 0, 0, 0, 0";
                            break;

                        case var _ when selTable == defTblMetaDataSongCategory:
                            additionalFields = $", {defSongCategoryMaxFreq}, {defSongCategoryMaxFreqPerformer}, {defSongCategoryHourDifference}, " +
                                             $"{defSongCategoryColor}, {defSongCategoryElse02}, {defSongCategoryMaxnum}, " +
                                             $"{defMetaDataForeignKeyTable_Deleted}, {defMetaDataForeignKeyTable_DeletedUser}, " +
                                             $"{defMetaDataForeignKeyTable_DeletedComputer}, {defMetaDataForeignKeyTable_DeletedInfo}, {defMetaDataForeignKeyTable_SourceIS}";
                            additionalValues = ", 0, 0, 0, 0, 0, 0, 0, 0, '', '', 0";
                            break;

                        case var _ when selTable == defTblMetaDataMedia:
                            additionalFields = $", {defSongMediaTableType}, {defSongMediaPerformer1}, {defSongMediaPerformer2}, " +
                                             $"{defSongMediaYear}, {defSongMediaPublisher}, {defSongMediaWebID}, " +
                                             $"{defSongMediaElse01}, {defSongMediaElse02}, {defMetaDataForeignKeyTable_SourceIS}";
                            additionalValues = ", 0, 0, 0, 0, 0, 0, 0, 0, 0";
                            break;

                        case var _ when selTable == defTblMetaDataPublisher:
                            additionalFields = $", {defSongPublWebID}, {defSongPublElse01}, {defSongPublElse02}, {defMetaDataForeignKeyTable_SourceIS}";
                            additionalValues = ", 0, 0, 0, 0";
                            break;
                    }

                    cmd.CommandText += additionalFields + $") OUTPUT INSERTED.{selIDField} VALUES (@newValue" + additionalValues + ")";
                    cmd.Parameters.AddWithValue("@newValue", setDatabaseTextFieldNews(newValue, 0));

                    recordID = (long)cmd.ExecuteScalar();
                }

                if (selTable == defTblMetaDataSongCategory)
                {
                    WriteDatabaseUpdated("uac");
                    modifyPermissionCommandOnCreatingNewCategory("D", recordID);
                }

                WriteDatabaseUpdated("songs");

                return recordID;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"AddNewMetaDataSongData: {ex.Message}");
                CloseConnection("songs", false);
                return 0;
            }
        }

        public static long UpdtateMetaDataSongData(string table, string IDfield, string textField, string newText, long ID)
        {
            try
            {
                if (!checkSQLDatabase("songs"))
                {
                    return 0;
                }

                string updateQuery = $"UPDATE {table} SET {textField}= '{newText.Replace("'", "chr(39)")}' WHERE {IDfield} = {ID}";

                using (SqlCommand cmd = new SqlCommand(updateQuery, frm42NETDatabase.conSQLSongs))
                {
                    cmd.ExecuteNonQuery();
                }

                return 1;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Options UpdtateMetaDataSongData: {ex.Message}");
                CloseConnection("songs", false);
                return 0;
            }
        }

        public static void recordDelete_Songs(string table, string IDfield, long ID)
        {
            try
            {
                if (!checkSQLDatabase("songs"))
                {
                    return;
                }

                string updateQuery = $"DELETE FROM {table} WHERE {IDfield} = {ID}";
                
                using (SqlCommand cmd = new SqlCommand(updateQuery, frm42NETDatabase.conSQLSongs))
                {
                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Options recordDelete_Main: {ex.Message}");
                CloseConnection("songs", false);
            }
        }

        public static long AddNewMetaDataForeignData(string callerIS)
        {
            try
            {
                long recordID = 0;

                if (!checkSQLDatabase("songs"))
                {
                    return 0;
                }

                string tableName = "";
                string textValue = "";

                switch (callerIS)
                {
                    case "01_Genre":
                        tableName = defTblMetaDataGenre;
                        textValue = frm42MetaData.txtAddNewMetaData_01.Text;
                        break;

                    case "02_Contributor":
                        tableName = defTblMetaDataContributor;
                        textValue = frm42MetaData.txtAddNewMetaData_02.Text;
                        break;

                    case "03_Source":
                        tableName = defTblMetaDataSource;
                        textValue = frm42MetaData.txtAddNewMetaData_03.Text;
                        break;

                    case "03_SourceHolder":
                        tableName = defTblMetaDataSourceHolder;
                        textValue = frm42MetaData.txtAddNewMetaData_03.Text;
                        break;

                    case "03_Quality":
                        tableName = defTblMetaDataQuality;
                        textValue = frm42MetaData.txtAddNewMetaData_03.Text;
                        break;

                    case "05_ContactType":
                        tableName = defTblMetaDataContactType;
                        textValue = frm42MetaData.txtAddNewMetaData_05.Text;
                        break;

                    case "05_OriginPlace":
                        tableName = defTblMetaDataOriginPlace;
                        textValue = frm42MetaData.txtAddNewMetaData_05.Text;
                        break;

                    case "05_OriginTime":
                        tableName = defTblMetaDataOriginTime;
                        textValue = frm42MetaData.txtAddNewMetaData_05.Text;
                        break;

                    case "05_Rights":
                        tableName = defTblMetaDataRights;
                        textValue = frm42MetaData.txtAddNewMetaData_05.Text;
                        break;

                    case "05_PermissionInternal":
                        tableName = defTblMetaDataPermissionInternal;
                        textValue = frm42MetaData.txtAddNewMetaData_05.Text;
                        break;

                    case "05_PermissionExternal":
                        tableName = defTblMetaDataPermissionExternal;
                        textValue = frm42MetaData.txtAddNewMetaData_05.Text;
                        break;
                }

                if (!string.IsNullOrEmpty(tableName))
                {
                    using (SqlCommand cmd = new SqlCommand())
                    {
                        cmd.Connection = frm42NETDatabase.conSQLSongs;
                        cmd.CommandText = $"INSERT INTO {tableName} ({defMetaDataForeignKeyTable_Title}) OUTPUT INSERTED.ID VALUES (@title)";
                        cmd.Parameters.AddWithValue("@title", setDatabaseTextFieldNews(textValue, 0));

                        recordID = (long)cmd.ExecuteScalar();
                    }
                }

                return recordID;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"AddNewMetaDataForeignData: {ex.Message}");
                CloseConnection("songs", false);
                return 0;
            }
        }

        public static bool checkThisNewTextData(string selCaption, string intext)
        {
            try
            {
                string resultText = intext.Trim();
                
                if (resultText.Length > 0)
                {
                    return true;
                }
                else
                {
                    System.Windows.Forms.MessageBox.Show(
                        selCaption + Environment.NewLine + Environment.NewLine + sysCaptions_common_warning(5),
                        selCaption,
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                    return false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"checkThisNewTextData: {ex.Message}");
                return false;
            }
        }
    }
}

