
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic.Data;
using Surfer.Core.LegacyLogic.Utils;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_TrashManagement
    {
        public static void manageTrashNow(string selFlagOrAll, object selForm, string trashMode,
                                         object mainCaption, object selCaption, object pgbComponent)
        {
            try
            {
                long lngTodayDay;

                string querySongs;
                string queryJingles;
                string queryVoices;

                lngTodayDay = DateTimeHelper.NormalToUnix(DateTime.Today.ToString("d") + " 00:00:00", "manageTrashNow");
                querySongs = $"SELECT {DatabaseConstants.def_00_DataID}, {DatabaseConstants.def_00_Title} FROM {DatabaseConstants.defTblSong} WHERE {DatabaseConstants.def_00_DayOfDeletion} < {lngTodayDay}";
                queryJingles = $"SELECT {DatabaseConstants.def_00_ID}, {DatabaseConstants.def_00_Title} FROM {DatabaseConstants.defTblJingle} WHERE {DatabaseConstants.def_00_DayOfDeletion} < {lngTodayDay}";
                queryVoices = $"SELECT {DatabaseConstants.def_00_ID}, {DatabaseConstants.def_00_Title} FROM {DatabaseConstants.defTblVoice} WHERE {DatabaseConstants.def_00_DayOfDeletion} < {lngTodayDay}";

                switch (selFlagOrAll)
                {
                    case "D":
                        manageTrashSelectedFlag(selForm, "D", querySongs, trashMode, mainCaption, selCaption, pgbComponent);
                        break;
                    case "S":
                        manageTrashSelectedFlag(selForm, "S", queryJingles, trashMode, mainCaption, selCaption, pgbComponent);
                        break;
                    case "V":
                        manageTrashSelectedFlag(selForm, "V", queryVoices, trashMode, mainCaption, selCaption, pgbComponent);
                        break;
                    default:
                        manageTrashSelectedFlag(selForm, "D", querySongs, trashMode, mainCaption, selCaption, pgbComponent);
                        manageTrashSelectedFlag(selForm, "S", queryJingles, trashMode, mainCaption, selCaption, pgbComponent);
                        manageTrashSelectedFlag(selForm, "V", queryVoices, trashMode, mainCaption, selCaption, pgbComponent);
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"manageTrashNow: {ex.Message}");
            }
        }

        private static void manageTrashSelectedFlag(object selForm, string selFlag, string selQuery, string trashMode,
                                                    object mainCaption, object selCaption, object pgbComponent)
        {
            SqlDataReader rs = null;
            SqlConnection connection = null;

            try
            {
                long where = 0;

                // check frm42NETDatabase.conSQLSongs
                if (DatabaseHelper.checkSQLDatabase("songs") == false)
                {
                    return;
                }

                connection = DatabaseHelper.GetConnection("songs");
                SqlCommand cmd = new SqlCommand(selQuery, connection);

                if (connection.State != ConnectionState.Open)
                {
                    connection.Open();
                }

                rs = cmd.ExecuteReader();

                dynamic formObj = selForm;
                dynamic mainCaptionObj = mainCaption;
                dynamic selCaptionObj = selCaption;
                dynamic pgbObj = pgbComponent;

                formObj.fraMainProgressbar.Visible = true;
                formObj.fraMainProgressbar.ZOrder(0);
                mainCaptionObj.Caption = "Trash kezelés";

                DataTable dt = new DataTable();
                dt.Load(rs);
                int recordCount = dt.Rows.Count;

                pgbObj.min = 0;
                pgbObj.value = 0;
                pgbObj.max = recordCount + 1;

                foreach (DataRow row in dt.Rows)
                {
                    selCaptionObj.Caption = row[1].ToString();
                    pgbObj.value = where;
                    System.Windows.Forms.Application.DoEvents();

                    TrashManagement.sendSelectedSoundsToTrash(trashMode, selFlag, Convert.ToInt64(row[0]));
                    where = where + 1;
                }

                formObj.pgbMainProgressBar.Visible = false;
            }
            catch (Exception ex)
            {
                dynamic formObj = selForm;
                formObj.fraMainProgressbar.Visible = false;
                ErrorLogger.ErrorLogWrite("ERR", $"manageTrashSelectedFlag: {ex.Message}");
                DatabaseHelper.CloseConnection("songs", false);
            }
            finally
            {
                if (rs != null && !rs.IsClosed)
                {
                    rs.Close();
                }
            }
        }
    }
}

