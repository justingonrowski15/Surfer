```csharp
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using ADODB;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Database_NonPlayer
    {
        public static bool checkExistMent_DataCBO(object cbo, string titleField, string text)
        {
            try
            {
                // VB6 DataCombo logic - UI kontrollogika kivonva
                // A tényleges megvalósítás UI-függő, itt csak a logikai váz
                return false;
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "checkExistMent_DataCBO: " + ex.Message);
                return false;
            }
        }

        public static void fillDataCombo_Songs(object cbo, string query, string caller)
        {
            SqlDataReader rs = null;
            try
            {
                if (modComDB_SQLDatabase.checkSQLDatabase("songs") == false)
                {
                    return;
                }

                SqlConnection conn = modFormReferences.frm42NETDatabase.conSQLSongs;
                SqlCommand cmd = new SqlCommand(query, conn);
                rs = cmd.ExecuteReader(CommandBehavior.CloseConnection);

                // DataCombo binding logic - UI réteg, core logika itt nem implementálható
                // Az adatforrás elérhető rs-ben
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_Songs: " + ex.Message + " " + caller);
                modComDB_SQLDatabase.CloseConnection("songs", false);
            }
            finally
            {
                rs?.Close();
            }
        }

        public static void fillDataCombo_Structure(object cbo, string query, string caller)
        {
            SqlDataReader rs = null;
            try
            {
                if (modComDB_SQLDatabase.checkSQLDatabase("structure") == false)
                {
                    return;
                }

                SqlConnection conn = modFormReferences.frm42NETDatabase.conSQLStructures;
                SqlCommand cmd = new SqlCommand(query, conn);
                rs = cmd.ExecuteReader(CommandBehavior.CloseConnection);

                // DataCombo binding logic - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_Structure: " + ex.Message + " " + caller);
                modComDB_SQLDatabase.CloseConnection("structure", false);
            }
            finally
            {
                rs?.Close();
            }
        }

        public static void fillDataCombo_News(object cbo, string query, string caller)
        {
            SqlDataReader rs = null;
            try
            {
                if (modComDB_SQLDatabase.checkSQLDatabase("news") == false)
                {
                    return;
                }

                SqlConnection conn = modFormReferences.frm42NETDatabase.conSQLNews;
                SqlCommand cmd = new SqlCommand(query, conn);
                rs = cmd.ExecuteReader(CommandBehavior.CloseConnection);

                // DataCombo binding logic - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_News: " + ex.Message + " " + caller);
                modComDB_SQLDatabase.CloseConnection("news", false);
            }
            finally
            {
                rs?.Close();
            }
        }

        public static void fillDataCombo_Structure_OwnerRadio(object cbo)
        {
            try
            {
                DataTable rsTemp = new DataTable();
                rsTemp.Columns.Add("IDF", typeof(int));
                rsTemp.Columns.Add("TIF", typeof(string));

                if (modGlobals.radioArray_VIS[0] == true)
                {
                    DataRow row = rsTemp.NewRow();
                    row["IDF"] = 0;
                    row["TIF"] = modGlobals.sysCaptions_common_browser[30]; // "Minden állomáson"
                    rsTemp.Rows.Add(row);
                }

                for (int i = modGlobals.radioTitleArray.GetLowerBound(0); i <= modGlobals.radioTitleArray.GetUpperBound(0); i++)
                {
                    string thisRadio = modUtilities.getAvailableElementString(modGlobals.radioTitleArray, i);

                    if (i > 0)
                    {
                        if (thisRadio.Length > 0 && modUtilities.getAvailableElementBoolean(modGlobals.radioArray_VIS, i) == true)
                        {
                            DataRow row = rsTemp.NewRow();
                            row["IDF"] = i;
                            row["TIF"] = thisRadio;
                            rsTemp.Rows.Add(row);
                        }
                    }
                }

                // DataCombo binding - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_Structure_OwnerRadio: " + ex.Message);
            }
        }

        public static void fillDataCombo_Structure_OwnerRadioWithoutAll(object cbo)
        {
            try
            {
                DataTable rsTemp = new DataTable();
                rsTemp.Columns.Add("IDF", typeof(int));
                rsTemp.Columns.Add("TIF", typeof(string));

                for (long i = modGlobals.radioTitleArray.GetLowerBound(0); i <= modGlobals.radioTitleArray.GetUpperBound(0); i++)
                {
                    string thisRadio = modUtilities.getAvailableElementString(modGlobals.radioTitleArray, i);

                    if (i > 0)
                    {
                        if (thisRadio.Length > 0 && modUtilities.getAvailableElementBoolean(modGlobals.radioArray_VIS, i) == true)
                        {
                            DataRow row = rsTemp.NewRow();
                            row["IDF"] = i;
                            row["TIF"] = thisRadio;
                            rsTemp.Rows.Add(row);
                        }
                    }
                }

                // DataCombo binding - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_Structure_OwnerRadioWithoutAll: " + ex.Message);
            }
        }

        public static void fillDataCombo_CompactingGroups(object cbo)
        {
            try
            {
                DataTable rsTemp = new DataTable();
                rsTemp.Columns.Add("IDF", typeof(int));
                rsTemp.Columns.Add("TIF", typeof(string));

                DataRow row0 = rsTemp.NewRow();
                row0["IDF"] = 0;
                row0["TIF"] = modGlobals.sysCaptions_common_expression[18]; // "Törlés"
                rsTemp.Rows.Add(row0);

                DataRow row1 = rsTemp.NewRow();
                row1["IDF"] = 1;
                row1["TIF"] = modLanguage.GetThisLangText(modGlobals.sysCaptions_common_expression[26], "1"); // "1. csoport"
                rsTemp.Rows.Add(row1);

                DataRow row2 = rsTemp.NewRow();
                row2["IDF"] = 2;
                row2["TIF"] = modLanguage.GetThisLangText(modGlobals.sysCaptions_common_expression[26], "2"); // "2. csoport"
                rsTemp.Rows.Add(row2);

                DataRow row3 = rsTemp.NewRow();
                row3["IDF"] = 3;
                row3["TIF"] = modLanguage.GetThisLangText(modGlobals.sysCaptions_common_expression[26], "3"); // "3. csoport"
                rsTemp.Rows.Add(row3);

                DataRow row4 = rsTemp.NewRow();
                row4["IDF"] = 4;
                row4["TIF"] = modLanguage.GetThisLangText(modGlobals.sysCaptions_common_expression[26], "4"); // "4. csoport"
                rsTemp.Rows.Add(row4);

                // DataCombo binding - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_CompactingGroups: " + ex.Message);
            }
        }

        public static void fillDataCombo_Songs_CollabMode(object cbo)
        {
            try
            {
                DataTable rsTemp = new DataTable();
                rsTemp.Columns.Add("IDF", typeof(int));
                rsTemp.Columns.Add("TIF", typeof(string));

                rsTemp.Rows.Add(0, "");
                rsTemp.Rows.Add(1, "&");
                rsTemp.Rows.Add(2, "and");
                rsTemp.Rows.Add(3, "with");
                rsTemp.Rows.Add(4, "feat.");
                rsTemp.Rows.Add(5, "vs.");
                rsTemp.Rows.Add(6, "pres.");

                // DataCombo binding - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_Songs_CollabMode: " + ex.Message);
            }
        }

        public static void fillDataCombo_Genres(object cbo)
        {
            try
            {
                DataTable rsTemp = new DataTable();
                rsTemp.Columns.Add("IDF", typeof(int));
                rsTemp.Columns.Add("TIF", typeof(string));

                rsTemp.Rows.Add(0, modGlobals.sysCaptions_common_expression[6].Substring(0, Math.Min(20, modGlobals.sysCaptions_common_expression[6].Length))); // nincs adat
                rsTemp.Rows.Add(1, "Blues");
                rsTemp.Rows.Add(2, "Classical");
                rsTemp.Rows.Add(3, "Country");
                rsTemp.Rows.Add(4, "Electro/Dance");
                rsTemp.Rows.Add(5, "Electronica");
                rsTemp.Rows.Add(6, "Jazz");
                rsTemp.Rows.Add(7, "Latin");
                rsTemp.Rows.Add(8, "Metal");
                rsTemp.Rows.Add(9, "Mulatós");
                rsTemp.Rows.Add(10, "Pop");
                rsTemp.Rows.Add(11, "RAndB");
                rsTemp.Rows.Add(12, "Rap");
                rsTemp.Rows.Add(13, "Reggae");
                rsTemp.Rows.Add(14, "Rock");
                rsTemp.Rows.Add(15, "Soul");
                rsTemp.Rows.Add(16, "Soundtrack");
                rsTemp.Rows.Add(17, "World");
                rsTemp.Rows.Add(18, "NMMH - 18");
                rsTemp.Rows.Add(19, "NMMH - 19");

                // DataCombo binding - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_Genres: " + ex.Message);
            }
        }

        public static void fillDataCombo_Ages(object cbo)
        {
            try
            {
                DataTable rsTemp = new DataTable();
                rsTemp.Columns.Add("IDF", typeof(int));
                rsTemp.Columns.Add("TIF", typeof(string));

                rsTemp.Rows.Add(0, modGlobals.sysCaptions_common_expression[6].Substring(0, Math.Min(20, modGlobals.sysCaptions_common_expression[6].Length))); // nincs adat
                rsTemp.Rows.Add(1, modGlobals.sysCaptions_common_metadata[152].Substring(0, Math.Min(20, modGlobals.sysCaptions_common_metadata[152].Length))); // "Korhatár nélkül"
                rsTemp.Rows.Add(2, "6");
                rsTemp.Rows.Add(3, "12");
                rsTemp.Rows.Add(4, "16");
                rsTemp.Rows.Add(5, "18");
                rsTemp.Rows.Add(6, modGlobals.sysCaptions_common_metadata[153].Substring(0, Math.Min(20, modGlobals.sysCaptions_common_metadata[153].Length))); // "Nem közzétehetı"

                // DataCombo binding - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_Ages: " + ex.Message);
            }
        }

        public static void fillDataCombo_PublicService(object cbo)
        {
            try
            {
                DataTable rsTemp = new DataTable();
                rsTemp.Columns.Add("IDF", typeof(int));
                rsTemp.Columns.Add("TIF", typeof(string));

                rsTemp.Rows.Add(0, modGlobals.sysCaptions_common_expression[6]); // nincs adat
                rsTemp.Rows.Add(1, "T");
                rsTemp.Rows.Add(2, "H");
                rsTemp.Rows.Add(3, "F");

                // DataCombo binding - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_PublicService: " + ex.Message);
            }
        }

        public static void fillDataCombo_ProgramType(object cbo)
        {
            try
            {
                DataTable rsTemp = new DataTable();
                rsTemp.Columns.Add("IDF", typeof(int));
                rsTemp.Columns.Add("TIF", typeof(string));

                rsTemp.Rows.Add(0, modGlobals.sysCaptions_common_expression[6].Substring(0, Math.Min(20, modGlobals.sysCaptions_common_expression[6].Length))); // nincs adat
                rsTemp.Rows.Add(1, "A");
                rsTemp.Rows.Add(2, "B");
                rsTemp.Rows.Add(3, "C");
                rsTemp.Rows.Add(4, "D");
                rsTemp.Rows.Add(5, "E");
                rsTemp.Rows.Add(6, "F");
                rsTemp.Rows.Add(7, "G");
                rsTemp.Rows.Add(8, "H");
                rsTemp.Rows.Add(9, "I");

                // DataCombo binding - UI réteg
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fillDataCombo_ProgramType: " + ex.Message);
            }
        }

        public static void fillDataCombo_ProgramTypeForCLX(object cbo)
        {
            try
            {
                DataTable rsTemp = new DataTable();
                rsTemp.Columns.Add("IDF", typeof(int));
                rsTemp.Columns.Add("TIF", typeof(string));

                rsTemp.Rows.Add(0, modGlobals.sysCaptions_common_expression[157].Substring(0, Math.Min(20, modGlobals.sysCaptions_common_expression[157].Length))); // Nincs definiálva
                rsTemp.Rows.Add(1, modGlobals.sysCaptions_common_metadata[30].Substring(0, Math.Min(20
