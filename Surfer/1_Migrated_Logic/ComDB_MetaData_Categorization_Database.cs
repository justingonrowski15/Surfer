```csharp
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using System.Windows.Forms;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Categorization_Database
    {
        public static void createPermissionsForSelector()
        {
            try
            {
                if (GlobalVariables.defApplicationName != "AdminTools")
                {
                    PermissionsModule.addTasksToPermissions_06_MusicScheduler();
                }
                PermissionsModule.openThisUserPermissionThisApp(PermissionsModule.getThisJobID("MusicScheduler"));
                PermissionsModule.createBiggestPermissionArrayForThisAppication(GlobalVariables.permission_code_06_MusicScheduler);
                PermissionsModule.setPermissionBooleanValues_06_MusicScheduler();
            }
            catch (Exception ex)
            {
                ErrorLogModule.ErrorLogWrite("ERR", $"Selector createPermissionsForSelector: {ex.Message}");
            }
        }

        public static void fillReceiver(string fillWhat)
        {
            try
            {
                var frmCategorization = Forms.frm42MetaData.frmEmbedCategorization;

                switch (fillWhat)
                {
                    case "category":
                        SelectorFlexInit();
                        setCategoryFlexRecordsetGrouping(Query_Select_Table_Category_All(), frmCategorization.flxSelectorCategory);
                        CategorizationReceiverFlexInit();
                        setCategoryFlexRecordsetGrouping(Query_Select_Table_Category_All(), frmCategorization.flxCategoryReceiver);
                        break;

                    case "style":
                        setStyleFlexRecordset("clocks style", Query_Select_Table_Style_All(), frmCategorization.flxSelectorStyle);
                        setStyleFlexRecordset("grouping style", Query_Select_Table_Style_All(), frmCategorization.flxStyleReceiver);
                        break;

                    case "tempo":
                        setStyleFlexRecordset("clocks tempo", Query_Select_Table_Tempo_All(), frmCategorization.flxSelectorTempo);
                        setStyleFlexRecordset("grouping tempo", Query_Select_Table_Tempo_All(), frmCategorization.flxTempoReceiver);
                        break;

                    case "language":
                        setStyleFlexRecordset("clocks language", Query_Select_Table_Language_All(), frmCategorization.flxSelectorLanguage);
                        setStyleFlexRecordset("grouping language", Query_Select_Table_Language_All(), frmCategorization.flxLanguageReceiver);
                        break;

                    case "jingles":
                        jingleCategoryFlexInit_Categorization();
                        DataGetJingleCategoryCategorization(frmCategorization.flxJingleGroupReceiver);
                        JingleGroupSetHeaderSelector();

                        var grid = frmCategorization.flxJingleGroupReceiver;
                        grid.AddItem(0, 1);
                        grid.TextMatrix[1, 1] = GlobalVariables.sysCaptions_common_browser[35];
                        grid.TextMatrix[1, 2] = "0";
                        grid.TextMatrix[1, 3] = "0";
                        grid.TextMatrix[1, 4] = "";

                        fillDataCombo_Structure_YesNo(frmCategorization.cboSetJingleInAutomatic);

                        DataGetJingleCategoryCategorization(frmCategorization.flxSelectorJingle);
                        JingleSetHeaderSelector();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogModule.ErrorLogWrite("ERR", $"Selector fillReceiver: {ex.Message}");
            }
        }

        public static string Query_Select_Table_Category_All()
        {
            string query = $"SELECT {GlobalVariables.defMetaDataForeignKeyTable_ID} AS HE, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_Title} AS TIF, " +
                $"{GlobalVariables.defSongCategoryMaxFreq} AS cnt, " +
                $"{GlobalVariables.defSongCategoryMaxFreqPerformer} AS fkprc, " +
                $"{GlobalVariables.defSongCategoryHourDifference} AS fkHighCat, " +
                $"{GlobalVariables.defSongCategoryColor} AS Szín, " +
                $"{GlobalVariables.defSongCategoryShortTitle} AS fkRov, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_ID} AS IDF" +
                $" FROM {GlobalVariables.defTblMetaDataSongCategory}" +
                $" WHERE {GlobalVariables.defMetaDataForeignKeyTable_Deleted} = 0";

            query += $" ORDER BY {GlobalVariables.defMetaDataForeignKeyTable_Title} ASC";

            return query;
        }

        public static string Query_Select_Table_Style_All()
        {
            string query = $"SELECT {GlobalVariables.defMetaDataForeignKeyTable_ID} AS IDF, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_Title} AS TIF, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_Title} AS cnt, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_Title} AS prc" +
                $" FROM {GlobalVariables.defTblMetaDataSongStyle}";

            return query;
        }

        public static string Query_Select_Table_Tempo_All()
        {
            string query = $"SELECT {GlobalVariables.defMetaDataForeignKeyTable_ID} AS IDF, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_Title} AS TIF, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_Title} AS cnt, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_Title} AS prc" +
                $" FROM {GlobalVariables.defTblMetaDataSongTempo}";

            return query;
        }

        public static string Query_Select_Table_Language_All()
        {
            string query = $"SELECT {GlobalVariables.defMetaDataForeignKeyTable_ID} AS IDF" +
                $", {GlobalVariables.defMetaDataForeignKeyTable_Title} AS TIF, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_Title} AS fkcnt, " +
                $"{GlobalVariables.defMetaDataForeignKeyTable_Title} AS fkprc" +
                $" FROM {GlobalVariables.defTblMetaDataLanguage}";

            return query;
        }

        public static void setCategoryFlexRecordsetGrouping(string query, object grid)
        {
            try
            {
                int lRow;
                int selColor;

                if (!DatabaseModule.checkSQLDatabase("songs"))
                {
                    return;
                }

                using (SqlConnection conn = Forms.frm42NETDatabase.conSQLSongs)
                using (SqlCommand cmd = new SqlCommand(query, conn))
                using (SqlDataAdapter adapter = new SqlDataAdapter(cmd))
                {
                    DataTable dt = new DataTable();
                    adapter.Fill(dt);

                    var flexGrid = (dynamic)grid;
                    flexGrid.Redraw = false;

                    if (dt.Rows.Count > 0)
                    {
                        flexGrid.DataSource = dt;
                    }
                    else
                    {
                        flexGrid.Clear();
                        flexGrid.Rows = 1;
                    }

                    flexGrid.AddItem("", 1);
                    flexGrid.TextMatrix[1, 1] = GlobalVariables.sysCaptions_common_metadata[257] + "1";
                    flexGrid.TextMatrix[1, 7] = "h1";

                    flexGrid.AddItem("", 2);
                    flexGrid.TextMatrix[2, 1] = GlobalVariables.sysCaptions_common_metadata[257] + "2";
                    flexGrid.TextMatrix[2, 7] = "h2";

                    flexGrid.AddItem("", 3);
                    flexGrid.TextMatrix[3, 1] = GlobalVariables.sysCaptions_common_metadata[257] + "3";
                    flexGrid.TextMatrix[3, 7] = "h3";

                    flexGrid.AddItem("", 4);
                    flexGrid.TextMatrix[4, 1] = GlobalVariables.sysCaptions_common_browser[35];
                    flexGrid.TextMatrix[4, 7] = "r";

                    flexGrid.TextMatrix[0, 0] = "";
                    if (flexGrid.Cols > 1) flexGrid.TextMatrix[0, 2] = GlobalVariables.sysCaptions_selector_expression[18];
                    if (flexGrid.Cols > 2) flexGrid.TextMatrix[0, 3] = "%";

                    flexGrid.row = 1;
                    flexGrid.col = 0;
                    flexGrid.CellBackColor = GlobalVariables.defHighCatH1Color;
                    flexGrid.col = 1;
                    flexGrid.CellBackColor = 0xE0E0E0;
                    flexGrid.col = 2;
                    flexGrid.CellBackColor = 0xE0E0E0;

                    flexGrid.row = 2;
                    flexGrid.col = 0;
                    flexGrid.CellBackColor = GlobalVariables.defHighCatH2Color;
                    flexGrid.col = 1;
                    flexGrid.CellBackColor = 0xE0E0E0;
                    flexGrid.col = 2;
                    flexGrid.CellBackColor = 0xE0E0E0;

                    flexGrid.row = 3;
                    flexGrid.col = 0;
                    flexGrid.CellBackColor = GlobalVariables.defHighCatH3Color;
                    flexGrid.col = 1;
                    flexGrid.CellBackColor = 0xE0E0E0;
                    flexGrid.col = 2;
                    flexGrid.CellBackColor = 0xE0E0E0;

                    flexGrid.row = 4;
                    flexGrid.col = 0;
                    flexGrid.CellBackColor = GlobalVariables.defReserveCatColor;
                    flexGrid.col = 1;
                    flexGrid.CellBackColor = 0xE0E0E0;
                    flexGrid.col = 2;
                    flexGrid.CellBackColor = 0xE0E0E0;

                    for (lRow = 5; lRow <= flexGrid.Rows - 1; lRow++)
                    {
                        flexGrid.TextMatrix[lRow, 0] = "";
                        if (flexGrid.Cols > 1) flexGrid.TextMatrix[lRow, 2] = "0";
                        if (flexGrid.Cols > 2) flexGrid.TextMatrix[lRow, 3] = "0";

                        flexGrid.col = 0;
                        flexGrid.row = lRow;
                        selColor = UtilityModule.checkLongNumeric(flexGrid.TextMatrix[lRow, 5]);
                        if (selColor > 0) flexGrid.CellBackColor = selColor;
                    }

                    flexGrid.Redraw = true;
                }
            }
            catch (Exception ex)
            {
                ErrorLogModule.ErrorLogWrite("ERR", $"Selector setCategoryFlexRecordsetGrouping: {ex.Message}");
            }
        }

        public static void setStyleFlexRecordset(string caller, string query, object grid)
        {
            try
            {
                int lRow;

                if (!DatabaseModule.checkSQLDatabase("songs"))
                {
                    return;
                }

                using (SqlConnection conn = Forms.frm42NETDatabase.conSQLSongs)
                using (SqlCommand cmd = new SqlCommand(query, conn))
                using (SqlDataAdapter adapter = new SqlDataAdapter(cmd))
                {
                    DataTable dt = new DataTable();
                    adapter.Fill(dt);

                    var flexGrid = (dynamic)grid;

                    if (dt.Rows.Count > 0)
                    {
                        flexGrid.DataSource = dt;
                    }
                    else
                    {
                        flexGrid.Clear();
                        flexGrid.Rows = 1;
                    }

                    if (flexGrid.Cols > 1) flexGrid.TextMatrix[0, 2] = GlobalVariables.sysCaptions_selector_expression[18];
                    if (flexGrid.Cols > 2) flexGrid.TextMatrix[0, 3] = "%";

                    for (lRow = 1; lRow <= flexGrid.Rows - 1; lRow++)
                    {
                        if (flexGrid.Cols > 1) flexGrid.TextMatrix[lRow, 2] = "0";
                        if (flexGrid.Cols > 2) flexGrid.TextMatrix[lRow, 3] = "0";
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogModule.ErrorLogWrite("ERR", $"Selector setStyleFlexRecordset: {ex.Message} {caller}");
            }
        }

        public static void DataGetSong_Categorization(string records, string searchQuery)
        {
            try
            {
                int lCol;
                int sRow;

                var frm = Forms.frm42NetCategorization;
                var frmCat = Forms.frm42MetaData.frmEmbedCategorization;

                if (records == "ALL")
                {
                    FlexGridModule.setFlexRecordset_Main("DataGetSong_Categorization", 
                        songFlxSearchedQuery_Categorization(""), frmCat.flxRecordsSender);
                }
                else if (records == "THIS")
                {
                    FlexGridModule.setFlexRecordset_Main("DataGetSong_Categorization", 
                        songFlxSearchedQuery_Categorization(searchQuery), frmCat.flxRecordsSender);
                }

                SongsSetHeader();

                var grid = frmCat.flxRecordsSender;
                grid.Redraw = false;

                for (lCol = 3; lCol <= grid.Cols - 1; lCol++)
                {
                    grid.ColWidth[lCol] = 0;
                }

                frm.btnDeleteAll.Visible = false;

                if (grid.Rows > 1 && UtilityModule.checkLongNumeric(grid.TextMatrix[1, 4]) > 0)
                {
                    if (GlobalVariables.PERM_APP_06_mus_songs)
                    {
                        frmCat.btnSelectAllInList_Songs.Visible = true;
                        frmCat.btnDeselect_Songs.Visible = true;
                    }
                }
                else
                {
                    frmCat.lblSongCount = GlobalVariables.sysCaptions_common_warning[34];
                    frmCat.btnDeleteAll.Visible = false;

                    if (GlobalVariables.PERM_APP_06_mus_songs)
                    {
                        frmCat.btnSelectAllInList_Songs.Visible = false;
                        frmCat.btnDeselect_Songs.Visible = false;
                    }

                    grid.Visible = true;
                    grid.Redraw = true;
                    return;
                }

                for (sRow = 1; sRow <= grid.Rows - 1; sRow++)
                {
                    Application.DoEvents();
                
