
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using System.Windows.Forms;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    // frm42NetGrouping - Kategória és Trash kezelés
    public class Frm42NetGrouping
    {
        // Változók kategória szerkesztéshez
        private int[] editGridRow = new int[6];
        private int[] editGridCol = new int[6];
        private bool[] disableCBOChangeEvent = new bool[6];
        private long[] groupSourceRow = new long[6];
        private long[] selectedGroupID = new long[6];
        private string[] selectedGroupTitle = new string[6];

        // Trash kezelés változók
        private long sTrashRowSong;
        private long sTrashRowJingle;
        private long sTrashRowClx;
        private long sTrashRowVoice;

        // Kategória owner radio változások
        public void CboGrouping_00_Songs_OwnerRadio_Click(int area)
        {
            try
            {
                if (area == 0) return;
                // Ha zárolt, kilép
                // long id = CheckLongNumeric(GetDataCBO_ID(cboGrouping_00_Songs_OwnerRadio));
                // groupingRadioIs[0] = id;
                // DataGetMetaDataGroups();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CboGrouping_00_Songs_OwnerRadio_Click: {ex.Message}");
            }
        }

        public void CboGrouping_02_Jingles_OwnerRadio_Click(int area)
        {
            try
            {
                if (area == 0) return;
                // long id = CheckLongNumeric(GetDataCBO_ID(cboGrouping_02_Jingles_OwnerRadio));
                // groupingRadioIs[2] = id;
                // DataGetMetaDataGroups();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CboGrouping_02_Jingles_OwnerRadio_Click: {ex.Message}");
            }
        }

        public void CboGrouping_03_Clx_OwnerRadio_Click(int area)
        {
            try
            {
                if (area == 0) return;
                // long id = CheckLongNumeric(GetDataCBO_ID(cboGrouping_03_Clx_OwnerRadio));
                // groupingRadioIs[3] = id;
                // DataGetMetaDataGroups();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CboGrouping_03_Clx_OwnerRadio_Click: {ex.Message}");
            }
        }

        public void CboGrouping_04_Voices_OwnerRadio_Click(int area)
        {
            try
            {
                if (area == 0) return;
                // long id = CheckLongNumeric(GetDataCBO_ID(cboGrouping_04_Voices_OwnerRadio));
                // groupingRadioIs[4] = id;
                // DataGetMetaDataGroups();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CboGrouping_04_Voices_OwnerRadio_Click: {ex.Message}");
            }
        }

        // Kategória gombok
        public void BtnGrouping_AddNew_Click(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        AddNewSongCategory();
                        break;
                    case 2:
                        AddNewJingleGroup();
                        break;
                    case 3:
                        AddNewClxGroup();
                        break;
                    case 4:
                        AddNewVoiceGroup();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"BtnGrouping_AddNew_Click: {ex.Message}");
            }
        }

        public void BtnGrouping_Delete_Click(int index)
        {
            try
            {
                DialogResult ans = MessageBox.Show(
                    $"Törli a kategóriát?\n{selectedGroupTitle[index]}", 
                    "42NET", 
                    MessageBoxButtons.OKCancel, 
                    MessageBoxIcon.Question);

                if (ans != DialogResult.OK) return;

                // SetButton(btnGrouping_Delete[index], false, btnColorRed);

                string query = string.Empty;
                switch (index)
                {
                    case 0:
                        query = Query_GroupDeletion("songs", selectedGroupID[0], "MAM törlés");
                        ExecuteQuery_SQL("songs", query);
                        break;
                    case 2:
                        query = Query_GroupDeletion("jingles", selectedGroupID[2], "MAM törlés");
                        ExecuteQuery_SQL("structure", query);
                        break;
                    case 3:
                        query = Query_GroupDeletion("clx", selectedGroupID[3], "MAM törlés");
                        ExecuteQuery_SQL("structure", query);
                        break;
                    case 4:
                        query = Query_GroupDeletion("voice", selectedGroupID[4], "MAM törlés");
                        ExecuteQuery_SQL("structure", query);
                        break;
                }

                WriteDatabaseUpdated("uac");
                // Refresh_Categories(index, true);
                // SetFormBackAsActual(frm42MetaData);
                DataGetMetaDataGroups();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"BtnGrouping_Delete_Click: {ex.Message}");
            }
        }

        // Új kategóriák hozzáadása
        private void AddNewSongCategory()
        {
            try
            {
                long groupID = AddNewSongCategoryToDatabase("Új dal kategória", 0 /* groupingRadioIs[0] */);
                DataGetMetaDataGroups();
                // int where = FindNewestRecordInGrid(flxSongCategory);
                // Grid highlight és szerkesztés logika
                WriteDatabaseUpdated("uac");
                // SetFormBackAsActual(frm42MetaData);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"AddNewSongCategory: {ex.Message}");
            }
        }

        private void AddNewJingleGroup()
        {
            try
            {
                long groupID = AddNewJingleGroupToDatabase("Új szignál kategória", 0 /* groupingRadioIs[2] */);
                DataGetMetaDataGroups();
                WriteDatabaseUpdated("uac");
                // SetFormBackAsActual(frm42MetaData);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"AddNewJingleGroup: {ex.Message}");
            }
        }

        private void AddNewClxGroup()
        {
            try
            {
                long groupID = AddNewCLXGroupToDatabase("Új clx kategória", 0 /* groupingRadioIs[3] */);
                DataGetMetaDataGroups();
                WriteDatabaseUpdated("uac");
                // SetFormBackAsActual(frm42MetaData);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"AddNewClxGroup: {ex.Message}");
            }
        }

        private void AddNewVoiceGroup()
        {
            try
            {
                long groupID = AddNewVoiceGroupToDatabase("Új voice kategória", 0 /* groupingRadioIs[4] */);
                DataGetMetaDataGroups();
                // UpdateVoiceGroupArraysOnChange();
                WriteDatabaseUpdated("uac");
                // SetFormBackAsActual(frm42MetaData);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"AddNewVoiceGroup: {ex.Message}");
            }
        }

        // Grid események - dalok
        public void FlxSongCategory_DblClick()
        {
            try
            {
                // HideAddNewComponents("songs");
                disableCBOChangeEvent[0] = true;
                
                // Grid cella szerkesztés logika thisRow, thisCol alapján
                // Switch case a különböző oszlopokhoz

                disableCBOChangeEvent[0] = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"FlxSongCategory_DblClick: {ex.Message}");
            }
        }

        // Trash kezelés
        public void BtnTrash_Restore_Click(int index)
        {
            try
            {
                DialogResult ans = MessageBox.Show(
                    "Visszaállítja a kiválasztott hanganyago(ka)t?", 
                    "42NET", 
                    MessageBoxButtons.OKCancel, 
                    MessageBoxIcon.Question);

                if (ans != DialogResult.OK) return;

                // fraMainProgressbar.Visible = true;

                switch (index)
                {
                    case 0: // Dalok
                        // DeleteThisOrSelectedSound("restoreback", "Trash: visszaállítás", "D", ...);
                        WriteDatabaseUpdated("songs");
                        // Refresh_Database(0, true);
                        break;
                    case 2: // Jingle-ök
                        WriteDatabaseUpdated("jingles");
                        break;
                    case 3: // CLX
                        WriteDatabaseUpdated("clx");
                        break;
                    case 4: // Voice
                        WriteDatabaseUpdated("voices");
                        break;
                }

                DataGetMetaDataTrash();
                // fraMainProgressbar.Visible = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"BtnTrash_Restore_Click: {ex.Message}");
            }
        }

        public void BtnTrash_Delete_Click(int index)
        {
            try
            {
                DialogResult ans = MessageBox.Show(
                    "Véglegesen törli a kiválasztott hanganyago(ka)t?", 
                    "42NET", 
                    MessageBoxButtons.OKCancel, 
                    MessageBoxIcon.Question);

                if (ans != DialogResult.OK) return;

                // fraMainProgressbar.Visible = true;

                switch (index)
                {
                    case 0: // Dalok
                        // DeleteThisOrSelectedSound("finaldelete", ...);
                        break;
                    case 2: // Jingles
                        break;
                    case 3: // CLX
                        break;
                    case 4: // Voice
                        break;
                }

                DataGetMetaDataTrash();
                // fraMainProgressbar.Visible = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"BtnTrash_Delete_Click: {ex.Message}");
            }
        }

        // Adatlekérdezések
        public void DataGetMetaDataGroups()
        {
            try
            {
                string metaDataFlagIs = "D"; // Példa flag

                switch (metaDataFlagIs)
                {
                    case "D": // Songs
                        // SetButton(btnGrouping_Delete[0], false, btnColorRed);
                        // InitThisGridButSimple(flxSongCategory);
                        // SetFlexRecordset_Main("songcategory", songCategoryQuery_Grouping(...), flxSongCategory);
                        // FormatSongCategory_Grouping(flxSongCategory);
                        break;
                    case "S": // Jingles
                        break;
                    case "C": // CLX
                        break;
                    case "V": // Voice
                        // CountVoicesAndCreateArray();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"DataGetMetaDataGroups: {ex.Message}");
            }
        }

        public void DataGetMetaDataTrash()
        {
            try
            {
                string metaDataFlagIs = "D"; // Példa

                switch (metaDataFlagIs)
                {
                    case "D":
                        // InitThisGridButSimple(flxSongsTrash);
                        // SetFlexRecordset_Main("songtrash", songQueryTrash(...), flxSongsTrash);
                        break;
                    case "S":
                        break;
                    case "C":
                        break;
                    case "V":
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"DataGetMetaDataTrash: {ex.Message}");
            }
        }

        // Segédfüggvények (példák - implementálandók)
        private long AddNewSongCategoryToDatabase(string title, long radioId)
        {
            // SQL INSERT végrehajtás
            return 0;
        }

        private long AddNewJingleGroupToDatabase(string title, long radioId)
        {
            return 0;
        }

        private long AddNewCLXGroupToDatabase(string title, long radioId)
        {
            return 0;
        }

        private long AddNewVoiceGroupToDatabase(string title, long radioId)
        {
            return 0;
        }

        private string Query_GroupDeletion(string type, long id, string reason)
        {
            return $"UPDATE tbl SET deleted=1 WHERE id={id}";
        }

        private void ExecuteQuery_SQL(string database, string query)
        {
            // SQL végrehajtás Microsoft.Data.SqlClient-tel
        }

        private void WriteDatabaseUpdated(string type)
        {
            // Adatbázis frissítés jelzése
        }

        private void ErrorLogWrite(string level, string message)
        {
            // Hiba naplózás
            Console.WriteLine($"{level}: {message}");
        }
    }
}

