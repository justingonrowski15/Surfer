
using System;
using System.Data;
using System.Linq;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public class Frm42SongDatabase
    {
        private string[] perfArray;
        private string selScroll;
        private string selectedDatabaseEdit;
        private bool dataUpdate;
        private bool dataAddNew;
        private string rowhead;
        private string heading;
        private string selectQuery;
        private string selectedTable;
        private string selectedTableID;
        private string selectedTitle;
        private int selectedDatabaseCBO;
        private long cboItem1;
        private long cboItem2;
        private long cboItem3;
        private bool dataUpdate_Group;
        private bool dataAddNew_Group;

        private const long WIDTH_MIN = 4890;
        private const long WIDTH_MAX = 14430;

        // Adatbázis flex inicializálás
        private void DatabaseFlexInit()
        {
            // Üzleti logika: Grid inicializálása 2 sor, 3 oszlop
            // Fejléc sor, nincs fix oszlop
        }

        // MSHFlexGrid sor keresése ID alapján
        public long GetMSHFlexRowByID(string grid, long ID)
        {
            try
            {
                // Üzleti logika: Adott grid-ben ID alapján sor keresése
                // Visszatérés: sor index vagy 0
                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"GetMSHFlexRowByID: {ex.Message}");
                return 0;
            }
        }

        // Adatbázis flex recordset beállítás
        private DataTable SetDatabaseFlexRecordset(string query)
        {
            try
            {
                // SQL kapcsolat ellenőrzés
                if (!CheckSQLDatabase("songs"))
                {
                    return null;
                }

                using (var connection = new SqlConnection(GetConnectionString("songs")))
                {
                    connection.Open();
                    using (var command = new SqlCommand(query, connection))
                    {
                        using (var adapter = new SqlDataAdapter(command))
                        {
                            var dataTable = new DataTable();
                            adapter.Fill(dataTable);

                            if (dataTable.Rows.Count > 0)
                            {
                                // chr(39) csere aposztróf-ra
                                foreach (DataRow row in dataTable.Rows)
                                {
                                    if (row.ItemArray.Length > 1 && row[1] != DBNull.Value)
                                    {
                                        row[1] = row[1].ToString().Replace("chr(39)", "'");
                                    }
                                }
                            }
                            return dataTable;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"SetDatabaseFlexRecordset: {ex.Message}");
                CloseConnection("songs", false);
                return null;
            }
        }

        // MAIN DATABASE gomb események
        private void CmdDatabaseSongNew_Click()
        {
            try
            {
                Data_Enabled_Main(true);
                dataUpdate = false;
                dataAddNew = true;
                // txtDatabaseSel törlése és fókusz
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongNew_Click: {ex.Message}");
            }
        }

        private void CmdDatabaseSongCancel_Click()
        {
            try
            {
                Data_Enabled_Main(false);
                dataUpdate = false;
                dataAddNew = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongCancel_Click: {ex.Message}");
            }
        }

        private void CmdDatabaseSongEdit_Click()
        {
            try
            {
                Data_Enabled_Main(true);
                dataUpdate = true;
                dataAddNew = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongEdit_Click: {ex.Message}");
            }
        }

        private void CmdDatabaseSongOK_Click()
        {
            try
            {
                long dataID = 0;
                Data_Enabled_Main(false);

                if (dataAddNew)
                {
                    string txtDatabaseSelValue = GetTextBoxValue("txtDatabaseSel");
                    if (!string.IsNullOrEmpty(txtDatabaseSelValue))
                    {
                        dataID = AddNewMetaDataSongData(rowhead, selectedTable, selectedTableID, selectedTitle, txtDatabaseSelValue);
                        SetTextBoxValue("txtDatabaseID", dataID.ToString());
                        DatabaseFlexInit();
                        SetDatabaseFlexRecordset(selectQuery);
                        if (dataID > 0) GetMSHFlexRowByID("flxDatabase", dataID);
                    }
                }

                if (dataUpdate)
                {
                    string txtDatabaseSelValue = GetTextBoxValue("txtDatabaseSel");
                    if (txtDatabaseSelValue.Length > 0)
                    {
                        dataID = long.Parse(GetTextBoxValue("txtDatabaseID"));
                        UpdateMetaDataSongData(selectedTable, selectedTableID, selectedTitle, txtDatabaseSelValue.Trim(), dataID);
                        DatabaseFlexInit();
                        SetDatabaseFlexRecordset(selectQuery);
                        if (dataID > 0) GetMSHFlexRowByID("flxDatabase", dataID);
                    }
                }

                perfArray = GetAngleArray_Main("database performer", "defTblMetaDataPerformer", "defMetaDataForeignKeyTable_ID", "defMetaDataForeignKeyTable_Title");
                dataUpdate = false;
                dataAddNew = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongOK_Click: {ex.Message}");
            }
        }

        private void CmdDatabaseSongDelete_Click()
        {
            try
            {
                long ID = CheckLongNumeric(GetTextBoxValue("txtDatabaseID"));
                string txtDatabaseSelValue = GetTextBoxValue("txtDatabaseSel");

                // Megerősítés kérdés
                if (MessageBoxConfirm($"Biztos törli?\n{txtDatabaseSelValue}"))
                {
                    if (selectedDatabaseEdit != "category")
                    {
                        RecordDelete_Songs(selectedTable, selectedTableID, ID);
                    }
                    else
                    {
                        ExecuteQuery_SQL("structure", QueryGroupDeletion("songs", ID, "42NET Surfer törlés"));
                    }

                    DatabaseFlexInit();
                    SetDatabaseFlexRecordset(selectQuery);
                    SetTextBoxValue("txtDatabaseSel", $"törölve: {txtDatabaseSelValue}");
                    dataUpdate = false;
                    dataAddNew = false;
                    perfArray = GetAngleArray_Main("database performer", "defTblMetaDataPerformer", "defMetaDataForeignKeyTable_ID", "defMetaDataForeignKeyTable_Title");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongDelete_Click: {ex.Message}");
            }
        }

        // PERFORMER GROUP gomb események
        private void CmdGroupNew_Click()
        {
            try
            {
                Data_Enabled_Group(true);
                dataUpdate_Group = false;
                dataAddNew_Group = true;
                SetTextBoxValue("txtGroupID", "");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdGroupNew_Click: {ex.Message}");
            }
        }

        private void CmdGroupOK_Click()
        {
            try
            {
                long dataID = 0;
                int editedRow = 0;

                if (dataAddNew_Group)
                {
                    string txtGroupSelValue = GetTextBoxValue("txtGroupSel").Trim();
                    if (!string.IsNullOrEmpty(txtGroupSelValue))
                    {
                        dataID = AddNewMetaDataSongData("groups", "defTblMetaDataPerformerGroup", "defMetaDataForeignKeyTable_ID", "defMetaDataForeignKeyTable_Title", txtGroupSelValue);
                        SetTextBoxValue("txtGroupID", dataID.ToString());
                        DatabaseFlexInit();
                        if (dataID > 0) editedRow = (int)GetMSHFlexRowByID("flxGroup", dataID);
                    }
                }
                else if (dataUpdate_Group)
                {
                    string txtGroupSelValue = GetTextBoxValue("txtGroupSel").Trim();
                    if (!string.IsNullOrEmpty(txtGroupSelValue))
                    {
                        dataID = long.Parse(GetTextBoxValue("txtGroupID"));
                        UpdateMetaDataSongData("defTblMetaDataPerformerGroup", "defMetaDataForeignKeyTable_ID", "defMetaDataForeignKeyTable_Title", txtGroupSelValue, dataID);
                        DatabaseFlexInit();
                        if (dataID > 0) editedRow = (int)GetMSHFlexRowByID("flxGroup", dataID);
                    }
                }

                dataUpdate_Group = false;
                dataAddNew_Group = false;
                UpdateNow_Group(editedRow);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdGroupOK_Click: {ex.Message}");
            }
        }

        private void CmdGroupDelete_Click()
        {
            try
            {
                string txtGroupSelValue = GetTextBoxValue("txtGroupSel");
                if (MessageBoxConfirm($"Biztos törli az előadó csoportot?\n{txtGroupSelValue}"))
                {
                    long groupID = long.Parse(GetTextBoxValue("txtGroupID").Trim());
                    RecordDelete_Songs("defTblMetaDataPerformerGroup", "defMetaDataForeignKeyTable_ID", groupID.ToString());
                    DatabaseFlexInit();
                    SetPerformer_GroupsID_Array();
                    dataUpdate_Group = false;
                    dataAddNew_Group = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdGroupDelete_Click: {ex.Message}");
            }
        }

        private void ListPerformerGroupItems(string selCommand)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(selCommand)) return;

                string[] commandArray = selCommand.Split('|');
                int where = 1;

                foreach (string item in commandArray)
                {
                    long selID = CheckNumeric(item);
                    if (selID > 0)
                    {
                        string selTitle = GetAvailableElementString(perfArray, selID);
                        if (!string.IsNullOrWhiteSpace(selTitle))
                        {
                            // Grid hozzáadás logika
                            where++;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"ListPerformerGroupItems: {ex.Message}");
            }
        }

        private void BtnAddPerformerToGroup_Click()
        {
            try
            {
                long perfID = CheckLongNumeric(GetTextBoxValue("txtDatabaseID"));
                long groupID = CheckLongNumeric(GetTextBoxValue("txtGroupID"));

                if (groupID == 0) return;

                string newItemCommand = GetTextBoxValue("txtItemsCommand") + perfID + "|";
                ExecuteQuery_SQL("songs", $"UPDATE defTblMetaDataPerformerGroup SET defSongPerfGroupCommand = '{newItemCommand}' WHERE defMetaDataForeignKeyTable_ID = {groupID}");
                SetPerformer_GroupsID_Array();
                DatabaseFlexInit();
                SetTextBoxValue("txtItemsCommand", newItemCommand);
                ListPerformerGroupItems(newItemCommand);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"BtnAddPerformerToGroup_Click: {ex.Message}");
            }
        }

        private void BtnFilterGroupsByPerformer_Click()
        {
            try
            {
                long searchedPerformerID = CheckLongNumeric(GetTextBoxValue("txtDatabaseID"));
                DatabaseFlexInit();
                // Szűrés logika
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"BtnFilterGroupsByPerformer_Click: {ex.Message}");
            }
        }

        // Segéd metódusok
        private void UpdateNow(int selRow)
        {
            try
            {
                Data_Enabled_Main(false);
                dataUpdate = false;
                dataAddNew = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"UpdateNow: {ex.Message}");
            }
        }

        private void UpdateNow_Group(int selRow)
        {
            try
            {
                Data_Enabled_Group(false);
                dataUpdate_Group = false;
                dataAddNew_Group = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"UpdateNow_Group: {ex.Message}");
            }
        }

        private void UpdateNow_GroupItem(int selRow)
        {
        }

        private void Data_Enabled_Main(bool toEnable)
        {
        }

        private void Data_Enabled_Group(bool toEnable)
        {
        }

        // Külső függvények (placeholder)
        private bool CheckSQLDatabase(string dbName) => true;
        private string GetConnectionString(string dbName) => "";
        private void ErrorLogWrite(string level, string message) { }
        private void CloseConnection(string dbName, bool flag) { }
        private long CheckLongNumeric(string value) => long.TryParse(value, out long result) ? result : 0;
        private long CheckNumeric(string value) => long.TryParse(value, out long result) ? result : 0;
        private long AddNewMetaDataSongData(string p1, string p2, string p3, string p4, string p5) => 0;
        private void UpdateMetaDataSongData(string p1, string p2, string p3, string p4, long p5) { }
        private void RecordDelete_Songs(string p1, string p2, long p3) { }
        private void RecordDelete_Songs(string p1, string p2, string p3) { }
        private void ExecuteQuery_SQL(string p1, string p2) { }
        private string QueryGroupDeletion(string p1, long p2, string p3) => "";
        private string[] GetAngleArray_Main(string p1, string p2, string p3, string p4) => new string[0];
        private string GetAvailableElementString(string[] arr, long id) => "";
        private void SetPerformer_GroupsID_Array() { }
        private bool MessageBoxConfirm(string msg) => false;
        private string GetTextBoxValue(string name) => "";
        private void SetTextBoxValue(string name, string value) { }
    }
}

