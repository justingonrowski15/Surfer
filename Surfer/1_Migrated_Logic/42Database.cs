```csharp
using System;
using System.Data;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public class Frm42DatabaseLogic
    {
        private string[] perfArray;
        private string selScroll;
        
        // main database
        private string selectedDatabaseEdit;
        private bool dataUpdate;
        private bool dataAddNew;
        private string rowhead;
        private string heading;
        private string selectQuery;
        private string selectedTable;
        private string selectedTableID;
        private string selectedTitle;
        
        // return item in cbo
        private int selectedDatabaseCBO;
        private long cboItem1;
        private long cboItem2;
        private long cboItem3;
        
        // group
        private bool dataUpdate_Group;
        private bool dataAddNew_Group;
        
        private const long WIDTH_MIN = 4890;
        private const long WIDTH_MAX = 14430;
        
        // DatabaseFlexInit - inicializálja a grid-et
        private void DatabaseFlexInit(DataGridView grid)
        {
            grid.Rows.Clear();
            grid.Columns.Clear();
            
            grid.Columns.Add("ID", "");
            grid.Columns.Add("Title", "");
            grid.Columns.Add("Command", "");
            
            grid.Columns[0].Width = 0;
            grid.Columns[1].Width = 5260;
            grid.Columns[2].Width = 0;
            
            grid.ColumnHeadersVisible = true;
        }
        
        // SetDatabaseFlexRecordset - tölti a grid-et adatokkal
        private SqlDataReader SetDatabaseFlexRecordset(string query, DataGridView grid, SqlConnection connection)
        {
            try
            {
                if (!CheckSQLDatabase("songs", connection))
                {
                    return null;
                }
                
                SqlCommand cmd = new SqlCommand(query, connection);
                SqlDataReader rs = cmd.ExecuteReader();
                
                if (rs.HasRows)
                {
                    grid.Rows.Clear();
                    while (rs.Read())
                    {
                        int rowIndex = grid.Rows.Add();
                        for (int i = 0; i < rs.FieldCount && i < grid.Columns.Count; i++)
                        {
                            string value = rs[i].ToString().Replace("chr(39)", "'");
                            grid.Rows[rowIndex].Cells[i].Value = value;
                        }
                    }
                }
                else
                {
                    grid.Rows.Clear();
                }
                
                return rs;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"SetDatabaseFlexRecordset: {ex.Message}");
                return null;
            }
        }
        
        // MAIN DATABASE - új rekord
        private void CmdDatabaseSongNew_Click()
        {
            try
            {
                Data_Enabled_Main(true);
                
                dataUpdate = false;
                dataAddNew = true;
                
                // txtDatabaseSel.text = "";
                // txtDatabaseSel.SetFocus();
                // txtDatabaseID.text = "";
                
                // cmdDatabaseSongEdit.Enabled = false;
                // cmdDatabaseSongNew.Enabled = false;
                // cmdDatabaseSongCancel.Enabled = true;
                // cmdDatabaseSongOK.Enabled = true;
                // cmdDatabaseSongDelete.Enabled = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongNew_Click: {ex.Message}");
            }
        }
        
        // MAIN DATABASE - cancel
        private void CmdDatabaseSongCancel_Click()
        {
            try
            {
                Data_Enabled_Main(false);
                
                dataUpdate = false;
                dataAddNew = false;
                
                // cmdDatabaseSongNew.Enabled = true;
                // cmdDatabaseSongCancel.Enabled = false;
                // cmdDatabaseSongOK.Enabled = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongCancel_Click: {ex.Message}");
            }
        }
        
        // MAIN DATABASE - edit
        private void CmdDatabaseSongEdit_Click()
        {
            try
            {
                Data_Enabled_Main(true);
                
                dataUpdate = true;
                dataAddNew = false;
                
                // cmdDatabaseSongEdit.Enabled = false;
                // cmdDatabaseSongNew.Enabled = false;
                // cmdDatabaseSongCancel.Enabled = true;
                // cmdDatabaseSongOK.Enabled = true;
                // cmdDatabaseSongDelete.Enabled = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongEdit_Click: {ex.Message}");
            }
        }
        
        // MAIN DATABASE - OK
        private void CmdDatabaseSongOK_Click(string txtDatabaseSelText, string txtDatabaseIDText, DataGridView flxDatabase, SqlConnection connection)
        {
            try
            {
                long dataID = 0;
                Data_Enabled_Main(false);
                
                if (dataAddNew)
                {
                    if (!string.IsNullOrEmpty(txtDatabaseSelText))
                    {
                        dataID = SongAddSub(selectedTable, selectedTableID, selectedTitle, txtDatabaseSelText, connection);
                        // txtDatabaseID.text = dataID;
                        DatabaseFlexInit(flxDatabase);
                        SetDatabaseFlexRecordset(selectQuery, flxDatabase, connection);
                        if (dataID > 0)
                        {
                            GetMSHFlexRowByID("flxDatabase", dataID, flxDatabase);
                        }
                    }
                }
                
                if (dataUpdate)
                {
                    if (txtDatabaseSelText.Trim().Length > 0)
                    {
                        dataID = long.Parse(txtDatabaseIDText);
                        SongUpdateSub(selectedTable, selectedTableID, selectedTitle, txtDatabaseSelText.Trim(), dataID, connection);
                        DatabaseFlexInit(flxDatabase);
                        SetDatabaseFlexRecordset(selectQuery, flxDatabase, connection);
                        if (dataID > 0)
                        {
                            GetMSHFlexRowByID("flxDatabase", dataID, flxDatabase);
                        }
                    }
                }
                
                perfArray = GetAngleArray_Main("database performer", "defTblMetaDataPerformer", "defMetaDataForeignKeyTable_ID", "defMetaDataForeignKeyTable_Title", connection);
                
                dataUpdate = false;
                dataAddNew = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongOK_Click: {ex.Message}");
            }
        }
        
        // MAIN DATABASE - delete
        private void CmdDatabaseSongDelete_Click(string txtDatabaseSelText, string txtDatabaseIDText, DataGridView flxDatabase, SqlConnection connection)
        {
            try
            {
                DialogResult ans = MessageBox.Show($"Biztos törli?\n{txtDatabaseSelText}", "Megerősítés", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                
                if (ans == DialogResult.OK)
                {
                    // cmdDatabaseSongEdit.Enabled = false;
                    // cmdDatabaseSongDelete.Enabled = false;
                    
                    SongDelete(selectedTable, selectedTableID, txtDatabaseIDText, connection);
                    DatabaseFlexInit(flxDatabase);
                    SetDatabaseFlexRecordset(selectQuery, flxDatabase, connection);
                    
                    // txtDatabaseSel.text = $"törölve: {txtDatabaseSelText}";
                    
                    dataUpdate = false;
                    dataAddNew = false;
                    
                    perfArray = GetAngleArray_Main("database performer", "defTblMetaDataPerformer", "defMetaDataForeignKeyTable_ID", "defMetaDataForeignKeyTable_Title", connection);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdDatabaseSongDelete_Click: {ex.Message}");
            }
        }
        
        // FlxDatabase_Click - sor kiválasztás
        private void FlxDatabase_Click()
        {
            try
            {
                selScroll = "maindatabase";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"FlxDatabase_Click: {ex.Message}");
            }
        }
        
        // UpdateNow - frissíti a kijelölt sort
        private void UpdateNow(int selRow, DataGridView flxDatabase)
        {
            try
            {
                long ID = CheckLongNumeric(flxDatabase.Rows[selRow].Cells[0].Value?.ToString());
                // txtDatabaseID.text = ID;
                // txtDatabaseSel.text = flxDatabase.Rows[selRow].Cells[1].Value?.ToString();
                
                Data_Enabled_Main(false);
                
                dataUpdate = false;
                dataAddNew = false;
                
                // cmdDatabaseSongNew.Enabled = true;
                // cmdDatabaseSongOK.Enabled = false;
                
                if (ID > 0)
                {
                    // cmdDatabaseSongEdit.Enabled = true;
                    // cmdDatabaseSongDelete.Enabled = true;
                    // cmdDatabaseSongCancel.Enabled = false;
                }
                else
                {
                    // cmdDatabaseSongEdit.Enabled = false;
                    // cmdDatabaseSongDelete.Enabled = false;
                    // cmdDatabaseSongCancel.Enabled = false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"UpdateNow: {ex.Message}");
            }
        }
        
        // Data_Enabled_Main - engedélyezi/letiltja a szerkesztést
        private void Data_Enabled_Main(bool toEnable)
        {
            try
            {
                // txtDatabaseSel beállítása
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Data_Enabled_Main: {ex.Message}");
            }
        }
        
        // GROUP DATABASE - új csoport
        private void CmdGroupNew_Click()
        {
            try
            {
                Data_Enabled_Group(true);
                
                dataUpdate_Group = false;
                dataAddNew_Group = true;
                
                // txtGroupID.text = "";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdGroupNew_Click: {ex.Message}");
            }
        }
        
        // GROUP DATABASE - cancel
        private void CmdGroupCancel_Click()
        {
            try
            {
                Data_Enabled_Group(false);
                
                dataUpdate_Group = false;
                dataAddNew_Group = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdGroupCancel_Click: {ex.Message}");
            }
        }
        
        // GROUP DATABASE - edit
        private void CmdGroupEdit_Click()
        {
            try
            {
                Data_Enabled_Group(true);
                
                dataUpdate_Group = true;
                dataAddNew_Group = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdGroupEdit_Click: {ex.Message}");
            }
        }
        
        // GROUP DATABASE - OK
        private void CmdGroupOK_Click(string txtGroupSelText, string txtGroupIDText, DataGridView flxGroup, SqlConnection connection)
        {
            try
            {
                long dataID = 0;
                int editedRow = 0;
                
                if (dataAddNew_Group)
                {
                    if (!string.IsNullOrEmpty(txtGroupSelText.Trim()))
                    {
                        dataID = SongAddSub("defTblMetaDataPerformerGroup", "defMetaDataForeignKeyTable_ID", "defMetaDataForeignKeyTable_Title", txtGroupSelText.Trim(), connection);
                        // txtGroupID.text = dataID;
                        DatabaseFlexInit(flxGroup);
                        SetDatabaseFlexRecordset("Query_Select_Table_PerformerGroup", flxGroup, connection);
                        if (dataID > 0)
                        {
                            editedRow = (int)GetMSHFlexRowByID("flxGroup", dataID, flxGroup);
                        }
                    }
                }
                else if (dataUpdate_Group)
                {
                    if (!string.IsNullOrEmpty(txtGroupSelText.Trim()))
                    {
                        dataID = long.Parse(txtGroupIDText);
                        SongUpdateSub("defTblMetaDataPerformerGroup", "defMetaDataForeignKeyTable_ID", "defMetaDataForeignKeyTable_Title", txtGroupSelText.Trim(), dataID, connection);
                        DatabaseFlexInit(flxGroup);
                        SetDatabaseFlexRecordset("Query_Select_Table_PerformerGroup", flxGroup, connection);
                        if (dataID > 0)
                        {
                            editedRow = (int)GetMSHFlexRowByID("flxGroup", dataID, flxGroup);
                        }
                    }
                }
                
                dataUpdate_Group = false;
                dataAddNew_Group = false;
                
                HighlightThisRow(flxGroup, editedRow);
                UpdateNow_Group(editedRow, flxGroup);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdGroupOK_Click: {ex.Message}");
            }
        }
        
        // GROUP DATABASE - delete
        private void CmdGroupDelete_Click(string txtGroupSelText, string txtGroupIDText, DataGridView flxGroup, DataGridView flxGroupItems, SqlConnection connection)
        {
            try
            {
                DialogResult ans = MessageBox.Show($"Biztos törli?\n{txtGroupSelText}", "Megerősítés", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                
                if (ans == DialogResult.OK)
                {
                    SongDelete("defTblMetaDataPerformerGroup", "defMetaDataForeignKeyTable_ID", txtGroupIDText.Trim(), connection);
                    DatabaseFlexInit(flxGroup);
                    SetDatabaseFlexRecordset("Query_Select_Table_PerformerGroup", flxGroup, connection);
                    
                    SetPerformer_GroupsID_Array(connection);
                    
                    // txtGroupID.text = 0;
                    // txtGroupSel.text = "";
                    
                    dataUpdate_Group = false;
                    dataAddNew_Group = false;
                    
                    flxGroupItems.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"CmdGroupDelete_Click: {ex.Message}");
            }
        }
        
        // UpdateNow_Group - frissíti a kijelölt csoport sort
        private void UpdateNow_Group(int selRow, DataGridView flxGroup)
        {
            try
            {
                long ID = CheckLongNumeric(flxGroup.Rows[selRow].Cells[0].Value?.ToString());
