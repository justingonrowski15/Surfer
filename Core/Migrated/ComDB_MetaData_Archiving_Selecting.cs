```csharp
using System;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Archiving_Selecting
    {
        public static string deleteDataFlagIs;
        public static long deleteDataID;
        public static string deleteDataTitle;
        public static string deleteDataTableIs;
        public static string deleteDataModeIs;

        public static long trashDataID;
        public static string trashDataTitle;

        public static void moveThisOrSelectedSoundToSoundGroup(
            Form selForm, 
            object grid,
            long soundID, 
            string selTable, 
            string selIDField, 
            string selGroupField, 
            long newSoundGroup,
            int IDCol, 
            int titleCol, 
            int markSelectionCol,
            long selectedCtrl, 
            long selectedFrom, 
            long selectedTo, 
            string moveMode)
        {
            try
            {
                long lRow;
                long thisID;
                bool selectedVoiceIsBetweenGroup = false;
                
                dynamic fraMainProgressbar = selForm.GetType().GetProperty("fraMainProgressbar")?.GetValue(selForm);
                if (fraMainProgressbar != null)
                {
                    fraMainProgressbar.Visible = true;
                    fraMainProgressbar.ZOrder(0);
                }

                if ((selectedFrom == 0 || selectedTo == 0) && selectedCtrl == 0)
                {
                    soundMoveToAnotherSoundGroup(soundID, selTable, selIDField, selGroupField, newSoundGroup, moveMode);
                }
                else
                {
                    dynamic gridObj = grid;
                    gridObj.Redraw = false;
                    
                    for (lRow = 1; lRow <= gridObj.Rows - 1; lRow++)
                    {
                        if (gridObj.TextMatrix[lRow, markSelectionCol] == "X")
                        {
                            dynamic asxMainProgressbar = selForm.GetType().GetProperty("asxMainProgressbar")?.GetValue(selForm);
                            if (asxMainProgressbar != null)
                            {
                                asxMainProgressbar.Caption = gridObj.TextMatrix[lRow, titleCol];
                            }
                            Application.DoEvents();
                            
                            thisID = modCommon.checkLongNumeric(gridObj.TextMatrix[lRow, IDCol]);
                            soundMoveToAnotherSoundGroup(thisID, selTable, selIDField, selGroupField, newSoundGroup, moveMode);
                            if (thisID == soundID) selectedVoiceIsBetweenGroup = true;
                        }
                    }
                    gridObj.Redraw = true;

                    if (selectedVoiceIsBetweenGroup == false)
                    {
                        soundMoveToAnotherSoundGroup(soundID, selTable, selIDField, selGroupField, newSoundGroup, moveMode);
                    }
                }

                if (fraMainProgressbar != null)
                {
                    fraMainProgressbar.Visible = false;
                }
            }
            catch (Exception ex)
            {
                dynamic gridObj = grid;
                gridObj.Redraw = true;
                modCommon.ErrorLogWrite("ERR", $"moveThisOrSelectedSoundToSoundGroup: {ex.Message}");
            }
        }

        public static void copyThisOrSelectedSoundToSoundGroup(
            Form selForm, 
            object grid,
            long soundID, 
            string selFlag,
            string selTable, 
            string selIDField, 
            string selGroupField, 
            long newSoundGroup,
            int IDCol, 
            int titleCol, 
            int markSelectionCol,
            long selectedCtrl, 
            long selectedFrom, 
            long selectedTo, 
            string copyMode)
        {
            try
            {
                long lRow;
                long thisID;
                bool selectedVoiceIsBetweenGroup = false;
                
                long newID;
                long newSoundID;
                string thisSourceFile;
                string thisTargetFile;

                dynamic fraMainProgressbar = selForm.GetType().GetProperty("fraMainProgressbar")?.GetValue(selForm);
                dynamic asxMainProgressbar = selForm.GetType().GetProperty("asxMainProgressbar")?.GetValue(selForm);
                dynamic pgbMainProgressBar = selForm.GetType().GetProperty("pgbMainProgressBar")?.GetValue(selForm);

                if (fraMainProgressbar != null)
                {
                    fraMainProgressbar.Visible = true;
                    fraMainProgressbar.ZOrder(0);
                }

                if ((selectedFrom == 0 || selectedTo == 0) && selectedCtrl == 0)
                {
                    if (asxMainProgressbar != null)
                    {
                        asxMainProgressbar.Caption = "";
                    }

                    newID = modComDB_MetaData.cloneOrCopyToAnotherTable_AnyTable(selFlag, selTable, selTable, selIDField, selIDField, soundID, "clone");

                    if (selFlag == "D")
                    {
                        newSoundID = modComDB_MetaData.getNextSongID();
                        modComDB_MetaData.executeQuery_SQL("songs", $"UPDATE {modComDB_MetaData.defTblSong} SET {modComDB_MetaData.def_00_DataID} = {newSoundID} WHERE {modComDB_MetaData.def_00_ID} = {newID}");
                        soundMoveToAnotherSoundGroup(newSoundID, selTable, selIDField, selGroupField, newSoundGroup, copyMode);
                    }
                    else
                    {
                        soundMoveToAnotherSoundGroup(newID, selTable, selIDField, selGroupField, newSoundGroup, copyMode);
                        newSoundID = newID;
                    }

                    thisSourceFile = modComDB_MetaData.GetTotalPath(selFlag, soundID);
                    thisTargetFile = modComDB_MetaData.GetTotalPath(selFlag, newSoundID);
                    modFileSystem.CopyFast(thisSourceFile, thisTargetFile, pgbMainProgressBar);
                }
                else
                {
                    dynamic gridObj = grid;
                    gridObj.Redraw = false;
                    
                    for (lRow = 1; lRow <= gridObj.Rows - 1; lRow++)
                    {
                        if (gridObj.TextMatrix[lRow, markSelectionCol] == "X")
                        {
                            if (asxMainProgressbar != null)
                            {
                                asxMainProgressbar.Caption = gridObj.TextMatrix[lRow, titleCol];
                            }
                            Application.DoEvents();
                            
                            thisID = modCommon.checkLongNumeric(gridObj.TextMatrix[lRow, IDCol]);
                            newID = modComDB_MetaData.cloneOrCopyToAnotherTable_AnyTable(selFlag, selTable, selTable, selIDField, selIDField, thisID, "clone");

                            if (selFlag == "D")
                            {
                                newSoundID = modComDB_MetaData.getNextSongID();
                                modComDB_MetaData.executeQuery_SQL("songs", $"UPDATE {modComDB_MetaData.defTblSong} SET {modComDB_MetaData.def_00_DataID} = {newSoundID} WHERE {modComDB_MetaData.def_00_ID} = {newID}");
                                soundMoveToAnotherSoundGroup(newSoundID, selTable, selIDField, selGroupField, newSoundGroup, copyMode);
                            }
                            else
                            {
                                soundMoveToAnotherSoundGroup(newID, selTable, selIDField, selGroupField, newSoundGroup, copyMode);
                                newSoundID = newID;
                            }

                            thisSourceFile = modComDB_MetaData.GetTotalPath(selFlag, thisID);
                            thisTargetFile = modComDB_MetaData.GetTotalPath(selFlag, newSoundID);
                            modFileSystem.CopyFast(thisSourceFile, thisTargetFile, pgbMainProgressBar);
                            
                            if (thisID == soundID) selectedVoiceIsBetweenGroup = true;
                        }
                    }
                    gridObj.Redraw = true;

                    if (selectedVoiceIsBetweenGroup == false)
                    {
                        if (asxMainProgressbar != null)
                        {
                            asxMainProgressbar.Caption = "";
                        }
                        
                        thisID = soundID;
                        newID = modComDB_MetaData.cloneOrCopyToAnotherTable_AnyTable(selFlag, selTable, selTable, selIDField, selIDField, thisID, "clone");

                        if (selFlag == "D")
                        {
                            newSoundID = modComDB_MetaData.getNextSongID();
                            modComDB_MetaData.executeQuery_SQL("songs", $"UPDATE {modComDB_MetaData.defTblSong} SET {modComDB_MetaData.def_00_DataID} = {newSoundID} WHERE {modComDB_MetaData.def_00_ID} = {newID}");
                            soundMoveToAnotherSoundGroup(newSoundID, selTable, selIDField, selGroupField, newSoundGroup, copyMode);
                        }
                        else
                        {
                            soundMoveToAnotherSoundGroup(newID, selTable, selIDField, selGroupField, newSoundGroup, copyMode);
                            newSoundID = newID;
                        }

                        thisSourceFile = modComDB_MetaData.GetTotalPath(selFlag, soundID);
                        thisTargetFile = modComDB_MetaData.GetTotalPath(selFlag, newSoundID);
                        modFileSystem.CopyFast(thisSourceFile, thisTargetFile, pgbMainProgressBar);
                    }
                }

                if (fraMainProgressbar != null)
                {
                    fraMainProgressbar.Visible = false;
                }
            }
            catch (Exception ex)
            {
                dynamic gridObj = grid;
                gridObj.Redraw = true;
                modCommon.ErrorLogWrite("ERR", $"copyThisOrSelectedSoundToSoundGroup: {ex.Message}");
            }
        }

        public static void soundMoveToAnotherSoundGroup(
            long soundID, 
            string selTable, 
            string selIDField, 
            string selGroupField, 
            long newGroupID, 
            string v_03_RecordModifyMode)
        {
            try
            {
                string query;

                if (modComDB_MetaData.checkSQLDatabase("songs") == false)
                {
                    return;
                }

                query = $"UPDATE {selTable} SET ";

                if (selTable != modComDB_MetaData.defTblCLXCompositions)
                {
                    query += $"{modComDB_MetaData.def_03_RecordModifyDate} = {modCommon.NormalToUnix(DateTime.Now, "soundMoveToAnotherSoundGroup")}, ";
                    query += $"{modComDB_MetaData.def_03_RecordModifyComputer} = '{modComDB_MetaData.setDatabaseTextFieldNews(modCommon.defComputerName, 0)}', ";
                    query += $"{modComDB_MetaData.def_03_RecordModifyMode} = '{modComDB_MetaData.setDatabaseTextFieldNews(v_03_RecordModifyMode, 40)}', ";
                    query += $"{modComDB_MetaData.def_03_RecordModifyUser} = {modCommon.currentUserID}, ";
                }
                query += $"{selGroupField} = {newGroupID}";
                query += $" where {selIDField} = {soundID}";

                switch (selTable)
                {
                    case var _ when selTable == modComDB_MetaData.defTblCLXCompositions:
                        modComDB_MetaData.executeQuery_SQL("structure", query);
                        break;
                    default:
                        modComDB_MetaData.executeQuery_SQL("songs", query);
                        break;
                }
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("recorder", $"soundMoveToAnotherSoundGroup: {ex.Message}");
            }
        }

        public static void deleteThisOrSelectedCLX(
            string directionIs, 
            string deleteMode,
            object grid, 
            long soundID,
            long selCtrl, 
            long selFrom, 
            long selTo,
            object displayLabel, 
            object pgb,
            int isSelectedColumn)
        {
            try
            {
                long thisID;
                string insertText;
                string query = "";
                long lRow;
                bool selectedVoiceIsBetweenGroup = false;

                switch (directionIs)
                {
                    case "totrash":
                        insertText = $"del|{modCommon.NormalToUnix(DateTime.Now, "deleteThisOrSelectedCLX")}|{modCommon.currentUserID}|{deleteMode}";
                        query = $"UPDATE {modComDB_MetaData.defTblCLXCompositions} SET {modComDB_MetaData.defCLXCompCode} = '{insertText.Substring(0, Math.Min(39, insertText.Length))}'";
                        break;
                    case "restoreback":
                        query = $"UPDATE {modComDB_MetaData.defTblCLXCompositions} SET {modComDB_MetaData.defCLXCompCode} = ' '";
                        break;
                    case "finaldelete":
                        query = $"DELETE FROM {modComDB_MetaData.defTblCLXCompositions}";
                        break;
                }

                if ((selFrom == 0 || selTo == 0) && selCtrl == 0)
                {
                    thisID = soundID;
                    modComDB_MetaData.executeQuery_SQL("structure", $"{query} WHERE {modComDB_MetaData.defCLXCompID} = {thisID}");
                }
                else
                {
                    dynamic gridObj = grid;
                    dynamic pgbObj = pgb;
                    dynamic lblObj = displayLabel;

                    gridObj.Redraw = false;
                    pgbObj.min = 0;
                    pgbObj.value = 0;
                    pgbObj.Max = gridObj.Rows;

                    for (lRow = 1; lRow <= gridObj.Rows - 1; lRow++)
                    {
                        if (gridObj.TextMatrix[lRow, isSelectedColumn] == "X")
                        {
                            lblObj.Caption = gridObj.TextMatrix[lRow, 2];
                            pgbObj.value = lRow;
                            Application.DoEvents();

                            thisID = modCommon.checkLongNumeric(gridObj.TextMatrix[lRow, 0]);
                            modComDB_MetaData.executeQuery_SQL("structure", $"{query} WHERE {modComDB_MetaData.defCLXCompID} = {thisID}");

                            if (thisID == soundID) selectedVoiceIsBetweenGroup = true;
                        }
                    }
                    gridObj.Redraw = true;

                    if (selectedVoiceIsBetweenGroup == false)
                    {
                        thisID = soundID;
                        modComDB_MetaData.executeQuery_SQL("structure", $
