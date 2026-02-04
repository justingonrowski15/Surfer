
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Grouping_Selection
    {
        public static bool[] m_trash_booKeyCtrl = new bool[5];
        public static bool[] m_trash_booKeyShift = new bool[5];
        
        public static long[] selectTrashItem = new long[5];
        public static long[] selectTrashItemFrom = new long[5];
        public static long[] selectTrashItemTo = new long[5];
        
        public static void markTheseBrowserItems_Voices(object grid, long itemFrom, long itemTo, int markSelectionCol)
        {
            try
            {
                long fromRow;
                long toRow;
                
                if (itemFrom < itemTo)
                {
                    fromRow = itemFrom;
                    toRow = itemTo;
                }
                else
                {
                    fromRow = itemTo;
                    toRow = itemFrom;
                }
                
                for (long lRow = fromRow; lRow <= toRow; lRow++)
                {
                    SetGridCell(grid, lRow, markSelectionCol, "X");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"markTheseBrowserItems_Voices: {ex.Message}");
            }
        }
        
        public static void markTheseBrowserItems_NonVoices(object grid, long itemFrom, long itemTo, 
            int firstDayCol, int lastDayCol, int deleteDayCol, int searchedCol, int markSelectionCol)
        {
            try
            {
                long fromRow;
                long toRow;
                
                string todayDay = DateTime.Today.ToString("yyyy.MM.dd.");
                
                if (itemFrom < itemTo)
                {
                    fromRow = itemFrom;
                    toRow = itemTo;
                }
                else
                {
                    fromRow = itemTo;
                    toRow = itemFrom;
                }
                
                int cols = GetGridCols(grid);
                
                for (long lRow = fromRow; lRow <= toRow; lRow++)
                {
                    SetGridCell(grid, lRow, markSelectionCol, "X");
                    
                    string firstDayValue = GetGridCell(grid, lRow, firstDayCol);
                    string lastDayValue = GetGridCell(grid, lRow, lastDayCol);
                    string deleteDayValue = GetGridCell(grid, lRow, deleteDayCol);
                    string searchedValue = GetGridCell(grid, lRow, searchedCol);
                    string markSelectionValue = GetGridCell(grid, lRow, markSelectionCol);
                    
                    formatStatusColorNonVoices(grid, lRow, 0, cols - 1, todayDay,
                        checkLongNumeric(firstDayValue), 
                        checkLongNumeric(lastDayValue), 
                        checkLongNumeric(deleteDayValue), 
                        searchedValue, 
                        markSelectionValue);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"markTheseBrowserItems_NonVoices: {ex.Message}");
            }
        }
        
        public static void clearSelectedBrowserItems_Voices(object grid, int firstDayCol, int lastDayCol, 
            int deleteDayCol, int searchedCol, int markSelectionCol)
        {
            try
            {
                string todayDay = DateTime.Today.ToString("yyyy.MM.dd.");
                int rows = GetGridRows(grid);
                
                for (long lRow = 1; lRow <= rows - 1; lRow++)
                {
                    SetGridCell(grid, lRow, markSelectionCol, "");
                    
                    string firstDayValue = GetGridCell(grid, lRow, firstDayCol);
                    string lastDayValue = GetGridCell(grid, lRow, lastDayCol);
                    string deleteDayValue = GetGridCell(grid, lRow, deleteDayCol);
                    string searchedValue = GetGridCell(grid, lRow, searchedCol);
                    string markSelectionValue = GetGridCell(grid, lRow, markSelectionCol);
                    
                    formatStatusColorVoices(grid, lRow, 0, 3, todayDay,
                        checkLongNumeric(firstDayValue), 
                        checkLongNumeric(lastDayValue), 
                        checkLongNumeric(deleteDayValue), 
                        searchedValue, 
                        markSelectionValue);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"clearSelectedBrowserItems_Voices: {ex.Message}");
            }
        }
        
        private static long checkLongNumeric(string value)
        {
            if (long.TryParse(value, out long result))
            {
                return result;
            }
            return 0;
        }
        
        private static void formatStatusColorNonVoices(object grid, long row, int colStart, int colEnd, 
            string todayDay, long firstDay, long lastDay, long deleteDay, string searched, string markSelection)
        {
        }
        
        private static void formatStatusColorVoices(object grid, long row, int colStart, int colEnd, 
            string todayDay, long firstDay, long lastDay, long deleteDay, string searched, string markSelection)
        {
        }
        
        private static void SetGridCell(object grid, long row, int col, string value)
        {
        }
        
        private static string GetGridCell(object grid, long row, int col)
        {
            return string.Empty;
        }
        
        private static int GetGridRows(object grid)
        {
            return 0;
        }
        
        private static int GetGridCols(object grid)
        {
            return 0;
        }
        
        private static void ErrorLogWrite(string level, string message)
        {
        }
    }
}

