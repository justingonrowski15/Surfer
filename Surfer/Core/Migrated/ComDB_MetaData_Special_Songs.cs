
using System;
using System.Data;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Special_Songs
    {
        public static long filterColorEmpty;
        public static long filterColorFilled;
        public static int filterButtonClicked;

        public static void setFilterFillColors()
        {
            try
            {
                filterColorEmpty = 0xFF00;
                filterColorFilled = 0xFF;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setFilterFillColors: " + ex.Message);
            }
        }

        public static void initDayFilterGrid(string callerIS)
        {
            try
            {
                // Business logic extracted - UI control manipulation removed
                // Grid initialization would be handled by presentation layer
                // Keeping logic constants
                int cols = 8;
                int rows = 25;
                int colWidth0 = 440;
                int rowHeight0 = 220;
                int colWidth = 420;
                int rowHeight = 210;

                // Logic for day filter grid structure preserved
                for (int lRow = 1; lRow <= 24; lRow++)
                {
                    string hourLabel = (lRow - 1).ToString("00") + " ";
                    
                    for (int lCol = 1; lCol <= 7; lCol++)
                    {
                        // Cell background color initialization logic
                        long cellBackColor = 0xFF00;
                    }
                }

                for (int lCol = 1; lCol <= 7; lCol++)
                {
                    string wDayName = GetShortDayNameNormal(lCol);
                    if (wDayName.Length == 1)
                    {
                        wDayName = " " + wDayName;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "initDayFilterGrid: " + ex.Message);
            }
        }

        public static void showSoundFilterCommand(string filterCommand)
        {
            try
            {
                int lRow;
                int lCol;
                string thisFilterCommand;
                int fIndex = 0;
                string fValue;
                string tempstring = "";

                thisFilterCommand = filterCommand.Trim();

                // First pass through 24x7 grid
                for (lRow = 1; lRow <= 24; lRow++)
                {
                    for (lCol = 1; lCol <= 7; lCol++)
                    {
                        fIndex = fIndex + 1;
                        fValue = thisFilterCommand.Substring(fIndex - 1, 1);
                        tempstring = tempstring + fValue;

                        long cellBackColor;
                        switch (fValue)
                        {
                            case "0":
                                cellBackColor = filterColorEmpty;
                                break;
                            case "1":
                                cellBackColor = filterColorFilled;
                                break;
                        }
                    }
                }

                // Second pass through 24x7 grid
                for (lRow = 1; lRow <= 24; lRow++)
                {
                    for (lCol = 1; lCol <= 7; lCol++)
                    {
                        fIndex = fIndex + 1;
                        fValue = thisFilterCommand.Substring(fIndex - 1, 1);
                        tempstring = tempstring + fValue;

                        long cellBackColor;
                        switch (fValue)
                        {
                            case "0":
                                cellBackColor = filterColorEmpty;
                                break;
                            case "1":
                                cellBackColor = filterColorFilled;
                                break;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "showSoundFilterCommand: " + ex.Message);
            }
        }

        public static string createSoundFilterCommand()
        {
            try
            {
                string filterCommand = "";
                int lRow;
                int lCol;
                bool anyFiltered = false;

                // Extract filter command from grid state
                for (lRow = 1; lRow <= 24; lRow++)
                {
                    for (lCol = 1; lCol <= 7; lCol++)
                    {
                        // Logic to determine cell state
                        // In actual implementation, would read from grid control
                        long cellBackColor = filterColorEmpty; // Placeholder
                        
                        if (cellBackColor == filterColorEmpty)
                        {
                            filterCommand = filterCommand + "0";
                        }
                        else
                        {
                            filterCommand = filterCommand + "1";
                            if (anyFiltered == false)
                            {
                                anyFiltered = true;
                            }
                        }
                    }
                }

                filterCommand = filterCommand.Trim();
                
                // write in database only if anything filtered
                if (anyFiltered == true)
                {
                    return filterCommand;
                }
                else
                {
                    return " ";
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "createSoundFilterCommand: " + ex.Message);
                return string.Empty;
            }
        }

        public static long getNextSongID(string connectionString)
        {
            SqlConnection conn = null;
            SqlDataReader rs = null;
            
            try
            {
                // check database connection
                if (checkSQLDatabase("songs") == false)
                {
                    return 0;
                }

                conn = new SqlConnection(connectionString);
                conn.Open();

                string query = "SELECT max(" + def_00_DataID + ") FROM " + defTblSong;
                SqlCommand cmd = new SqlCommand(query, conn);
                
                rs = cmd.ExecuteReader(CommandBehavior.SingleRow);
                
                long nextID = 0;
                if (rs.Read())
                {
                    if (!rs.IsDBNull(0))
                    {
                        nextID = rs.GetInt64(0) + 1;
                    }
                    else
                    {
                        nextID = 1;
                    }
                }

                return nextID;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "getNextSongID: " + ex.Message);
                CloseConnection("songs", false);
                return 0;
            }
            finally
            {
                if (rs != null && !rs.IsClosed)
                {
                    rs.Close();
                    rs.Dispose();
                }
                if (conn != null && conn.State == ConnectionState.Open)
                {
                    conn.Close();
                    conn.Dispose();
                }
            }
        }

        private static string GetShortDayNameNormal(int dayNumber)
        {
            // Placeholder - implement actual day name logic
            string[] dayNames = { "", "Mo", "Di", "Mi", "Do", "Fr", "Sa", "So" };
            if (dayNumber >= 1 && dayNumber <= 7)
            {
                return dayNames[dayNumber];
            }
            return "";
        }

        private static bool checkSQLDatabase(string dbName)
        {
            // Placeholder - implement actual database check logic
            return true;
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder - implement actual error logging
        }

        private static void CloseConnection(string connectionName, bool force)
        {
            // Placeholder - implement actual connection closing logic
        }

        // Placeholder constants - should be defined elsewhere
        private static string def_00_DataID = "DataID";
        private static string defTblSong = "tblSongs";
    }
}

