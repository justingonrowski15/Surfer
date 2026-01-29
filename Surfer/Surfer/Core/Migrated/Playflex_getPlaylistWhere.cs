
using System;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modPlayflex_getplaylistWhere
    {
        public static bool trimOverflow;

        public static int getPlaylistWhere(int row, int whichHour)
        {
            try
            {
                int lRow;
                int foundRow = 0;
                long timeBetweenRows;
                long selGroup;
                long selGroupNext;
                int nextHour;

                nextHour = whichHour + 1;

                var flxPlayList = GlobalReferences.frmPlayListEditor.flxPlayList;

                if (row == -1)
                {
                    return -1;
                }

                if (GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[row, 28]) + GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[row, 21]) > 86399000)
                {
                    return -1;
                }

                if (flxPlayList.TextMatrix[row, 0].Length >= 3 && flxPlayList.TextMatrix[row, 0].Substring(2, 1) != ":")
                {
                    return -1;
                }

                if (flxPlayList.TextMatrix[row, 0].Length >= 2 && GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[row, 0].Substring(0, 2)) > whichHour)
                {
                    if (trimOverflow == true)
                    {
                        return -1;
                    }
                    else
                    {
                        return findNextHourRow(whichHour);
                    }
                }

                if (row == flxPlayList.Rows - 1)
                {
                    row = row - 1;
                }

                for (lRow = row; lRow <= flxPlayList.Rows - 1; lRow++)
                {
                    timeBetweenRows = GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow + 1, 28]) - (GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow, 28]) + GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow, 21]));

                    if (GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 77]) == nextHour)
                    {
                        foundRow = lRow;
                        break;
                    }
                    else if (timeBetweenRows > 0)
                    {
                        foundRow = lRow + 1;
                        break;
                    }
                }

                return foundRow;
            }
            catch (Exception ex)
            {
                GlobalHelpers.ErrorLogWrite("ERR", $"Editor getPlaylistWhere: {ex.Message} row: {row}");
                return 0;
            }
        }

        public static int getPlaylistWhere_Mode2(string selItem, int row, int whichHour)
        {
            try
            {
                int lRow;
                int foundRow = 0;
                long timeBetweenRows;
                int nextHour;

                nextHour = whichHour + 1;

                var flxPlayList = GlobalReferences.frmPlayListEditor.flxPlayList;

                if (row == -1)
                {
                    return -1;
                }

                if (GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[row, 28]) + GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[row, 21]) > 86399000)
                {
                    return -2;
                }

                if (flxPlayList.TextMatrix[row, 0].Length >= 3 && flxPlayList.TextMatrix[row, 0].Substring(2, 1) != ":")
                {
                    return -3;
                }

                if (flxPlayList.TextMatrix[row, 0].Length >= 2 && GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[row, 0].Substring(0, 2)) > whichHour)
                {
                    return findNextHourRow(whichHour);
                }

                if (row == flxPlayList.Rows - 1)
                {
                    row = row - 1;
                }

                for (lRow = row; lRow <= flxPlayList.Rows - 1; lRow++)
                {
                    timeBetweenRows = GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow + 1, 28]) - (GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow, 28]) + GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow, 21]));

                    if (GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 77]) == nextHour)
                    {
                        foundRow = lRow;
                        break;
                    }
                    else if (timeBetweenRows > 0)
                    {
                        foundRow = lRow + 1;
                        break;
                    }
                }

                return foundRow;
            }
            catch (Exception ex)
            {
                GlobalHelpers.ErrorLogWrite("ERR", $"Editor getPlaylistWhere_Mode2: {ex.Message} row: {row}");
                return 0;
            }
        }

        public static int findFirstSongPosition_AfterOtherElements(int thisHour)
        {
            try
            {
                int lRow;
                int toRow;
                int selHour;
                int findRow = 0;
                long timeBetweenRows;

                var flxPlayList = GlobalReferences.frmPlayListEditor.flxPlayList;
                toRow = flxPlayList.Rows - 1;

                for (lRow = 1; lRow <= toRow; lRow++)
                {
                    selHour = GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 77]);

                    if (selHour == thisHour)
                    {
                        findRow = lRow + 1;
                        break;
                    }
                }

                for (lRow = findRow; lRow <= toRow; lRow++)
                {
                    if (flxPlayList.TextMatrix[lRow, 14] != "SYSTEM")
                    {
                        timeBetweenRows = GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow + 1, 28]) - (GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow, 28]) + GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow, 21]) + GlobalHelpers.checkLongNumeric(flxPlayList.TextMatrix[lRow, 37]));
                        if (timeBetweenRows > 0)
                        {
                            findRow = lRow + 1;
                            break;
                        }
                        if (selHour > thisHour)
                        {
                            break;
                        }
                    }
                    else
                    {
                        findRow = lRow;
                        break;
                    }
                }

                return findRow;
            }
            catch (Exception ex)
            {
                GlobalHelpers.ErrorLogWrite("ERR", $"Editor findFirstSongPosition_AfterOtherElements: {ex.Message}");
                return 0;
            }
        }

        public static int findFirstPosition_AfterClockStart(int thisHour)
        {
            try
            {
                int lRow;
                int toRow;
                int selHour;
                int findRow = 0;
                long timeBetweenRows;

                var flxPlayList = GlobalReferences.frmPlayListEditor.flxPlayList;
                toRow = flxPlayList.Rows - 1;

                for (lRow = 1; lRow <= toRow; lRow++)
                {
                    if (flxPlayList.TextMatrix[lRow, 14] == "SYSTEM")
                    {
                        selHour = GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 77]);
                        if (selHour == thisHour)
                        {
                            findRow = lRow + 1;
                            break;
                        }
                    }
                }

                return findRow;
            }
            catch (Exception ex)
            {
                GlobalHelpers.ErrorLogWrite("ERR", $"Editor findFirstPosition_AfterClockStart: {ex.Message}");
                return 0;
            }
        }

        public static int getSongPositionInTemplate(int selHour, int selItem)
        {
            try
            {
                int lRow;
                int foundRow;

                foundRow = -1;

                var flxPlayList = GlobalReferences.frmPlayListEditor.flxPlayList;

                for (lRow = 2; lRow <= flxPlayList.Rows - 2; lRow++)
                {
                    if (GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 77]) == selHour)
                    {
                        if (GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 7]) == selItem)
                        {
                            if (flxPlayList.TextMatrix[lRow, 1] == "d")
                            {
                                foundRow = lRow;
                                break;
                            }
                        }
                    }
                }

                return foundRow;
            }
            catch (Exception ex)
            {
                GlobalHelpers.ErrorLogWrite("ERR", $"Editor getSongPositionInTemplate: {ex.Message}");
                return -1;
            }
        }

        public static int getJinglePositionInTemplate(int selHour, int selItem)
        {
            try
            {
                int lRow;
                int foundRow;

                foundRow = -1;

                var flxPlayList = GlobalReferences.frmPlayListEditor.flxPlayList;

                for (lRow = 2; lRow <= flxPlayList.Rows - 2; lRow++)
                {
                    if (GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 77]) == selHour)
                    {
                        if (GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 7]) == selItem)
                        {
                            if (flxPlayList.TextMatrix[lRow, 1] == "s")
                            {
                                foundRow = lRow;
                                break;
                            }
                        }
                    }
                }

                return foundRow;
            }
            catch (Exception ex)
            {
                GlobalHelpers.ErrorLogWrite("ERR", $"Editor getjinglePositionInTemplate: {ex.Message}");
                return -1;
            }
        }

        public static int getPositionInTemplate(string selFlag, int selHour, int selItem)
        {
            try
            {
                int lRow;
                int foundRow;

                if (selFlag == "O")
                {
                    selFlag = "d";
                }
                else if (selFlag == "J")
                {
                    selFlag = "s";
                }

                foundRow = -1;

                var flxPlayList = GlobalReferences.frmPlayListEditor.flxPlayList;

                for (lRow = 2; lRow <= flxPlayList.Rows - 2; lRow++)
                {
                    if (flxPlayList.TextMatrix[lRow, 1] == "d" || flxPlayList.TextMatrix[lRow, 1] == "s")
                    {
                        if (GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 77]) == selHour)
                        {
                            if (GlobalHelpers.checkNumeric(flxPlayList.TextMatrix[lRow, 7]) == selItem)
                            {
                                if (flxPlayList.TextMatrix[lRow, 1] == selFlag)
                                {
                                    foundRow = lRow;
                                    break;
                                }
                            }
                        }
                    }
                }

                if (foundRow < 2)
                {
                    System.Diagnostics.Debug.Print($"{selFlag} {selHour} {selItem} found: {foundRow}");
                }

                return foundRow;
            }
            catch (Exception ex)
            {
                GlobalHelpers.ErrorLogWrite("ERR", $"Editor getPositionInTemplate: {ex.Message}");
                return -1;
            }
        }

        private static int findNextHourRow(int whichHour)
        {
            return 0;
        }
    }
}

