```csharp
using System;
using System.Drawing;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Grouping
    {
        public static int[] groupingRadioIs = new int[6];
        public static int[] trashManagementRadioIs = new int[6];
        
        public static long[] voiceGroupItemsCountArray;
        public static long[] voiceGroupItemsLengthArray;

        public static void formatSongCategory_Grouping(object grid)
        {
            try
            {
                dynamic flexGrid = grid;
                int lRow;
                long thisID;

                flexGrid.Redraw = false;
                flexGrid.TextMatrix[0, 1] = "";
                flexGrid.TextMatrix[0, 2] = modComCaptions.sysCaptions_common_expression(96);
                
                flexGrid.TextMatrix[0, 3] = modComCaptions.sysCaptions_common_metadata(71);
                flexGrid.TextMatrix[0, 4] = modComCaptions.sysCaptions_common_expression(24);
                
                flexGrid.TextMatrix[0, 5] = "";
                flexGrid.TextMatrix[0, 6] = modComCaptions.sysCaptions_common_expression(25);
                
                flexGrid.TextMatrix[0, 7] = "";
                flexGrid.TextMatrix[0, 8] = modComCaptions.sysCaptions_selector_expression(13);
                
                flexGrid.TextMatrix[0, 9] = "";
                flexGrid.TextMatrix[0, 10] = modComCaptions.sysCaptions_selector_expression(14);
                
                flexGrid.TextMatrix[0, 11] = "";
                flexGrid.TextMatrix[0, 12] = modComCaptions.sysCaptions_selector_expression(15);
                
                flexGrid.TextMatrix[0, 13] = "";
                flexGrid.TextMatrix[0, 14] = modComCaptions.sysCaptions_common_metadata(69);
                flexGrid.TextMatrix[0, 15] = modComCaptions.sysCaptions_common_metadata(278);

                for (lRow = 1; lRow <= flexGrid.Rows - 1; lRow++)
                {
                    if (modCommon.checkLongNumeric(flexGrid.TextMatrix[lRow, 1]) > 0)
                    {
                        flexGrid.Col = 2;
                        flexGrid.Row = lRow;
                        flexGrid.CellBackColor = Convert.ToInt32(flexGrid.TextMatrix[lRow, 1]);
                    }
                    flexGrid.TextMatrix[lRow, 2] = "";

                    if (modCommon.checkLongNumeric(flexGrid.TextMatrix[lRow, 5]) == 0)
                    {
                        flexGrid.TextMatrix[lRow, 6] = modComCaptions.sysCaptions_common_expression(11);
                    }
                    else
                    {
                        flexGrid.TextMatrix[lRow, 6] = modComCaptions.sysCaptions_common_expression(10);
                    }

                    flexGrid.TextMatrix[lRow, 8] = modCommon.GetTimeWithDay(flexGrid.TextMatrix[lRow, 7]);
                    flexGrid.TextMatrix[lRow, 10] = modCommon.GetTimeWithDay(flexGrid.TextMatrix[lRow, 9]);
                    flexGrid.TextMatrix[lRow, 12] = modCommon.GetTimeWithDay(flexGrid.TextMatrix[lRow, 11]);

                    thisID = modCommon.checkLongNumeric(flexGrid.TextMatrix[lRow, 0]);
                    if (thisID > 0)
                    {
                        flexGrid.TextMatrix[lRow, 14] = modComDB_MetaData.getThisRadioTitleWithAllRadio(flexGrid.TextMatrix[lRow, 13]);
                    }

                    if (thisID > 0)
                    {
                        if (thisID == modComDB_DefConstants.defCompactSongGroup[1])
                        {
                            flexGrid.TextMatrix[lRow, 15] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(26), "1");
                        }
                        else if (thisID == modComDB_DefConstants.defCompactSongGroup[2])
                        {
                            flexGrid.TextMatrix[lRow, 15] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(26), "2");
                        }
                        else if (thisID == modComDB_DefConstants.defCompactSongGroup[3])
                        {
                            flexGrid.TextMatrix[lRow, 15] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(26), "3");
                        }
                        else if (thisID == modComDB_DefConstants.defCompactSongGroup[4])
                        {
                            flexGrid.TextMatrix[lRow, 15] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(26), "4");
                        }
                        else
                        {
                            flexGrid.TextMatrix[lRow, 15] = "";
                        }
                    }
                }
                flexGrid.Redraw = true;
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"formatSongCategory_Grouping: {ex.Message}");
            }
        }

        public static void formatJingleGroup_Grouping(object grid)
        {
            try
            {
                dynamic flexGrid = grid;
                int lRow;
                long thisID;

                flexGrid.Redraw = false;
                flexGrid.TextMatrix[0, 1] = modComCaptions.sysCaptions_common_metadata(72);
                flexGrid.TextMatrix[0, 4] = modComCaptions.sysCaptions_common_metadata(69);
                flexGrid.TextMatrix[0, 5] = modComCaptions.sysCaptions_common_metadata(278);

                for (lRow = 1; lRow <= flexGrid.Rows - 1; lRow++)
                {
                    thisID = modCommon.checkLongNumeric(flexGrid.TextMatrix[lRow, 0]);
                    if (thisID > 0)
                    {
                        flexGrid.TextMatrix[lRow, 4] = modComDB_MetaData.getThisRadioTitleWithAllRadio(flexGrid.TextMatrix[lRow, 3]);

                        if (thisID == modComDB_DefConstants.defCompactJingleGroup[1])
                        {
                            flexGrid.TextMatrix[lRow, 5] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(26), "1");
                        }
                        else if (thisID == modComDB_DefConstants.defCompactJingleGroup[2])
                        {
                            flexGrid.TextMatrix[lRow, 5] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(26), "2");
                        }
                        else if (thisID == modComDB_DefConstants.defCompactJingleGroup[3])
                        {
                            flexGrid.TextMatrix[lRow, 5] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(26), "3");
                        }
                        else if (thisID == modComDB_DefConstants.defCompactJingleGroup[4])
                        {
                            flexGrid.TextMatrix[lRow, 5] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(26), "4");
                        }
                        else
                        {
                            flexGrid.TextMatrix[lRow, 5] = "";
                        }
                    }
                }
                flexGrid.Redraw = true;
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"formatJingleGroup_Grouping: {ex.Message}");
            }
        }

        public static void formatClxGroup_Grouping(object grid)
        {
            try
            {
                dynamic flexGrid = grid;
                int lRow;
                long thisID;

                flexGrid.Redraw = false;
                flexGrid.TextMatrix[0, 1] = modComCaptions.sysCaptions_common_metadata(73);
                flexGrid.TextMatrix[0, 4] = modComCaptions.sysCaptions_common_metadata(69);
                flexGrid.TextMatrix[0, 6] = modComCaptions.sysCaptions_common_expression(27);
                flexGrid.TextMatrix[0, 7] = modComCaptions.sysCaptions_common_expression(28);

                for (lRow = 1; lRow <= flexGrid.Rows - 1; lRow++)
                {
                    thisID = modCommon.checkLongNumeric(flexGrid.TextMatrix[lRow, 0]);
                    if (thisID > 0)
                    {
                        flexGrid.TextMatrix[lRow, 4] = modComDB_MetaData.getThisRadioTitleWithAllRadio(flexGrid.TextMatrix[lRow, 3]);
                        flexGrid.TextMatrix[lRow, 6] = getClxTypeDisplayByString(flexGrid.TextMatrix[lRow, 5]);
                    }
                }
                flexGrid.Redraw = true;
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"formatClxGroup_Grouping: {ex.Message}");
            }
        }

        public static void formatVoiceGroup_Grouping(object grid)
        {
            try
            {
                dynamic flexGrid = grid;
                int lRow;
                long thisID;
                long thisLength;
                long thisMinQuota;
                long thisMaxQuota;
                long thisLengthInMins;
                long thisUserID;
                int thisToNotify;

                if (flexGrid.Cols < 15) flexGrid.Cols = 15;
                flexGrid.Redraw = false;
                flexGrid.TextMatrix[0, 1] = modComCaptions.sysCaptions_common_metadata(74);
                flexGrid.TextMatrix[0, 4] = modComCaptions.sysCaptions_common_metadata(69);
                flexGrid.TextMatrix[0, 5] = modComCaptions.sysCaptions_common_metadata(245);
                flexGrid.TextMatrix[0, 6] = modComCaptions.sysCaptions_common_browser(5);
                flexGrid.TextMatrix[0, 8] = modComCaptions.sysCaptions_common_metadata(246);
                flexGrid.TextMatrix[0, 10] = modComCaptions.sysCaptions_common_metadata(247);
                flexGrid.TextMatrix[0, 12] = modComCaptions.sysCaptions_common_metadata(248);
                flexGrid.TextMatrix[0, 14] = modComCaptions.sysCaptions_common_metadata(249);

                for (lRow = 1; lRow <= flexGrid.Rows - 1; lRow++)
                {
                    thisID = modCommon.checkLongNumeric(flexGrid.TextMatrix[lRow, 0]);
                    if (thisID > 0)
                    {
                        flexGrid.TextMatrix[lRow, 4] = modComDB_MetaData.getThisRadioTitleWithAllRadio(flexGrid.TextMatrix[lRow, 3]);
                        flexGrid.TextMatrix[lRow, 5] = modCommon.getAvailableElementLong(voiceGroupItemsCountArray, thisID).ToString();

                        thisLength = modCommon.getAvailableElementLong(voiceGroupItemsLengthArray, thisID);
                        flexGrid.TextMatrix[lRow, 6] = modCommon.GetTimeOwnFormatted_ShorterDesc(thisLength);

                        thisMinQuota = modCommon.checkLongNumeric(flexGrid.TextMatrix[lRow, 7]);
                        thisMaxQuota = modCommon.checkLongNumeric(flexGrid.TextMatrix[lRow, 9]);
                        thisLengthInMins = thisLength / 60000;
                        thisToNotify = modCommon.checkNumeric(flexGrid.TextMatrix[lRow, 11]);

                        flexGrid.TextMatrix[lRow, 8] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(156), thisMinQuota.ToString());
                        flexGrid.TextMatrix[lRow, 10] = modComCaptions.GetThisLangText(modComCaptions.sysCaptions_common_expression(156), thisMaxQuota.ToString());

                        thisUserID = modCommon.checkLongNumeric(flexGrid.TextMatrix[lRow, 13]);
                        flexGrid.TextMatrix[lRow, 15] = "";

                        if (thisToNotify != 0)
                        {
                            if (thisLengthInMins < thisMinQuota)
                            {
                                flexGrid.Row = lRow;
                                flexGrid.Col = 6;
                                flexGrid.CellBackColor = 0x80FF;
                                flexGrid.TextMatrix[lRow, 15] = "L";
                            }

                            if (thisLengthInMins > thisMaxQuota)
                            {
                                flexGrid.Row = lRow;
                                flexGrid.Col = 6;
                                flexGrid.CellBackColor = ColorTranslator.ToOle(Color.Red);
                                flexGrid.TextMatrix[lRow, 15] = "M";
                            }
                        }

                        if (thisToNotify != 0)
                        {
                            flexGrid.TextMatrix[lRow, 12] = modComCaptions.sysCaptions_common_expression(10);
                        }
                        else
                        {
                            flexGrid.TextMatrix[lRow, 12] = modComCaptions.sysCaptions_common_expression(11);
                        }

                        if (thisUserID > 0)
                        {
                            flexGrid.TextMatrix[lRow, 14] = modComDB_MetaData.getThisUser(thisUserID);
                        }
                        else
                        {
                            flexGrid.TextMatrix[lRow, 14] = "";
                        }
                    }
                }
                flexGrid.Redraw = true;
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", $"formatVoiceGroup_Grouping: {ex.Message}");
            }
        }

        public static void formatSongsTrash_Grouping(object grid)
        {
            try
            {
                dynamic flexGrid = grid;
                int lRow;
                long thisID;
                long thisLength;

                flexGrid.Redraw = false;
                flexGrid.TextMatrix[0, 2] = modComCaptions.getTitleWithFirstLetterUcaption(modComCaptions.sysCaptions_common_metadata(26));
                flexGrid.Row = 0;
                flexGrid.Col = 5;
                flexGrid.CellAlignment = 1;
                flexGrid.Col = 8;
                flexGrid.CellAlignment = 1;

                flexGrid.TextMatrix[0, 3] = "Hossz";
                flexGrid.TextMatrix[0, 5] = "Törölve";
                flexGrid.TextMatrix[0, 6] = "Törlés helye
