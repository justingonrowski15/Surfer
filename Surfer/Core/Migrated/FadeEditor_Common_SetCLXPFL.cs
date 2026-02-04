```csharp
using System;
using System.Linq;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_SetCLXPFL
    {
        public static void setPFL_CLXposition(int track, long position)
        {
            try
            {
                int t;
                long tempPosition = 0;
                int tempItem = 0;

                // reset
                GlobalVariables.PFL_CLX[track] = "";
                GlobalVariables.PFL_CLX_position[track] = 0;
                GlobalVariables.PFL_CLX_SelItem[track] = 0;

                // beginning
                if (GlobalVariables.PFL_CLX_BegLength[track] > 0)
                {
                    tempPosition = GlobalVariables.PFL_CLX_BegLength[track];

                    if (position < GlobalVariables.PFL_CLX_BegLength[track])
                    {
                        GlobalVariables.PFL_CLX_position[track] = position;
                        GlobalVariables.PFL_CLX[track] = "BEG";
                        return;
                    }
                }

                // items
                if (GlobalVariables.PFL_CLXItems[track] > 0)
                {
                    switch (track)
                    {
                        case 1:
                            for (t = 0; t <= GlobalVariables.PFL_CLXlengthArray1.GetUpperBound(0); t++)
                            {
                                tempPosition = tempPosition + GlobalVariables.PFL_CLXlengthArray1[t];

                                if (position >= tempPosition)
                                {
                                    tempItem = tempItem + 1;
                                }
                                else
                                {
                                    GlobalVariables.PFL_CLX[track] = t.ToString();
                                    GlobalVariables.PFL_CLX_position[track] = GlobalVariables.PFL_CLXlengthArray1[t] - (tempPosition - position);
                                    GlobalVariables.PFL_CLX_SelItem[track] = t;
                                    return;
                                }
                            }
                            break;
                        case 2:
                            for (t = 0; t <= GlobalVariables.PFL_CLXlengthArray2.GetUpperBound(0); t++)
                            {
                                tempPosition = tempPosition + GlobalVariables.PFL_CLXlengthArray2[t];

                                if (position >= tempPosition)
                                {
                                    tempItem = tempItem + 1;
                                }
                                else
                                {
                                    GlobalVariables.PFL_CLX[track] = t.ToString();
                                    GlobalVariables.PFL_CLX_position[track] = GlobalVariables.PFL_CLXlengthArray2[t] - (tempPosition - position);
                                    GlobalVariables.PFL_CLX_SelItem[track] = t;
                                    return;
                                }
                            }
                            break;
                        case 3:
                            for (t = 0; t <= GlobalVariables.PFL_CLXlengthArray3.GetUpperBound(0); t++)
                            {
                                tempPosition = tempPosition + GlobalVariables.PFL_CLXlengthArray3[t];

                                if (position >= tempPosition)
                                {
                                    tempItem = tempItem + 1;
                                }
                                else
                                {
                                    GlobalVariables.PFL_CLX[track] = t.ToString();
                                    GlobalVariables.PFL_CLX_position[track] = GlobalVariables.PFL_CLXlengthArray3[t] - (tempPosition - position);
                                    GlobalVariables.PFL_CLX_SelItem[track] = t;
                                    return;
                                }
                            }
                            break;
                    }
                }

                // ending
                if (GlobalVariables.PFL_CLX_EndLength[track] > 0)
                {
                    tempPosition = tempPosition + GlobalVariables.PFL_CLX_EndLength[track];

                    if (position < tempPosition)
                    {
                        GlobalVariables.PFL_CLX_position[track] = GlobalVariables.PFL_CLX_EndLength[track] - (tempPosition - position);
                        GlobalVariables.PFL_CLX[track] = "END";
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"setPFL_CLXposition: {ex.Message}");
            }
        }

        public static void setPFL_UnderlayPosition(int track, long position)
        {
            try
            {
                long underlayLength;
                long startPos;
                long endPos;
                string where;

                underlayLength = GlobalVariables.PFL_CLX_UndLength[track];

                // start position of underlay
                if (position < underlayLength)
                {
                    GlobalVariables.PFL_CLX_Underlay_position[track] = position;
                }
                else if (position > underlayLength)
                {
                    GlobalVariables.PFL_CLX_Underlay_position[track] = position % underlayLength;
                }
                else
                {
                    // equals :)
                    GlobalVariables.PFL_CLX_Underlay_position[track] = 0;
                }

                startPos = GlobalVariables.PFL_CLX_BegLength[track] + GlobalVariables.pfl_underlayStart[track];
                endPos = (GlobalVariables.frm42FadeEditor.fraTrack[track].Width * GlobalVariables.trackLengthDiv) - GlobalVariables.PFL_CLX_EndLength[track] - GlobalVariables.pfl_underlayEnd[track];

                // volume and slide of underlay
                if (position < startPos)
                {
                    where = "before fadein";

                    GlobalVariables.PFL_action_Underlay_Start_Volume[track] = 0;
                    GlobalVariables.PFL_action_Underlay_Start_SlideVolumeTo[track] = 0;
                    GlobalVariables.PFL_action_Underlay_Start_SlideLength[track] = 0;

                    GlobalVariables.COND_PFLCLXUnderlayCanFadeIn[track] = true;
                    GlobalVariables.COND_PFLCLXUnderlayCanFadeOut[track] = true;
                }
                else if (position >= startPos && position < (startPos + GlobalVariables.pfl_underlayFadeIn[track]))
                {
                    where = "in fadein";
                    GlobalVariables.PFL_action_Underlay_Start_Volume[track] = (GlobalVariables.pfl_underlayVolume[track] * (position - (GlobalVariables.PFL_CLX_BegLength[track] + GlobalVariables.pfl_underlayStart[track]))) / GlobalVariables.pfl_underlayFadeIn[track];
                    GlobalVariables.PFL_action_Underlay_Start_SlideVolumeTo[track] = GlobalVariables.pfl_underlayVolume[track];
                    GlobalVariables.PFL_action_Underlay_Start_SlideLength[track] = (GlobalVariables.PFL_CLX_BegLength[track] + GlobalVariables.pfl_underlayStart[track] + GlobalVariables.pfl_underlayFadeIn[track]) - position;

                    GlobalVariables.COND_PFLCLXUnderlayCanFadeIn[track] = false;
                    GlobalVariables.COND_PFLCLXUnderlayCanFadeOut[track] = true;
                }
                else if (position >= (GlobalVariables.pfl_underlayStart[track] + GlobalVariables.pfl_underlayFadeIn[track]) && position < endPos)
                {
                    where = "between";

                    GlobalVariables.PFL_action_Underlay_Start_Volume[track] = GlobalVariables.pfl_underlayVolume[track];
                    GlobalVariables.PFL_action_Underlay_Start_SlideVolumeTo[track] = 0;
                    GlobalVariables.PFL_action_Underlay_Start_SlideLength[track] = 0;

                    GlobalVariables.COND_PFLCLXUnderlayCanFadeIn[track] = false;
                    GlobalVariables.COND_PFLCLXUnderlayCanFadeOut[track] = true;
                }
                else if (position >= endPos && position < endPos + GlobalVariables.pfl_underlayFadeOut[track])
                {
                    where = "in fadeout";
                    GlobalVariables.PFL_action_Underlay_Start_Volume[track] = (GlobalVariables.pfl_underlayVolume[track] * (position - endPos)) / GlobalVariables.pfl_underlayFadeOut[track];
                    GlobalVariables.PFL_action_Underlay_Start_Volume[track] = GlobalVariables.pfl_underlayVolume[track] - GlobalVariables.PFL_action_Underlay_Start_Volume[track];
                    GlobalVariables.PFL_action_Underlay_Start_SlideVolumeTo[track] = 0;
                    GlobalVariables.PFL_action_Underlay_Start_SlideLength[track] = (endPos + GlobalVariables.pfl_underlayFadeOut[track]) - position;

                    GlobalVariables.COND_PFLCLXUnderlayCanFadeIn[track] = false;
                    GlobalVariables.COND_PFLCLXUnderlayCanFadeOut[track] = false;
                }
                else
                {
                    where = "after fadeout";
                    GlobalVariables.PFL_action_Underlay_Start_Volume[track] = 0;
                    GlobalVariables.PFL_action_Underlay_Start_SlideVolumeTo[track] = 0;
                    GlobalVariables.PFL_action_Underlay_Start_SlideLength[track] = 0;

                    GlobalVariables.COND_PFLCLXUnderlayCanFadeIn[track] = false;
                    GlobalVariables.COND_PFLCLXUnderlayCanFadeOut[track] = false;
                }
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"setPFL_UnderlayPosition: {ex.Message}");
            }
        }

        public static long setPFL_CLXplayedHandle(int track)
        {
            try
            {
                switch (track)
                {
                    case 1:
                        if (Utilities.IsNumeric(GlobalVariables.PFL_CLX[1]))
                        {
                            return GlobalVariables.PFLclx1ItemHandle[Utilities.checkNumeric(GlobalVariables.PFL_CLX[1])];
                        }
                        else
                        {
                            switch (GlobalVariables.PFL_CLX[1])
                            {
                                case "BEG":
                                    return GlobalVariables.PFL_ClxBegHandle[1];
                                case "END":
                                    return GlobalVariables.PFL_ClxEndHandle[1];
                                case "UND":
                                    return GlobalVariables.PFL_ClxUndHandle[1];
                            }
                        }
                        break;
                    case 2:
                        if (Utilities.IsNumeric(GlobalVariables.PFL_CLX[2]))
                        {
                            return GlobalVariables.PFLclx2ItemHandle[Utilities.checkNumeric(GlobalVariables.PFL_CLX[2])];
                        }
                        else
                        {
                            switch (GlobalVariables.PFL_CLX[2])
                            {
                                case "BEG":
                                    return GlobalVariables.PFL_ClxBegHandle[2];
                                case "END":
                                    return GlobalVariables.PFL_ClxEndHandle[2];
                                case "UND":
                                    return GlobalVariables.PFL_ClxUndHandle[2];
                            }
                        }
                        break;
                    case 3:
                        if (Utilities.IsNumeric(GlobalVariables.PFL_CLX[3]))
                        {
                            return GlobalVariables.PFLclx3ItemHandle[Utilities.checkNumeric(GlobalVariables.PFL_CLX[3])];
                        }
                        else
                        {
                            switch (GlobalVariables.PFL_CLX[3])
                            {
                                case "BEG":
                                    return GlobalVariables.PFL_ClxBegHandle[3];
                                case "END":
                                    return GlobalVariables.PFL_ClxEndHandle[3];
                                case "UND":
                                    return GlobalVariables.PFL_ClxUndHandle[3];
                            }
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"setPFL_CLXplayedHandle: {ex.Message}");
            }

            return 0;
        }

        public static void setPFL_CLXcompData(int track)
        {
            try
            {
                string[] beginArray;
                string[] underArray;
                string[] endArray;

                string thisClxCompData, clxData;
                string clxBegPattern, clxUndPattern, clxEndPattern;

                long beginningID, underlayID, endingID;
                long beginLength, underlayLength, endingLength;

                string beginFile;
                string underlayFile;
                string endingFile;

                // compilation stuffs, topRow
                thisClxCompData = GlobalVariables.pfl_clxCompData[track];

                clxBegPattern = @"\b_CLXBEG_.*?\b_CLXUND_";
                clxUndPattern = @"\b_CLXUND_.*?\b_CLXEND_";
                clxEndPattern = @"\b_CLXEND_.*?\b_E_";

                // regular expression search from modRobi
                beginArray = RegexUtilities.FindRegExp(clxBegPattern, thisClxCompData, "_CLXBEG_", "_CLXUND_");
                underArray = RegexUtilities.FindRegExp(clxUndPattern, thisClxCompData, "_CLXUND_", "_CLXEND_");
                endArray = RegexUtilities.FindRegExp(clxEndPattern, thisClxCompData, "_CLXEND_", "_E_");

                if (!Utilities.IsNumeric(beginArray[0]) || !Utilities.IsNumeric(underArray[0]) || !Utilities.IsNumeric(endArray[0]))
                {
                    ErrorHandling.ErrorLogWrite("CATCH-ERR", $"PFL CLX DATA: Missing one of ID in compData: BEG ({beginArray[0]}) UND ({underArray[0]}) END ({endArray[0]}) in {GlobalVariables.pfl_playStartTime[track]}  {GlobalVariables.pfl_playTitle[track]}");
                    return;
                }

                beginningID = long.Parse(beginArray[0]);
                underlayID = long.Parse(underArray[0]);
                endingID = long.Parse(endArray[0]);

                if (beginningID > 0)
                {
                    GlobalVariables.PFL_CLX_BegID[track] = beginningID;
                    beginFile = FileUtilities.GetTotalPath("S", beginningID);
                    if (FileUtilities.sFileExist(beginFile))
                    {
                        beginLength = AudioUtilities.GetSoundMSLength(beginFile);
                        
