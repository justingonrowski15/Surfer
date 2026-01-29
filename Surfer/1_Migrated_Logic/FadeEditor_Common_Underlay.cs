
using System;
using System.Linq;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_Underlay
    {
        public static string createPFL_UnderlayCommand(int track)
        {
            try
            {
                string underlayCommand = string.Empty;

                underlayCommand = underlayCommand + GlobalVariables.pfl_underlayStart[track] + "~";
                underlayCommand = underlayCommand + GlobalVariables.pfl_underlayFadeIn[track] + "~";
                underlayCommand = underlayCommand + GlobalVariables.pfl_underlayEnd[track] + "~";
                underlayCommand = underlayCommand + GlobalVariables.pfl_underlayFadeOut[track];

                if (underlayCommand.Length > 0)
                {
                    return "***UNDERLAY***" + underlayCommand;
                }

                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("PLAYER-ERR", $"createPFL_UnderlayCommand: {ex.Message}");
                return string.Empty;
            }
        }

        public static void setPFL_UnderlayCommand(int track)
        {
            try
            {
                string underlayData = GlobalVariables.pfl_underlayData[track].Replace("***UNDERLAY***", "");
                string[] underlayArray = underlayData.Split('~');

                if (underlayData.Length == 0 || underlayArray == null || underlayArray.Length == 0)
                {
                    GlobalVariables.pfl_underlayStart[track] = 0;
                    GlobalVariables.pfl_underlayFadeIn[track] = 0;
                    GlobalVariables.pfl_underlayEnd[track] = 0;
                    GlobalVariables.pfl_underlayFadeOut[track] = 0;
                }
                else
                {
                    GlobalVariables.pfl_underlayStart[track] = Convert.ToInt32(underlayArray[0]);
                    GlobalVariables.pfl_underlayFadeIn[track] = Convert.ToInt32(underlayArray[1]);
                    GlobalVariables.pfl_underlayEnd[track] = Convert.ToInt32(underlayArray[2]);
                    GlobalVariables.pfl_underlayFadeOut[track] = Convert.ToInt32(underlayArray[3]);
                }
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("PLAYER-ERR", $"setPFL_UnderlayCommand: {ex.Message}");
            }
        }

        public static void setTrack_UnderlayArray(int track)
        {
            try
            {
                string underlayData = GlobalVariables.TRACK_Underlay_CommandData[track].Replace("***UNDERLAY***", "");
                string[] underlayArray = underlayData.Split('~');

                if (underlayData.Length == 0 || underlayArray == null || underlayArray.Length == 0)
                {
                    GlobalVariables.TRACK_action_UnderlayStart[track] = GlobalVariables.CLX_BegLength[track];
                    GlobalVariables.TRACK_action_UnderlayFadeIn[track] = 0;
                    GlobalVariables.TRACK_action_UnderlayEnd[track] = GlobalVariables.TRACK_action_Length[track] - GlobalVariables.CLX_EndLength[track];
                    GlobalVariables.TRACK_action_UnderlayFadeOut[track] = 0;
                }
                else
                {
                    GlobalVariables.TRACK_action_UnderlayStart[track] = GlobalVariables.CLX_BegLength[track] + Convert.ToInt32(underlayArray[0]);
                    GlobalVariables.TRACK_action_UnderlayFadeIn[track] = Convert.ToInt32(underlayArray[1]);
                    GlobalVariables.TRACK_action_UnderlayEnd[track] = GlobalVariables.TRACK_action_Length[track] - GlobalVariables.CLX_EndLength[track] - Convert.ToInt32(underlayArray[2]);
                    GlobalVariables.TRACK_action_UnderlayFadeOut[track] = Convert.ToInt32(underlayArray[3]);
                }

                // correct them
                if (GlobalVariables.TRACK_action_UnderlayStart[track] < 0)
                    GlobalVariables.TRACK_action_UnderlayStart[track] = 0;
                if (GlobalVariables.TRACK_action_UnderlayFadeIn[track] < 0)
                    GlobalVariables.TRACK_action_UnderlayFadeIn[track] = 0;
                if (GlobalVariables.TRACK_action_UnderlayEnd[track] < 0)
                    GlobalVariables.TRACK_action_UnderlayEnd[track] = 0;
                if (GlobalVariables.TRACK_action_UnderlayFadeOut[track] < 0)
                    GlobalVariables.TRACK_action_UnderlayFadeOut[track] = 0;
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("PLAYER-ERR", $"setTrack_UnderlayArray: {ex.Message}");
            }
        }
    }
}

