```csharp
using System;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_SetPFLSlide
    {
        public static void erase_slideArrays(bool track1, bool track2, bool track3)
        {
            try
            {
                if (track1)
                {
                    GlobalVariables.pfl_slidePoint1_X = null;
                    GlobalVariables.pfl_slidePoint1_Y = null;
                    GlobalVariables.slidePoints1_X = null;
                    GlobalVariables.slidePoints1_Y = null;
                }

                if (track2)
                {
                    GlobalVariables.pfl_slidePoint2_X = null;
                    GlobalVariables.pfl_slidePoint2_Y = null;
                    GlobalVariables.slidePoints2_X = null;
                    GlobalVariables.slidePoints2_Y = null;
                }

                if (track3)
                {
                    GlobalVariables.pfl_slidePoint3_X = null;
                    GlobalVariables.pfl_slidePoint3_Y = null;
                    GlobalVariables.slidePoints3_X = null;
                    GlobalVariables.slidePoints3_Y = null;
                }
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("PLAYER-ERR", $"erase_slideArrays: {ex.Message}");
            }
        }

        public static string createPFL_SlideCommandX(int track)
        {
            try
            {
                string slideCommand = "";
                double[] slidePointArray = null;

                switch (track)
                {
                    case 1:
                        slidePointArray = GlobalVariables.pfl_slidePoint1_X;
                        break;
                    case 2:
                        slidePointArray = GlobalVariables.pfl_slidePoint2_X;
                        break;
                    case 3:
                        slidePointArray = GlobalVariables.pfl_slidePoint3_X;
                        break;
                }

                if (slidePointArray != null)
                {
                    for (int i = 0; i < slidePointArray.Length; i++)
                    {
                        slideCommand += slidePointArray[i].ToString() + "~";
                    }
                }

                if (slideCommand.Length > 0)
                {
                    return "***SLIDE_X***" + slideCommand.Substring(0, slideCommand.Length - 1);
                }

                return "";
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("PLAYER-ERR", $"createPFL_SlideCommandX: {ex.Message}");
                return "";
            }
        }

        public static string createPFL_SlideCommandY(int track)
        {
            try
            {
                string slideCommand = "";
                double[] slidePointArray = null;

                switch (track)
                {
                    case 1:
                        slidePointArray = GlobalVariables.pfl_slidePoint1_Y;
                        break;
                    case 2:
                        slidePointArray = GlobalVariables.pfl_slidePoint2_Y;
                        break;
                    case 3:
                        slidePointArray = GlobalVariables.pfl_slidePoint3_Y;
                        break;
                }

                if (slidePointArray != null)
                {
                    for (int i = 0; i < slidePointArray.Length; i++)
                    {
                        slideCommand += slidePointArray[i].ToString() + "~";
                    }
                }

                if (slideCommand.Length > 0)
                {
                    return "***SLIDE_Y***" + slideCommand.Substring(0, slideCommand.Length - 1);
                }

                return "";
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("PLAYER-ERR", $"createPFL_SlideCommandY: {ex.Message}");
                return "";
            }
        }

        public static void setPFL_SlideArrays(int track)
        {
            try
            {
                string slideDataX;
                string[] slideArrayX = null;
                string slideDataY;
                string[] slideArrayY = null;

                slideDataX = GlobalVariables.pfl_slideDataX[track]?.Replace("***SLIDE_X***", "") ?? "";
                if (!string.IsNullOrEmpty(slideDataX))
                {
                    slideArrayX = slideDataX.Split('~');
                }

                slideDataY = GlobalVariables.pfl_slideDataY[track]?.Replace("***SLIDE_Y***", "") ?? "";
                if (!string.IsNullOrEmpty(slideDataY))
                {
                    slideArrayY = slideDataY.Split('~');
                }

                switch (track)
                {
                    case 1:
                        if (string.IsNullOrEmpty(slideDataX) || slideArrayX == null || slideArrayX.Length == 0)
                        {
                            // no slide data, values came from startCue, fadein, newstartcue, fadeout values
                            GlobalVariables.pfl_slidePoint1_X = new double[2];
                            GlobalVariables.pfl_slidePoint1_Y = new double[2];
                            GlobalVariables.slidePoints1_X = new double[2];
                            GlobalVariables.slidePoints1_Y = new double[2];

                            if (GlobalVariables.debugMode) Logger.WriteLog("exptc");

                            GlobalVariables.pfl_slidePoint1_X[0] = GlobalVariables.pfl_startCue[1] + GlobalVariables.pfl_newStartCue[1] + GlobalVariables.pfl_fadeIn[1];
                            GlobalVariables.pfl_slidePoint1_Y[0] = 0;

                            GlobalVariables.pfl_slidePoint1_X[1] = GlobalVariables.pfl_startCue[1] + GlobalVariables.pfl_length[1] + GlobalVariables.pfl_toldani[1] - GlobalVariables.pfl_fadeOutCue[1];
                            GlobalVariables.pfl_slidePoint1_Y[1] = 0;
                        }
                        else
                        {
                            GlobalVariables.pfl_slidePoint1_X = new double[slideArrayX.Length];
                            GlobalVariables.pfl_slidePoint1_Y = new double[slideArrayX.Length];
                            GlobalVariables.slidePoints1_X = new double[slideArrayX.Length];
                            GlobalVariables.slidePoints1_Y = new double[slideArrayX.Length];

                            for (int i = 0; i < slideArrayX.Length; i++)
                            {
                                GlobalVariables.pfl_slidePoint1_X[i] = Convert.ToDouble(slideArrayX[i]);
                                GlobalVariables.pfl_slidePoint1_Y[i] = Convert.ToDouble(slideArrayY[i]);
                            }
                        }
                        break;

                    case 2:
                        if (string.IsNullOrEmpty(slideDataX) || slideArrayX == null || slideArrayX.Length == 0)
                        {
                            // no slide data, values came from startCue, fadein, newstartcue, fadeout values
                            GlobalVariables.pfl_slidePoint2_X = new double[2];
                            GlobalVariables.pfl_slidePoint2_Y = new double[2];
                            GlobalVariables.slidePoints2_X = new double[2];
                            GlobalVariables.slidePoints2_Y = new double[2];

                            if (GlobalVariables.debugMode) Logger.WriteLog("exptc");

                            GlobalVariables.pfl_slidePoint2_X[0] = GlobalVariables.pfl_startCue[2] + GlobalVariables.pfl_newStartCue[2] + GlobalVariables.pfl_fadeIn[2];
                            GlobalVariables.pfl_slidePoint2_Y[0] = 0;

                            GlobalVariables.pfl_slidePoint2_X[1] = GlobalVariables.pfl_startCue[2] + GlobalVariables.pfl_length[2] + GlobalVariables.pfl_toldani[2] - GlobalVariables.pfl_fadeOutCue[2];
                            GlobalVariables.pfl_slidePoint2_Y[1] = 0;
                        }
                        else
                        {
                            GlobalVariables.pfl_slidePoint2_X = new double[slideArrayX.Length];
                            GlobalVariables.pfl_slidePoint2_Y = new double[slideArrayX.Length];
                            GlobalVariables.slidePoints2_X = new double[slideArrayX.Length];
                            GlobalVariables.slidePoints2_Y = new double[slideArrayX.Length];

                            for (int i = 0; i < slideArrayX.Length; i++)
                            {
                                GlobalVariables.pfl_slidePoint2_X[i] = Convert.ToDouble(slideArrayX[i]);
                                GlobalVariables.pfl_slidePoint2_Y[i] = Convert.ToDouble(slideArrayY[i]);
                            }
                        }
                        break;

                    case 3:
                        if (string.IsNullOrEmpty(slideDataX) || slideArrayX == null || slideArrayX.Length == 0)
                        {
                            // no slide data, values came from startCue, fadein, newstartcue, fadeout values
                            GlobalVariables.pfl_slidePoint3_X = new double[2];
                            GlobalVariables.pfl_slidePoint3_Y = new double[2];
                            GlobalVariables.slidePoints3_X = new double[2];
                            GlobalVariables.slidePoints3_Y = new double[2];

                            if (GlobalVariables.debugMode) Logger.WriteLog("exptc");

                            GlobalVariables.pfl_slidePoint3_X[0] = GlobalVariables.pfl_startCue[3] + GlobalVariables.pfl_newStartCue[3] + GlobalVariables.pfl_fadeIn[3];
                            GlobalVariables.pfl_slidePoint3_Y[0] = 0;

                            GlobalVariables.pfl_slidePoint3_X[1] = GlobalVariables.pfl_startCue[3] + GlobalVariables.pfl_length[3] + GlobalVariables.pfl_toldani[3] - GlobalVariables.pfl_fadeOutCue[3];
                            GlobalVariables.pfl_slidePoint3_Y[1] = 0;
                        }
                        else
                        {
                            GlobalVariables.pfl_slidePoint3_X = new double[slideArrayX.Length];
                            GlobalVariables.pfl_slidePoint3_Y = new double[slideArrayX.Length];
                            GlobalVariables.slidePoints3_X = new double[slideArrayX.Length];
                            GlobalVariables.slidePoints3_Y = new double[slideArrayX.Length];

                            for (int i = 0; i < slideArrayX.Length; i++)
                            {
                                GlobalVariables.pfl_slidePoint3_X[i] = Convert.ToDouble(slideArrayX[i]);
                                GlobalVariables.pfl_slidePoint3_Y[i] = Convert.ToDouble(slideArrayY[i]);
                            }
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("PLAYER-ERR", $"setPFL_SlideArrays: {ex.Message}");
            }
        }

        public static void setPFL_slidePositions(int track)
        {
            try
            {
                int s = 0;
                int lastIndex;

                switch (track)
                {
                    case 1:
                        GlobalVariables.PFL_Slide_PositionArray1 = null;
                        GlobalVariables.PFL_Slide_ThisVolume1 = null;
                        GlobalVariables.PFL_Slide_NextVolume1 = null;
                        GlobalVariables.PFL_Slide_Length1 = null;
                        GlobalVariables.PFL_Slide_Active1 = null;
                        GlobalVariables.COND_PFL_Slide1CanStart = null;

                        lastIndex = GlobalVariables.slidePoints1_X.Length - 1;
                        GlobalVariables.PFL_Slide_PositionArray1 = new double[lastIndex + 1];
                        GlobalVariables.PFL_Slide_ThisVolume1 = new int[lastIndex + 1];
                        GlobalVariables.PFL_Slide_NextVolume1 = new int[lastIndex + 1];
                        GlobalVariables.PFL_Slide_Length1 = new long[lastIndex + 1];
                        GlobalVariables.PFL_Slide_Active1 = new int[lastIndex + 1];
                        GlobalVariables.COND_PFL_Slide1CanStart = new bool[lastIndex + 1];

                        if (GlobalVariables.debugMode) Logger.WriteLog("setPFL_slidePositions");

                        for (int i = 0; i <= lastIndex; i++)
                        {
                            GlobalVariables.PFL_Slide_PositionArray1[s] = GlobalVariables.pfl_slidePoint1_X[i] / 1000;
                            GlobalVariables.PFL_Slide_ThisVolume1[s] = VolumeHelper.SetVolumeFromFloat(GlobalVariables.pfl_intVolume[1] + GlobalVariables.pfl_slidePoint1_Y[i]);

                            if (i < lastIndex)
                            {
                                GlobalVariables.PFL_Slide_NextVolume1[s] = VolumeHelper.SetVolumeFromFloat(GlobalVariables.pfl_intVolume[1] + GlobalVariables.pfl_slidePoint1_Y[i + 1]);
                                if (GlobalVariables.PFL_Slide_NextVolume1[s] != GlobalVariables.PFL_Slide_ThisVolume1[s])
                                {
                                    GlobalVariables.PFL_Slide_Active1[s] = 1;
                                }
                                GlobalVariables.PFL_Slide_Length1[s] = (long)(GlobalVariables.pfl_slidePoint1_X[i + 1] - GlobalVariables.pfl_slidePoint1_X[i]);
                            }
                            else
                            {
                                GlobalVariables.PFL_Slide_NextVolume1[s] = 0;
                                GlobalVariables.PFL_Slide_Active1[s] = 1;
                                GlobalVariables.PFL_Slide_Length1[s] = GlobalVariables.pfl_fadeOut[1];
                            }

                            s++;
                        }
                        break;

                    case 2:
                        GlobalVariables.PFL_Slide_PositionArray2 = null;
                        GlobalVariables.PFL_Slide_ThisVolume2 = null;
                        GlobalVariables.PFL_Slide_NextVolume2 = null;
                        GlobalVariables.PFL_Slide_Length2 = null;
                        GlobalVariables.PFL_Slide_Active2 = null;
                        GlobalVariables.COND_PFL_Slide2CanStart = null;

                        lastIndex = GlobalVariables.slidePoints2_X.Length - 1;
                        GlobalVariables.PFL_Slide_PositionArray2 = new double[lastIndex + 1];
                        GlobalVariables.PFL_Slide_ThisVolume2 = new int[lastIndex + 1];
                        GlobalVariables.PFL_Slide_NextVolume2 = new int[lastIndex + 1];
                        GlobalVariables.PFL_Slide_Length2 = new long[lastIndex + 1];
                        GlobalVariables.PFL_Slide_Active2 = new int[lastIndex + 1];
                        GlobalVariables.COND_PFL_Slide2CanStart = new bool[lastIndex + 1];

                        if (GlobalVariables.debug
