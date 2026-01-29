
using System;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_SetPFL
    {
        public static long[] t_trackLeft = new long[4];
        public static long[] t_trackWidth = new long[4];

        // added 20100311 send mirror command only if tracks changed in fadeeditor
        public static bool tracksChanged;

        public static bool trackerOn;

        // playlist sound row
        public static int selSoundRow_First;
        public static int[] selSoundRow = new int[4];

        //************************************************************************************
        //*** transfered values
        //************************************************************************************
        public static int[] pfl_Acts = new int[4];

        // values to transfer
        public static string[] pfl_UNIQID = new string[4]; // added 20110912

        public static string[] pfl_flag = new string[4];
        public static int[] pfl_mustPlay = new int[4]; // added 20110421 for check deleting must play items
        public static string[] pfl_playTitle = new string[4];
        public static string[] pfl_playFile = new string[4];

        public static long[] pfl_startCue = new long[4];
        public static long[] pfl_newStartCue = new long[4];
        public static long[] pfl_intro = new long[4];
        public static long[] pfl_selStart = new long[4];
        public static long[] pfl_selEnd = new long[4];
        public static long[] pfl_fadeIn = new long[4];
        public static long[] pfl_nextCue = new long[4];
        public static long[] pfl_fadeOutCue = new long[4];
        public static long[] pfl_fadeOut = new long[4];
        public static long[] pfl_length = new long[4];
        public static long[] pfl_playLength = new long[4];
        public static long[] pfl_totalLength = new long[4];
        public static long[] pfl_endCue = new long[4];

        public static long[] pfl_loopStart = new long[4];
        public static long[] pfl_loopEnd = new long[4];
        public static int[] pfl_loopEnabled = new int[4];
        public static long[] pfl_loopDuration = new long[4];
        public static int[] pfl_loopClicked = new int[4];

        public static int[] pfl_isTeaser = new int[4];

        public static int[] pfl_Volume = new int[4]; // translated volume
        public static int[] pfl_intVolume = new int[4]; // real volume

        public static string[] pfl_playStartTime = new string[4];

        public static long[] pfl_selSongID = new long[4]; // used in setLoopsBack for editor

        // tracker set mode
        public static string[] pfl_modeStart = new string[3];
        public static string[] pfl_modeEnd = new string[3];

        public static int[] pfl_setEnd = new int[3];
        public static int[] pfl_setStart = new int[3];

        // clx
        public static int[] pfl_isCLX = new int[3];
        public static long[] pfl_clxGroup = new long[4]; // added 20110119 for check deleting commercials

        public static string[] pfl_clxCompData = new string[4];
        public static string[] pfl_clxItemsData = new string[4];

        public static int[] pfl_CLXIntVolume = new int[4];
        public static int[] pfl_CLXVolume = new int[4];

        public static int[] pfl_underlayIntVolume = new int[4];
        public static int[] pfl_underlayVolume = new int[4];

        public static string[] pfl_underlayData = new string[4];

        // slide
        public static string[] pfl_slideDataX = new string[4];
        public static string[] pfl_slideDataY = new string[4];

        // dropin
        public static int[] pfl_dropInOn = new int[4];
        public static string[] pfl_dropInData = new string[4];

        //*******************************************************************
        //*** created runtime
        //*******************************************************************
        public static bool[] pfl_isLooped = new bool[4]; // added 90327 enabling dinamic set of loop values on Play PFL

        public static long[] pfl_loopedArea = new long[4];
        public static long[] pfl_loopRest = new long[4];
        public static long[] pfl_toldani = new long[4];
        public static long[] pfl_loopTotalCycles = new long[4];
        public static long[] pfl_loopCycles = new long[4];

        public static long[] pfl_dropInLoopMSLength = new long[4];

        public static long[] pfl_slidePoint1_X;
        public static long[] pfl_slidePoint2_X;
        public static long[] pfl_slidePoint3_X;

        public static float[] pfl_slidePoint1_Y;
        public static float[] pfl_slidePoint2_Y;
        public static float[] pfl_slidePoint3_Y;

        public static long[] pfl_underlayStart = new long[4];
        public static long[] pfl_underlayFadeIn = new long[4];
        public static long[] pfl_underlayEnd = new long[4];
        public static long[] pfl_underlayFadeOut = new long[4];

        public static int getVolumeInPosition(int calledFrom, string slideCommandX, string slideCommandY, long selPosition)
        {
            try
            {
                string[] slideArrayX;
                string[] slideArrayY;
                int i;
                int positionIndex;

                if (!slideCommandX.Contains("***SLIDE_X***"))
                    return 0;

                slideArrayX = slideCommandX.Replace("***SLIDE_X***", "").Split('~');
                slideArrayY = slideCommandY.Replace("***SLIDE_Y***", "").Split('~');

                positionIndex = -1;

                if (slideArrayX != null && slideArrayX.Length > 0)
                {
                    for (i = 0; i < slideArrayX.Length; i++)
                    {
                        if (i < slideArrayX.Length - 1)
                        {
                            if (selPosition >= long.Parse(slideArrayX[i]) && selPosition <= long.Parse(slideArrayX[i + 1]))
                            {
                                positionIndex = i;
                                break;
                            }
                        }
                    }
                }

                if (positionIndex > -1)
                {
                    return int.Parse(slideArrayY[positionIndex]);
                }

                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "getVolumeInPosition: " + ex.Message);
                return 0;
            }
        }

        private static void ErrorLogWrite(string category, string message)
        {
            // Placeholder for error logging implementation
        }
    }
}

