```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_SetPFL
    {
        public static string[] playStartTime = new string[4];
        public static long[] length = new long[4];
        public static long[] totalLength = new long[4];
        public static long[] endCue = new long[4];
        public static long[] clxLength = new long[4];
        public static long[] playLength = new long[4];

        public static long[] selPFLsongID = new long[4];

        public static long[] startCue = new long[4];
        public static long[] newStartCue = new long[4];
        public static long[] Intro = new long[4];
        public static long[] loopStart = new long[4];
        public static long[] loopEnd = new long[4];

        public static bool[] isTeaser = new bool[4];
        public static int[] isTeaserINT = new int[4];

        public static long[] loopDuration = new long[4];
        public static long[] loopedArea = new long[4];
        public static long[] loopRest = new long[4];
        public static long[] toldani = new long[4];
        public static long[] loopTotalCycles = new long[4];
        public static long[] loopCycles = new long[4];
        public static int[] loopEnabled = new int[4];
        public static bool[] loopClicked = new bool[4];
        public static int[] loopClickedINT = new int[4];

        public static bool[] isLooped = new bool[4];

        public static long[] selStart = new long[4];
        public static long[] selEnd = new long[4];
        public static long[] fadeIn = new long[4];
        public static long[] fadeOut = new long[4];
        public static long[] Outro = new long[4];
        public static long[] fadeOutCue = new long[4];

        public static string[] flag = new string[4];
        public static string[] PlayFile = new string[4];
        public static string[] playTitle = new string[4];

        public static string[] signalTitle = new string[4];
        public static long[] signalMSLength = new long[4];
        public static string[] signalFile = new string[4];
        public static long[] signalPos = new long[4];
        public static long[] signalPosInNext = new long[4];

        public static int[] pflVolume = new int[4];
        public static int[] pflDuck = new int[4];
        public static int[] pflDuckNext = new int[4];

        public static int[] signalVolume = new int[4];
        public static int[] signalDuck = new int[4];
        public static int[] signalDuckNext = new int[4];

        public static int[] clxVolume = new int[4];
        public static int[] underlayVolume = new int[4];

        public static bool trackerJustOpened;
        public static bool signalJustAdded;
        public static bool tracksChanged;
        public static int trackerRow;
        public static int[] selSoundRow = new int[4];
        public static double trackLengthDiv;

        public static double timePFL1;
        public static double timePFL2;
        public static double timePFL3;

        public static double timePFL1CLX;
        public static double timePFL2CLX;
        public static double timePFL3CLX;

        public static double timePFL1CLX_Total;
        public static double timePFL2CLX_Total;
        public static double timePFL3CLX_Total;

        public static double PFL_CLX_end1;
        public static double PFL_CLX_end2;
        public static double PFL_CLX_end3;

        public static string PFL_PlayTitle1, PFL_playTitle2, PFL_playTitle3;

        public static string PFL_playFile1, PFL_playFile2, PFL_playFile3;
        public static long PFL_Length1, PFL_StartCue1, PFL_PlayLength1, PFL_NewStartCue1, PFL_FadeIn1, PFL_nextTrackStart1, PFL_FadeOutCue1, PFL_FadeOut1;
        public static long PFL_Length2, PFL_StartCue2, PFL_PlayLength2, PFL_NewStartCue2, PFL_FadeIn2, PFL_nextTrackStart2, PFL_FadeOutCue2, PFL_FadeOut2;
        public static long PFL_Length3, PFL_StartCue3, PFL_PlayLength3, PFL_NewStartCue3, PFL_FadeIn3, PFL_nextTrackStart3, PFL_FadeOutCue3, PFL_FadeOut3;

        public static long PFL_FadeIn2Diff, PFL_FadeIn3Diff;

        public static long PFL_CLXlength1, PFL_CLXlength2, PFL_CLXlength3;

        public static long PFL_Intro1, PFL_Intro2, PFL_Intro3;

        public static int PFL_LoopEnabled1, PFL_LoopEnabled2, PFL_LoopEnabled3;
        public static long PFL_LoopStart1, PFL_LoopStart2, PFL_LoopStart3;
        public static long PFL_LoopEnd1, PFL_LoopEnd2, PFL_LoopEnd3;

        public static long PFL_LoopStartBytes;
        public static long PFL_LoopEndBytes;
        public static int PFL_SelectedLoop;

        public static int PFL1Volume, PFL2Volume, PFL3Volume;
        public static int PFL_IntVolume1, PFL_IntVolume2, PFL_IntVolume3;

        public static int PFL_IntDuck1, PFL_IntDuck2, PFL_IntDuck3;
        public static int PFL_Duck1, PFL_Duck2, PFL_Duck3;

        public static int PFL_IntDuck1_Next, PFL_IntDuck2_Next, PFL_IntDuck3_Next;
        public static int PFL_Duck1_Next, PFL_Duck2_Next, PFL_Duck3_Next;

        public static double PFL1NextStart;
        public static double PFL2NextStart;
        public static double PFL1FadeOutCue;
        public static double PFL2FadeOutCue;

        public static double PFL1Length;
        public static double PFL2Length;

        public static double PFL1SignalPlayLength;
        public static double PFL2SignalPlayLength;
        public static double PFL3SignalPlayLength;

        public static string PFL_SignalTitle1, PFL_SignalTitle2, PFL_SignalTitle3;
        public static long PFL_SignalLength1, PFL_SignalLength2, PFL_SignalLength3;
        public static string PFL_SignalFile1, PFL_SignalFile2, PFL_SignalFile3;
        public static long PFL_SignalStart1, PFL_SignalStart2, PFL_SignalStart3;

        public static int PFL_SignalIntVolume1, PFL_SignalIntVolume2, PFL_SignalIntVolume3;
        public static int PFL_SignalVolume1, PFL_SignalVolume2, PFL_SignalVolume3;

        public static int PFL_SignalIntDuck1, PFL_SignalIntDuck2, PFL_SignalIntDuck3;
        public static int PFL_SignalDuck1, PFL_SignalDuck2, PFL_SignalDuck3;

        public static int PFL_SignalIntDuck1_Next, PFL_SignalIntDuck2_Next, PFL_SignalIntDuck3_Next;
        public static int PFL_SignalDuck1_Next, PFL_SignalDuck2_Next, PFL_SignalDuck3_Next;

        public static double PFL1SignalStart;
        public static double PFL2SignalStart;
        public static double PFL3SignalStart;

        public static double PFL1_SignalStartCue, PFL2_SignalStartCue, PFL3_SignalStartCue;

        public static int PFL_CLXIntVolume1, PFL_CLXIntVolume2, PFL_CLXIntVolume3;
        public static int PFL_CLXVolume1, PFL_CLXVolume2, PFL_CLXVolume3;

        public static int PFL_UnderlayIntVolume1, PFL_UnderlayIntVolume2, PFL_UnderlayIntVolume3;
        public static int PFL_UnderlayVolume1, PFL_UnderlayVolume2, PFL_UnderlayVolume3;

        public static bool COND_PFL1StartNext;
        public static bool COND_PFL2StartNext;

        public static bool COND_PFL1SignalCanStart;
        public static bool COND_PFL2SignalCanStart;
        public static bool COND_PFL3SignalCanStart;

        public static bool COND_PFL1SignalPlayed;
        public static bool COND_PFL2SignalPlayed;
        public static bool COND_PFL3SignalPlayed;

        public static bool COND_PFL1SignalOverlapsNextTrack;
        public static bool COND_PFL2SignalOverlapsNextTrack;

        public static bool COND_PFL1FadeOut;
        public static bool COND_PFL2FadeOut;

        public static bool COND_PFL1Else;
        public static bool COND_PFL2Else;

        public static bool COND_PFL1LoopSignalToIntro;
        public static bool COND_PFL2LoopSignalToIntro;
        public static bool COND_PFL3LoopSignalToIntro;

        public static bool COND_PFL1End;
        public static bool COND_PFL2End;
        public static bool COND_PFL3End;

        public static bool COND_PFL1CLXBeginningPlayed;
        public static bool COND_PFL2CLXBeginningPlayed;
        public static bool COND_PFL3CLXBeginningPlayed;

        public static bool COND_PFL2_DuckNext;

        public static bool PFL_clx1On;
        public static bool PFL_clx2On;
        public static bool PFL_clx3On;

        public static string[] TRACK_ModeStart = new string[4];
        public static string[] TRACK_ModeEnd = new string[4];

        public static bool[] TRACK_SetEnd = new bool[4];
        public static bool[] TRACK_SetStart = new bool[4];

        public static bool[] PFL_isCLX = new bool[4];
        public static int[] PFL_isCLX_INT = new int[4];

        public static long[] PFL_CLX_BegID = new long[4];
        public static long[] PFL_CLX_UndID = new long[4];
        public static long[] PFL_CLX_EndID = new long[4];

        public static long[] PFL_CLX_BegLength = new long[4];
        public static long[] PFL_CLX_UndLength = new long[4];
        public static long[] PFL_CLX_EndLength = new long[4];

        public static int[] PFL_CLXItems = new int[4];

        public static object[] PFL_CLXflagArray1;
        public static object[] PFL_CLXflagArray2;
        public static object[] PFL_CLXflagArray3;

        public static object[] PFL_CLXtitleArray1;
        public static object[] PFL_CLXtitleArray2;
        public static object[] PFL_CLXtitleArray3;

        public static object[] PFL_CLXpathArray1;
        public static object[] PFL_CLXpathArray2;
        public static object[] PFL_CLXpathArray3;

        public static object[] PFL_CLXlengthArray1;
        public static object[] PFL_CLXlengthArray2;
        public static object[] PFL_CLXlengthArray3;

        public static object[] PFL_CLXStartTimeArray1;
        public static object[] PFL_CLXStartTimeArray2;
        public static object[] PFL_CLXStartTimeArray3;

        public static long[] PFL_CLX_position = new long[4];
        public static string[] PFL_CLX = new string[4];
        public static int[] PFL_CLX_SelItem = new int[4];

        public static bool pflOn;

        public static bool trackLeft;
        public static bool trackRight;

        public static int clickTrack;
        public static long clickTrackPos;
        public static long[] clickPos = new long[4];

        public static bool trackerIsPlaying;
        public static bool blockTrackerActions;

        public static bool[] soundDown = new bool[4];
        public static long[] sound_down_X = new long[4];

        public static bool[] startTopDown = new bool[4];
        public static bool[] startBottomDown = new bool[4];
        public static long[] startTop_down_X = new long[4];
        public static long[] startBottom_down_X = new long[4];

        public static bool[] outroTopDown = new bool[4];
        public static bool[] outroBottomDown = new bool[4];
        public static long[] outroTop_down_X = new long[4];
        public static long[] outroBottom_down_X = new long[4];

        public static long[] endCueDown = new long[4];
        public static long[] endCue_down_X = new long[4];

        public static bool[] soundDown_signal = new bool[4];
        public static long[] sound_down_signal_X = new long[4];

        public static int addSignalTo;
        public static int setCLXTo;

        public static double signalCollisionDiv;

        public static long deb_clickPos1;
        public static long deb_clickPos2;
        public static long deb_clickPos3;

        public static long deb_signalPos1;
        public static long deb_signalPos2;
        public static long deb_signalPos3;

        public static long tracks_down_X;
        public static bool tracksDown;

        public static long clickScroll;
        public static long clickDiff;

        public static bool trackMoved;

        public static int lastPlayedRowTrack1;
        public static int lastPlayedRowTrack2;
        public static int lastPlayedRowTrack3;

        public static double setTrackDivider(long track2length)
        {
            try
            {
                int lDiv = 1;

                for (lDiv = 1; lDiv <= 1024; lDiv++)
                {
                    lDiv = 2 * lDiv;
                    if ((track2length / lDiv) < 23400)
                    {
                        return lDiv;
                    }
                }
                return 30;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "setTrackDivider: " + ex.Message);
                return 30;
            }
        }

        public static void setPFLTracks_Step_2_Volumes()
        {
            try
            {
                PFL_IntVolume1 = pflVolume[1];
                PFL_IntVolume2 = pflVolume[2];
                PFL_IntVolume3 = pflVolume[3];

                PFL1Volume = SetVolume(PFL_IntVolume1);
                PFL2Volume = SetVolume(PFL_IntVolume2);
                PFL3Volume = SetVolume(PFL_IntVolume3);
