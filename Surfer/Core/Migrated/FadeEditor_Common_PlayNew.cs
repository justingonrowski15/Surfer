```csharp
using System;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_PlayNew
    {
        public static object pflMainForm;

        // PFL values
        public static long[] PFL_Handle = new long[4]; // 1 To 3
        public static long[] PFL_SignalHandle = new long[4]; // 1 To 3

        // clx
        public static long[] PFL_ClxBegHandle = new long[4]; // 1 To 3
        public static long[] PFL_ClxUndHandle = new long[4]; // 1 To 3
        public static long[] PFL_ClxEndHandle = new long[4]; // 1 To 3
        public static long[] PFL_ClxBreHandle = new long[4]; // 1 To 3

        public static long[] PFLclx1ItemHandle;
        public static long[] PFLclx2ItemHandle;
        public static long[] PFLclx3ItemHandle;

        public static long[] PFL_Immediate_DropInHandle;

        public static long[] PFL_DropInHandle1;
        public static long[] PFL_DropInHandle2;
        public static long[] PFL_DropInHandle3;

        public static long[] PFL_DropInLoopedHandle = new long[4]; // 1 To 3

        // pfl loop sync
        private static long[] PFL_LoopStartBytes = new long[4]; // 1 To 3

        private static long lsyncLoopPFL1;
        private static long lsyncLoopPFL2;
        private static long lsyncLoopPFL3;

        public static void playPFL1(long fromCue)
        {
            try
            {
                GlobalVariables.COND_PFL1LoopDropInToIntro = false;

                if (GlobalVariables.pfl_loopEnabled[1] > 0)
                {
                    if (GlobalVariables.pfl_dropInLoopMSLength[1] > 0 && fromCue < GlobalVariables.pfl_dropInLoopMSLength[1])
                    {
                        GlobalVariables.COND_PFL1LoopDropInToIntro = true;
                        fromCue = GlobalVariables.pfl_loopDuration[1] - GlobalVariables.pfl_loopRest[1] + GlobalVariables.pfl_loopStart[1];

                        if (GlobalVariables.pfl_loopTotalCycles[1] > 0)
                        {
                            PFL_LoopStartBytes[1] = BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[1], GlobalVariables.pfl_loopStart[1] / 1000.0);
                            PFL1_SetLoopEnd(PFL_Handle[1], BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[1], GlobalVariables.pfl_loopEnd[1] / 1000.0));
                        }
                        else
                        {
                            fromCue = GlobalVariables.pfl_intro[1] - GlobalVariables.pfl_dropInLoopMSLength[1];
                        }
                    }
                    else
                    {
                        PFL_LoopStartBytes[1] = BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[1], GlobalVariables.pfl_loopStart[1] / 1000.0);
                        PFL1_SetLoopEnd(PFL_Handle[1], BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[1], GlobalVariables.pfl_loopEnd[1] / 1000.0));
                    }
                }
                if (fromCue == -1) fromCue = GlobalVariables.pfl_startCue[1] + GlobalVariables.pfl_newStartCue[1];
                playPFL_1(fromCue / 1000.0);
                GlobalVariables.COND_PFL1End = true;
            }
            catch (Exception ex)
            {
                LoggingHelper.ErrorLogWrite("ERR", $"playPFL1: {ex.Message}");
            }
        }

        public static void playPFL2(long fromCue)
        {
            try
            {
                GlobalVariables.COND_PFL2LoopDropInToIntro = false;

                if (GlobalVariables.pfl_loopEnabled[2] > 0)
                {
                    if (GlobalVariables.pfl_dropInLoopMSLength[2] > 0 && (fromCue + GlobalVariables.pfl_toldani[2]) < GlobalVariables.pfl_dropInLoopMSLength[2])
                    {
                        GlobalVariables.COND_PFL2LoopDropInToIntro = true;

                        if (GlobalVariables.pfl_loopTotalCycles[2] > 0)
                        {
                            fromCue = GlobalVariables.pfl_loopDuration[2] - GlobalVariables.pfl_loopRest[2] + GlobalVariables.pfl_loopStart[2];
                            PFL_LoopStartBytes[2] = BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[2], GlobalVariables.pfl_loopStart[2] / 1000.0);
                            PFL2_SetLoopEnd(PFL_Handle[2], BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[2], GlobalVariables.pfl_loopEnd[2] / 1000.0));
                        }
                        else
                        {
                            if (GlobalVariables.clickTrack == 1) fromCue = GlobalVariables.pfl_intro[2] - GlobalVariables.pfl_dropInLoopMSLength[2];
                        }
                    }
                    else
                    {
                        if (GlobalVariables.pfl_dropInLoopMSLength[2] == 0)
                        {
                            PFL_LoopStartBytes[2] = BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[2], GlobalVariables.pfl_loopStart[2] / 1000.0);
                            PFL2_SetLoopEnd(PFL_Handle[2], BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[2], GlobalVariables.pfl_loopEnd[2] / 1000.0));
                        }
                    }
                }

                if (fromCue == -1) fromCue = GlobalVariables.pfl_startCue[2] + GlobalVariables.pfl_newStartCue[2];
                playPFL_2(fromCue / 1000.0);
                GlobalVariables.COND_PFL2End = true;
            }
            catch (Exception ex)
            {
                LoggingHelper.ErrorLogWrite("ERR", $"playPFL2: {ex.Message}");
            }
        }

        public static void playPFL3(long fromCue)
        {
            try
            {
                GlobalVariables.COND_PFL3LoopDropInToIntro = false;

                if (GlobalVariables.pfl_loopEnabled[3] > 0)
                {
                    if (GlobalVariables.pfl_dropInLoopMSLength[3] > 0 && (fromCue + GlobalVariables.pfl_toldani[3]) < GlobalVariables.pfl_dropInLoopMSLength[3])
                    {
                        GlobalVariables.COND_PFL3LoopDropInToIntro = true;

                        if (GlobalVariables.pfl_loopTotalCycles[3] > 0)
                        {
                            fromCue = GlobalVariables.pfl_loopDuration[3] - GlobalVariables.pfl_loopRest[3] + GlobalVariables.pfl_loopStart[3];

                            PFL_LoopStartBytes[3] = BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[3], GlobalVariables.pfl_loopStart[3] / 1000.0);
                            PFL3_SetLoopEnd(PFL_Handle[3], BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[3], GlobalVariables.pfl_loopEnd[3] / 1000.0));
                        }
                        else
                        {
                            if (GlobalVariables.clickTrack == 2) fromCue = GlobalVariables.pfl_intro[3] - GlobalVariables.pfl_dropInLoopMSLength[3];
                        }
                    }
                    else
                    {
                        if (GlobalVariables.pfl_dropInLoopMSLength[3] == 0)
                        {
                            PFL_LoopStartBytes[3] = BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[3], GlobalVariables.pfl_loopStart[3] / 1000.0);
                            PFL3_SetLoopEnd(PFL_Handle[3], BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[3], GlobalVariables.pfl_loopEnd[3] / 1000.0));
                        }
                    }
                }
                if (fromCue == -1) fromCue = GlobalVariables.pfl_startCue[3] + GlobalVariables.pfl_newStartCue[3];
                playPFL_3(fromCue / 1000.0);
                GlobalVariables.COND_PFL3End = true;
            }
            catch (Exception ex)
            {
                LoggingHelper.ErrorLogWrite("ERR", $"playPFL3: {ex.Message}");
            }
        }

        public static void playPFL_1(double startCue)
        {
            try
            {
                if (startCue > 0) BassWrapper.BASS_ChannelSetPosition(PFL_Handle[1], BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[1], startCue));

                BassWrapper.BASS_ChannelSetAttributes(PFL_Handle[1], -1, GlobalVariables.PFL_action_Start_Volume[1], -101);

                if (BassWrapper.BASS_ChannelPlay(PFL_Handle[1], BassConstants.BASSFALSE) == 0)
                {
                    LoggingHelper.LogWrite(GlobalVariables.defPlaylistFileName, 1, "", "X", "P-TR", $"Can't play 1: {GlobalVariables.pfl_playTitle[1]}", 0, 0, 0, 0, 0, 0, 0, "");
                }
                else
                {
                    GlobalVariables.COND_PFL1Else = false;
                    GlobalVariables.COND_PFL1StartNext = false;

                    if (GlobalVariables.PFL_action_Start_SlideLength[1] > 0) BassWrapper.BASS_ChannelSlideAttributes(PFL_Handle[1], -1, GlobalVariables.PFL_action_Start_SlideVolumeTo[1], -101, GlobalVariables.PFL_action_Start_SlideLength[1]);

                    LoggingHelper.LogWrite(GlobalVariables.defPlaylistFileName, 1, "", "P", "P-TR", $"PLAY 1: {GlobalVariables.pfl_playTitle[1]}", 0, 0, 0, 0, 0, 0, 0, "");
                    UIHelper.showThisTracksPFLTitle($"TRACK1: {GlobalVariables.pfl_playTitle[1]}", true);
                }
            }
            catch (Exception ex)
            {
                LoggingHelper.ErrorLogWrite("ERR", $"playPFL_1: {ex.Message}");
            }
        }

        public static void playPFL_2(double thisStartCue)
        {
            try
            {
                if (thisStartCue > 0) BassWrapper.BASS_ChannelSetPosition(PFL_Handle[2], BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[2], thisStartCue));

                BassWrapper.BASS_ChannelSetAttributes(PFL_Handle[2], -1, GlobalVariables.PFL_action_Start_Volume[2], -101);

                if (BassWrapper.BASS_ChannelPlay(PFL_Handle[2], BassConstants.BASSFALSE) == 0)
                {
                    LoggingHelper.LogWrite(GlobalVariables.defPlaylistFileName, 2, "", "X", "P-TR", $"Can't play 2: {GlobalVariables.pfl_playTitle[2]}", 0, 0, 0, 0, 0, 0, 0, "");
                }
                else
                {
                    GlobalVariables.COND_PFL2Else = false;
                    GlobalVariables.COND_PFL2StartNext = false;

                    if (GlobalVariables.PFL_action_Start_SlideLength[2] > 0) BassWrapper.BASS_ChannelSlideAttributes(PFL_Handle[2], -1, GlobalVariables.PFL_action_Start_SlideVolumeTo[2], -101, GlobalVariables.PFL_action_Start_SlideLength[2]);

                    LoggingHelper.LogWrite(GlobalVariables.defPlaylistFileName, 2, "", "P", "P-TR", $"PLAY 2: {GlobalVariables.pfl_playTitle[2]}", 0, 0, 0, 0, 0, 0, 0, "");
                    UIHelper.showThisTracksPFLTitle($"TRACK2: {GlobalVariables.pfl_playTitle[2]}", true);
                }
            }
            catch (Exception ex)
            {
                LoggingHelper.ErrorLogWrite("ERR", $"playPFL_2: {ex.Message}");
            }
        }

        public static void playPFL_3(double thisStartCue)
        {
            try
            {
                if (thisStartCue > 0) BassWrapper.BASS_ChannelSetPosition(PFL_Handle[3], BassWrapper.BASS_ChannelSeconds2Bytes(PFL_Handle[3], thisStartCue));

                BassWrapper.BASS_ChannelSetAttributes(PFL_Handle[3], -1, GlobalVariables.PFL_action_Start_Volume[3], -101);

                if (BassWrapper.BASS_ChannelPlay(PFL_Handle[3], BassConstants.BASSFALSE) == 0)
                {
                    LoggingHelper.LogWrite(GlobalVariables.defPlaylistFileName, 3, "", "X", "P-TR", $"Can't play 3: {GlobalVariables.pfl_playTitle[3]}", 0, 0, 0, 0, 0, 0, 0, "");
                }
                else
                {
                    if (GlobalVariables.PFL_action_Start_SlideLength[3] > 0) BassWrapper.BASS_ChannelSlideAttributes(PFL_Handle[3], -1, GlobalVariables.PFL_action_Start_SlideVolumeTo[3], -101, GlobalVariables.PFL_action_Start_SlideLength[3]);

                    LoggingHelper.LogWrite(GlobalVariables.defPlaylistFileName, 3, "", "P", "P-TR", $"PLAY 3: {GlobalVariables.pfl_playTitle[3]}", 0, 0, 0, 0, 0, 0, 0, "");
                    UIHelper.showThisTracksPFLTitle($"TRACK3: {GlobalVariables.pfl_playTitle[3]}", true);
                }
            }
            catch (Exception ex)
            
