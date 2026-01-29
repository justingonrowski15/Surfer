```csharp
using System;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_DisplayFunctions
    {
        public static void showThisTracksPFLTitle(string showTitle, bool clearPrevious)
        {
            try
            {
                string previousTitle = pflMainForm.lblPFL_Caption;
                if (clearPrevious == true)
                {
                    pflMainForm.lblPFL_Caption = showTitle.Replace(Environment.NewLine, " -- ");
                }
                else
                {
                    pflMainForm.lblPFL_Caption = previousTitle + " " + showTitle.Replace(Environment.NewLine, " -- ");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "showThisTracksPFLTitle: " + ex.Message);
            }
        }

        public static void showTracks()
        {
            try
            {
                frm42FadeEditor.fraTrack_Visible(1, true);
                frm42FadeEditor.fraTrack_Visible(2, true);
                frm42FadeEditor.fraTrack_Visible(3, true);

                frm42FadeEditor.asxTrack_Visible(1, true);
                frm42FadeEditor.asxTrack_Visible(2, true);
                frm42FadeEditor.asxTrack_Visible(3, true);

                frm42FadeEditor.asxTrack_Visible(4, true);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "showTracks: " + ex.Message);
            }
        }

        public static void hideTracks()
        {
            try
            {
                frm42FadeEditor.fraTrack_Visible(1, false);
                frm42FadeEditor.fraTrack_Visible(2, false);
                frm42FadeEditor.fraTrack_Visible(3, false);

                frm42FadeEditor.asxTrack_Visible(1, false);
                frm42FadeEditor.asxTrack_Visible(2, false);
                frm42FadeEditor.asxTrack_Visible(3, false);
                frm42FadeEditor.asxTrack_Visible(4, false);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "hideTracks: " + ex.Message);
            }
        }

        public static void disableTrackerButtons()
        {
            try
            {
                frm42FadeEditor.cmdTracker_Enabled(2, false);
                frm42FadeEditor.cmdTracker_Enabled(3, false);
                frm42FadeEditor.cmdTracker_Enabled(4, false);
                frm42FadeEditor.cmdTracker_Enabled(5, false);
                frm42FadeEditor.cmdTracker_Enabled(6, false);
                frm42FadeEditor.cmdTracker_Enabled(7, false);

                frm42FadeEditor.cmdTracker_Enabled(11, false);
                frm42FadeEditor.cmdTracker_Enabled(12, false);

                frm42FadeEditor.fraTrack_Enabled(1, false);
                frm42FadeEditor.fraTrack_Enabled(2, false);
                frm42FadeEditor.fraTrack_Enabled(3, false);

                frm42FadeEditor.cmdAddJingle_Enabled = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "disableTrackerButtons: " + ex.Message);
            }
        }

        public static void enableTrackerButtons()
        {
            try
            {
                frm42FadeEditor.cmdTracker_Enabled(2, true);
                frm42FadeEditor.cmdTracker_Enabled(3, true);
                frm42FadeEditor.cmdTracker_Enabled(4, true);
                frm42FadeEditor.cmdTracker_Enabled(5, true);
                frm42FadeEditor.cmdTracker_Enabled(6, true);
                frm42FadeEditor.cmdTracker_Enabled(7, true);

                frm42FadeEditor.cmdTracker_Enabled(11, true);
                frm42FadeEditor.cmdTracker_Enabled(12, true);

                frm42FadeEditor.fraTrack_Enabled(1, true);
                frm42FadeEditor.fraTrack_Enabled(2, true);
                frm42FadeEditor.fraTrack_Enabled(3, true);

                frm42FadeEditor.cmdAddJingle_Enabled = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Player enableTrackerButtons: " + ex.Message);
            }
        }

        public static void TrackerCommand_DividerIncr()
        {
            try
            {
                double checkTrackLengthDiv = GlobalVariables.trackLengthDiv * 2;

                if (((GlobalVariables.pfl_length[2] + GlobalVariables.pfl_toldani[2]) / checkTrackLengthDiv) > 80)
                {
                    GlobalVariables.trackLengthDiv = GlobalVariables.trackLengthDiv * 2;

                    if (frm42FadeEditor.cmdTracker_Enabled(1) == false)
                        frm42FadeEditor.cmdTracker_Enabled(1, true);

                    setTracksWidth();
                    frm42FadeEditor.setTrackerToThisPosition();

                    if (GlobalVariables.trackLengthDiv > 1024)
                        frm42FadeEditor.cmdTracker_Enabled(0, false);

                    if (frm42FadeEditor.fraMain_Left > 0)
                        frm42FadeEditor.fraMain_Left = -100;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "TrackerCommand_DividerIncr: " + ex.Message);
            }
        }

        public static void TrackerCommand_DividerDecr()
        {
            try
            {
                double divider;

                if (GlobalVariables.trackLengthDiv > 2)
                {
                    divider = 0.5;
                }
                else
                {
                    divider = 0.8;
                }

                double checkTrackLengthDiv = GlobalVariables.trackLengthDiv * divider;

                if (((GlobalVariables.pfl_length[1] + GlobalVariables.pfl_toldani[1]) / checkTrackLengthDiv) < 245000 &&
                    ((GlobalVariables.pfl_length[2] + GlobalVariables.pfl_toldani[2]) / checkTrackLengthDiv) < 245000 &&
                    ((GlobalVariables.pfl_length[3] + GlobalVariables.pfl_toldani[3]) / checkTrackLengthDiv) < 245000)
                {
                    GlobalVariables.trackLengthDiv = GlobalVariables.trackLengthDiv * divider;

                    if (frm42FadeEditor.cmdTracker_Enabled(0) == false)
                        frm42FadeEditor.cmdTracker_Enabled(0, true);

                    setTracksWidth();

                    frm42FadeEditor.setTrackerToThisPosition();

                    if (GlobalVariables.t_trackWidth[1] > 245000 || 
                        GlobalVariables.t_trackWidth[2] > 245000 || 
                        GlobalVariables.t_trackWidth[3] > 245000)
                    {
                        TrackerCommand_DividerIncr();
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "TrackerCommand_DividerDecr: " + ex.Message);
            }
        }

        public static void preparePFL()
        {
            try
            {
                string iFile;
                int i;
                int s;

                System.Windows.Forms.Application.DoEvents();

                if (GlobalVariables.pfl_isCLX[1] == 0)
                {
                    if (GlobalVariables.PFL_Handle[1] != 0)
                    {
                        BASS_StreamFree(GlobalVariables.PFL_Handle[1]);
                        GlobalVariables.PFL_Handle[1] = 0;
                    }
                    if (GlobalVariables.lastDeviceNR != 2) setPFLTracksDevice();
                    GlobalVariables.PFL_Handle[1] = BASS_StreamCreateFile(false, GlobalVariables.pfl_playFile[1], 0, 0, BASS_STREAM_AUTOFREE);

                    if (GlobalVariables.PFL_dropIn_Items[1] > 0)
                    {
                        if (GlobalVariables.PFL_DropInHandle1 != null)
                        {
                            for (i = 0; i <= GlobalVariables.PFL_DropInHandle1.GetUpperBound(0); i++)
                            {
                                if (GlobalVariables.PFL_DropInHandle1[i] != 0)
                                {
                                    BASS_StreamFree(GlobalVariables.PFL_DropInHandle1[i]);
                                    GlobalVariables.PFL_DropInHandle1[i] = 0;
                                }
                            }
                        }

                        Array.Resize(ref GlobalVariables.PFL_DropInHandle1, GlobalVariables.PFL_dropIn_Items[1] + 1);
                    }
                }
                else
                {
                    if (GlobalVariables.PFL_CLX_BegLength[1] > 0)
                    {
                        if (GlobalVariables.PFL_ClxBegHandle[1] != 0)
                        {
                            BASS_StreamFree(GlobalVariables.PFL_ClxBegHandle[1]);
                            GlobalVariables.PFL_ClxBegHandle[1] = 0;
                        }
                        if (GlobalVariables.lastDeviceNR != 2) setPFLTracksDevice();
                        GlobalVariables.PFL_ClxBegHandle[1] = BASS_StreamCreateFile(false, GetTotalPath("S", GlobalVariables.PFL_CLX_BegID[1]), 0, 0, BASS_STREAM_AUTOFREE);
                    }

                    if (GlobalVariables.PFL_CLX_UndLength[1] > 0)
                    {
                        if (GlobalVariables.PFL_ClxUndHandle[1] != 0)
                        {
                            BASS_StreamFree(GlobalVariables.PFL_ClxUndHandle[1]);
                            GlobalVariables.PFL_ClxUndHandle[1] = 0;
                        }
                        if (GlobalVariables.lastDeviceNR != 2) setPFLTracksDevice();
                        GlobalVariables.PFL_ClxUndHandle[1] = BASS_StreamCreateFile(false, GetTotalPath("S", GlobalVariables.PFL_CLX_UndID[1]), 0, 0, BASS_SAMPLE_LOOP | BASS_STREAM_AUTOFREE);
                    }

                    if (GlobalVariables.PFL_CLX_EndLength[1] > 0)
                    {
                        if (GlobalVariables.PFL_ClxEndHandle[1] != 0)
                        {
                            BASS_StreamFree(GlobalVariables.PFL_ClxEndHandle[1]);
                            GlobalVariables.PFL_ClxEndHandle[1] = 0;
                        }
                        if (GlobalVariables.lastDeviceNR != 2) setPFLTracksDevice();
                        GlobalVariables.PFL_ClxEndHandle[1] = BASS_StreamCreateFile(false, GetTotalPath("S", GlobalVariables.PFL_CLX_EndID[1]), 0, 0, BASS_STREAM_AUTOFREE);
                    }

                    if (GlobalVariables.PFL_CLXItems[1] > 0)
                    {
                        if (GlobalVariables.PFLclx1ItemHandle != null)
                        {
                            for (i = 0; i <= GlobalVariables.PFLclx1ItemHandle.GetUpperBound(0); i++)
                            {
                                if (GlobalVariables.PFLclx1ItemHandle[i] != 0)
                                {
                                    BASS_StreamFree(GlobalVariables.PFLclx1ItemHandle[i]);
                                    GlobalVariables.PFLclx1ItemHandle[i] = 0;
                                }
                            }
                        }

                        Array.Resize(ref GlobalVariables.PFLclx1ItemHandle, GlobalVariables.PFL_CLXItems[1] + 1);

                        for (s = 0; s <= GlobalVariables.PFL_CLXpathArray1.GetUpperBound(0); s++)
                        {
                            iFile = getTotalPathBySoundPath(GlobalVariables.PFL_CLXflagArray1[s].ToString(), GlobalVariables.PFL_CLXpathArray1[s].ToString());
                            if (GlobalVariables.lastDeviceNR != 2) setPFLTracksDevice();
                            GlobalVariables.PFLclx1ItemHandle[s] = BASS_StreamCreateFile(false, iFile, 0, 0, BASS_STREAM_AUTOFREE);
                            BASS_ChannelPreBuf(GlobalVariables.PFLclx1ItemHandle[s], GlobalVariables.defSoundBufferTracks);
                        }
                    }
                }

                System.Windows.Forms.Application.DoEvents();

                if (GlobalVariables.pfl_isCLX[2] == 0)
                {
                    if (GlobalVariables.PFL_Handle[2] != 0)
                    {
                        BASS_StreamFree(GlobalVariables.PFL_Handle[2]);
                        GlobalVariables.PFL_Handle[2] = 0;
                    }
                    if (GlobalVariables.lastDeviceNR != 2) setPFLTracksDevice();
                    GlobalVariables.PFL_Handle[2] = BASS_StreamCreateFile(false, GlobalVariables.pfl_playFile[2], 0, 0, BASS_STREAM_AUTOFREE);
                    BASS_ChannelPreBuf(GlobalVariables.PFL_Handle[2], GlobalVariables.defSoundBufferTracks);

                    if (GlobalVariables.PFL_dropIn_Items[2] > 0)
                    {
                        if (GlobalVariables.PFL_DropInHandle2 != null)
                        {
                            for (i = 0; i <= GlobalVariables.PFL_DropInHandle2.GetUpperBound(0); i++)
                            {
                                if (GlobalVariables.PFL_DropInHandle2[i] != 0)
                                {
                                    BASS_StreamFree(GlobalVariables.PFL_DropInHandle2[i]);
                                    GlobalVariables.PFL_DropInHandle2[i] = 0;
                                }
                            }
                        }

                        Array.Resize(ref GlobalVariables.PFL_DropInHandle2, GlobalVariables.PFL_dropIn_Items[2] + 1);
                    }
                }
                else
                {
                    if (GlobalVariables.PFL_CLX_BegLength[2] > 0)
                    {
                        if (GlobalVariables.PFL_ClxBegHandle[2] != 0)
                        {
                            BASS_StreamFree(GlobalVariables.PFL_ClxBegHandle[2]);
                            GlobalVariables.PFL_ClxBegHandle[2] = 0;
                        }
