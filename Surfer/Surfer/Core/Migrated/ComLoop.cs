```csharp
using System;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class modComLoop
    {
        public static float incDecrValue;
        public static float LOOP_INIT_WIDTH;
        public static int LOOP_WIDTH_;
        public static int LOOP_HEIGHT_;

        public static int bpp;
        public static int loop_cur_pos;
        public static int[] loop_ = new int[10];

        public static int lsync;

        private static int[] LP_wavebuf_L;
        public static int setLoopHandle;
        public static int setLoopDrawHandle;

        public static short LP_selectedTrack;
        public static short LP_selectedRow;

        public static int LOOP_songID;
        public static int LOOP_Total;
        public static int LOOP_StartCue;
        public static int LOOP_Intro;
        public static int LOOP_LoopStart;
        public static int LOOP_LoopEnd;
        public static int LOOP_SelStart;
        public static int LOOP_SelEnd;
        public static int LOOP_Outro;
        public static int LOOP_FadeOutCue;
        public static int LOOP_FadeOut;
        public static int LOOP_TrackEnd;
        public static int LOOP_Length;
        public static int LOOP_Volume;
        public static short LOOP_IntVolume;

        public static string LOOP_File;
        public static string LOOP_Title;

        public static short LOOP_xStartCue;
        public static int LOOP_xTrackEnd;

        private static double LP_wDivider;

        public static string loopFile;
        public static string loopIsFrom;
        public static string loopclick;
        public static short loop_track_down_X;
        public static int loop_clickpos;
        public static int loop_clickposDiff;
        public static bool loop_range_right;
        public static bool loop_range_left;

        public static void LoopSyncProc(int handle, int channel, int data, int user)
        {
            try
            {
                if (loopclick == "loopendset" || loopclick == "introset" || loopclick == "loopend") return;
                if (Bass.BASS_ChannelSetPosition(channel, loop_[2]) == false)
                {
                    Bass.BASS_ChannelSetPosition(channel, 0);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("EDITOR-ERR", "LoopSyncProc: " + ex.Message);
            }
        }

        public static void setChannelActivePaused()
        {
            try
            {
                if (Bass.BASS_ChannelIsActive(setLoopHandle) != BASSActive.BASS_ACTIVE_STOPPED)
                {
                    Bass.BASS_ChannelStop(setLoopHandle);
                }

                setPFLLoopDevice("Loop active paused");
                setLoopHandle = Bass.BASS_StreamCreateFile(LOOP_File, 0, 0, BASSFlag.BASS_DEFAULT);
                if (setLoopHandle == 0)
                {
                    ErrorLogWrite("CATCH-ERR", "can't create loop stream: " + LOOP_File);
                    return;
                }

                Bass.BASS_ChannelPlay(setLoopHandle, false);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("EDITOR-ERR", "setChannelActivePaused: " + ex.Message);
            }
        }

        public static void setloopPlay(int loop_cur_pos)
        {
            try
            {
                if (setLoopHandle == 0)
                {
                    if (Bass.BASS_ChannelIsActive(setLoopHandle) != BASSActive.BASS_ACTIVE_STOPPED)
                    {
                        Bass.BASS_ChannelStop(setLoopHandle);
                    }
                    setPFLLoopDevice("Loop set play");
                    setLoopHandle = Bass.BASS_StreamCreateFile(LOOP_File, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                }

                if (setLoopHandle == 0)
                {
                    ErrorLogWrite("CATCH-ERR", "can't create loop stream: " + LOOP_File);
                    return;
                }

                if (loop_[3] > 0) SetLoopEnd(loop_[3]);

                if (Bass.BASS_ChannelSetPosition(setLoopHandle, loop_cur_pos) == false)
                {
                    Bass.BASS_ChannelSetPosition(setLoopHandle, 0);
                }
                Bass.BASS_ChannelSetAttribute(setLoopHandle, BASSAttribute.BASS_ATTRIB_VOL, LOOP_Volume);
                Bass.BASS_ChannelPlay(setLoopHandle, false);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("EDITOR-ERR", "setloopPlay: " + ex.Message);
            }
        }

        public static void setLoopStop()
        {
            try
            {
                if (Bass.BASS_ChannelIsActive(setLoopHandle) != BASSActive.BASS_ACTIVE_STOPPED)
                {
                    Bass.BASS_ChannelPause(setLoopHandle);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("EDITOR-ERR", "setLoopStop: " + ex.Message);
            }
        }

        public static void SetStartCue(int pos)
        {
            loop_[0] = pos;
        }

        public static void SetIntro(int pos)
        {
            loop_[1] = pos;
        }

        public static void SetLoopStart(int pos)
        {
            loop_[2] = pos;
        }

        public static void SetLoopEnd(int pos)
        {
            try
            {
                loop_[3] = pos;
                Bass.BASS_ChannelRemoveSync(setLoopHandle, lsync);
                lsync = Bass.BASS_ChannelSetSync(setLoopHandle, BASSSync.BASS_SYNC_POS | BASSSync.BASS_SYNC_MIXTIME, loop_[3], LoopSyncProc, IntPtr.Zero);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("EDITOR-ERR", "SetLoopEnd: " + ex.Message);
            }
        }

        public static void SetSelStart(int pos)
        {
            loop_[4] = pos;
        }

        public static void SetSelEnd(int pos)
        {
            loop_[5] = pos;
        }

        public static void SetNextStart(int pos)
        {
            loop_[6] = pos;
        }

        public static void SetFadeOut(int pos)
        {
            loop_[7] = pos;
        }

        public static void setTrackEnd(int pos)
        {
            loop_[8] = pos;
        }

        public static bool initLoopWaveform(Form frmHolder)
        {
            try
            {
                var pctLoop = GetControl<PictureBox>(frmHolder, "pctLoop");
                
                pctLoop.Refresh();
                pctLoop.Left = 0;
                LOOP_WIDTH_ = pctLoop.Width;
                LOOP_HEIGHT_ = pctLoop.Height;
                LOOP_INIT_WIDTH = pctLoop.Width;

                incDecrValue = 1.2f;

                if (setLoopDrawHandle != 0) Bass.BASS_StreamFree(setLoopDrawHandle);

                setPFLLoopDevice("Init Loop WaveForm");
                setLoopDrawHandle = Bass.BASS_StreamCreateFile(LOOP_File, 0, 0, BASSFlag.BASS_STREAM_DECODE);

                if (setLoopDrawHandle == 0)
                {
                    return false;
                }

                LOOP_Total = GetMSDuration(setLoopDrawHandle);
                bpp = (int)(Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_Total / 1000.0) / LOOP_WIDTH_);

                if (whichCue == "song")
                {
                    if (LOOP_Length > 0)
                    {
                        LOOP_TrackEnd = LOOP_Length - ssEndCue;
                    }
                    else
                    {
                        LOOP_TrackEnd = LOOP_Total;
                    }

                    LOOP_Outro = LOOP_TrackEnd - ssNextCue;
                    LOOP_FadeOutCue = LOOP_TrackEnd - ssFadeCue;
                    LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue;
                }
                else if (whichCue == "signal")
                {
                    if (LOOP_Length > 0)
                    {
                        LOOP_TrackEnd = LOOP_Length;
                    }
                    else
                    {
                        LOOP_TrackEnd = LOOP_Total;
                    }

                    LOOP_Outro = LOOP_TrackEnd - ssignalNextCue;
                    LOOP_FadeOutCue = LOOP_TrackEnd - ssignalFadeCue;
                    LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue;
                }

                loop_[0] = (int)Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_StartCue / 1000.0);
                loop_[1] = (int)Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_Intro / 1000.0);
                loop_[2] = (int)Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_LoopStart / 1000.0);
                loop_[3] = (int)Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_LoopEnd / 1000.0);
                loop_[4] = (int)Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_SelStart / 1000.0);
                loop_[5] = (int)Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_SelEnd / 1000.0);
                loop_[6] = (int)Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_Outro / 1000.0);
                loop_[7] = (int)Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_FadeOutCue / 1000.0);
                loop_[8] = (int)Bass.BASS_ChannelSeconds2Bytes(setLoopDrawHandle, LOOP_TrackEnd / 1000.0);

                SetLoopVisibility(frmHolder);
                SetLoopPositions(frmHolder);
                SetLoopLabels(frmHolder);

                if (LOOP_IntVolume > 4) LOOP_IntVolume = 4;

                var pdpTrackVolume = GetControl<Control>(frmHolder, "pdpTrackVolume", 9);
                SetControlValue(pdpTrackVolume, checkNumeric(LOOP_IntVolume));

                var asxTrackvolume = GetControl<Control>(frmHolder, "asxTrackvolume", 9);
                asxTrackvolume.Text = LOOP_IntVolume + " dB";

                return true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("COM-ERR", "initLoopWaveform: " + ex.Message);
                return false;
            }
        }

        public static void ScanLoopPeaks(int setLoopDrawHandle, Form frmHolder)
        {
            try
            {
                int cpos = 0, peak = 0;
                int Level = 0, pos = 0;

                var pgbLoadingLoop = GetControl<ProgressBar>(frmHolder, "pgbLoadingLoop");
                pgbLoadingLoop.Value = 0;
                pgbLoadingLoop.Maximum = LOOP_WIDTH_;
                pgbLoadingLoop.Minimum = 0;
                pgbLoadingLoop.Visible = true;

                while (pos > -1)
                {
                    Level = Bass.BASS_ChannelGetLevel(setLoopDrawHandle);
                    pos = (int)(Bass.BASS_ChannelGetPosition(setLoopDrawHandle) / bpp);

                    Array.Resize(ref LP_wavebuf_L, pos + 1);

                    if (peak < Utils.LowWord32(Level)) peak = Utils.LowWord32(Level);

                    if (Bass.BASS_ChannelIsActive(setLoopDrawHandle) == BASSActive.BASS_ACTIVE_STOPPED)
                    {
                        pos = -1;
                    }
                    else
                    {
                        pos = (int)(Bass.BASS_ChannelGetPosition(setLoopDrawHandle) / bpp);
                    }

                    if (pos > cpos)
                    {
                        LP_wavebuf_L[pos] = peak;

                        if (pos >= LOOP_WIDTH_) break;
                        pgbLoadingLoop.Value = pos;
                        cpos = pos;
                        peak = 0;
                    }

                    Application.DoEvents();
                }

                pgbLoadingLoop.Visible = false;
                Bass.BASS_StreamFree(setLoopDrawHandle);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("EDITOR-ERR", "ScanLoopPeaks: " + ex.Message);
                Bass.BASS_StreamFree(setLoopDrawHandle);
            }
        }

        public static void LoopDraw(Form frmHolder)
        {
            try
            {
                int lLine;
                int xStart;
                int xFadeIn;
                int xTrackEnd;
                double xStartCoeff;

                int L_HEIGHT, R_HEIGHT;

                var pctLoop = GetControl<PictureBox>(frmHolder, "pctLoop");
                pctLoop.Visible = false;

                L_HEIGHT = (int)((pctLoop.Height - 1) * 0.5);
                R_HEIGHT = (int)((pctLoop.Height + 1) * 0.5);

                pctLoop.Refresh();

                LP_wDivider = pctLoop.Width / (double)(LOOP_WIDTH_ * (pctLoop.Width / pctLoop.ClientSize.Width));
                xStart = LOOP_xStartCue;
                xFadeIn = 0;
                xTrackEnd = LOOP_xTrackEnd;
                xStartCoeff = 1;

                if (LP_wavebuf_L == null) return;

                using (Graphics g = pctLoop.CreateGraphics())
                {
                    Pen pen = new Pen(Color.FromArgb(0x80, 0xFF, 0x80));

                    for (lLine = 0; lLine < LP_wavebuf_L.Length; lLine++)
                    {
                        float x = (float)(lLine * LP_wDivider * xStartCoeff);
                        float y1 = L_HEIGHT - ((LP_wavebuf_L[lLine] * L_HEIGHT) / 36000f);
                        float y2 = R_HEIGHT + ((LP_wavebuf_L[lLine] * R_HEIGHT) / 36000f);

                        g.DrawLine(pen, x, L_HEIGHT, x, y1);
                        g.DrawLine(pen, x, R_HEIGHT, x, y2);
                    }
                }

                pctLoop.Visible = true;
            }
