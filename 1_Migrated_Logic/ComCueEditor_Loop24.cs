
using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class modComCueEditor_Loop24
    {
        public static string whichCue;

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

        public static int LP_selectedTrack;
        public static int LP_selectedRow;

        public static int LOOP_songID;

        public static int LOOP_Total;

        public static int LOOP_PowerIntroID;
        public static int LOOP_PowerIntroPos;
        public static int LOOP_PowerIntroMSLength;
        public static int LOOP_PowerIntroDuck;
        public static string LOOP_PowerIntroTitle;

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
        public static int LOOP_IntVolume;

        public static string LOOP_File;
        public static string LOOP_Title;

        public static int LOOP_xStartCue;
        public static int LOOP_xTrackEnd;

        private static double LP_wDivider;

        public static string loopFile;

        public static string loopIsFrom;

        public static string loopclick;
        public static int loop_track_down_X;
        public static int loop_clickpos;
        public static int loop_clickposDiff;
        public static bool loop_range_right;
        public static bool loop_range_left;

        public static void LoopSyncProc(int handle, int channel, int data, int user)
        {
            try
            {
                if (loopclick == "loopendset" || loopclick == "introset" || loopclick == "loopend") return;
                
                if (Bass.BASS_ChannelSetPosition(channel, loop_[2], BASSMode.BASS_POS_BYTE) == false)
                {
                    Bass.BASS_ChannelSetPosition(channel, 0, BASSMode.BASS_POS_BYTE);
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

                setPFLLoopDevice();
                setLoopHandle = Bass.BASS_StreamCreateFile(LOOP_File, 0, 0, BASSFlag.BASS_DEFAULT);
                
                if (setLoopHandle == 0)
                {
                    ErrorLogWrite("CATCH - ERR", "can't create loop stream: " + LOOP_File);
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
                    
                    setPFLLoopDevice();
                    setLoopHandle = Bass.BASS_StreamCreateFile(LOOP_File, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                }

                if (setLoopHandle == 0)
                {
                    ErrorLogWrite("CATCH - ERR", "can't create loop stream: " + LOOP_File);
                    return;
                }

                if (loop_[3] > 0)
                {
                    SetLoopEnd(loop_[3]);
                }

                if (Bass.BASS_ChannelSetPosition(setLoopHandle, loop_cur_pos, BASSMode.BASS_POS_BYTE) == false)
                {
                    Bass.BASS_ChannelSetPosition(setLoopHandle, 0, BASSMode.BASS_POS_BYTE);
                }
                
                Bass.BASS_ChannelSetAttribute(setLoopHandle, BASSAttribute.BASS_ATTRIB_VOL, LOOP_Volume / 100.0f);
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
                lsync = Bass.BASS_ChannelSetSync(setLoopHandle, BASSSync.BASS_SYNC_POS | BASSSync.BASS_SYNC_MIXTIME, loop_[3], new SYNCPROC(LoopSyncProc), IntPtr.Zero);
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

        public static void ScanLoopPeaks(int setLoopDrawHandle, object frmHolder)
        {
            try
            {
                int cpos = 0;
                int peak = 0;
                int Level = 0;
                int pos = 0;

                dynamic frm = frmHolder;
                frm.pgbLoadingLoop.Value = 0;
                frm.pgbLoadingLoop.Maximum = LOOP_WIDTH_;
                frm.pgbLoadingLoop.Minimum = 0;
                frm.pgbLoadingLoop.Visible = true;

                while (pos > -1)
                {
                    Level = Bass.BASS_ChannelGetLevel(setLoopDrawHandle);
                    pos = (int)(Bass.BASS_ChannelGetPosition(setLoopDrawHandle, BASSMode.BASS_POS_BYTE) / bpp);

                    Array.Resize(ref LP_wavebuf_L, pos + 1);

                    int loWord = Level & 0xFFFF;
                    if (peak < loWord) peak = loWord;

                    if (Bass.BASS_ChannelIsActive(setLoopDrawHandle) == BASSActive.BASS_ACTIVE_STOPPED)
                    {
                        pos = -1;
                    }
                    else
                    {
                        pos = (int)(Bass.BASS_ChannelGetPosition(setLoopDrawHandle, BASSMode.BASS_POS_BYTE) / bpp);
                    }

                    if (pos > cpos)
                    {
                        LP_wavebuf_L[pos] = peak;

                        if (pos >= LOOP_WIDTH_) break;
                        
                        frm.pgbLoadingLoop.Value = pos;
                        cpos = pos;
                        peak = 0;
                    }

                    System.Windows.Forms.Application.DoEvents();
                }

                frm.pgbLoadingLoop.Visible = false;
                Bass.BASS_StreamFree(setLoopDrawHandle);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("EDITOR-ERR", "ScanLoopPeaks: " + ex.Message);
                Bass.BASS_StreamFree(setLoopDrawHandle);
            }
        }

        public static void LoopDraw(object frmHolder)
        {
            try
            {
                int lLine = 0;
                int xStart = 0;
                int xFadeIn = 0;
                int xTrackEnd = 0;
                double xStartCoeff = 1.0;

                int L_HEIGHT = 0;
                int R_HEIGHT = 0;

                dynamic frm = frmHolder;
                dynamic pct = frm.pctLoop;

                pct.Visible = false;
                pct.AutoRedraw = true;

                L_HEIGHT = (int)((pct.Height - 1) * 0.5);
                R_HEIGHT = (int)((pct.Height + 1) * 0.5);

                pct.Cls();

                LP_wDivider = pct.Width / (LOOP_WIDTH_ * System.Windows.Forms.Screen.PrimaryScreen.Bounds.Width / 96.0);
                xStart = LOOP_xStartCue;
                xFadeIn = 0;
                xTrackEnd = LOOP_xTrackEnd;
                xStartCoeff = 1;

                pct.DrawWidth = 1;
                pct.ForeColor = 0xFF00;

                if (LP_wavebuf_L == null) return;

                for (lLine = 0; lLine < LP_wavebuf_L.Length; lLine++)
                {
                    double xPos = lLine * 15 * LP_wDivider * xStartCoeff;
                    int yTop = (int)(L_HEIGHT - ((LP_wavebuf_L[lLine] * L_HEIGHT) / 36000.0));
                    int yBottom = (int)(R_HEIGHT + ((LP_wavebuf_L[lLine] * R_HEIGHT) / 36000.0));

                    pct.Line(xPos, L_HEIGHT, xPos, yTop);
                    pct.Line(xPos, R_HEIGHT, xPos, yBottom);
                }

                pct.AutoRedraw = false;
                pct.Visible = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("EDITOR-ERR", "LoopDraw: " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string category, string message)
        {
        }

        private static void setPFLLoopDevice()
        {
        }
    }
}

