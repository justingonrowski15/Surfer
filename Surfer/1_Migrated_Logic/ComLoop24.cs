```csharp
using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComLoop24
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
        
        public static short LP_selectedTrack;
        public static short LP_selectedRow;
        
        public static int LOOP_songID;
        public static int LOOP_Total;
        
        public static int LOOP_PowerIntroID;
        public static int LOOP_PowerIntroPos;
        public static int LOOP_PowerIntroMSLength;
        public static short LOOP_PowerIntroDuck;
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
                if (loopclick == "loopendset" || loopclick == "introset" || loopclick == "loopend")
                    return;
                    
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
                
                setPFLLoopDevice("Loop active paused");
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
                    
                    setPFLLoopDevice("Loop set play");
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
        
        public static bool initLoopWaveform(object frmHolder)
        {
            try
            {
                dynamic frm = frmHolder;
                
                frm.pctLoop.Cls();
                frm.pctLoop.Left = 0;
                LOOP_WIDTH_ = frm.pctLoop.Width;
                LOOP_HEIGHT_ = frm.pctLoop.Height;
                LOOP_INIT_WIDTH = frm.pctLoop.Width;
                
                incDecrValue = 1.2f;
                
                if (setLoopDrawHandle != 0)
                {
                    Bass.BASS_StreamFree(setLoopDrawHandle);
                }
                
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
                
                frm.asxLoop[2].Visible = false; frm.lblLoop[2].Visible = false;
                frm.asxLoop[3].Visible = false; frm.lblLoop[3].Visible = false;
                frm.asxLoop[4].Visible = false; frm.lblLoop[4].Visible = false;
                frm.asxLoop[5].Visible = false; frm.lblLoop[5].Visible = false;
                
                if (loop_[2] > 0)
                {
                    frm.asxLoop[2].Visible = true; frm.lblLoop[2].Visible = true;
                }
                
                if (loop_[3] > 0)
                {
                    frm.asxLoop[3].Visible = true; frm.lblLoop[3].Visible = true;
                }
                
                if (loop_[4] > 0)
                {
                    frm.asxLoop[4].Visible = true; frm.lblLoop[4].Visible = true;
                }
                
                if (loop_[5] > 0)
                {
                    frm.asxLoop[5].Visible = true; frm.lblLoop[5].Visible = true;
                }
                
                frm.asxLoopPosition[0].Caption = GetShortMSTime(Bass.BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_[0]));
                if (loop_[1] > 0 && loop_[1] > loop_[0])
                    frm.asxLoopPosition[1].Caption = GetShortMSTime(Bass.BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_[1] - loop_[0]));
                if (loop_[2] > 0)
                    frm.asxLoopPosition[2].Caption = GetShortMSTime(Bass.BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_[2] - loop_[0]));
                if (loop_[3] > 0)
                    frm.asxLoopPosition[3].Caption = GetShortMSTime(Bass.BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_[3] - loop_[0]));
                if (loop_[4] > 0)
                    frm.asxLoopPosition[4].Caption = GetShortMSTime(Bass.BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_[4] - loop_[0]));
                if (loop_[5] > 0)
                    frm.asxLoopPosition[5].Caption = GetShortMSTime(Bass.BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_[5] - loop_[0]));
                frm.asxLoopPosition[6].Caption = GetShortMSTime(Bass.BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_[6] - loop_[0]));
                frm.asxLoopPosition[7].Caption = GetShortMSTime(Bass.BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_[7] - loop_[0]));
                frm.asxLoopPosition[8].Caption = GetShortMSTime(Bass.BASS_ChannelBytes2Seconds(setLoopDrawHandle, loop_[8] - loop_[0]));
                
                frm.asxLoop[0].Left = loop_[0] / bpp;
                frm.lblLoop[0].Left = loop_[0] / bpp;
                frm.asxLoop[1].Left = loop_[1] / bpp;
                frm.lblLoop[1].Left = loop_[1] / bpp;
                frm.asxLoop[2].Left = loop_[2] / bpp;
                frm.lblLoop[2].
