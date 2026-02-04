
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public class JinglePaletteDialog
    {
        // Public fields
        public bool autoPlay;
        public bool isPlaying;
        public bool isAuto;
        public string playFile;

        // Private fields for dialog state
        private int dialogSoundhandle;
        private int dialogInfohandle;
        private bool dialogVisible;

        // Label/display properties
        public string SoundTitle { get; set; }
        public string SoundPerformer { get; set; }
        public string SoundAlbum { get; set; }
        public string SoundYear { get; set; }
        public string SoundGenre { get; set; }
        public string SoundInfo { get; set; }
        public string SoundFrequency { get; set; }
        public string SoundTime { get; set; }
        public string SoundFileLength { get; set; }
        public string FileInfo { get; set; }

        // Button state
        private string cmdPlayCaption;
        private int cmdAutoBackColor;

        // System settings
        private int defSndCrdPFL;

        public void CmdPlay_Click()
        {
            if (!isPlaying)
            {
                SoundPlay(playFile);
            }
            else
            {
                cmdPlayCaption = "Lejátszás";
                if (BASS_ChannelIsActive(dialogSoundhandle))
                {
                    BASS_ChannelStop(dialogSoundhandle);
                }
                isPlaying = false;
            }
        }

        private void CmdAuto_Click()
        {
            if (!isAuto)
            {
                cmdAutoBackColor = 0xE0E0E0;
                isAuto = true;
            }
            else
            {
                cmdAutoBackColor = unchecked((int)0x80000000);
                isAuto = false;
            }
        }

        public void SoundInfo(string playFile)
        {
            try
            {
                BASS_ChannelStop(dialogInfohandle);
                BASS_SetDevice(defSndCrdPFL);
                dialogInfohandle = BASS_StreamCreateFile(BASSFALSE, playFile, 0, 0, BASS_STREAM_AUTOFREE);

                SoundInfo = GetType(dialogInfohandle) + " " + GetBitrate(dialogInfohandle);
                SoundFrequency = GetFrequency(dialogInfohandle) + "Hz " + GetBits(dialogInfohandle) + " bit " + GetMode(dialogInfohandle);
                SoundTime = "Hossz: " + GetShortMSTime(GetDuration(dialogInfohandle));
                SoundFileLength = (BASS_ChannelGetLength(dialogInfohandle, BASS_POS_BYTE) / 1000).ToString() + " K";

                BASS_ChannelStop(dialogInfohandle);
                BASS_StreamFree(dialogInfohandle);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Dialog SoundInfo: " + ex.Message + " " + playFile);
                if (dialogSoundhandle != 0)
                {
                    // Resume next equivalent
                    return;
                }
            }
        }

        public void SoundPlay(string playFile)
        {
            try
            {
                BASS_ChannelStop(dialogSoundhandle);
                BASS_SetDevice(defSndCrdPFL);
                dialogSoundhandle = BASS_StreamCreateFile(BASSFALSE, playFile, 0, 0, BASS_STREAM_AUTOFREE);

                if (BASS_ChannelPlay(dialogSoundhandle, BASSFALSE) == 0)
                {
                    // Temporary error handling mode
                }
                else
                {
                    cmdPlayCaption = "Stop";
                    isPlaying = true;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Dialog SoundInfo: " + ex.Message + " " + playFile);
            }
        }

        public void ClearSoundInfos()
        {
            SoundTitle = "";
            SoundPerformer = "";
            SoundAlbum = "";
            SoundYear = "";
            SoundGenre = "";
            SoundInfo = "";
            SoundFrequency = "";
            SoundFileLength = "";
            SoundTime = "";
        }

        public void Form_Load()
        {
            try
            {
                OnTop(this);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Dialog load: " + ex.Message + " " + playFile);
            }
        }

        public void Form_Unload()
        {
            dialogVisible = false;
        }

        // BASS library wrapper methods (placeholder signatures)
        private const int BASSFALSE = 0;
        private const int BASS_STREAM_AUTOFREE = 0x40000;
        private const int BASS_POS_BYTE = 0;

        private bool BASS_ChannelIsActive(int handle) { return false; }
        private void BASS_ChannelStop(int handle) { }
        private void BASS_SetDevice(int device) { }
        private int BASS_StreamCreateFile(int mem, string file, long offset, long length, int flags) { return 0; }
        private int BASS_ChannelPlay(int handle, int restart) { return 0; }
        private long BASS_ChannelGetLength(int handle, int mode) { return 0; }
        private void BASS_StreamFree(int handle) { }

        // Helper methods (placeholder signatures)
        private string GetType(int handle) { return ""; }
        private string GetBitrate(int handle) { return ""; }
        private string GetFrequency(int handle) { return ""; }
        private string GetBits(int handle) { return ""; }
        private string GetMode(int handle) { return ""; }
        private string GetShortMSTime(long duration) { return ""; }
        private long GetDuration(int handle) { return 0; }
        private void OnTop(object form) { }
        private void ErrorLogWrite(string level, string message) { }
    }
}

