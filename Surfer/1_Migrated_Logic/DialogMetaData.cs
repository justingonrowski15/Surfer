
using System;
using System.IO;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public class DialogMetaData
    {
        // Public mezők
        public bool IsWindowLoaded { get; set; }
        public bool AutoPlay { get; set; }
        public bool IsPlaying { get; set; }
        public bool IsAuto { get; set; }
        public string PlayFile { get; set; }

        // browse in dialog (tag thing)
        public string BrowsePerformer { get; set; }
        public string BrowseTitle { get; set; }
        public string BrowseAlbum { get; set; }
        public string BrowseYear { get; set; }
        public string BrowseGenre { get; set; }

        // Privát mezők
        private int SPflHandle;
        private string defFormatFile_Title;
        private string defFormatFile_Version;
        private string defFormatFile_ExtID;
        private int defUseFormatingTitle;
        private int defDivideCollab;
        private int defSndCrdPFL;

        public void ChkFormatFileName_Click(bool isChecked)
        {
            try
            {
                SoundInfoDialog(PlayFile);

                if (isChecked)
                {
                    defUseFormatingTitle = 1;
                }
                else
                {
                    defUseFormatingTitle = 0;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"chkFormatFileName_Click: {ex.Message}");
            }
        }

        public void ChkDivideCollab_Click(bool isChecked)
        {
            try
            {
                SoundInfoDialog(PlayFile);

                if (isChecked)
                {
                    defDivideCollab = 1;
                }
                else
                {
                    defDivideCollab = 0;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"chkDivideCollab_Click: {ex.Message}");
            }
        }

        public void CmdPlay_Click()
        {
            if (!IsPlaying)
            {
                SoundPlay(PlayFile);
            }
            else
            {
                if (BASS_ChannelIsActive(SPflHandle))
                {
                    BASS_ChannelStop(SPflHandle);
                }
                IsPlaying = false;
            }
        }

        public void CmdAuto_Click()
        {
            IsAuto = !IsAuto;
        }

        public void SoundInfoDialog(string playFile)
        {
            try
            {
                int infoHandle = 0;

                BASS_ChannelStop(infoHandle);
                BASS_SetDevice(defSndCrdPFL);
                infoHandle = BASS_StreamCreateFile(false, playFile, 0, 0, BASS_STREAM_AUTOFREE);

                var tags = GetTags(infoHandle);
                
                string soundPerformer = tags.StrArtist.Replace("&", "&&");
                string soundTitle = tags.StrTitle.Replace("&", "&&");
                string soundAlbum = tags.StrAlbum.Replace("&", "&&");
                string soundYear = CheckNumeric(tags.StrYear);
                string soundGenre = tags.StrGenre.Replace("&", "&&");

                BrowsePerformer = soundPerformer;
                BrowseTitle = soundTitle;
                BrowseAlbum = soundAlbum;
                BrowseYear = soundYear;
                BrowseGenre = soundGenre;

                string soundInfo = GetType(infoHandle) + " " + GetBitrate(infoHandle);
                string soundFrequency = GetFrequency(infoHandle) + "Hz " + GetBits(infoHandle) + " bit " + GetMode(infoHandle);
                string soundTime = GetShortMSTime(GetDuration(infoHandle));
                string soundFileLength = (BASS_ChannelGetLength(infoHandle, BASS_POS_BYTE) / 1000).ToString() + " K";

                if (defUseFormatingTitle == 1)
                {
                    FormatTitleFromFileName(Path.GetFileName(playFile));
                    
                    if (defDivideCollab == 1)
                    {
                        DividePerformer(soundPerformer);
                    }
                }

                BASS_ChannelStop(infoHandle);
                BASS_StreamFree(infoHandle);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Dialog SoundInfoDialog: {ex.Message} {playFile}");
            }
        }

        public void SoundPlay(string playFile)
        {
            try
            {
                BASS_ChannelStop(SPflHandle);
                BASS_SetDevice(defSndCrdPFL);
                SPflHandle = BASS_StreamCreateFile(false, playFile, 0, 0, BASS_STREAM_AUTOFREE);

                if (BASS_ChannelPlay(SPflHandle, false) != 0)
                {
                    IsPlaying = true;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Dialog SoundPlay: {ex.Message} {playFile}");
            }
        }

        public void ClearSoundInfos()
        {
            try
            {
                BrowseTitle = string.Empty;
                BrowsePerformer = string.Empty;
                BrowseAlbum = string.Empty;
                BrowseYear = string.Empty;
                BrowseGenre = string.Empty;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Dialog clearSoundInfos: {ex.Message} {PlayFile}");
            }
        }

        public void FormLoad()
        {
            try
            {
                defFormatFile_Title = "-";
                defFormatFile_Version = "(";
                defFormatFile_ExtID = "_";

                IsWindowLoaded = true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Dialog load: {ex.Message}");
            }
        }

        public void FormUnload()
        {
            try
            {
                IsWindowLoaded = false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Dialog unload: {ex.Message}");
            }
        }

        public void TxtDivideTitle_Change(string text)
        {
            defFormatFile_Title = text;
        }

        public void TxtDivideVersion_Change(string text)
        {
            defFormatFile_Version = text;
        }

        public void TxtDivideExtID_Change(string text)
        {
            defFormatFile_ExtID = text;
        }

        // Segéd metódusok - stubek, implementálandók
        private void ErrorLogWrite(string level, string message)
        {
            // TODO: Implementálandó
        }

        private void BASS_ChannelStop(int handle) { }
        private void BASS_SetDevice(int device) { }
        private int BASS_StreamCreateFile(bool mem, string file, long offset, long length, int flags) { return 0; }
        private bool BASS_ChannelIsActive(int handle) { return false; }
        private int BASS_ChannelPlay(int handle, bool restart) { return 0; }
        private void BASS_StreamFree(int handle) { }
        private long BASS_ChannelGetLength(int handle, int mode) { return 0; }
        
        private AudioTags GetTags(int handle) { return new AudioTags(); }
        private string GetType(int handle) { return string.Empty; }
        private string GetBitrate(int handle) { return string.Empty; }
        private string GetFrequency(int handle) { return string.Empty; }
        private string GetBits(int handle) { return string.Empty; }
        private string GetMode(int handle) { return string.Empty; }
        private string GetShortMSTime(long duration) { return string.Empty; }
        private long GetDuration(int handle) { return 0; }
        private string CheckNumeric(string value) { return value; }
        private void FormatTitleFromFileName(string fileName) { }
        private void DividePerformer(string performer) { }

        // Konstansok
        private const int BASS_STREAM_AUTOFREE = 0x40000;
        private const int BASS_POS_BYTE = 0;

        private class AudioTags
        {
            public string StrArtist { get; set; } = string.Empty;
            public string StrTitle { get; set; } = string.Empty;
            public string StrAlbum { get; set; } = string.Empty;
            public string StrYear { get; set; } = string.Empty;
            public string StrGenre { get; set; } = string.Empty;
        }
    }
}

