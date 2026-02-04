
using System;
using System.IO;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public class DialogLogic
    {
        // Publikus változók
        public bool autoPlay;
        public bool isPlaying;
        public bool isAuto;
        public string playFile;

        // Privát változók
        private int pflHandle;
        private int defUseFormatingTitle;
        private int defDivideCollab;
        private string defFormatFile_Title;
        private string defFormatFile_Version;
        private string defFormatFile_ExtID;
        private int defSndCrdPFL;

        public void FormatFileNameChanged(bool isChecked, string fileName)
        {
            try
            {
                SoundInfoDialog(fileName);

                defUseFormatingTitle = isChecked ? 1 : 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"FormatFileNameChanged: {ex.Message}");
            }
        }

        public void DivideCollabChanged(bool isChecked, string fileName)
        {
            try
            {
                SoundInfoDialog(fileName);
                defDivideCollab = isChecked ? 1 : 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"DivideCollabChanged: {ex.Message}");
            }
        }

        public void PlayButtonClick()
        {
            if (!isPlaying)
            {
                SoundPlay(playFile);
            }
            else
            {
                if (BASS_ChannelIsActive(pflHandle))
                {
                    BASS_ChannelStop(pflHandle);
                }
                isPlaying = false;
            }
        }

        public void AutoButtonClick()
        {
            isAuto = !isAuto;
        }

        public SoundInfoResult SoundInfoDialog(string playFile)
        {
            try
            {
                string performer = string.Empty;
                int infoHandle = 0;

                BASS_ChannelStop(infoHandle);
                BASS_SetDevice(defSndCrdPFL);
                infoHandle = BASS_StreamCreateFile(false, playFile, 0, 0, BASS_STREAM_AUTOFREE);

                var tags = GetTags(infoHandle);
                var result = new SoundInfoResult
                {
                    Artist = tags.strArtist,
                    Title = tags.strTitle,
                    Album = tags.strAlbum,
                    Year = checkNumeric(tags.strYear),
                    Genre = tags.strGenre,
                    Info = GetType(infoHandle) + " " + GetBitrate(infoHandle),
                    Frequency = GetFrequency(infoHandle) + "Hz " + GetBits(infoHandle) + " bit " + GetMode(infoHandle),
                    Time = "Hossz: " + GetShortMSTime(GetDuration(infoHandle)),
                    FileLength = BASS_ChannelGetLength(infoHandle, BASS_POS_BYTE) / 1000 + " K"
                };

                if (defUseFormatingTitle == 1)
                {
                    FormatTitleFromFileName(ExtractF(playFile), result);
                    performer = result.PerformerTag;
                    
                    if (defDivideCollab == 1)
                    {
                        DividePerformer(performer, result);
                    }
                    else
                    {
                        result.Performer2 = string.Empty;
                        result.Performer3 = string.Empty;
                        result.Collab1 = string.Empty;
                        result.Collab2 = string.Empty;
                    }
                }
                else
                {
                    result.Title = ExtractF(playFile);
                    result.Artist = string.Empty;
                    result.Performer2 = string.Empty;
                    result.Performer3 = string.Empty;
                    result.Collab1 = string.Empty;
                    result.Collab2 = string.Empty;
                }

                BASS_ChannelStop(infoHandle);
                BASS_StreamFree(infoHandle);

                return result;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Dialog SoundInfoDialog: {ex.Message} {playFile}");
                return null;
            }
        }

        public void SoundPlay(string playFile)
        {
            try
            {
                BASS_ChannelStop(pflHandle);
                BASS_SetDevice(defSndCrdPFL);
                pflHandle = BASS_StreamCreateFile(false, playFile, 0, 0, BASS_STREAM_AUTOFREE);

                if (BASS_ChannelPlay(pflHandle, false) != 0)
                {
                    isPlaying = true;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Dialog SoundPlay: {ex.Message} {playFile}");
            }
        }

        public void ClearSoundInfos()
        {
            // Üres metódus - UI tisztítás logika nélkül
        }

        public void Initialize(string appPath)
        {
            try
            {
                Directory.SetCurrentDirectory(appPath);
                
                defFormatFile_Title = GetDefaultFormatTitle();
                defFormatFile_Version = GetDefaultFormatVersion();
                defFormatFile_ExtID = GetDefaultFormatExtID();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Dialog Initialize: {ex.Message}");
            }
        }

        public void UpdateDivideTitle(string value)
        {
            defFormatFile_Title = value;
        }

        public void UpdateDivideVersion(string value)
        {
            defFormatFile_Version = value;
        }

        public void UpdateDivideExtID(string value)
        {
            defFormatFile_ExtID = value;
        }

        // Helper metódusok
        private void ErrorLogWrite(string level, string message)
        {
            // Log implementáció
        }

        private string ExtractF(string filePath)
        {
            return Path.GetFileNameWithoutExtension(filePath);
        }

        private string checkNumeric(string value)
        {
            if (int.TryParse(value, out _))
                return value;
            return string.Empty;
        }

        private void FormatTitleFromFileName(string fileName, SoundInfoResult result)
        {
            // Fájlnév formázás logika
        }

        private void DividePerformer(string performer, SoundInfoResult result)
        {
            // Előadó szétválasztás logika
        }

        private string GetDefaultFormatTitle() => "-";
        private string GetDefaultFormatVersion() => "(";
        private string GetDefaultFormatExtID() => "_";

        // BASS audio library stubs
        private void BASS_ChannelStop(int handle) { }
        private void BASS_SetDevice(int device) { }
        private int BASS_StreamCreateFile(bool mem, string file, long offset, long length, int flags) => 0;
        private bool BASS_ChannelIsActive(int handle) => false;
        private int BASS_ChannelPlay(int handle, bool restart) => 0;
        private void BASS_StreamFree(int handle) { }
        private long BASS_ChannelGetLength(int handle, int mode) => 0;
        
        private const int BASS_STREAM_AUTOFREE = 0x40000;
        private const int BASS_POS_BYTE = 0;

        private TagInfo GetTags(int handle) => new TagInfo();
        private string GetType(int handle) => "MP3";
        private string GetBitrate(int handle) => "128 kbps";
        private string GetFrequency(int handle) => "44100";
        private string GetBits(int handle) => "16";
        private string GetMode(int handle) => "stereo";
        private long GetDuration(int handle) => 0;
        private string GetShortMSTime(long duration) => "00:00";
    }

    public class SoundInfoResult
    {
        public string Artist { get; set; }
        public string Title { get; set; }
        public string Album { get; set; }
        public string Year { get; set; }
        public string Genre { get; set; }
        public string Info { get; set; }
        public string Frequency { get; set; }
        public string Time { get; set; }
        public string FileLength { get; set; }
        public string PerformerTag { get; set; }
        public string Performer2 { get; set; }
        public string Performer3 { get; set; }
        public string Collab1 { get; set; }
        public string Collab2 { get; set; }
    }

    public class TagInfo
    {
        public string strArtist { get; set; }
        public string strTitle { get; set; }
        public string strAlbum { get; set; }
        public string strYear { get; set; }
        public string strGenre { get; set; }
    }
}

