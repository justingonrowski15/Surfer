
using System;
using System.IO;
using System.Text.RegularExpressions;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Features
    {
        public static string makeSimpleFile(string inFileName)
        {
            try
            {
                string outFileName = clearHunText(inFileName);
                outFileName = outFileName.Replace(":", "");
                outFileName = outFileName.Replace("'", "");
                outFileName = outFileName.Replace("/", "");
                outFileName = outFileName.Replace("--", "-");
                outFileName = outFileName.Replace(".", "");
                outFileName = outFileName.Replace(",", "");
                outFileName = outFileName.Replace("+", " ");
                outFileName = outFileName.Replace(";", "");
                outFileName = outFileName.Replace("!", "");
                outFileName = outFileName.Replace("?", "");
                outFileName = outFileName.Replace("&", "_");

                return outFileName.Trim();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"makeSimpleFile {ex.GetHashCode()}  {ex.Message}");
                return string.Empty;
            }
        }

        public static void exportThisSound(string sourceFile, string selTitle)
        {
            try
            {
                string saveFile;
                string thisExtension;

                thisExtension = GetSoundExtension(sourceFile);

                saveFile = makeSimpleFile(selTitle.Trim());

                if (saveFile.Length == 0)
                {
                    saveFile = "export-" + DateTime.Now.ToString("yyMMdd_HHmmss");
                }

                string dialogTitle = sysCaptions_common_dialog[11];
                string initialDir = defSoundExportPath;
                string fileName = saveFile;

                saveFile = ShowSaveFileDialog(dialogTitle, initialDir, fileName);

                if (string.IsNullOrEmpty(saveFile))
                {
                    return;
                }

                defSoundExportPath = ExtractPath(saveFile) + "\\";

                sWriteINI2("Export", "Path", defSoundExportPath, INIFileNameThisApp);

                ShowProgressBar(true);
                CopyFast(sourceFile, saveFile + "." + thisExtension);
                ShowProgressBar(false);
            }
            catch (Exception ex)
            {
                if (ex.HResult == -2147467260)
                {
                    // Dialog Cancelled (32755)
                    return;
                }
                ErrorLogWrite("ERR", $"exportThisSound: {ex.HResult}  {ex.Message}");
            }
        }

        public static void setPerformerPic(string performerPic, string toolTip)
        {
            try
            {
                if (!sFileExist(performerPic))
                {
                    if (metaDataFlagIs == "D")
                    {
                        ShowMessage($"Az előadói kép nem található: {toolTip}");
                    }
                    else
                    {
                        ShowMessage($"A voice kép nem található: {toolTip}");
                    }
                    return;
                }

                LoadPictureToControl(0, performerPic, toolTip);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setPerformerPic: {ex.HResult} {ex.Message}");
            }
        }

        public static void setSongPic(string songPic, string toolTip)
        {
            try
            {
                if (!sFileExist(songPic))
                {
                    ShowMessage($"Az dal képe nem található: {toolTip}");
                    return;
                }

                LoadPictureToControl(1, songPic, toolTip);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setSongPic: {ex.HResult} {ex.Message}");
            }
        }

        public static void setThisSongWebPicture(long songID, long performerID)
        {
            try
            {
                string songImageFile = defSongPicturePath + get42SoundPath("S", songID) + ".jpg";
                string performerImageFile = defArtistPicturePath + get42SoundPath("P", performerID) + ".jpg";

                if (sFileExist(songImageFile))
                {
                    SetPictureLabelVisibility(1, false);
                    setSongPic(songImageFile, $"S{songID:0000000}.jpg");
                }
                else
                {
                    SetPictureLabelVisibility(1, true);
                    ClearPictureControl(1);
                }

                if (sFileExist(performerImageFile))
                {
                    SetPictureLabelVisibility(0, false);
                    setPerformerPic(performerImageFile, $"P{performerID:0000000}.jpg");
                }
                else
                {
                    SetPictureLabelVisibility(0, true);
                    ClearPictureControl(0);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setThisSongWebPicture: {ex.HResult}");
            }
        }

        public static void setThisVoiceWebPicture(long voiceID)
        {
            try
            {
                string voiceImageFile = defVoicePicturePath + get42SoundPath("V", voiceID) + ".jpg";

                if (sFileExist(voiceImageFile))
                {
                    SetPictureLabelVisibility(0, false);
                    setSongPic(voiceImageFile, $"V{voiceID:0000000}.jpg");
                }
                else
                {
                    SetPictureLabelVisibility(0, true);
                    ClearPictureControl(0);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setThisVoiceWebPicture: {ex.HResult}");
            }
        }

        private static string clearHunText(string text)
        {
            return text;
        }

        private static string GetSoundExtension(string filePath)
        {
            return Path.GetExtension(filePath).TrimStart('.');
        }

        private static string ExtractPath(string fullPath)
        {
            return Path.GetDirectoryName(fullPath) ?? string.Empty;
        }

        private static bool sFileExist(string path)
        {
            return File.Exists(path);
        }

        private static void ErrorLogWrite(string level, string message)
        {
        }

        private static void sWriteINI2(string section, string key, string value, string iniFile)
        {
        }

        private static string get42SoundPath(string prefix, long id)
        {
            return $"{prefix}{id:0000000}";
        }

        private static string ShowSaveFileDialog(string title, string initialDir, string fileName)
        {
            return string.Empty;
        }

        private static void ShowProgressBar(bool visible)
        {
        }

        private static void CopyFast(string source, string dest)
        {
            File.Copy(source, dest, true);
        }

        private static void LoadPictureToControl(int index, string path, string toolTip)
        {
        }

        private static void ShowMessage(string message)
        {
        }

        private static void SetPictureLabelVisibility(int index, bool visible)
        {
        }

        private static void ClearPictureControl(int index)
        {
        }

        private static string defSoundExportPath = string.Empty;
        private static string defSongPicturePath = string.Empty;
        private static string defArtistPicturePath = string.Empty;
        private static string defVoicePicturePath = string.Empty;
        private static string INIFileNameThisApp = string.Empty;
        private static string metaDataFlagIs = string.Empty;
        private static string[] sysCaptions_common_dialog = new string[12];
    }
}

