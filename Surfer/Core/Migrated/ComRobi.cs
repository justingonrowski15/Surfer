```csharp
using System;
using System.IO;
using System.Text.RegularExpressions;

namespace Surfer.Core.LegacyLogic
{
    public static class modComRobi
    {
        // RPP = Return Proper Path
        public static string RPP(string fp)
        {
            try
            {
                return fp.Substring(fp.Length - 1, 1) != "\\" ? fp + "\\" : fp;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"RPP: {ex.Message}");
                return string.Empty;
            }
        }

        // get file name from file path
        public static string GetFileName(string fp)
        {
            try
            {
                int lastSlash = fp.LastIndexOf("\\");
                return fp.Substring(lastSlash + 1);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"GetFileName: {ex.Message}");
                return string.Empty;
            }
        }

        public static string getHexaPath(long sId)
        {
            try
            {
                string hexNumber = sId.ToString("X");

                switch (hexNumber.Length)
                {
                    case 1:
                        return "00000000\\" + "0000000" + hexNumber;
                    case 2:
                        return "00000000\\" + "000000" + hexNumber;
                    case 3:
                        return "00000" + hexNumber.Substring(0, 1) + "00\\" + "00000" + hexNumber;
                    case 4:
                        return "0000" + hexNumber.Substring(0, 2) + "00\\" + "0000" + hexNumber;
                    case 5:
                        return "000" + hexNumber.Substring(0, 3) + "00\\" + "000" + hexNumber;
                    default:
                        return string.Empty;
                }
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string get42SoundDir(string flag, long playID)
        {
            try
            {
                string ID = playID.ToString().Trim();

                switch (ID.Length)
                {
                    case 1:
                    case 2:
                        return flag + "0000000";
                    case 3:
                        return flag + "0000" + ID.Substring(0, 1) + "00";
                    case 4:
                        return flag + "000" + ID.Substring(0, 2) + "00";
                    case 5:
                        return flag + "00" + ID.Substring(0, 3) + "00";
                    case 6:
                        return flag + "0" + ID.Substring(0, 4) + "00";
                    case 7:
                        return flag + ID.Substring(0, 5) + "0";
                    default:
                        return string.Empty;
                }
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string get42SoundPath(string flag, long playID)
        {
            try
            {
                string ID = playID.ToString().Trim();

                switch (ID.Length)
                {
                    case 1:
                        return flag + "0000000\\" + flag + "000000" + ID;
                    case 2:
                        return flag + "0000000\\" + flag + "00000" + ID;
                    case 3:
                        return flag + "0000" + ID.Substring(0, 1) + "00\\" + flag + "0000" + ID;
                    case 4:
                        return flag + "000" + ID.Substring(0, 2) + "00\\" + flag + "000" + ID;
                    case 5:
                        return flag + "00" + ID.Substring(0, 3) + "00\\" + flag + "00" + ID;
                    case 6:
                        return flag + "0" + ID.Substring(0, 4) + "00\\" + flag + "0" + ID;
                    case 7:
                        return flag + ID.Substring(0, 5) + "0\\" + flag + ID;
                    default:
                        return string.Empty;
                }
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string get42NewsThumbnailPath(string flag, long playID)
        {
            try
            {
                string ID = playID.ToString().Trim();

                switch (ID.Length)
                {
                    case 1:
                        return "N0000000\\" + "000000" + ID + flag;
                    case 2:
                        return "N0000000\\" + "00000" + ID + flag;
                    case 3:
                        return "N0000" + ID.Substring(0, 1) + "00\\" + "0000" + ID + flag;
                    case 4:
                        return "N000" + ID.Substring(0, 2) + "00\\" + "000" + ID + flag;
                    case 5:
                        return "N00" + ID.Substring(0, 3) + "00\\" + "00" + ID + flag;
                    case 6:
                        return "N0" + ID.Substring(0, 4) + "00\\" + "0" + ID + flag;
                    case 7:
                        return "N" + ID.Substring(0, 5) + "0\\" + ID + flag;
                    default:
                        return string.Empty;
                }
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string getTotalPathBySoundPath(string flgItem, string sndPath)
        {
            try
            {
                switch (flgItem)
                {
                    case "D":
                        return GlobalConfig.defSongPath + sndPath.Trim() + "." + GlobalConfig.defSongExt;
                    case "S":
                        return GlobalConfig.defSignalPath + sndPath.Trim() + "." + GlobalConfig.defSignalExt;
                    case "R":
                        return GlobalConfig.defCommercialPath + sndPath.Trim() + "." + GlobalConfig.defCommercialExt;
                    case "V":
                        return GlobalConfig.defVoicePath + sndPath.Trim() + "." + GlobalConfig.defVoiceExt;
                    case "M":
                        return GlobalConfig.defMp3Path + sndPath.Trim();
                    case "N":
                        return GlobalConfig.defExtVoicePath + "\\" + sndPath.Trim() + "." + GlobalConfig.defExtVoiceExt;
                    default:
                        return string.Empty;
                }
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string GetTotalPath(string flgItem, long playID)
        {
            try
            {
                string playFile = string.Empty;

                switch (flgItem)
                {
                    case "D":
                        playFile = GlobalConfig.defSongPath + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defSongExt;
                        break;
                    case "R":
                        playFile = GlobalConfig.defCommercialPath + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defCommercialExt;
                        break;
                    case "S":
                        playFile = GlobalConfig.defSignalPath + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defSignalExt;
                        break;
                    case "V":
                        playFile = GlobalConfig.defVoicePath + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defVoiceExt;
                        break;
                    case "T":
                        playFile = GlobalConfig.defTeaserPath + get42SoundPath(flgItem, playID) + ".mp3";
                        break;
                    case "N":
                        playFile = GlobalConfig.defExtVoicePath + "\\" + getHexaPath(playID) + "." + GlobalConfig.defExtVoiceExt;
                        break;
                }

                return playFile;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string getTotalPathBySoundPath_Local(string flgItem, string sndPath)
        {
            try
            {
                string playFile = string.Empty;

                if (GlobalConfig.defEnableLocalPlay == 1)
                {
                    switch (flgItem)
                    {
                        case "D":
                            playFile = GlobalConfig.defLocalPlayPath + "data-songs\\" + sndPath.Trim() + "." + GlobalConfig.defSongExt;
                            break;
                        case "S":
                            playFile = GlobalConfig.defLocalPlayPath + "data-jingles\\" + sndPath.Trim() + "." + GlobalConfig.defSignalExt;
                            break;
                        case "R":
                            playFile = GlobalConfig.defLocalPlayPath + "data-commercials\\" + sndPath.Trim() + "." + GlobalConfig.defCommercialExt;
                            break;
                        case "V":
                            playFile = GlobalConfig.defLocalPlayPath + "data-voice\\" + sndPath.Trim() + "." + GlobalConfig.defVoiceExt;
                            break;
                        case "M":
                            playFile = GlobalConfig.defLocalPlayPath + "data-mp3\\" + sndPath.Trim();
                            break;
                    }

                    if (File.Exists(playFile))
                    {
                        return playFile;
                    }
                }

                switch (flgItem)
                {
                    case "D":
                        playFile = GlobalConfig.defSongPath + sndPath.Trim() + "." + GlobalConfig.defSongExt;
                        break;
                    case "S":
                        playFile = GlobalConfig.defSignalPath + sndPath.Trim() + "." + GlobalConfig.defSignalExt;
                        break;
                    case "R":
                        playFile = GlobalConfig.defCommercialPath + sndPath.Trim() + "." + GlobalConfig.defCommercialExt;
                        break;
                    case "V":
                        playFile = GlobalConfig.defVoicePath + sndPath.Trim() + "." + GlobalConfig.defVoiceExt;
                        break;
                    case "M":
                        playFile = GlobalConfig.defMp3Path + sndPath.Trim();
                        break;
                }

                return playFile;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string GetTotalPath_Local(string flgItem, long playID)
        {
            try
            {
                string playFile = string.Empty;

                if (GlobalConfig.defEnableLocalPlay == 1)
                {
                    switch (flgItem)
                    {
                        case "D":
                            playFile = GlobalConfig.defLocalPlayPath + "data-songs\\" + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defSongExt;
                            break;
                        case "R":
                            playFile = GlobalConfig.defLocalPlayPath + "data-commercials\\" + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defCommercialExt;
                            break;
                        case "S":
                            playFile = GlobalConfig.defLocalPlayPath + "data-jingles\\" + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defSignalExt;
                            break;
                        case "V":
                            playFile = GlobalConfig.defLocalPlayPath + "data-voice\\" + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defVoiceExt;
                            break;
                        case "T":
                            playFile = GlobalConfig.defTeaserPath + get42SoundPath(flgItem, playID) + ".mp3";
                            break;
                    }

                    if (File.Exists(playFile))
                    {
                        return playFile;
                    }
                }

                switch (flgItem)
                {
                    case "D":
                        playFile = GlobalConfig.defSongPath + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defSongExt;
                        break;
                    case "R":
                        playFile = GlobalConfig.defCommercialPath + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defCommercialExt;
                        break;
                    case "S":
                        playFile = GlobalConfig.defSignalPath + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defSignalExt;
                        break;
                    case "V":
                        playFile = GlobalConfig.defVoicePath + get42SoundPath(flgItem, playID) + "." + GlobalConfig.defVoiceExt;
                        break;
                    case "T":
                        playFile = GlobalConfig.defTeaserPath + get42SoundPath(flgItem, playID) + ".mp3";
                        break;
                }

                return playFile;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string GetHexaTotalPath(string flgItem, long playID)
        {
            try
            {
                string playFile = string.Empty;

                switch (flgItem)
                {
                    case "V":
                        playFile = GlobalConfig.defExtVoicePath + "\\" + getHexaPath(playID) + "." + GlobalConfig.defExtVoiceExt;
                        break;
                }

                return playFile;
            }
            catch
            {
                return string.Empty;
            }
        }

        // this is used only in dropIns.... retrieve ID from soundpath (no ID data in dropins, only soundpath) ... for edit in Receditor
        public static long getIDFromSoundPath(string flgItem, string soundPath)
        {
            try
            {
                long soundID = 0;
                string extractedFile = string.Empty;

                switch (flgItem)
                {
                    case "D":
                        break;
                    case "R":
                        break;
                    case "S":
                        extractedFile = Path.GetFileName(soundPath);
                        extractedFile = extractedFile.Replace("." + GlobalConfig.defSignalExt, "");
                        extractedFile = extractedFile.Substring(1);
                        break;
                    case "V":
                        extractedFile = Path.GetFileName(soundPath);
                        extractedFile = extractedFile.Replace("." + GlobalConfig.defVoiceExt, "");
                        extractedFile = extractedFile.Substring(1);
                        soundID = checkLongNumeric(extractedFile);
                        break;
                }

                return soundID;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"getIDFromSoundPath: {ex.Message}");
                return 0;
            }
        }

        // match strings and put them in array
        // MS VBScript Regular Expressions required
        public static string[] FindRegExp(string myPattern, string myString, string replStart, string replTerm)
        {
            try
            {
                Regex objRegExp = new Regex(myPattern, RegexOptions.IgnoreCase);

                if (objRegExp.IsMatch(myString))
                {
                    MatchCollection colMatches = objReg
