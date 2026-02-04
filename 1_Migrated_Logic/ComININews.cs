```csharp
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComININews
    {
        public const string INIFileName = "c:\\42Player\\INITIAL\\42News.ini";
        public const string INIFileNameCommon = "c:\\42Player\\INITIAL\\42player.ini";
        public const string INIFileNameExternal = "c:\\42Player\\INITIAL\\42External.ini";
        public const string INIFileNameAds = "c:\\42Player\\INITIAL\\42Ads.ini";
        public const string INIFileNameImages = "c:\\42Player\\INITIAL\\42Image.ini";

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi)]
        private static extern int GetPrivateProfileString(
            string lpApplicationName,
            string lpKeyName,
            string lpDefault,
            System.Text.StringBuilder lpReturnedString,
            int nSize,
            string lpFileName);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi)]
        private static extern int WritePrivateProfileString(
            string lpApplicationName,
            string lpKeyName,
            string lpString,
            string lpFileName);

        public static string sReadINI(string sAppName, string sKeyName, string sFileName)
        {
            System.Text.StringBuilder sReturn = new System.Text.StringBuilder(255);
            GetPrivateProfileString(sAppName, sKeyName, "", sReturn, sReturn.Capacity, sFileName);
            return sReturn.ToString();
        }

        public static void sWriteINI(string sAppName, string sKeyName, string writeText)
        {
            WritePrivateProfileString(sAppName, sKeyName, writeText, INIFileName);
        }

        public static void sWriteINI2(string sAppName, string sKeyName, string writeText, string sFileName)
        {
            WritePrivateProfileString(sAppName, sKeyName, writeText, sFileName);
        }

        public static void readIniStartup()
        {
            try
            {
                GlobalVariables.defApplicationPath = sReadINI("App", "Path", INIFileNameCommon);
                GlobalVariables.defCommonPath = sReadINI("App", "CommonPath", INIFileNameCommon);
                GlobalVariables.defExtAppPath = sReadINI("App", "ExtPath", INIFileNameCommon);
                GlobalVariables.defAccessViaInternet = Utilities.checkNumeric(sReadINI("App", "WAN", INIFileNameCommon));
                GlobalVariables.defAccessRemotehost = sReadINI("App", "RemoteHost", INIFileNameCommon);
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"readIniStartup: {ex.Message}");
            }
        }

        public static void readIniExternal()
        {
            try
            {
                GlobalVariables.defExtAppPath = sReadINI("App", "ExtPath", INIFileNameExternal);
                GlobalVariables.defExtSoundPath = sReadINI("App", "ExtSoundPath", INIFileNameExternal);

                GlobalVariables.defExtVoicePath = sReadINI("ExtVoices", "Path", INIFileNameExternal);
                GlobalVariables.defExtVoiceExt = sReadINI("ExtVoices", "Extension", INIFileNameExternal);
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("PLAYER-ERR", $"readIniExternal: {ex.Message}");
            }
        }

        public static void readINICommon()
        {
            try
            {
                GlobalVariables.defCheckExisting = sReadINI("Options", "CheckExisting", INIFileNameCommon);
                GlobalVariables.defScrollable = sReadINI("Options", "Scroll", INIFileNameCommon);
                GlobalVariables.defShowError = Utilities.checkNumeric(sReadINI("Options", "ShowError", INIFileName));

                GlobalVariables.defVoiceHead = sReadINI("Voices", "Head", INIFileNameCommon);
                GlobalVariables.defVoicePath = sReadINI("Voices", "Path", INIFileNameCommon);
                GlobalVariables.defVoiceExt = sReadINI("Voices", "Extension", INIFileNameCommon);
                GlobalVariables.defCLXInTime = sReadINI("Complex", "CLXInTime", INIFileNameCommon);
                GlobalVariables.defNextCLXInTime = sReadINI("Complex", "nextCLXInTime", INIFileNameCommon);
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"Ads readINICommon: {ex.Message}");
            }
        }

        public static void readINIRecorder()
        {
            try
            {
                GlobalVariables.defEncoderType = sReadINI("VoiceRecorder", "EncoderType", INIFileNameCommon);
                GlobalVariables.defEncoderBitrate = Utilities.checkNumeric(sReadINI("VoiceRecorder", "EncoderBitrate", INIFileNameCommon));
                GlobalVariables.defEncoderSampleRate = Utilities.checkNumeric(sReadINI("VoiceRecorder", "EncoderSampleRate", INIFileNameCommon));
                GlobalVariables.defEncoderMode = sReadINI("VoiceRecorder", "EncoderMode", INIFileNameCommon);
                GlobalVariables.defEncoderExtension = sReadINI("VoiceRecorder", "EncoderExtension", INIFileNameCommon);
                GlobalVariables.defEncoderPath = sReadINI("VoiceRecorder", "Path", INIFileNameCommon);
                GlobalVariables.defEncoderTitle = sReadINI("VoiceRecorder", "EncoderTitle", INIFileNameCommon);

                GlobalVariables.defRecorderResolution = Utilities.checkNumeric(sReadINI("VoiceRecorder", "RecorderResolution", INIFileNameCommon));
                GlobalVariables.defRecorderMode = Utilities.checkNumeric(sReadINI("VoiceRecorder", "RecorderMode", INIFileNameCommon));
                GlobalVariables.defRecorderSampleRate = Utilities.checkNumeric(sReadINI("VoiceRecorder", "RecorderSampleRate", INIFileNameCommon));
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"readINIRecorder: {ex.Message}");
            }
        }

        public static void readINIVU()
        {
            try
            {
                GlobalVariables.defVUplayerSndCrd = Utilities.checkNumeric(sReadINI("VUmeter", "Player", INIFileNameCommon));
                GlobalVariables.defVUSwitchSndCrd = Utilities.checkNumeric(sReadINI("VUmeter", "Switch", INIFileNameCommon));
                GlobalVariables.defVUPflSndCrd = Utilities.checkNumeric(sReadINI("VUmeter", "PFL", INIFileNameCommon));
                GlobalVariables.defVUVoiceSndCrd = Utilities.checkNumeric(sReadINI("VUmeter", "Voice", INIFileNameCommon));
                GlobalVariables.defVURecordSndCrd = Utilities.checkNumeric(sReadINI("VUmeter", "Record", INIFileNameCommon));

                GlobalVariables.defVUplayerSndCrdInput = Utilities.checkNumeric(sReadINI("VUmeter", "PlayerInput", INIFileNameCommon));
                GlobalVariables.defVUSwitchSndCrdInput = Utilities.checkNumeric(sReadINI("VUmeter", "SwitchInput", INIFileNameCommon));
                GlobalVariables.defVUPflSndCrdInput = Utilities.checkNumeric(sReadINI("VUmeter", "PFLInput", INIFileNameCommon));
                GlobalVariables.defVUVoiceSndCrdInput = Utilities.checkNumeric(sReadINI("VUmeter", "VoiceInput", INIFileNameCommon));
                GlobalVariables.defVURecordSndCrdInput = Utilities.checkNumeric(sReadINI("VUmeter", "RecordInput", INIFileNameCommon));

                GlobalVariables.defVuPositionX = Utilities.checkNumeric(sReadINI("VUmeter", "VuPositionX", INIFileNameCommon));
                GlobalVariables.defVuPositionY = Utilities.checkNumeric(sReadINI("VUmeter", "VuPositionY", INIFileNameCommon));
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"readINIVU: {ex.Message}");
            }
        }

        public static void readININews(bool isMainEditor, Form callerFrm)
        {
            try
            {
                int appWidth = 0;
                int appHeight = 0;
                int recordFormWidth = 0;
                int recordFormHeight = 0;

                if (isMainEditor)
                {
                    appWidth = Utilities.checkNumeric(sReadINI("Enviroment", "Width", INIFileName));
                    appHeight = Utilities.checkNumeric(sReadINI("Enviroment", "Height", INIFileName));

                    if (appWidth < 11640)
                    {
                        callerFrm.Width = 11640;
                    }
                    else
                    {
                        callerFrm.Width = appWidth;
                    }

                    if (appHeight < 8490)
                    {
                        callerFrm.Height = 8490;
                    }
                    else
                    {
                        callerFrm.Height = appHeight;
                    }
                }

                GlobalVariables.defRecordEnabled = Utilities.checkNumeric(sReadINI("Options", "Record", INIFileName));

                GlobalVariables.selNewsGroup = Utilities.checkNumeric(sReadINI("Group", "Feeds", INIFileName));
                GlobalVariables.selVoiceGroup = Utilities.checkNumeric(sReadINI("Group", "Voices", INIFileName));

                GlobalVariables.defShowNewsItemCount = Utilities.checkNumeric(sReadINI("List", "Feeds", INIFileName));
                GlobalVariables.defShowVoiceItemCount = Utilities.checkNumeric(sReadINI("List", "Voices", INIFileName));

                GlobalVariables.defShowPrefix = Utilities.checkNumeric(sReadINI("List", "ShowPrefix", INIFileName));

                GlobalVariables.defPrintDispoMainHeader = sReadINI("Print", "MainHeader", INIFileName);
                GlobalVariables.defPrintDispoSubHeader1 = sReadINI("Print", "SubHeader1", INIFileName);
                GlobalVariables.defPrintDispoSubHeader2 = sReadINI("Print", "SubHeader2", INIFileName);

                GlobalVariables.defPrintDispoShowBlockTitle = Utilities.checkNumeric(sReadINI("Print", "ShowBlockTitle", INIFileName));
                GlobalVariables.defPrintDispoShowBlockTime = Utilities.checkNumeric(sReadINI("Print", "ShowBlockTime", INIFileName));
                GlobalVariables.defPrintDispoShowUserID = Utilities.checkNumeric(sReadINI("Print", "ShowUserID", INIFileName));
                GlobalVariables.defPrintDispoShowNewsTitle = Utilities.checkNumeric(sReadINI("Print", "ShowNewsTitle", INIFileName));

                GlobalVariables.defPrintTMPPath = GlobalVariables.defEncoderPath;
                GlobalVariables.defWordProcessorApp = sReadINI("Print", "WordApp", INIFileName);

                GlobalVariables.defTextFontType = sReadINI("Edit", "FontType", INIFileName);
                GlobalVariables.defTextFontSize = Utilities.checkNumeric(sReadINI("Edit", "FontSize", INIFileName));

                GlobalVariables.defRecordFormLeftPosition = Utilities.checkNumeric(sReadINI("Record", "LeftPos", INIFileName));
                GlobalVariables.defRecordFormTopPosition = Utilities.checkNumeric(sReadINI("Record", "TopPos", INIFileName));

                recordFormWidth = Utilities.checkNumeric(sReadINI("Record", "Width", INIFileName));
                recordFormHeight = Utilities.checkNumeric(sReadINI("Record", "Height", INIFileName));

                if (recordFormWidth >= 5865)
                {
                    GlobalVariables.defRecordFormWidth = recordFormWidth;
                }
                else
                {
                    GlobalVariables.defRecordFormWidth = 5865;
                }

                if (recordFormHeight >= 6165)
                {
                    GlobalVariables.defRecordFormHeight = recordFormHeight;
                }
                else
                {
                    GlobalVariables.defRecordFormHeight = 6165;
                }

                GlobalVariables.defStatisticInDispoFormLeftPosition = Utilities.checkNumeric(sReadINI("StatInDispo", "LeftPos", INIFileName));
                GlobalVariables.defStatisticInDispoFormTopPosition = Utilities.checkNumeric(sReadINI("StatInDispo", "TopPos", INIFileName));

                GlobalVariables.defStatisticOnAirFormLeftPosition = Utilities.checkNumeric(sReadINI("StatOnAir", "LeftPos", INIFileName));
                GlobalVariables.defStatisticOnAirFormTopPosition = Utilities.checkNumeric(sReadINI("StatOnAir", "TopPos", INIFileName));

                GlobalVariables.defRecorderSndCrdPFL = Utilities.checkNumeric(sReadINI("Soundcards", "SndCrdPFL", INIFileName));
                GlobalVariables.defRecorderSndCrd = Utilities.checkNumeric(sReadINI("Soundcards", "SndCrdRecord", INIFileName));
                GlobalVariables.defRecorderInput = Utilities.checkNumeric(sReadINI("Soundcards", "RecordInput", INIFileName));
                GlobalVariables.defRecorderInputVolume = Utilities.checkNumeric(sReadINI("Soundcards", "InputVolume", INIFileName));

                GlobalVariables.defSoundBrowserPath = sReadINI("Browser", "Path", INIFileName);
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"Ads readININews: {ex.Message}");
            }
        }

        public static void readINIImages()
        {
            try
            {
                GlobalVariables.defNewsImagesBrowserPath = sReadINI("Browser", "Path", GlobalVariables.defCommonSettingsImages);

                GlobalVariables.defOutputExtension = "JPG";
                GlobalVariables.defJpegQuality = Utilities.checkNumeric(sReadINI("Output", "JPGQuality", GlobalVariables.defCommonSettingsImages));

                if (GlobalVariables.defJpegQuality == 0) GlobalVariables.defJpegQuality = 100;

                GlobalVariables.defMainImageXRatio = Utilities.checkNumeric(sReadINI("Output", "MainXRatio", GlobalVariables.defCommonSettingsImages));
                if (GlobalVariables.defMainImageXRatio == 0) GlobalVariables.defMainImageXRatio = 210;

                GlobalVariables.defMainImageYRatio = Utilities.checkNumeric(sReadINI("Output", "MainYRatio", GlobalVariables.defCommonSettingsImages));
                if (GlobalVariables.defMainImageYRatio == 0) Global
