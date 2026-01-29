
using System;
using System.IO;
using System.Collections.Generic;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_Download
    {
        public static List<string> languagesOnNetListArray = new List<string>();
        public const string defLanguagesDirOnWeb = "http://www.42netmedia.com/admin/resources/languages/";

        public static string downLoadActionIs = string.Empty;
        public static bool isDownLoading = false;
        public static int downLoadingIdleTime = 0;
        public static int languageIndex = 0;
        public static int downLoadedLanguages = 0;
        public static bool abortDownload = false;

        public static bool openLanguagesListFile(System.Windows.Forms.TextBox logTxt)
        {
            try
            {
                string fileName = string.Empty;
                string thisLine = string.Empty;
                int items = 0;

                languagesOnNetListArray.Clear();

                fileName = modCommon.defCommonPath + "/resources/languages/languages.txt";

                using (StreamReader sr = new StreamReader(fileName))
                {
                    while (!sr.EndOfStream)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        thisLine = sr.ReadLine();

                        thisLine = thisLine.Trim();

                        if (thisLine.IndexOf("lang_") > -1)
                        {
                            languagesOnNetListArray.Add(thisLine);
                            items++;
                        }
                    }
                }

                if (items > 0)
                {
                    XmlWriteLog(logTxt, modLanguageSystem.GetThisLangText(modLanguageSystem.sysCaptions_admintools_languages[2], items.ToString()));
                    return true;
                }
                else
                {
                    XmlWriteLog(logTxt, modLanguageSystem.sysCaptions_admintools_languages[3]);
                    return false;
                }
            }
            catch (Exception ex)
            {
                modErrorHandling.ErrorLogWrite("ERR", "openLanguagesListFile: " + ex.Message);
                return false;
            }
        }

        public static string getExtractLanguagePackNameFromFile(string selFile)
        {
            try
            {
                string strResult = string.Empty;

                strResult = selFile.ToLower();
                strResult = strResult.Replace("lang_", "");
                strResult = strResult.Replace(".xml", "");

                return modLanguageSystem.sysCaptions_admintools_languages[15].ToUpper() + "-" + strResult.ToUpper();
            }
            catch (Exception ex)
            {
                modErrorHandling.ErrorLogWrite("ERR", "getExtractLanguagePackNameFromFile: " + ex.Message);
                return string.Empty;
            }
        }

        public static void XmlWriteLog(System.Windows.Forms.TextBox txtBoxIs, string writeString)
        {
            try
            {
                if (txtBoxIs != null)
                {
                    txtBoxIs.Text = txtBoxIs.Text + DateTime.Now.ToString("yyyy.MM.dd HH:mm:ss") + "\t" + writeString + Environment.NewLine;
                    txtBoxIs.SelectionStart = txtBoxIs.Text.Length;
                }
            }
            catch (Exception ex)
            {
                modErrorHandling.ErrorLogWrite("ERR", "XmlWriteLog: " + ex.Message);
            }
        }

        public static string getInetState(int selState)
        {
            try
            {
                switch (selState)
                {
                    case 1:
                        return "The control is looking up the IP address of the specified host computer.";

                    case 2:
                        return "The control successfully found the IP address of the specified host computer.";

                    case 3:
                        return "Csatlakozás a szerverhez...";

                    case 4:
                        return "Sikeres csatlakozás";

                    case 5:
                        return "The control is sending a request to the host computer.";

                    case 6:
                        return "The control successfully sent the request.";

                    case 7:
                        return "The control is receiving a response from the host computer.";

                    case 8:
                        return "The control successfully received a response from the host computer.";

                    case 9:
                        return "The control is disconnecting from the host computer.";

                    case 10:
                        return "The control successfully disconnected from the host computer.";

                    case 11:
                        return "An error occurred in communicating with the host computer.";

                    case 12:
                        return "The request has been completed and all data has been received.";

                    default:
                        return string.Empty;
                }
            }
            catch (Exception ex)
            {
                modErrorHandling.ErrorLogWrite("ERR", "getInetState: " + ex.Message);
                return string.Empty;
            }
        }
    }
}

