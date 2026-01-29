
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComCreateUserReport
    {
        public static string defUploadScriptMain;
        public static string defUploadScriptAdmin;
        public static int defLogSendMode;
        public static string firstRadio;

        private const int NETWORK_ALIVE_AOL = 0x4;
        private const int NETWORK_ALIVE_LAN = 0x1;
        private const int NETWORK_ALIVE_WAN = 0x2;

        [DllImport("SENSAPI.DLL")]
        private static extern int IsNetworkAlive(ref int lpdwFlags);

        private const int FLAG_ICC_FORCE_CONNECTION = 0x1;

        [DllImport("wininet.dll", CharSet = CharSet.Ansi)]
        private static extern int InternetCheckConnection(string lpszUrl, int dwFlags, int dwReserved);

        private static void readIniSendLog()
        {
            try
            {
                defLogSendMode = modIniReadWrite.checkNumeric(modIniReadWrite.sReadINI("LS", "Mode", modDefinitions.defCommonSettingsPlayer));
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"readIniSendLog: {ex.Message}");
            }
        }

        public static void Definitions_Own_Update()
        {
            try
            {
                readIniSendLog();
                defUploadScriptMain = "http://www.fortunaradio.hu/42versions/upload_files.php";
                defUploadScriptAdmin = "http://www.fortunaradio.hu/42versions/upload_files.php";
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"Definitions_Own: {ex.Message}");
            }
        }

        public static string NetworkStatus()
        {
            try
            {
                int ret = 0;
                string str;

                if (IsNetworkAlive(ref ret) == 0)
                {
                    str = "";
                }
                else
                {
                    str = "The local system is connected to a " + 
                          (ret == NETWORK_ALIVE_AOL ? "AOL" : 
                           ret == NETWORK_ALIVE_LAN ? "LAN" : "WAN") + " network!";
                }

                return str;
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"NetworkStatus: {ex.Message}");
                return string.Empty;
            }
        }

        public static int InternetStatus(string webStr)
        {
            try
            {
                return InternetCheckConnection(webStr, FLAG_ICC_FORCE_CONNECTION, 0);
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"InternetStatus: {ex.Message}");
                return 0;
            }
        }

        public static string getRadiosCommand()
        {
            try
            {
                StringBuilder str = new StringBuilder();
                bool firstRadioFound = false;

                for (int r = 0; r < modDefinitions.radioArray.Length; r++)
                {
                    string thisRadio = modDefinitions.radioArray[r];
                    if (!string.IsNullOrEmpty(thisRadio))
                    {
                        if (!firstRadioFound)
                        {
                            firstRadioFound = true;
                            firstRadio = thisRadio + " " + modDefinitions.getThisRadioHost(r);
                        }
                        str.Append($"ID={r} {thisRadio} ");
                    }
                }

                return str.ToString();
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"getRadiosCommand: {ex.Message}");
                return string.Empty;
            }
        }

        public static string createUserReportAction(int sendAnyway)
        {
            try
            {
                string network = NetworkStatus();
                if (string.IsNullOrEmpty(network))
                {
                    return "The local system is not connected to a network!";
                }

                if (InternetStatus("http://www.fortunaradio.hu/") == 0)
                {
                    return "Connection to http://www.microsoft.hu/ failed!";
                }

                Definitions_Own_Update();

                string userReport_Previous = string.Empty;
                string userReport_Actual;
                string reportFile = Path.Combine(modDefinitions.defCommonDataPath, "versiondata.txt");

                if (modFileSystem.sFileExist(reportFile))
                {
                    userReport_Previous = modFileSystem.ReadingStringFromFile_methode2(reportFile).Trim();
                }

                userReport_Actual = createUserReport().Trim().ToLower();
                userReport_Actual = encodeTo(userReport_Actual);

                if (userReport_Actual.Length > 400 && userReport_Previous.Length > 400)
                {
                    if (string.Compare(userReport_Actual.Substring(400), userReport_Previous.Substring(400), StringComparison.OrdinalIgnoreCase) != 0)
                    {
                        modFileSystem.WriteStringToFile(reportFile, userReport_Actual);
                        System.Windows.Forms.Application.DoEvents();

                        string response_upload;
                        if (defLogSendMode != 1)
                        {
                            response_upload = UploadXML(defUploadScriptMain, reportFile, "", "", firstRadio);
                        }
                        else
                        {
                            response_upload = UploadXML(defUploadScriptAdmin, reportFile, "", "", firstRadio);
                        }

                        return "new versiondata created";
                    }
                }

                return "data is same";
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"createUserReportAction: {ex.Message}");
                return string.Empty;
            }
        }

        public static string createUserReport()
        {
            try
            {
                StringBuilder reportString = new StringBuilder();
                StringBuilder placeholder = new StringBuilder();

                reportString.Append("start_!_");
                reportString.Append($"{DateTime.Now}_!_");
                reportString.Append("free1_!_");
                reportString.Append("free2_!_");
                reportString.Append("free3_!_");
                reportString.Append("free4_!_");
                reportString.Append("free5_!_");
                reportString.Append($"{modDefinitions.currentUser}_!_");
                reportString.Append($"{getRadiosCommand()}_!_");

                for (int i = 1; i <= 400; i++)
                {
                    placeholder.Append("@");
                }

                string sSubDir = GetSubDir(Path.Combine(modDefinitions.defCommonPath, "42ver\\"));

                if (!string.IsNullOrEmpty(sSubDir))
                {
                    string[] arSubDir = sSubDir.Split(';');

                    foreach (string subDir in arSubDir)
                    {
                        if (!subDir.EndsWith(".ver", StringComparison.OrdinalIgnoreCase))
                        {
                            string selApplication = modFileSystem.ExtractFileName(subDir);
                            string selDir = subDir;
                            reportString.Append($"{selApplication}_|_{createVersionStringInFolder(selDir)}|||");
                        }
                    }
                }

                return reportString.ToString();
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"createUserReport: {ex.Message}");
                return string.Empty;
            }
        }

        public static string createVersionStringInFolder(string selFolder)
        {
            try
            {
                StringBuilder reportString = new StringBuilder();
                string sSubDir = GetSubDir(selFolder);

                if (!string.IsNullOrEmpty(sSubDir))
                {
                    string[] arSubDir = sSubDir.Split(';');

                    foreach (string subDir in arSubDir)
                    {
                        if (subDir.EndsWith(".ver", StringComparison.OrdinalIgnoreCase))
                        {
                            string selFile = subDir;
                            string selComputer = modFileSystem.ExtractFileName(subDir).Replace(".ver", "");
                            reportString.Append($"{selComputer} {modFileSystem.ReadingStringFromFile_methode2(selFile)}~");
                        }
                    }
                }

                return reportString.ToString();
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"createVersionStringInFolder: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetSubDir(string sPath, string sPattern = null)
        {
            try
            {
                if (!sPath.EndsWith("\\"))
                {
                    sPath += "\\";
                }

                List<string> directories = new List<string>();

                if (string.IsNullOrEmpty(sPattern))
                {
                    directories.AddRange(Directory.GetDirectories(sPath));
                    directories.AddRange(Directory.GetFiles(sPath));
                }
                else
                {
                    directories.AddRange(Directory.GetDirectories(sPath, sPattern));
                    directories.AddRange(Directory.GetFiles(sPath, sPattern));
                }

                return string.Join(";", directories);
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string UploadXML(string webUrl, string strFileNameWithPath, string selSecureKey, string selReportIs, string selRadioname, string strUserName = "", string strPassword = "")
        {
            try
            {
                string bound = "AaB03x";
                string boundSeparator = "--" + bound + "\r\n";
                string boundFooter = "--" + bound + "--\r\n";

                StringBuilder strBody = new StringBuilder();
                strBody.Append(boundSeparator);

                strBody.Append($"Content-Disposition: form-data; name=\"securekey\"\r\n\r\n{selSecureKey}");
                strBody.Append("\r\n" + boundSeparator);

                strBody.Append($"Content-Disposition: form-data; name=\"reportis\"\r\n\r\n{selReportIs}");
                strBody.Append("\r\n" + boundSeparator);

                strBody.Append($"Content-Disposition: form-data; name=\"radioname\"\r\n\r\n{selRadioname}");
                strBody.Append("\r\n" + boundSeparator);

                string strFile = getFile(strFileNameWithPath);

                strBody.Append($"Content-Disposition: form-data; name=\"file\"; filename=\"{strFileNameWithPath}\"\r\n");
                strBody.Append("Content-Type: text/xml\r\n\r\n");
                strBody.Append(strFile + "\r\n");
                strBody.Append(boundFooter);

                byte[] aPostBody = Encoding.Default.GetBytes(strBody.ToString());

                using (var client = new WebClient())
                {
                    if (!string.IsNullOrEmpty(strUserName) && !string.IsNullOrEmpty(strPassword))
                    {
                        client.Credentials = new NetworkCredential(strUserName, strPassword);
                    }

                    client.Headers.Add("Content-Type", "multipart/form-data; boundary=" + bound);
                    byte[] response = client.UploadData(webUrl, "POST", aPostBody);
                    return Encoding.Default.GetString(response);
                }
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"UploadXML: {ex.Message}");
                return string.Empty;
            }
        }

        public static string getFile(string strFileName)
        {
            try
            {
                return File.ReadAllText(strFileName, Encoding.Default);
            }
            catch
            {
                return string.Empty;
            }
        }

        public static string encodeTo(string dataIn)
        {
            try
            {
                return modEncryption.XOREncryption("CCCCCCCCCCCCCCCCCCCCC", dataIn);
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"encodeTo: {ex.Message}");
                return string.Empty;
            }
        }

        public static string decodeBack(string dataIn)
        {
            try
            {
                return modEncryption.XORDecryption("CCCCCCCCCCCCCCCCCCCCC", dataIn);
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", $"decodeBack: {ex.Message}");
                return string.Empty;
            }
        }
    }
}

