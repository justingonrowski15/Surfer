
using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSettings
    {
        public static string prevExchangeFile = string.Empty;

        public static string defApplicationData_Common = string.Empty;
        public static string defDocumentsData_Common = string.Empty;

        public static string defCommonSettingsPath = string.Empty;
        public static string defApplicationSettingsPath = string.Empty;

        public static string defLocalSettingsPath = string.Empty;
        public static string defLocalTMPPath = string.Empty;
        public static string defLocalLogPath = string.Empty;
        public static string defLocalDataPath = string.Empty;

        public static string defLocalDocumentsPath = string.Empty;

        public static string defErrorLogPath = string.Empty;

        private const int CSIDL_COMMON_APPDATA = 0x23;
        private const int CSIDL_COMMON_DOCUMENTS = 0x2E;

        public enum eSpecialFolders
        {
            SpecialFolder_AppData = 0x1A,
            SpecialFolder_CommonAppData = 0x23,
            SpecialFolder_LocalAppData = 0x1C,
            SpecialFolder_Documents = 0x5,
            SpecialFolder_DocumentsAllUsers = 0x2E
        }

        [DllImport("shfolder.dll", CharSet = CharSet.Auto)]
        private static extern int SHGetFolderPath(IntPtr hwndOwner, int nFolder, IntPtr hToken, int dwReserved, System.Text.StringBuilder lpszPath);

        public static string SpecialFolder(eSpecialFolders pFolder)
        {
            Type shellType = Type.GetTypeFromProgID("Shell.Application");
            dynamic objShell = Activator.CreateInstance(shellType);
            dynamic objFolder = objShell.NameSpace((int)pFolder);

            string result = string.Empty;

            if (objFolder != null)
            {
                result = objFolder.Self.Path;
            }

            Marshal.ReleaseComObject(objFolder);
            Marshal.ReleaseComObject(objShell);

            if (string.IsNullOrEmpty(result))
            {
                throw new Exception("The folder path could not be detected");
            }

            return result;
        }

        public static string strGetCommonAppDataPath()
        {
            System.Text.StringBuilder strPath = new System.Text.StringBuilder(512);
            SHGetFolderPath(IntPtr.Zero, CSIDL_COMMON_APPDATA, IntPtr.Zero, 0, strPath);
            
            string path = strPath.ToString();
            int nullIndex = path.IndexOf('\0');
            if (nullIndex >= 0)
            {
                path = path.Substring(0, nullIndex);
            }

            return path.Trim();
        }

        public static string strGetCommonDocumentsPath()
        {
            System.Text.StringBuilder strPath = new System.Text.StringBuilder(512);
            SHGetFolderPath(IntPtr.Zero, CSIDL_COMMON_DOCUMENTS, IntPtr.Zero, 0, strPath);
            
            string path = strPath.ToString();
            int nullIndex = path.IndexOf('\0');
            if (nullIndex >= 0)
            {
                path = path.Substring(0, nullIndex);
            }

            return path.Trim();
        }

        public static void checkAndCreateLocalSettings(string thisApp)
        {
            try
            {
                string oldFile = string.Empty;
                string oldAppPath = string.Empty;

                defApplicationData_Common = strGetCommonAppDataPath() + "\\42net\\";
                defDocumentsData_Common = strGetCommonDocumentsPath() + "\\42net\\";
                defApplicationData_Common = defApplicationData_Common.Replace("\0", "");
                defDocumentsData_Common = defDocumentsData_Common.Replace("\0", "");

                defLocalSettingsPath = defApplicationData_Common + "localsettings\\";
                MakeSureDirectoryPathExists(defLocalSettingsPath);

                defLocalTMPPath = defApplicationData_Common + "data-tmp\\";
                MakeSureDirectoryPathExists(defLocalTMPPath);

                defLocalDocumentsPath = defDocumentsData_Common + thisApp + "\\";
                MakeSureDirectoryPathExists(defLocalDocumentsPath);

                defLocalLogPath = defApplicationData_Common + "log\\" + thisApp + "\\";
                MakeSureDirectoryPathExists(defLocalLogPath);

                defLocalDataPath = defApplicationData_Common + "data\\";
                MakeSureDirectoryPathExists(defLocalDataPath);

                defErrorLogPath = defApplicationData_Common + "error\\" + thisApp + "\\";
                MakeSureDirectoryPathExists(defErrorLogPath);

                modPlayerGlobal.INIFileNameCommon = defLocalSettingsPath + "42Player.ini";

                if (!sFileExist(modPlayerGlobal.INIFileNameCommon))
                {
                    oldFile = "C:\\42Player\\initial\\42Player.ini";
                    if (sFileExist(oldFile))
                    {
                        moveOldFileToLocalSettings(oldFile, modPlayerGlobal.INIFileNameCommon);
                        oldAppPath = sReadINI("App", "Path", modPlayerGlobal.INIFileNameCommon).ToLower();
                        if (oldAppPath == "c:\\42net" || oldAppPath == "c:\\42net\\")
                        {
                            sWriteINI2("App", "Path", "c:\\program files\\42net\\", modPlayerGlobal.INIFileNameCommon);
                        }
                    }
                    else
                    {
                        System.Windows.Forms.MessageBox.Show("Can't find main system file!" + Environment.NewLine + "Please contact system administrator!", "", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                        Environment.Exit(0);
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", "checkAndCreateLocalSettings: " + ex.Message);
            }
        }

        public static void moveOldFileToLocalSettings(string sourceFile, string targetFile)
        {
            try
            {
                if (!sFileExist(targetFile))
                {
                    Type fsoType = Type.GetTypeFromProgID("Scripting.FileSystemObject");
                    dynamic fso = Activator.CreateInstance(fsoType);
                    fso.MoveFile(sourceFile, targetFile);
                    Marshal.ReleaseComObject(fso);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", "moveOldFileToLocalSettings: " + ex.Message);
            }
        }

        public static bool checkApplicationPath(bool toContinue)
        {
            try
            {
                string errString1 = string.Empty;
                string errString2 = string.Empty;

                if (!DirExists(modPlayerGlobal.defApplicationPath))
                {
                    errString1 = modPlayerGlobal.sysCaptions_common_warning(16) + Environment.NewLine + "Please contact system administrator!" + Environment.NewLine + modPlayerGlobal.defApplicationPath;
                }

                if (!DirExists(modPlayerGlobal.defCommonPath))
                {
                    errString2 = modPlayerGlobal.sysCaptions_common_warning(17) + Environment.NewLine + "Please contact system administrator!" + Environment.NewLine + modPlayerGlobal.defCommonPath;
                }

                if (string.IsNullOrEmpty(errString1 + errString2))
                {
                    return true;
                }
                else
                {
                    if (!toContinue)
                    {
                        System.Windows.Forms.MessageBox.Show(errString1 + Environment.NewLine + errString2, modPlayerGlobal.defApplicationName, System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                        Environment.Exit(0);
                    }
                    return false;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", "checkApplicationPath: " + ex.Message);
                return false;
            }
        }

        public static void checkAndCreateSettings(string computerName, string thisApplicationIs)
        {
            try
            {
                defCommonSettingsPath = modPlayerGlobal.defCommonPath + "settings\\";
                defApplicationSettingsPath = modPlayerGlobal.defCommonPath + "settings\\" + computerName + "\\";

                if (!DirExists(defApplicationSettingsPath))
                {
                    MakeSureDirectoryPathExists(defApplicationSettingsPath);
                }

                if (!string.IsNullOrEmpty(thisApplicationIs))
                {
                    moveSettingsFileFromLocalToServer(thisApplicationIs, defApplicationSettingsPath);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", "checkAndCreateSettings: " + ex.Message);
            }
        }

        private static void moveSettingsFileFromLocalToServer(string applicationIS, string settingsPathOnServer)
        {
            try
            {
                string settingsFile = string.Empty;
                string sourceFile = string.Empty;
                string targetFile = string.Empty;

                switch (applicationIS.ToLower())
                {
                    case "admintools":
                        settingsFile = "42AdminTools.ini";
                        break;
                    case "news":
                        settingsFile = "42News.ini";
                        break;
                    case "copyvoice":
                        settingsFile = "42Encoder.ini";
                        break;
                    case "switchout":
                        settingsFile = "42SwitchOut.ini";
                        break;
                    case "commercials":
                        settingsFile = "42Ads.ini";
                        break;
                    case "multiplayer":
                        settingsFile = "42Multi.ini";
                        break;
                    case "newmedia":
                        settingsFile = "42NewMedia.ini";
                        break;
                    case "playlisteditor":
                        settingsFile = "42Editor.ini";
                        break;
                    case "receditor":
                        settingsFile = "42Recorder.ini";
                        break;
                    case "reporter":
                        settingsFile = "42Reporter.ini";
                        break;
                    case "simpleclx":
                        settingsFile = "42simpledispo.ini";
                        break;
                    case "stationcheck":
                        settingsFile = "42StationCheck.ini";
                        break;
                    case "streamcastermc":
                        settingsFile = "42StreamCaster.ini";
                        break;
                    case "surfer":
                        settingsFile = "42Surfer.ini";
                        break;
                    case "uploadimages":
                        settingsFile = "42Images.ini";
                        break;
                    case "selector":
                        settingsFile = "42selector.ini";
                        break;
                    case "importdatabase":
                        settingsFile = "42import.ini";
                        break;
                    case "importdatabase2":
                        settingsFile = "42import2.ini";
                        break;
                    case "cartswall":
                        settingsFile = "42CartsWall.ini";
                        break;
                }

                sourceFile = "C:\\42Player\\initial\\" + settingsFile;
                targetFile = settingsPathOnServer + settingsFile;

                if (!sFileExist(targetFile))
                {
                    if (sFileExist(sourceFile))
                    {
                        Type fsoType = Type.GetTypeFromProgID("Scripting.FileSystemObject");
                        dynamic fso = Activator.CreateInstance(fsoType);
                        fso.MoveFile(sourceFile, targetFile);
                        Marshal.ReleaseComObject(fso);
                    }
                }

                modPlayerGlobal.INIFileNameThisApp = targetFile;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", "moveSettingsFileFromLocalToServer: " + ex.Message);
            }
        }

        public static void initAppSettingsOnComputer(System.IO.DirectoryInfo drlBox, System.Windows.Forms.ComboBox cbo, string whichApp)
        {
            try
            {
                string selAppDirectory = string.Empty;
                int i = 0;

                cbo.Items.Clear();

                if (Directory.Exists(defCommonSettingsPath))
                {
                    string[] directories = Directory.GetDirectories(defCommonSettingsPath);
                    
                    foreach (string dir in directories)
                    {
                        selAppDirectory = dir;
                        cbo.Items.Add(selAppDirectory.Replace(defCommonSettingsPath, ""));
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", "initAppSettingsOnComputer: " + ex.Message + " caller: " + whichApp);
            }
        }

        private static void MakeSureDirectoryPathExists(string path)
        {
            if (!Directory.Exists(path))
            {
                Directory.CreateDirectory(path);
            }
        }

        private static bool DirExists(string path)
        {
            return Directory.Exists(path);
        }

        private static bool sFileExist(string filename)
        {
            return File.Exists(filename);
        }

        private static string sReadINI(string section, string key, string filename)
        {
            return modPlayerGlobal.sReadINI(section, key, filename);
        }

        private static void sWriteINI2(string section, string key, string value, string filename)
        {
            modPlayerGlobal.sWriteINI2(section, key, value, filename);
        }

        private static void ErrorLogWrite(string category, string message)
        {
            modPlayerGlobal.ErrorLogWrite(category, message);
        }
    }
}

