
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi, Pack = 1)]
    internal struct AppLogItemNew
    {
        public int exactTime;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 50)]
        public string computerName;
        public short appID;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 18)]
        public string appVersion;
        public int userID;
        
        public short actionType; // login action = 1, system action= 2, user action = 3, info = 4, succesfull action = 5, warning = 6, error = 7
        
        public short actionObjectID;  // 3 = "adm_radiodata"
        public short actionFree1ID;
        public short actionFree2ID;
        
        public short actionEventID;
        
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 100)]
        public string actionDescription;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 300)]
        public string actionSurrValues;
        public short actionRadio;
        public byte actionContainsID;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 300)]
        public string actionCommand;
    }

    public static class ModComUsersLogEvents
    {
        public static void AppLogSimple(string actionString, int callerRadio, string selDescription = "")
        {
            try
            {
                if (GlobalSettings.SettingsIsLocal == true) return;

                switch (actionString)
                {
                    case "login_first":
                        AppLogWrite(1, 1, 1, GlobalSettings.DefAppBuild, "", (byte)callerRadio, 0, "");
                        break;

                    case "login_successfull":
                        AppLogWrite(5, 1, 2, "", "", (byte)callerRadio, 0, "");
                        break;

                    case "login_bad":
                        AppLogWrite(6, 1, 7, selDescription, "", (byte)callerRadio, 0, "");
                        break;

                    case "login_cancel":
                        AppLogWrite(1, 1, 8, "", "", (byte)callerRadio, 0, "");
                        break;

                    case "app_started":
                        AppLogWrite(2, 1, 3, "", "", (byte)callerRadio, 0, "");
                        LoginCurrentUserNow();
                        break;

                    case "login_admin_force_logout":
                        AppLogWrite(1, 1, 30, selDescription, "", (byte)callerRadio, 0, "");
                        break;

                    case "app_exit":
                        AppLogWrite(1, 1, 4, "", "", (byte)callerRadio, 0, "");
                        LogOutCurrentUserNow();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"AppLogSimple: {ex.Message}");
            }
        }

        public static void AppLogWrite(int selActionType,
                                      int selObjectID,
                                      int selEventID,
                                      string selDescription,
                                      string selSurrValues,
                                      byte selRadioID,
                                      byte selContainsID,
                                      string selCommand)
        {
            FileStream fnum = null;
            try
            {
                string appLogPath = GetAppLogPath(DateTime.Now, GlobalSettings.DefApplicationName);

                if (!Directory.Exists(appLogPath))
                {
                    if (!DirectoryHelper.MakeSureDirectoryPathExists(appLogPath))
                    {
                        ErrorLogger.ErrorLogWrite("ERR", "Can't find log path " + appLogPath);
                        return;
                    }
                }

                string fileName = Path.Combine(appLogPath, 
                    GlobalSettings.DefApplicationName.ToLower() + DateTime.Now.ToString("yyMMdd") + ".log");

                AppLogItemNew logSor = new AppLogItemNew
                {
                    exactTime = TimeHelper.GetTheTimeInMS(),
                    computerName = GlobalSettings.DefComputerName.Substring(0, Math.Min(49, GlobalSettings.DefComputerName.Length)),
                    appID = (short)GlobalSettings.DefApplicationID,
                    appVersion = GlobalSettings.DefAppBuild,
                    userID = GlobalSettings.CurrentUserID,
                    actionType = (short)selActionType,
                    actionObjectID = (short)selObjectID,
                    actionEventID = (short)selEventID,
                    actionFree1ID = 0,
                    actionFree2ID = 0,
                    actionDescription = selDescription.Length > 99 ? selDescription.Substring(0, 99) : selDescription,
                    actionSurrValues = selSurrValues.Length > 290 ? selSurrValues.Substring(0, 290) : selSurrValues,
                    actionRadio = (short)selRadioID,
                    actionContainsID = selContainsID,
                    actionCommand = selCommand.Length > 290 ? selCommand.Substring(0, 290) : selCommand
                };

                int recordSize = Marshal.SizeOf(typeof(AppLogItemNew));
                byte[] buffer = new byte[recordSize];
                IntPtr ptr = Marshal.AllocHGlobal(recordSize);

                try
                {
                    Marshal.StructureToPtr(logSor, ptr, false);
                    Marshal.Copy(ptr, buffer, 0, recordSize);
                }
                finally
                {
                    Marshal.FreeHGlobal(ptr);
                }

                fnum = new FileStream(fileName, FileMode.OpenOrCreate, FileAccess.Write, FileShare.Read);
                fnum.Seek(0, SeekOrigin.End);
                fnum.Write(buffer, 0, buffer.Length);
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"AppLogWrite: {ex.Message}");
            }
            finally
            {
                if (fnum != null)
                {
                    fnum.Close();
                    fnum.Dispose();
                }
            }
        }

        public static string GetAppLogPath(DateTime selDate, string selApplicationName)
        {
            try
            {
                return Path.Combine(
                    GlobalSettings.DefCommonPath,
                    "log-app",
                    selApplicationName.ToLower(),
                    selDate.ToString("yyyy"),
                    selDate.ToString("MM"),
                    selDate.ToString("dd")) + Path.DirectorySeparatorChar;
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"getAppLogPath: {ex.Message}");
                return string.Empty;
            }
        }

        public static string GetAppLogPath_Player(string targetRadio, DateTime selDate, string selApplicationName)
        {
            try
            {
                return Path.Combine(
                    GlobalSettings.DefCommonPath,
                    "log-app",
                    targetRadio.ToLower(),
                    selApplicationName.ToLower(),
                    selDate.ToString("yyyy"),
                    selDate.ToString("MM"),
                    selDate.ToString("dd")) + Path.DirectorySeparatorChar;
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"getAppLogPath_Player: {ex.Message}");
                return string.Empty;
            }
        }

        private static string GetLogActionPlaceByID(string appName, int actionPlace)
        {
            try
            {
                if (actionPlace > 0)
                {
                    switch (appName)
                    {
                        case "admintools":
                            return PermissionHelper.Permission_task_01_AdminTools(actionPlace);
                        case "playlisteditor":
                            return PermissionHelper.Permission_task_03_PlaylistEditor(actionPlace);
                        case "surfer":
                            return PermissionHelper.Permission_task_04_Surfer(actionPlace);
                        case "stationcheck":
                            return PermissionHelper.Permission_task_05_StationCheck(actionPlace);
                        case "musicscheduler":
                            return PermissionHelper.Permission_task_06_MusicScheduler(actionPlace);
                        case "newmedia":
                            return PermissionHelper.Permission_task_07_NewMedia(actionPlace);
                        case "commercials":
                            return PermissionHelper.Permission_task_08_Commercials(actionPlace);
                        case "news":
                            return PermissionHelper.Permission_task_09_News(actionPlace);
                        case "simpleclx":
                            return PermissionHelper.Permission_task_10_SimpleCLX(actionPlace);
                        case "reporter":
                            return PermissionHelper.Permission_task_11_Reporter(actionPlace);
                        default:
                            return string.Empty;
                    }
                }
                else
                {
                    return PermissionHelper.Permission_task_12_Mam(Math.Abs(actionPlace));
                }
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"Options getLogActionPlaceByID: {ex.Message}");
                return string.Empty;
            }
        }

        public static void AppLogReadNew(object grid,
                                     string appName,
                                     DateTime logDate,
                                     string filter_ComputerName,
                                     int filter_UserID)
        {
            FileStream fnum = null;
            try
            {
                string fileName = Path.Combine(GetAppLogPath(logDate, appName),
                    appName.ToLower() + logDate.ToString("yyMMdd") + ".log");

                if (!File.Exists(fileName))
                {
                    return;
                }

                int recordSize = Marshal.SizeOf(typeof(AppLogItemNew));
                fnum = new FileStream(fileName, FileMode.Open, FileAccess.Read, FileShare.Read);

                byte[] buffer = new byte[recordSize];
                int where = 1;

                while (fnum.Read(buffer, 0, recordSize) == recordSize)
                {
                    IntPtr ptr = Marshal.AllocHGlobal(recordSize);
                    try
                    {
                        Marshal.Copy(buffer, 0, ptr, recordSize);
                        AppLogItemNew logSor = (AppLogItemNew)Marshal.PtrToStructure(ptr, typeof(AppLogItemNew));

                        bool canLog = true;
                        int thisActionType = logSor.actionType;
                        int thisForeColor = 0;

                        switch (thisActionType)
                        {
                            case 1: // login
                                thisForeColor = 0x800000;
                                break;
                            case 2: // system
                                thisForeColor = 0xC0C000;
                                break;
                            case 3: // user
                                thisForeColor = 0x000000;
                                break;
                            case 4: // info
                                thisForeColor = 0xFF0000;
                                break;
                            case 5: // successfull
                                thisForeColor = 0x008000;
                                break;
                            case 6: // warning
                                thisForeColor = 0x0000FF;
                                break;
                            case 7: // error
                                thisForeColor = 0x0000FF;
                                break;
                        }

                        string thisComputer = logSor.computerName.Trim().ToUpper();
                        int thisUserID = logSor.userID;

                        if (!string.IsNullOrEmpty(filter_ComputerName))
                        {
                            if (thisComputer != filter_ComputerName && 
                                thisComputer != "[" + filter_ComputerName + "]")
                            {
                                canLog = false;
                            }
                        }

                        if (filter_UserID > -1)
                        {
                            if (thisUserID != filter_UserID) canLog = false;
                        }

                        if (canLog)
                        {
                            where++;
                        }
                    }
                    finally
                    {
                        Marshal.FreeHGlobal(ptr);
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"Options AppLogReadNew: {ex.Message}");
            }
            finally
            {
                if (fnum != null)
                {
                    fnum.Close();
                    fnum.Dispose();
                }
            }
        }

        private static void LoginCurrentUserNow()
        {
        }

        private static void LogOutCurrentUserNow()
        {
        }
    }
}

