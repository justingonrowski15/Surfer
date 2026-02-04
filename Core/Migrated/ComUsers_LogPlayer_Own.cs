
using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential, Pack = 1, CharSet = CharSet.Ansi)]
    public struct LogItem
    {
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 8)]
        public string exactTime;
        public short channel;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 8)]
        public string playTime;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 1)]
        public string flag;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 8)]
        public string action;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 100)]
        public string PlayItem;
        public double L1;
        public double NextStartTime;
        public int PlayTimeMSC;
        public int PlayTimeMSCEnd;
        public int Difference;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 100)]
        public string logString;
        public int archiveTime;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 1)]
        public string archAutomation;
    }

    public static class ModComUsers_LogPlayer_Own
    {
        public static void LogWrite(string targetRadio, int channel, string playTime, string flag, 
            string action, string PlayItem, int L1, int nextStart, int ID, int perfID, 
            int PlayTimeMSC, int PlayTimeMSCEnd, int exactTimeMS, string logStringValues)
        {
            string file_name = string.Empty;
            FileStream fnum = null;

            try
            {
                if (GlobalVariables.defIsInLocalPathMode == true)
                    return;

                System.Windows.Forms.Application.DoEvents();

                string appLogPath;
                if (GlobalVariables.defIsEditor == 0)
                {
                    appLogPath = GlobalVariables.defLogPath + targetRadio + "\\";
                }
                else
                {
                    appLogPath = PlayerHelpers.getAppLogPath_Player(targetRadio, DateTime.Now, "player_editor");
                }

                if (flag == "X")
                {
                    PlayerHelpers.addNewPlayerLogEventGlobal("error-X", "track: " + channel + " k�d: " + action, PlayItem);
                }

                if (FileHelpers.DirExists(appLogPath) == false)
                {
                    if (FileHelpers.MakeSureDirectoryPathExists(appLogPath) == 0)
                    {
                        LogHelpers.ErrorLogWrite("ERR", "Can't find log path: " + appLogPath);
                        return;
                    }
                }

                file_name = appLogPath + targetRadio + DateTime.Now.ToString("yyMMdd") + ".log";

                LogItem logSor = new LogItem();
                int recordSize = Marshal.SizeOf(typeof(LogItem));

                logSor.exactTime = DateTime.Now.ToString("HH:mm:ss");
                logSor.channel = (short)channel;
                logSor.playTime = playTime ?? string.Empty;
                logSor.flag = flag ?? string.Empty;
                logSor.action = action ?? string.Empty;
                logSor.PlayItem = PlayItem ?? string.Empty;
                logSor.L1 = L1 / 1000.0;
                logSor.NextStartTime = nextStart / 1000.0;
                logSor.PlayTimeMSC = PlayTimeMSC;
                logSor.PlayTimeMSCEnd = PlayTimeMSCEnd;
                logSor.logString = logStringValues ?? string.Empty;
                logSor.Difference = TimeHelpers.getTheTimeInMS();
                logSor.archAutomation = string.Empty;

                fnum = new FileStream(file_name, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.Read);
                
                int fHossz = (int)(fnum.Length / recordSize);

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

                fnum.Seek(fHossz * recordSize, SeekOrigin.Begin);
                fnum.Write(buffer, 0, recordSize);
                fnum.Close();
            }
            catch (Exception ex)
            {
                if (fnum != null)
                {
                    try { fnum.Close(); } catch { }
                }
                LogHelpers.WriteLog("LOG error: " + ex.Message + " " + file_name);
            }
        }
    }
}

