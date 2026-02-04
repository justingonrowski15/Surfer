
using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi, Pack = 1)]
    internal struct LogItem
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

    public static class ModComUsers_LogPlayer
    {
        public static void LogReadAll(int isEditor, object grid, object pgbComponent,
                                     string targetRadio, string playlistTime, string logType)
        {
            try
            {
                string file_name;
                string file_name_copy;
                int fnum;
                int fHossz;
                int where;
                int i;
                LogItem logSor = new LogItem();

                string actionIs;
                string flagIs;
                int channelIs;
                bool doNotFill;

                if (isEditor == 0)
                {
                    file_name = GlobalVariables.defLogPath + targetRadio + "\\" + targetRadio + 
                                DateTime.Parse(playlistTime).ToString("yyMMdd") + ".log";
                }
                else
                {
                    file_name = GetAppLogPath_Player(targetRadio, playlistTime, "player_editor") + 
                                targetRadio + DateTime.Parse(playlistTime).ToString("yyMMdd") + ".log";
                }

                if (SFileExist(file_name) == false)
                {
                    return;
                }

                file_name_copy = GlobalVariables.defLocalTMPPath + "tmplog.tmp";

                CopyFast(file_name, file_name_copy, pgbComponent);

                dynamic gridDyn = grid;
                gridDyn.Redraw = false;

                where = 1;
                i = 1;

                int recordSize = Marshal.SizeOf(typeof(LogItem));
                using (FileStream fs = new FileStream(file_name, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    fHossz = (int)(fs.Length / recordSize);
                    dynamic pgbDyn = pgbComponent;
                    pgbDyn.value = 0;
                    pgbDyn.max = fHossz + 1;
                    pgbDyn.Visible = true;

                    byte[] buffer = new byte[recordSize];
                    
                    while (fs.Position < fs.Length)
                    {
                        pgbDyn.value = i;
                        System.Windows.Forms.Application.DoEvents();

                        int bytesRead = fs.Read(buffer, 0, recordSize);
                        if (bytesRead < recordSize) break;

                        GCHandle handle = GCHandle.Alloc(buffer, GCHandleType.Pinned);
                        try
                        {
                            logSor = (LogItem)Marshal.PtrToStructure(handle.AddrOfPinnedObject(), typeof(LogItem));
                        }
                        finally
                        {
                            handle.Free();
                        }

                        actionIs = logSor.action?.Trim() ?? "";
                        channelIs = logSor.channel;
                        flagIs = logSor.flag?.Trim() ?? "";

                        if (logType == "basic" && flagIs == "-")
                        {
                            doNotFill = true;
                        }
                        else
                        {
                            doNotFill = false;
                        }

                        if (doNotFill == false)
                        {
                            gridDyn.AddItem("", where);
                            gridDyn.TextMatrix(where, 0) = logSor.exactTime?.Trim() ?? "";
                            if (logSor.channel > 0) gridDyn.TextMatrix(where, 1) = logSor.channel.ToString();
                            gridDyn.TextMatrix(where, 2) = logSor.playTime?.Trim() ?? "";
                            gridDyn.TextMatrix(where, 3) = flagIs;
                            gridDyn.TextMatrix(where, 4) = actionIs;
                            gridDyn.TextMatrix(where, 5) = (logSor.PlayItem?.Trim() ?? "").Replace("\r\n", " - ");
                            gridDyn.TextMatrix(where, 6) = logSor.PlayTimeMSC.ToString();
                            gridDyn.TextMatrix(where, 7) = logSor.PlayTimeMSCEnd.ToString();
                            gridDyn.TextMatrix(where, 8) = logSor.NextStartTime.ToString();

                            if (logSor.Difference > 0)
                            {
                                gridDyn.TextMatrix(where, 9) = GetTimeWithMS(logSor.Difference);
                            }
                            else
                            {
                                gridDyn.TextMatrix(where, 9) = "";
                            }

                            gridDyn.TextMatrix(where, 10) = "";
                            gridDyn.TextMatrix(where, 11) = "";
                            gridDyn.TextMatrix(where, 12) = logSor.logString?.Trim() ?? "";
                            gridDyn.TextMatrix(where, 13) = logSor.archiveTime.ToString();
                            gridDyn.TextMatrix(where, 14) = logSor.archAutomation?.Trim() ?? "";

                            RowLogFormat(grid, logSor.flag?.Trim() ?? "", where);

                            where = where + 1;
                        }
                        i = i + 1;
                    }
                }

                gridDyn.Redraw = true;
                pgbDyn.Visible = false;
            }
            catch (Exception ex)
            {
                dynamic gridDyn = grid;
                gridDyn.Redraw = true;
                ErrorLogWrite("ERR", "Options LogReadAll: " + ex.Message);
            }
        }

        public static void RowLogFormat(object grid, string actlist, int wRow)
        {
            try
            {
                dynamic g = grid;

                g.row = wRow;
                g.Col = 0;
                g.CellFontSize = 8;
                g.CellAlignment = 3;

                g.Col = 1;

                if (actlist != "P")
                {
                    g.CellBackColor = 0xFFFF00;
                }
                else
                {
                    g.CellBackColor = 0xFFE0C0;
                }

                g.CellForeColor = 0x000000;
                g.CellFontBold = true;
                g.CellAlignment = 3;

                g.Col = 2;
                g.CellAlignment = 3;

                g.Col = 3;

                switch (actlist)
                {
                    case "D":
                        g.CellBackColor = 0x0000FF;
                        g.CellForeColor = 0xFFFFFF;
                        break;
                    case "S":
                    case "s":
                    case "C":
                        g.CellBackColor = 0xFFFF00;
                        g.CellForeColor = 0x000000;
                        break;
                    case "P":
                        g.CellBackColor = 0xFFE0C0;
                        g.CellForeColor = 0x000000;
                        break;
                    case "M":
                        g.CellBackColor = 0xFF8080;
                        g.CellForeColor = 0xFFFFFF;
                        break;
                    case "V":
                        g.CellBackColor = 0x00FF00;
                        g.CellForeColor = 0x000000;
                        break;
                    case "I":
                        g.CellBackColor = 0xFF0000;
                        g.CellForeColor = 0xFFFFFF;
                        break;
                    case "!":
                        g.CellBackColor = 0x0000FF;
                        g.CellForeColor = 0x000000;
                        break;
                    case "-":
                        g.CellBackColor = 0x808080;
                        g.CellForeColor = 0x000000;
                        break;
                }

                g.CellFontSize = 9;
                g.CellFontBold = true;
                g.CellAlignment = 3;

                g.Col = 1;
                g.CellFontSize = 8;
                g.CellAlignment = 3;

                g.Col = 4;
                g.CellFontSize = 8;
                g.CellAlignment = 3;

                g.Col = 5;
                g.CellFontSize = 9;
                g.CellFontBold = true;
                g.CellAlignment = 1;

                g.Col = 6;
                g.CellFontSize = 7;
                g.CellAlignment = 1;

                g.Col = 7;
                g.CellFontSize = 7;
                g.CellAlignment = 1;

                g.Col = 9;
                g.CellFontSize = 9;
                g.CellAlignment = 1;

                g.Col = 11;
                if ((g.TextMatrix(wRow, 12) ?? "").Length > 0)
                {
                    g.CellBackColor = 0xC0FFC0;
                    g.CellForeColor = 0xFFFFFF;
                }

                g.Col = 14;
                if ((g.TextMatrix(wRow, 14) ?? "").Length > 0)
                {
                    g.CellBackColor = 0x808080;
                    g.CellFontBold = true;
                    g.CellForeColor = 0xFFFFFF;
                }

                if (CheckLongNumeric(g.TextMatrix(wRow, 7)) > 0)
                {
                    g.TextMatrix(wRow, 7) = SecondsToTime(long.Parse(g.TextMatrix(wRow, 7)) / 1000);
                }
                else
                {
                    g.TextMatrix(wRow, 7) = "";
                }

                if (CheckLongNumeric(g.TextMatrix(wRow, 8)) > 0)
                {
                    g.TextMatrix(wRow, 8) = GetShortTime(TimeToSeconds(g.TextMatrix(wRow, 0)) + 
                                                          double.Parse(g.TextMatrix(wRow, 8)));
                }
                else
                {
                    g.TextMatrix(wRow, 8) = "";
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Options RowLogFormat: " + ex.Message);
            }
        }

        private static string GetAppLogPath_Player(string targetRadio, string playlistTime, string type)
        {
            return "";
        }

        private static bool SFileExist(string fileName)
        {
            return File.Exists(fileName);
        }

        private static void CopyFast(string source, string destination, object progressBar)
        {
            File.Copy(source, destination, true);
        }

        private static string GetTimeWithMS(int milliseconds)
        {
            return "";
        }

        private static long CheckLongNumeric(string value)
        {
            if (long.TryParse(value, out long result))
                return result;
            return 0;
        }

        private static string SecondsToTime(long seconds)
        {
            return "";
        }

        private static int TimeToSeconds(string time)
        {
            return 0;
        }

        private static string GetShortTime(double seconds)
        {
            return "";
        }

        private static void ErrorLogWrite(string level, string message)
        {
        }
    }

    internal static class GlobalVariables
    {
        public static string defLogPath = "";
        public static string defLocalTMPPath = "";
    }
}

