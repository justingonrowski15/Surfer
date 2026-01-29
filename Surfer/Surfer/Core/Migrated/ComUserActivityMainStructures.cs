
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential)]
    internal struct LASTINPUTINFO
    {
        public uint cbSize;
        public uint dwTime;
    }

    public static class modComUserActivityMainStructures
    {
        [DllImport("user32.dll")]
        private static extern bool GetLastInputInfo(ref LASTINPUTINFO plii);

        [DllImport("kernel32.dll")]
        private static extern uint GetTickCount();

        public static long mvarIdleTime;
        public static bool databasesAreClosed;

        public static long GetInputTick(long forceValue = 0)
        {
            try
            {
                LASTINPUTINFO myLI = new LASTINPUTINFO();
                myLI.cbSize = (uint)Marshal.SizeOf(myLI);
                GetLastInputInfo(ref myLI);
                return myLI.dwTime;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetInputTick: " + ex.GetType().Name + "  " + ex.Message);
                return 0;
            }
        }

        public static void checkDatabaseIdle(object displayCaption)
        {
            try
            {
                if (databasesAreClosed == true)
                {
                    databasesAreClosed = false;
                    checkSQLDatabase("songs");
                    checkSQLDatabase("structure");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "checkDatabaseIdle: " + ex.GetType().Name + "  " + ex.Message);
            }
        }

        public static void checkIdle(object displayCaption)
        {
            try
            {
                if (GetTickCount() - GetInputTick() > mvarIdleTime)
                {
                    if (databasesAreClosed == false)
                    {
                        databasesAreClosed = true;
                        CloseConnection("songs", false);
                        CloseConnection("structure", false);
                    }
                }
                else
                {
                    checkDatabaseIdle(displayCaption);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "checkIdle: " + ex.GetType().Name + "  " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
        }

        private static void checkSQLDatabase(string databaseName)
        {
        }

        private static void CloseConnection(string connectionName, bool force)
        {
        }
    }
}

