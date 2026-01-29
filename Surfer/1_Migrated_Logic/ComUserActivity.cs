
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential)]
    private struct LASTINPUTINFO
    {
        public uint cbSize;
        public uint dwTime;
    }

    public static class modComUserActivity
    {
        [DllImport("user32.dll")]
        private static extern bool GetLastInputInfo(ref LASTINPUTINFO plii);

        [DllImport("kernel32.dll")]
        private static extern uint GetTickCount();

        public static long mvarIdleTime;
        public static bool databasesAreClosed;

        // Returns system tick count when last input occurred
        private static long GetInputTick()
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
                modErrorLog.ErrorLogWrite("ERR", "GetInputTick: " + ex.Message);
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

                    modSqlDB.checkSQLDatabase("songs");
                    modSqlDB.checkSQLDatabase("structure");
                    modSqlDB.checkSQLDatabase("news");
                    modSqlDB.checkSQLDatabase("playlist");

                    // displayCaption.BackColor = vbGreen
                    // displayCaption.Caption = "ON"
                }
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "checkDatabaseIdle: " + ex.Message);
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

                        modSqlDB.CloseConnection("songs", false);
                        modSqlDB.CloseConnection("structure", false);
                        modSqlDB.CloseConnection("news", false);
                        modSqlDB.CloseConnection("playlist", false);

                        // displayCaption.BackColor = vbRed
                        // displayCaption.Caption = "OFF"
                    }
                }
                else
                {
                    checkDatabaseIdle(displayCaption);
                }
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "checkIdle: " + ex.Message);
            }
        }
    }
}

