
using System;
using Microsoft.Data.SqlClient;
using Surfer.Core.Infrastructure;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_NonSurfer
    {
        public static int sSourceSelectedIndex;

        public static void trackerAction_CreateCommandAndSendToApplication(string selCommand)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"trackerAction_CreateCommandAndSendToApplication: {ex.Message}");
            }
        }

        public static void Refresh_Categories(int Index, bool toForceRefreshDatabase)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Refresh_Categories: {ex.Message}");
            }
        }

        public static void Refresh_Database(int selectedIndex, bool toForceRefresh)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Refresh_Database: {ex.Message}");
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            ErrorLogger.Write(level, message);
        }
    }
}

