
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_RDS
    {
        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        setLanguageCommon_Hungarian();
                        //setLanguageRDS_Hungarian
                        break;
                    default:
                        setLanguageCommon_English();
                        //setLanguageRDS_English
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        private static void setLanguageCommon_Hungarian()
        {
            // TODO: Implementation needed
        }

        private static void setLanguageCommon_English()
        {
            // TODO: Implementation needed
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // TODO: Implementation needed
        }
    }
}

