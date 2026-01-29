
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommonInternationalization_ImportSimpleDB
    {
        public static void setLanguage(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        setLanguageCommon_Hungarian();
                        break;
                    
                    default:
                        setLanguageCommon_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "setLanguage: " + ex.Message);
            }
        }

        private static void setLanguageCommon_Hungarian()
        {
            // TODO: Implement setLanguageCommon_Hungarian
            throw new NotImplementedException("setLanguageCommon_Hungarian not yet implemented");
        }

        private static void setLanguageCommon_English()
        {
            // TODO: Implement setLanguageCommon_English
            throw new NotImplementedException("setLanguageCommon_English not yet implemented");
        }

        private static void ErrorLogWrite(string category, string message)
        {
            // TODO: Implement ErrorLogWrite
            throw new NotImplementedException("ErrorLogWrite not yet implemented");
        }
    }
}

