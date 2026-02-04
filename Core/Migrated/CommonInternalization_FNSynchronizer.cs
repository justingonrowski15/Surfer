
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommonInternalization_FNSynchronizer
    {
        public static string[] sysMessages_fnsynchronizer_question = new string[21];

        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        modCommonInternalization.setLanguageCommon_Hungarian();
                        setLanguageFNSynchronizer_Hungarian();
                        break;
                    default:
                        modCommonInternalization.setLanguageCommon_English();
                        setLanguageFNSynchronizer_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogging.ErrorLogWrite("PLAYER-ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageFNSynchronizer_English()
        {
            try
            {
                // *******************************************************************************
                // *** INTERACTION question English
                // *******************************************************************************
                sysMessages_fnsynchronizer_question[0] = "FNSynchronizer is already running !";
            }
            catch (Exception ex)
            {
                ErrorLogging.ErrorLogWrite("ERR", "setLanguageFNSynchronizer_English: " + ex.Message);
            }
        }

        public static void setLanguageFNSynchronizer_Hungarian()
        {
            try
            {
                // *******************************************************************************
                // *** INTERACTION question Hungarian
                // *******************************************************************************
                sysMessages_fnsynchronizer_question[0] = "Már fut az FNSynchronizer program!";
            }
            catch (Exception ex)
            {
                ErrorLogging.ErrorLogWrite("ERR", "setLanguageFNSynchronizer_Hungarian: " + ex.Message);
            }
        }
    }
}

