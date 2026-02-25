
using System;
using Microsoft.Data.SqlClient;
using Surfer.Services;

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
            try
            {
                // Use I18nService to set Hungarian language (index 0)
                I18nService.LanguageIndex = 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setLanguageCommon_Hungarian: {ex.Message}");
            }
        }

        private static void setLanguageCommon_English()
        {
            try
            {
                // Use I18nService to set English language (index 1)
                I18nService.LanguageIndex = 1;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setLanguageCommon_English: {ex.Message}");
            }
        }

        private static void ErrorLogWrite(string category, string message)
        {
            try
            {
                // Use SoundBrowserErrorLog for error logging
                SoundBrowserErrorLog.ErrorLogWrite(category, message);
            }
            catch
            {
                // Last resort: write to console if logging fails
                Console.WriteLine($"[{category}] {message}");
            }
        }
    }
}

