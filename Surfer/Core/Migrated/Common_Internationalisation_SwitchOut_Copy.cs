
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_SwitchOut_Copy
    {
        public static string[] sysCaptions_switchoutcopy_expression = new string[21];

        public static void setLanguage(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        modCommon_Internationalisation.setLanguageCommon_Hungarian();
                        setLanguageSwitchOutCopy_Hungarian();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_Hungarian();
                        break;
                    default:
                        modCommon_Internationalisation.setLanguageCommon_English();
                        setLanguageSwitchOutCopy_English();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageSwitchOutCopy_English()
        {
            try
            {
                sysCaptions_switchoutcopy_expression[1] = "To copy";
                sysCaptions_switchoutcopy_expression[2] = "Remote path";
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "setLanguageSwitchOutCopy_English: " + ex.Message);
            }
        }

        public static void setLanguageSwitchOutCopy_Hungarian()
        {
            try
            {
                sysCaptions_switchoutcopy_expression[1] = "Másolni";
                sysCaptions_switchoutcopy_expression[2] = "Távoli elérési út";
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "setLanguageSwitchOutCopy_Hungarian: " + ex.Message);
            }
        }

        public static void setLanguageCaptions()
        {
            try
            {
                // UI logic omitted - form references removed
                // Original: frm42SwitchOutCopy.cmdTabSelect(0).Caption = UCase(sysCaptions_common_expression(111))
                // Original: frm42SwitchOutCopy.cmdTabSelect(1).Caption = UCase(sysCaptions_common_expression(77))
                // Original: frm42SwitchOutCopy.cmdTabSelect(2).Caption = UCase(sysCaptions_common_expression(108))
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "setLanguageSwitchOutCopy_Hungarian: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_SwitchOutCopy()
        {
            try
            {
                // Empty method body
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("ERR", "fetchLanguageArray_SwitchOutCopy: " + ex.Message);
            }
        }
    }
}

