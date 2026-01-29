
using System;
using System.Linq;

namespace Surfer.Core.LegacyLogic
{
    public static class ModCommonInternationalisationCopy
    {
        public static string[] SysCaptionsCopyWarning = new string[11];
        public static string[] SysCaptionsCopyQuestion = new string[11];
        public static string[] SysCaptionsCopyExpression = new string[11];

        public static void SetLanguage(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        ModCommonInternationalisation.SetLanguageCommonHungarian();
                        SetLanguageCopyHungarian();
                        break;
                    default:
                        ModCommonInternationalisation.SetLanguageCommonEnglish();
                        SetLanguageCopyEnglish();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogging.ErrorLogWrite("ERR", $"setLanguage: {ex.Message}");
            }
        }

        public static void SetLanguageCopyEnglish()
        {
            try
            {
                SysCaptionsCopyExpression[1] = "Source folder";
                SysCaptionsCopyExpression[2] = "Select a Voice category";
                SysCaptionsCopyExpression[3] = "Select files you want to copy";
            }
            catch (Exception ex)
            {
                ErrorLogging.ErrorLogWrite("ERR", $"setLanguageCopy_English: {ex.Message}");
            }
        }

        public static void SetLanguageCopyHungarian()
        {
            try
            {
                SysCaptionsCopyExpression[1] = "Forrás mappa";
                SysCaptionsCopyExpression[2] = "Válasszon Voice kategóriát";
                SysCaptionsCopyExpression[3] = "Válassza ki a másolandó fájlokat!";
            }
            catch (Exception ex)
            {
                ErrorLogging.ErrorLogWrite("ERR", $"setLanguageCopy_Hungarian: {ex.Message}");
            }
        }

        public static void SetCaptionsCopy()
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorLogging.ErrorLogWrite("ERR", $"setCaptionsCopy: {ex.Message}");
            }
        }

        public static void FetchLanguageArrayCopy()
        {
            try
            {
                if (ModCommonInternationalisation.XmlLanguageArrayID == null || 
                    ModCommonInternationalisation.XmlLanguageArrayID.Length == 0)
                {
                    return;
                }

                for (int i = 0; i < ModCommonInternationalisation.XmlLanguageArrayID.Length; i++)
                {
                    string thisKey = ModCommonInternationalisation.XmlLanguageArrayID[i].Length >= 7 
                        ? ModCommonInternationalisation.XmlLanguageArrayID[i].Substring(0, 7) 
                        : string.Empty;
                    
                    int thisID = 0;
                    if (ModCommonInternationalisation.XmlLanguageArrayID[i].Length >= 10)
                    {
                        string idPart = ModCommonInternationalisation.XmlLanguageArrayID[i].Substring(8, 3);
                        thisID = Utilities.CheckNumeric(idPart);
                    }

                    switch (thisKey)
                    {
                        case "cpy_wrn":
                            if (thisID < SysCaptionsCopyWarning.Length)
                            {
                                SysCaptionsCopyWarning[thisID] = ModCommonInternationalisation.XmlLanguageArrayText[i];
                            }
                            break;
                        case "cpy_qst":
                            if (thisID < SysCaptionsCopyQuestion.Length)
                            {
                                SysCaptionsCopyQuestion[thisID] = ModCommonInternationalisation.XmlLanguageArrayText[i];
                            }
                            break;
                        case "cpy_exp":
                            if (thisID < SysCaptionsCopyExpression.Length)
                            {
                                SysCaptionsCopyExpression[thisID] = ModCommonInternationalisation.XmlLanguageArrayText[i];
                            }
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogging.ErrorLogWrite("ERR", $"fetchLanguageArray_Copy: {ex.Message}");
            }
        }
    }
}

