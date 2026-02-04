
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_Multi
    {
        public static string[] sysCaptions_multi_warning = new string[11];
        public static string[] sysCaptions_multi_question = new string[11];
        public static string[] sysCaptions_multi_expression = new string[11];

        public static void setLanguage(int Index)
        {
            try
            {
                // inner language
                
                //Debug.Print "inner language: " & Index
                
                switch (Index)
                {
                    case 0:
                        setLanguageCommon_Hungarian();
                        setLanguageMulti_Hungarian();
                        setLanguageMetadata_Hungarian();
                        setLanguagePermissions_Hungarian();
                        break;
                        
                    default:
                        setLanguageCommon_English();
                        setLanguageMulti_English();
                        setLanguageMetadata_English();
                        setLanguagePermissions_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageMulti_English()
        {
            try
            {
                //question
                sysCaptions_multi_question[1] = "";
                sysCaptions_multi_question[2] = "*Biztos kilép a Player programokból?";
                sysCaptions_multi_question[3] = "";
                sysCaptions_multi_question[4] = "";
                sysCaptions_multi_question[5] = "";
                
                //warning
                sysCaptions_multi_warning[1] = "";
                sysCaptions_multi_warning[2] = "";
                sysCaptions_multi_warning[3] = "";
                sysCaptions_multi_warning[4] = "";
                sysCaptions_multi_warning[5] = "";
                
                //expression
                sysCaptions_multi_expression[1] = "All stations";
                sysCaptions_multi_expression[2] = "";
                sysCaptions_multi_expression[3] = "";
                sysCaptions_multi_expression[4] = "";
                sysCaptions_multi_expression[5] = "";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageMulti_English: " + ex.Message);
            }
        }

        public static void setLanguageMulti_Hungarian()
        {
            try
            {
                //question
                sysCaptions_multi_question[1] = "";
                sysCaptions_multi_question[2] = "Biztos kilép a Player programokból?";
                sysCaptions_multi_question[3] = "";
                sysCaptions_multi_question[4] = "";
                sysCaptions_multi_question[5] = "";
                
                //warning
                sysCaptions_multi_warning[1] = "";
                sysCaptions_multi_warning[2] = "";
                sysCaptions_multi_warning[3] = "";
                sysCaptions_multi_warning[4] = "";
                sysCaptions_multi_warning[5] = "";
                
                //expression
                sysCaptions_multi_expression[1] = "Minden rádió";
                sysCaptions_multi_expression[2] = "";
                sysCaptions_multi_expression[3] = "";
                sysCaptions_multi_expression[4] = "";
                sysCaptions_multi_expression[5] = "";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageMulti_Hungarian: " + ex.Message);
            }
        }

        public static void setCaptionsMultiPlayer()
        {
            try
            {
                // UI logic removed - handled in presentation layer
                // Original code referenced frm42Multi form controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCaptionsMultiPlayer: " + ex.Message);
            }
        }

        public static void setCaptions_Calendar()
        {
            try
            {
                // UI logic removed - handled in presentation layer
                // Original code referenced frmCalendar form controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCaptions_Calendar: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_Multi()
        {
            try
            {
                int i;
                string thisKey;
                int thisID;
                
                if (modCommon_Internationalisation.xmlLanguageArray_ID == null)
                {
                    // Array is null, nothing to process
                }
                else
                {
                    for (i = 0; i < modCommon_Internationalisation.xmlLanguageArray_ID.Length; i++)
                    {
                        if (modCommon_Internationalisation.xmlLanguageArray_ID[i].Length >= 7)
                        {
                            thisKey = modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(0, 7);
                            
                            if (modCommon_Internationalisation.xmlLanguageArray_ID[i].Length >= 11)
                            {
                                thisID = checkNumeric(modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(8, 3));
                            }
                            else
                            {
                                thisID = 0;
                            }
                            
                            switch (thisKey)
                            {
                                case "mul_wrn":
                                    if (thisID <= sysCaptions_multi_warning.Length - 1)
                                        sysCaptions_multi_warning[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                    break;
                                    
                                case "mul_qst":
                                    if (thisID <= sysCaptions_multi_question.Length - 1)
                                        sysCaptions_multi_question[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                    break;
                                    
                                case "mul_exp":
                                    if (thisID <= sysCaptions_multi_expression.Length - 1)
                                        sysCaptions_multi_expression[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                    break;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "fetchLanguageArray_Multi: " + ex.Message);
            }
        }

        private static void setLanguageCommon_Hungarian()
        {
            // Placeholder - implemented in modCommon_Internationalisation
        }

        private static void setLanguageCommon_English()
        {
            // Placeholder - implemented in modCommon_Internationalisation
        }

        private static void setLanguageMetadata_Hungarian()
        {
            // Placeholder - implemented in modCommon_Internationalisation_Metadata
        }

        private static void setLanguageMetadata_English()
        {
            // Placeholder - implemented in modCommon_Internationalisation_Metadata
        }

        private static void setLanguagePermissions_Hungarian()
        {
            // Placeholder - implemented in modCommon_Internationalisation_Permissions
        }

        private static void setLanguagePermissions_English()
        {
            // Placeholder - implemented in modCommon_Internationalisation_Permissions
        }

        private static int checkNumeric(string value)
        {
            if (int.TryParse(value, out int result))
                return result;
            return 0;
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder - implemented in error logging module
        }
    }
}

