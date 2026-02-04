
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_StationCheck
    {
        public static string[] sysCaptions_stationcheck_warning = new string[21];
        public static string[] sysCaptions_stationcheck_question = new string[11];
        public static string[] sysCaptions_stationcheck_expression = new string[31];

        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        setLanguageCommon_Hungarian();
                        setLanguageStationCheck_Hungarian();
                        setLanguageMetadata_Hungarian();
                        setLanguagePermissions_Hungarian();
                        break;
                    default:
                        setLanguageCommon_English();
                        setLanguageStationCheck_English();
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

        public static void setLanguageStationCheck_English()
        {
            try
            {
                sysCaptions_stationcheck_expression[1] = "Auto start";
                sysCaptions_stationcheck_expression[2] = "radio (short)";
                sysCaptions_stationcheck_expression[3] = "radio (full)";
                sysCaptions_stationcheck_expression[4] = "%(var1) minutes";
                sysCaptions_stationcheck_expression[5] = "total: %(var1) G free: %(var2) G %(var3)";
                sysCaptions_stationcheck_expression[6] = "";
                sysCaptions_stationcheck_expression[7] = "";
                sysCaptions_stationcheck_expression[8] = "";
                sysCaptions_stationcheck_expression[9] = "";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageStationCheck_English: " + ex.Message);
            }
        }

        public static void setLanguageStationCheck_Hungarian()
        {
            try
            {
                sysCaptions_stationcheck_expression[1] = "Auto indítás";
                sysCaptions_stationcheck_expression[2] = "rádió (rév.)";
                sysCaptions_stationcheck_expression[3] = "rádió (telj.)";
                sysCaptions_stationcheck_expression[4] = "%(var1) perc";
                sysCaptions_stationcheck_expression[5] = "összesen: %(var1) G szabad: %(var2) G %(var3)";
                sysCaptions_stationcheck_expression[6] = "";
                sysCaptions_stationcheck_expression[7] = "";
                sysCaptions_stationcheck_expression[8] = "";
                sysCaptions_stationcheck_expression[9] = "";
                sysCaptions_stationcheck_expression[10] = "";
                sysCaptions_stationcheck_expression[11] = "";
                sysCaptions_stationcheck_expression[12] = "";
                sysCaptions_stationcheck_expression[13] = "";
                sysCaptions_stationcheck_expression[14] = "";
                sysCaptions_stationcheck_expression[15] = "";
                sysCaptions_stationcheck_expression[16] = "";
                sysCaptions_stationcheck_expression[17] = "";
                sysCaptions_stationcheck_expression[18] = "";
                sysCaptions_stationcheck_expression[19] = "";
                sysCaptions_stationcheck_question[0] = "";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageStationCheck_Hungarian: " + ex.Message);
            }
        }

        public static void setCaptionsStationCheck1()
        {
            try
            {
                // UI manipulation removed - business logic only
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCaptionsStationCheck: " + ex.Message);
            }
        }

        public static void setCaptionsStationCheck2()
        {
            try
            {
                // UI manipulation removed - business logic only
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCaptionsStationCheck2: " + ex.Message);
            }
        }

        public static void setCaptionsStationCheck3()
        {
            try
            {
                // UI manipulation removed - business logic only
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCaptionsStationCheck3: " + ex.Message);
            }
        }

        public static void setCaptionsStationCheck4()
        {
            try
            {
                // UI manipulation removed - business logic only
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCaptionsStationCheck4: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_StationCheck()
        {
            try
            {
                long i;
                string thisKey;
                long thisID;

                if (xmlLanguageArray_ID == null || xmlLanguageArray_ID.Length == 0)
                {
                    // Array is empty or null
                }
                else
                {
                    for (i = 0; i < xmlLanguageArray_ID.Length; i++)
                    {
                        if (xmlLanguageArray_ID[i].Length >= 9)
                        {
                            thisKey = xmlLanguageArray_ID[i].Substring(0, 7);
                            string idPart = xmlLanguageArray_ID[i].Length >= 10 
                                ? xmlLanguageArray_ID[i].Substring(8, Math.Min(3, xmlLanguageArray_ID[i].Length - 8)) 
                                : "";
                            thisID = checkNumeric(idPart);

                            switch (thisKey)
                            {
                                case "sta_wrn":
                                    if (thisID < sysCaptions_stationcheck_warning.Length)
                                        sysCaptions_stationcheck_warning[thisID] = xmlLanguageArray_Text[i];
                                    break;
                                case "sta_qst":
                                    if (thisID < sysCaptions_stationcheck_question.Length)
                                        sysCaptions_stationcheck_question[thisID] = xmlLanguageArray_Text[i];
                                    break;
                                case "sta_exp":
                                    if (thisID < sysCaptions_stationcheck_expression.Length)
                                        sysCaptions_stationcheck_expression[thisID] = xmlLanguageArray_Text[i];
                                    break;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "fetchLanguageArray_StationCheck: " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Error logging implementation
        }

        private static long checkNumeric(string value)
        {
            if (long.TryParse(value, out long result))
                return result;
            return 0;
        }

        private static void setLanguageCommon_Hungarian()
        {
            // External method stub
        }

        private static void setLanguageMetadata_Hungarian()
        {
            // External method stub
        }

        private static void setLanguagePermissions_Hungarian()
        {
            // External method stub
        }

        private static void setLanguageCommon_English()
        {
            // External method stub
        }

        private static void setLanguageMetadata_English()
        {
            // External method stub
        }

        private static void setLanguagePermissions_English()
        {
            // External method stub
        }

        private static string[] xmlLanguageArray_ID;
        private static string[] xmlLanguageArray_Text;
    }
}

