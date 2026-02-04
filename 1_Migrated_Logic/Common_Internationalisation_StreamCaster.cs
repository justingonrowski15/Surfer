
using System;
using System.Linq;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_StreamCaster
    {
        public static string[] sysCaptions_streamcaster_log = new string[21];
        public static string[] sysCaptions_streamcaster_warning = new string[21];
        public static string[] sysCaptions_streamcaster_question = new string[21];
        public static string[] sysCaptions_streamcaster_expression = new string[31];

        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        modCommon_Internationalisation.setLanguageCommon_Hungarian();
                        setLanguageStreamCaster_Hungarian();
                        break;
                    default:
                        modCommon_Internationalisation.setLanguageCommon_English();
                        setLanguageStreamCaster_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                modCommon_Error.ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageStreamCaster_English()
        {
            try
            {
                // log
                sysCaptions_streamcaster_log[1] = "Attempt streaming...";
                sysCaptions_streamcaster_log[2] = "Couldn't start recording";
                sysCaptions_streamcaster_log[3] = "Couldn't start encoding";
                sysCaptions_streamcaster_log[4] = "Couldn't setup connection with server";
                sysCaptions_streamcaster_log[5] = "Attempt streaming stop..";
                sysCaptions_streamcaster_log[6] = "Streaming stopped OK";
                sysCaptions_streamcaster_log[7] = "Reconnect";
                sysCaptions_streamcaster_log[8] = "The encoder died!";
                sysCaptions_streamcaster_log[9] = "The server connection died!";
                sysCaptions_streamcaster_log[10] = "Disabled title";
                sysCaptions_streamcaster_log[11] = "Application started";

                // question
                sysCaptions_streamcaster_question[1] = "Would you like to save changes?";

                // warning
                sysCaptions_streamcaster_warning[1] = "Kilépés előtt állítsa le a streamelést!";

                // expression
                sysCaptions_streamcaster_expression[1] = "radio";
                sysCaptions_streamcaster_expression[2] = "web page";
                sysCaptions_streamcaster_expression[3] = "description";
                sysCaptions_streamcaster_expression[4] = "genre";
                sysCaptions_streamcaster_expression[5] = "server";
                sysCaptions_streamcaster_expression[6] = "public";
                sysCaptions_streamcaster_expression[7] = "reconnect";
                sysCaptions_streamcaster_expression[8] = "auto start";
                sysCaptions_streamcaster_expression[9] = "device";
                sysCaptions_streamcaster_expression[10] = "input";
                sysCaptions_streamcaster_expression[11] = "bitrate";
                sysCaptions_streamcaster_expression[12] = "RDS file";
                sysCaptions_streamcaster_expression[13] = "restart";
            }
            catch (Exception ex)
            {
                modCommon_Error.ErrorLogWrite("ERR", "setLanguageStreamCaster_English: " + ex.Message);
            }
        }

        public static void setLanguageStreamCaster_Hungarian()
        {
            try
            {
                // log
                sysCaptions_streamcaster_log[1] = "Attempt streaming...";
                sysCaptions_streamcaster_log[2] = "Couldn't start recording";
                sysCaptions_streamcaster_log[3] = "Couldn't start encoding";
                sysCaptions_streamcaster_log[4] = "Couldn't setup connection with server";
                sysCaptions_streamcaster_log[5] = "Attempt streaming stop..";
                sysCaptions_streamcaster_log[6] = "Streaming stopped OK";
                sysCaptions_streamcaster_log[7] = "Újracsatlakozás";
                sysCaptions_streamcaster_log[8] = "The encoder died!";
                sysCaptions_streamcaster_log[9] = "The server connection died!";
                sysCaptions_streamcaster_log[10] = "Disabled title";
                sysCaptions_streamcaster_log[11] = "Az alkalmazás elindult";
                sysCaptions_streamcaster_log[12] = "";
                sysCaptions_streamcaster_log[13] = "";
                sysCaptions_streamcaster_log[14] = "";
                sysCaptions_streamcaster_log[15] = "";
                sysCaptions_streamcaster_log[16] = "";
                sysCaptions_streamcaster_log[17] = "";
                sysCaptions_streamcaster_log[18] = "";
                sysCaptions_streamcaster_log[19] = "";
                sysCaptions_streamcaster_log[20] = "";

                // question
                sysCaptions_streamcaster_question[1] = "Menti a beállításokat?";

                // warning
                sysCaptions_streamcaster_warning[1] = "Kilépés előtt állítsa le a streamelést!";

                // expression
                sysCaptions_streamcaster_expression[1] = "rádió neve";
                sysCaptions_streamcaster_expression[2] = "holnap címe";
                sysCaptions_streamcaster_expression[3] = "leírás";
                sysCaptions_streamcaster_expression[4] = "stílus";
                sysCaptions_streamcaster_expression[5] = "szerver";
                sysCaptions_streamcaster_expression[6] = "publikus";
                sysCaptions_streamcaster_expression[7] = "újracsatlakozás";
                sysCaptions_streamcaster_expression[8] = "automatikus indítás";
                sysCaptions_streamcaster_expression[9] = "hangkártya";
                sysCaptions_streamcaster_expression[10] = "bemenet";
                sysCaptions_streamcaster_expression[11] = "bitráta";
                sysCaptions_streamcaster_expression[12] = "RDS  fájl";
                sysCaptions_streamcaster_expression[13] = "újraindítás";
                sysCaptions_streamcaster_expression[14] = "";
                sysCaptions_streamcaster_expression[15] = "";
                sysCaptions_streamcaster_expression[16] = "";
                sysCaptions_streamcaster_expression[17] = "";
                sysCaptions_streamcaster_expression[18] = "";
                sysCaptions_streamcaster_expression[19] = "";
                sysCaptions_streamcaster_expression[20] = "";
            }
            catch (Exception ex)
            {
                modCommon_Error.ErrorLogWrite("ERR", "setLanguageStreamCaster_Hungarian: " + ex.Message);
            }
        }

        public static void setCaptionsStreamCaster()
        {
            try
            {
                for (int i = 0; i <= 3; i++)
                {
                    // UI logic removed - form references excluded per requirements
                    // Business logic: Caption assignments would be handled by presentation layer
                }
            }
            catch (Exception ex)
            {
                modCommon_Error.ErrorLogWrite("ERR", "setCaptionsStreamCaster: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_StreamCaster()
        {
            try
            {
                long thisID;
                string thisKey;

                if (modCommon_Internationalisation.xmlLanguageArray_ID == null || 
                    modCommon_Internationalisation.xmlLanguageArray_ID.Length == 0)
                {
                    return;
                }

                for (int i = 0; i < modCommon_Internationalisation.xmlLanguageArray_ID.Length; i++)
                {
                    string idValue = modCommon_Internationalisation.xmlLanguageArray_ID[i];
                    
                    if (idValue.Length >= 7)
                    {
                        thisKey = idValue.Substring(0, 7);
                        
                        if (idValue.Length >= 10)
                        {
                            thisID = modCommon_Functions.checkNumeric(idValue.Substring(8, Math.Min(3, idValue.Length - 8)));
                        }
                        else
                        {
                            thisID = 0;
                        }

                        switch (thisKey)
                        {
                            case "cas_log":
                                if (thisID < sysCaptions_streamcaster_log.Length)
                                    sysCaptions_streamcaster_log[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                break;
                            case "cas_wrn":
                                if (thisID < sysCaptions_streamcaster_warning.Length)
                                    sysCaptions_streamcaster_warning[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                break;
                            case "cas_qst":
                                if (thisID < sysCaptions_streamcaster_question.Length)
                                    sysCaptions_streamcaster_question[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                break;
                            case "cas_exp":
                                if (thisID < sysCaptions_streamcaster_expression.Length)
                                    sysCaptions_streamcaster_expression[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                break;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                modCommon_Error.ErrorLogWrite("ERR", "fetchLanguageArray_StreamCaster: " + ex.Message);
            }
        }
    }
}

