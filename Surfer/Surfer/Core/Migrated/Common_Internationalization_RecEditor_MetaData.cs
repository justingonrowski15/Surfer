
using System;
using Surfer.Core.Common;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalization_RecEditor_MetaData
    {
        public static string[] sysCaptions_receditor_expression = new string[41];
        public static string[] sysCaptions_receditor_warning = new string[41];
        public static string[] sysCaptions_receditor_question = new string[41];

        public static void setLanguageRecEditor(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        setLanguageRecEditor_Hungarian();
                        break;
                    default:
                        setLanguageRecEditor_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageRecEditor: " + ex.Message);
            }
        }

        public static void setLanguageRecEditor_English()
        {
            try
            {
                sysCaptions_receditor_warning[0] = "";

                sysCaptions_receditor_question[0] = "Are you sure you want to close without saving?";
                sysCaptions_receditor_question[1] = "Are you sure you want to overwrite: ";
                sysCaptions_receditor_question[2] = "Save selection to new file";

                sysCaptions_receditor_expression[0] = "";
                sysCaptions_receditor_expression[1] = "Sound title";
                sysCaptions_receditor_expression[2] = "(Category: all voices)";
                sysCaptions_receditor_expression[3] = "NO";

                sysCaptions_receditor_expression[10] = "kijelölés eleje";
                sysCaptions_receditor_expression[11] = "kijelölés vége";
                sysCaptions_receditor_expression[12] = "kijelölés hossza";
                sysCaptions_receditor_expression[13] = "teljes hossz";
                sysCaptions_receditor_expression[14] = "Please specify title";

                sysCaptions_receditor_expression[15] = "new recording";
                sysCaptions_receditor_expression[16] = "continue recording";

                sysCaptions_receditor_expression[17] = "Effects";
                sysCaptions_receditor_expression[18] = "Markers";

                sysCaptions_receditor_expression[20] = "Volume";
                sysCaptions_receditor_expression[21] = "Silence";
                sysCaptions_receditor_expression[22] = "EQ";
                sysCaptions_receditor_expression[23] = "Tempo";

                sysCaptions_receditor_expression[24] = "Normalize";

                sysCaptions_receditor_expression[25] = "Change tempo";
                sysCaptions_receditor_expression[26] = "Current length";
                sysCaptions_receditor_expression[27] = "Needed length";

                sysCaptions_receditor_expression[28] = "Instert silence";
                sysCaptions_receditor_expression[29] = "Trim silence";
                sysCaptions_receditor_expression[30] = "volume";
                sysCaptions_receditor_expression[31] = "min. length";

                sysCaptions_receditor_expression[32] = "presets";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageRecEditor_English: " + ex.Message);
            }
        }

        public static void setLanguageRecEditor_Hungarian()
        {
            try
            {
                sysCaptions_receditor_warning[0] = "";

                sysCaptions_receditor_question[0] = "Bezárja anélkül, hogy mentené a hanganyagot?";
                sysCaptions_receditor_question[1] = "Felülírja a hanganyagot: ";
                sysCaptions_receditor_question[2] = "Kijelölt rész másolása új hanganyagba";

                sysCaptions_receditor_expression[0] = "";
                sysCaptions_receditor_expression[1] = "Hanganyag címe";
                sysCaptions_receditor_expression[2] = "(Kategória: minden voice)";
                sysCaptions_receditor_expression[3] = "NEM";

                sysCaptions_receditor_expression[10] = "kijelölés eleje";
                sysCaptions_receditor_expression[11] = "kijelölés vége";
                sysCaptions_receditor_expression[12] = "kijelölés hossza";
                sysCaptions_receditor_expression[13] = "teljes hossz";
                sysCaptions_receditor_expression[14] = "Kérlek, nevezd el a hanganyagot!";

                sysCaptions_receditor_expression[15] = "új felvétel";
                sysCaptions_receditor_expression[16] = "felvétel folytatása";

                sysCaptions_receditor_expression[17] = "Effektek";
                sysCaptions_receditor_expression[18] = "Markerek";

                sysCaptions_receditor_expression[20] = "Hangerő";
                sysCaptions_receditor_expression[21] = "Szünet";
                sysCaptions_receditor_expression[22] = "Hangszín";
                sysCaptions_receditor_expression[23] = "Tempó";

                sysCaptions_receditor_expression[24] = "Normalizál";

                sysCaptions_receditor_expression[25] = "Tempó változtatása";
                sysCaptions_receditor_expression[26] = "Jelenlegi hossz";
                sysCaptions_receditor_expression[27] = "Szükséges hossz";

                sysCaptions_receditor_expression[28] = "Szünet beszúrása";
                sysCaptions_receditor_expression[29] = "Szünet törlése";
                sysCaptions_receditor_expression[30] = "hangerő";
                sysCaptions_receditor_expression[31] = "min. hossz";

                sysCaptions_receditor_expression[32] = "presetek";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageRecEditor_Hungarian: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_Recorder()
        {
            try
            {
                if (modCommon_Internationalization_Application.xmlLanguageArray_ID == null || 
                    modCommon_Internationalization_Application.xmlLanguageArray_ID.Length == 0)
                {
                    return;
                }

                for (int i = 0; i < modCommon_Internationalization_Application.xmlLanguageArray_ID.Length; i++)
                {
                    string xmlID = modCommon_Internationalization_Application.xmlLanguageArray_ID[i];
                    if (string.IsNullOrEmpty(xmlID) || xmlID.Length < 9)
                        continue;

                    string thisKey = xmlID.Substring(0, Math.Min(7, xmlID.Length));
                    string idPart = xmlID.Length >= 11 ? xmlID.Substring(8, 3) : xmlID.Substring(8);
                    int thisID = modCommon_Functions.checkNumeric(idPart);

                    switch (thisKey)
                    {
                        case "rec_exp":
                            if (thisID < sysCaptions_receditor_expression.Length)
                                sysCaptions_receditor_expression[thisID] = modCommon_Internationalization_Application.xmlLanguageArray_Text[i];
                            break;
                        case "rec_wrn":
                            if (thisID < sysCaptions_receditor_warning.Length)
                                sysCaptions_receditor_warning[thisID] = modCommon_Internationalization_Application.xmlLanguageArray_Text[i];
                            break;
                        case "rec_qst":
                            if (thisID < sysCaptions_receditor_question.Length)
                                sysCaptions_receditor_question[thisID] = modCommon_Internationalization_Application.xmlLanguageArray_Text[i];
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "fetchLanguageArray_Recorder: " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            modCommon_Functions.ErrorLogWrite(level, message);
        }
    }
}

