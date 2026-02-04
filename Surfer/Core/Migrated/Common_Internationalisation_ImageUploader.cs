
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_ImageUploader
    {
        public static string[] sysCaptions_uploader_log = new string[11];
        public static string[] sysCaptions_uploader_warning = new string[11];
        public static string[] sysCaptions_uploader_question = new string[11];
        public static string[] sysCaptions_uploader_expression = new string[11];

        public static void setLanguage(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        modCommon_Internationalisation.setLanguageCommon_Hungarian();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_Hungarian();
                        modCommon_Internationalisation_Permissions.setLanguagePermissions_Hungarian();
                        setLanguageImageUploader_Hungarian();
                        break;
                    default:
                        modCommon_Internationalisation.setLanguageCommon_English();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_English();
                        modCommon_Internationalisation_Permissions.setLanguagePermissions_English();
                        setLanguageImageUploader_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageImageUploader_English()
        {
            try
            {
                // log
                sysCaptions_uploader_log[1] = "*Célkönyvtár beállítása...";
                sysCaptions_uploader_log[2] = "*Kép feltöltése...";
                sysCaptions_uploader_log[3] = "*FTP csatlakoztatva...";
                sysCaptions_uploader_log[4] = "*Célkönyvtár lekérdezve...";
                sysCaptions_uploader_log[5] = "*Célkönyvtár beállítva...";
                sysCaptions_uploader_log[6] = "*A fájl sikeresen feltöltve";
                sysCaptions_uploader_log[7] = "*Nem sikerült a feltöltés";
                sysCaptions_uploader_log[8] = "*FTP kapcsolat bontva";

                // warning
                sysCaptions_uploader_warning[1] = "*A kép feltöltő programot nem a News programokból hívta meg\nAdja meg a hír ID-ját";
                sysCaptions_uploader_warning[2] = "*Nincs internet kapcsolat.\nPróbálja meg később a feltöltést";

                // question
                sysCaptions_uploader_question[1] = "*Kép feltöltése az FTP-re: %(var1) \nfájl: %(var2)";

                // expression
                sysCaptions_uploader_expression[1] = "*Kép kiválasztása a hírhez: %(var1) képfájl: %(var2)";
                sysCaptions_uploader_expression[2] = "*ID megadása";
                sysCaptions_uploader_expression[3] = "Upload image";
                sysCaptions_uploader_expression[4] = "New upload";
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", "setLanguageImageUploader_English: " + ex.Message);
            }
        }

        public static void setLanguageImageUploader_Hungarian()
        {
            try
            {
                // log
                sysCaptions_uploader_log[1] = "Célkönyvtár beállítása...";
                sysCaptions_uploader_log[2] = "Kép feltöltése...";
                sysCaptions_uploader_log[3] = "FTP csatlakoztatva...";
                sysCaptions_uploader_log[4] = "Célkönyvtár lekérdezve...";
                sysCaptions_uploader_log[5] = "Célkönyvtár beállítva...";
                sysCaptions_uploader_log[6] = "A fájl sikeresen feltöltve";
                sysCaptions_uploader_log[7] = "Nem sikerült a feltöltés";
                sysCaptions_uploader_log[8] = "FTP kapcsolat bontva";

                // warning
                sysCaptions_uploader_warning[1] = "A kép feltöltő programot nem a News programokból hívta meg\nAdja meg a hír ID-ját";
                sysCaptions_uploader_warning[2] = "Nincs internet kapcsolat.\nPróbálja meg később a feltöltést";

                // question
                sysCaptions_uploader_question[1] = "Kép feltöltése az FTP-re: %(var1) \nfájl: %(var2)";

                // expression
                sysCaptions_uploader_expression[1] = "Kép kiválasztása a hírhez: %(var1) képfájl: %(var2)";
                sysCaptions_uploader_expression[2] = "ID megadása";
                sysCaptions_uploader_expression[3] = "Kép feltöltése";
                sysCaptions_uploader_expression[4] = "Új feltöltés";
                sysCaptions_uploader_expression[5] = "";
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", "setLanguageImageUploader_Hungarian: " + ex.Message);
            }
        }

        public static void setCaptionsImageUploader()
        {
            try
            {
                // UI logic removed - form caption setting would be handled in presentation layer
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", "setCaptionsImageUploader: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_ImageUploader()
        {
            try
            {
                long i;
                string thisKey;
                long thisID;

                if (modCommon_Internationalisation.xmlLanguageArray_ID != null)
                {
                    for (i = 0; i < modCommon_Internationalisation.xmlLanguageArray_ID.Length; i++)
                    {
                        if (modCommon_Internationalisation.xmlLanguageArray_ID[i].Length >= 9)
                        {
                            thisKey = modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(0, 7);
                            string idPart = modCommon_Internationalisation.xmlLanguageArray_ID[i].Length >= 9 
                                ? modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(8, Math.Min(3, modCommon_Internationalisation.xmlLanguageArray_ID[i].Length - 8))
                                : "0";
                            thisID = modCommon.checkNumeric(idPart);

                            switch (thisKey)
                            {
                                case "upl_log":
                                    if (thisID <= sysCaptions_uploader_log.Length - 1)
                                        sysCaptions_uploader_log[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                    break;
                                case "upl_wrn":
                                    if (thisID <= sysCaptions_uploader_warning.Length - 1)
                                        sysCaptions_uploader_warning[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                    break;
                                case "upl_qst":
                                    if (thisID <= sysCaptions_uploader_question.Length - 1)
                                        sysCaptions_uploader_question[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                    break;
                                case "upl_exp":
                                    if (thisID <= sysCaptions_uploader_expression.Length - 1)
                                        sysCaptions_uploader_expression[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                                    break;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                modCommon.ErrorLogWrite("ERR", "fetchLanguageArray_ImageUploader: " + ex.Message);
            }
        }
    }
}

