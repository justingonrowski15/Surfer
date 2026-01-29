```csharp
using System;
using Surfer.Core.LegacyLogic.Common;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_SilenceDetector
    {
        public static string[] sysCaptions_silencedetector_log = new string[51];
        public static string[] sysCaptions_silencedetector_warning = new string[51];
        public static string[] sysCaptions_silencedetector_question = new string[51];
        public static string[] sysCaptions_silencedetector_expression = new string[51];

        public static void setLanguage(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        modCommon_Internationalisation.setLanguageCommon_Hungarian();
                        setLanguageSilenceDetector_Hungarian();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_Hungarian();
                        modCommon_Internationalisation_Permissions.setLanguagePermissions_Hungarian();
                        break;
                    default:
                        modCommon_Internationalisation.setLanguageCommon_English();
                        setLanguageSilenceDetector_English();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_English();
                        modCommon_Internationalisation_Permissions.setLanguagePermissions_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                modCommon_ErrorLogging.ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageSilenceDetector_English()
        {
            try
            {
                sysCaptions_silencedetector_log[1] = "Attempt start";
                sysCaptions_silencedetector_log[2] = "Already connecting...";
                sysCaptions_silencedetector_log[3] = "Attempt start detecting INPUT";
                sysCaptions_silencedetector_log[4] = "Stopped";
                sysCaptions_silencedetector_log[5] = "Application started";
                sysCaptions_silencedetector_log[6] = "Detected silence %(var1)% during %(var2) secs, alert action started";
                sysCaptions_silencedetector_log[7] = "Sound is back during %(var1)% secs, resumed";
                sysCaptions_silencedetector_log[8] = "Network loss";
                sysCaptions_silencedetector_log[9] = "Stream stopped... try restart in %(var1) secs";
                sysCaptions_silencedetector_log[10] = "Not playing";
                sysCaptions_silencedetector_log[11] = "Connecting...";
                sysCaptions_silencedetector_log[12] = "Can't play the stream... try again in  %(var1) secs";
                sysCaptions_silencedetector_log[13] = "Started %(var1)";
                sysCaptions_silencedetector_log[14] = "Couldn't start detecting INPUT";
                sysCaptions_silencedetector_log[15] = "INPUT detecting started";
                sysCaptions_silencedetector_log[16] = "Listening input";
                sysCaptions_silencedetector_log[17] = "Can't initialize recording device";
                sysCaptions_silencedetector_log[18] = "Can't initialize output device";
                sysCaptions_silencedetector_log[19] = "Output soundcard is %(var1)";
                sysCaptions_silencedetector_log[20] = "Input soundcard is %(var1)";
                sysCaptions_silencedetector_log[21] = "Listening stream";
                sysCaptions_silencedetector_log[22] = "Can't initialize ASIO";
                sysCaptions_silencedetector_log[23] = "Copying: %(var1)";
                sysCaptions_silencedetector_log[24] = "File is missing";
                sysCaptions_silencedetector_log[25] = "Change mode";
                sysCaptions_silencedetector_log[26] = "Alert in %(var1)";
                sysCaptions_silencedetector_log[27] = "Detected silence %(var1) during %(var2) secs, try restart stream first. Stream status: %(var3)";
                sysCaptions_silencedetector_log[28] = "Waiting for resume";
                sysCaptions_silencedetector_log[29] = "Resuming in %(var1)";

                sysCaptions_silencedetector_warning[1] = "Please enter valid url adress!";
                sysCaptions_silencedetector_warning[2] = "Invalid local files path";
                sysCaptions_silencedetector_warning[3] = "*A célmappa nem egyezhet meg a szerver mappával!";

                sysCaptions_silencedetector_expression[1] = "Local play from backup is not enabled";
                sysCaptions_silencedetector_expression[2] = "%(var1) mins";
                sysCaptions_silencedetector_expression[10] = "Silence Detector input settings";
                sysCaptions_silencedetector_expression[11] = "driver";
                sysCaptions_silencedetector_expression[12] = "soundcard";
                sysCaptions_silencedetector_expression[13] = "input";
                sysCaptions_silencedetector_expression[14] = "alert after";
                sysCaptions_silencedetector_expression[15] = "resume ";
                sysCaptions_silencedetector_expression[16] = "Load on startup";
                sysCaptions_silencedetector_expression[17] = "netradio";
                sysCaptions_silencedetector_expression[18] = "Netradio url settings";
                sysCaptions_silencedetector_expression[19] = "server";
                sysCaptions_silencedetector_expression[20] = "Netradio settings";
                sysCaptions_silencedetector_expression[21] = "restart after ";
                sysCaptions_silencedetector_expression[22] = "silent mode (no sound output)";
                sysCaptions_silencedetector_expression[23] = "Proxy server";
                sysCaptions_silencedetector_expression[24] = "Direct connection";
                sysCaptions_silencedetector_expression[25] = "[user:pass@]server:port";
                sysCaptions_silencedetector_expression[26] = "Alert email settings";
                sysCaptions_silencedetector_expression[27] = "email";
                sysCaptions_silencedetector_expression[28] = "Skype alert settings";
                sysCaptions_silencedetector_expression[30] = "Hold copy";
                sysCaptions_silencedetector_expression[31] = "Local path";
                sysCaptions_silencedetector_expression[32] = "auto restart";
            }
            catch (Exception ex)
            {
                modCommon_ErrorLogging.ErrorLogWrite("ERR", "setLanguageSilenceDetector_English: " + ex.Message);
            }
        }

        public static void setLanguageSilenceDetector_Hungarian()
        {
            try
            {
                sysCaptions_silencedetector_log[1] = "Indítási kísérlet";
                sysCaptions_silencedetector_log[2] = "Már csatlakozik...";
                sysCaptions_silencedetector_log[3] = "Bemenet figyelésének indítása";
                sysCaptions_silencedetector_log[4] = "Leállítva";
                sysCaptions_silencedetector_log[5] = "Program elindult";
                sysCaptions_silencedetector_log[6] = "Detected silence %(var1)% during %(var2) secs, alert action started";
                sysCaptions_silencedetector_log[7] = "Sound is back during %(var1)% secs, resumed";
                sysCaptions_silencedetector_log[8] = "Network loss";
                sysCaptions_silencedetector_log[9] = "Stream stopped... try restart in %(var1) secs";
                sysCaptions_silencedetector_log[10] = "Nincs lejátszás";
                sysCaptions_silencedetector_log[11] = "Csatlakozás...";
                sysCaptions_silencedetector_log[12] = "Nem lehet lejátszani a sztreamet... próbálkozom %(var1) másodperc múlva";
                sysCaptions_silencedetector_log[13] = "%(var1) elindult";
                sysCaptions_silencedetector_log[14] = "A bemeneti eszköz figyelése sikertelen";
                sysCaptions_silencedetector_log[15] = "Bemeneti eszköz figyelése elindult";
                sysCaptions_silencedetector_log[16] = "Bemenet figyelése";
                sysCaptions_silencedetector_log[17] = "Nem sikerült inicializálálni a bemeneti hangeszközt";
                sysCaptions_silencedetector_log[18] = "Nem sikerült inicializálálni a hangeszközt";
                sysCaptions_silencedetector_log[19] = "A kimenő hangkártya: %(var1)";
                sysCaptions_silencedetector_log[20] = "A bemeneti eszköz: %(var1)";
                sysCaptions_silencedetector_log[21] = "Stream figyelése";
                sysCaptions_silencedetector_log[22] = "Nem sikerült inicializálálni az ASIO eszközt";
                sysCaptions_silencedetector_log[23] = "Másolás: %(var1)";
                sysCaptions_silencedetector_log[24] = "A fájl hiányzik";
                sysCaptions_silencedetector_log[25] = "Üzemmód váltás";
                sysCaptions_silencedetector_log[26] = "Riasztás %(var1) múlva";
                sysCaptions_silencedetector_log[27] = "Detected silence %(var1) during %(var2) secs, try restart stream first. Stream status: %(var3)";
                sysCaptions_silencedetector_log[28] = "Waiting for resume";
                sysCaptions_silencedetector_log[29] = "Resuming in %(var1)";

                sysCaptions_silencedetector_warning[1] = "Adjon meg egy létező url címet!";
                sysCaptions_silencedetector_warning[2] = "A helyi lejátszás mappa nem található!";
                sysCaptions_silencedetector_warning[3] = "A célmappa nem egyezhet meg a szerver mappával!";

                sysCaptions_silencedetector_expression[1] = "A helyi lejátszás nincs engedélyezve";
                sysCaptions_silencedetector_expression[2] = "%(var1) perc";
                sysCaptions_silencedetector_expression[10] = "Silence Detector input settings";
                sysCaptions_silencedetector_expression[11] = "driver";
                sysCaptions_silencedetector_expression[12] = "eszköz";
                sysCaptions_silencedetector_expression[13] = "bemenet";
                sysCaptions_silencedetector_expression[14] = "riasztás";
                sysCaptions_silencedetector_expression[15] = "visszaáll ";
                sysCaptions_silencedetector_expression[16] = "Automatikus indítás";
                sysCaptions_silencedetector_expression[17] = "netradio";
                sysCaptions_silencedetector_expression[18] = "Netradio url beállítások";
                sysCaptions_silencedetector_expression[19] = "szerver";
                sysCaptions_silencedetector_expression[20] = "Netradio beállítások";
                sysCaptions_silencedetector_expression[21] = "újraindítás ";
                sysCaptions_silencedetector_expression[22] = "csendes üzemmód (nincs kimenő hang)";
                sysCaptions_silencedetector_expression[23] = "Proxy szerver";
                sysCaptions_silencedetector_expression[24] = "Direkt csatlakozás";
                sysCaptions_silencedetector_expression[25] = "[felhasznalo:jelszo]szerver:port";
                sysCaptions_silencedetector_expression[26] = "Email risztás beállítások";
                sysCaptions_silencedetector_expression[27] = "email";
                sysCaptions_silencedetector_expression[28] = "Skype riasztás beállítások";
                sysCaptions_silencedetector_expression[30] = "Másolás szüneteltetése";
                sysCaptions_silencedetector_expression[31] = "Helyi mappa";
                sysCaptions_silencedetector_expression[32] = "auto restart";
            }
            catch (Exception ex)
            {
                modCommon_ErrorLogging.ErrorLogWrite("ERR", "setLanguageSilenceDetector_Hungarian: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_SilenceDetector()
        {
            try
            {
                if (modCommon_Internationalisation.xmlLanguageArray_ID == null)
                {
                    return;
                }

                for (int i = 0; i < modCommon_Internationalisation.xmlLanguageArray_ID.Length; i++)
                {
                    string thisKey = modCommon_Internationalisation.xmlLanguageArray_ID[i].Length >= 7 
                        ? modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(0, 7) 
                        : string.Empty;
                    
                    int thisID = 0;
                    if (modCommon_Internationalisation.xmlLanguageArray_ID[i].Length >= 10)
                    {
                        string idPart = modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(8, 
                            Math.Min(3, modCommon_Internationalisation.xmlLanguageArray_ID[i].Length - 8));
                        thisID = modCommon_Utilities.checkNumeric(idPart);
                    }

                    switch (thisKey)
                    {
                        case "sil_log":
                            if (thisID < sysCaptions_silencedetector_log.Length)
                                sysCaptions_silencedetector_log[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                            break;
                        case "sil_wrn":
                            if (thisID < sysCaptions_silencedetector_warning.Length)
                                sysCaptions_silencedetector_warning[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                            break;
                        case "sil_qst":
                            if (thisID < sysCaptions_silencedetector_question.Length)
                                sysCaptions_silencedetector_question[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                            break;
                        case "sil_exp":
                            if (thisID < sysCaptions_silencedetector_expression.Length)
                                sysCaptions_silencedetector_expression[thisID] = modCommon_
