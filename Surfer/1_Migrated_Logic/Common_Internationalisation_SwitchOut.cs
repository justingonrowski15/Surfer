
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_SwitchOut
    {
        public static string[] sysCaptions_switchout_log = new string[41];
        public static string[] sysCaptions_switchout_expression = new string[31];
        public static string[] sysCaptions_switchout_warning = new string[21];

        public static void setLanguage(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        modCommon_Internationalisation.setLanguageCommon_Hungarian();
                        setLanguageSwitchOut_Hungarian();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_Hungarian();
                        modCommon_Internationalisation_Permissions.setLanguagePermissions_Hungarian();
                        break;
                    default:
                        modCommon_Internationalisation.setLanguageCommon_English();
                        setLanguageSwitchOut_English();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_English();
                        modCommon_Internationalisation_Permissions.setLanguagePermissions_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                modCommon_ErrorLog.ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageSwitchOut_English()
        {
            try
            {
                sysCaptions_switchout_log[0] = "Starting Player";
                sysCaptions_switchout_log[1] = "";
                sysCaptions_switchout_log[2] = "Stop player";
                sysCaptions_switchout_log[3] = "Start program manually";
                sysCaptions_switchout_log[4] = "Application started";
                sysCaptions_switchout_log[5] = "Signal from satellite";
                sysCaptions_switchout_log[6] = "Check local window";
                sysCaptions_switchout_log[7] = "*Switch program kapcsolása";
                sysCaptions_switchout_log[8] = "Start program";
                sysCaptions_switchout_log[9] = "No connection with Player";
                sysCaptions_switchout_log[10] = "*Az átkapcsolás helyi műsorra befejeződött";
                sysCaptions_switchout_log[11] = "*Az átkapcsolás külső műsorra befejeződött";
                sysCaptions_switchout_log[12] = "Reload timing data";
                sysCaptions_switchout_log[13] = "Attempt to reconnect Player";
                sysCaptions_switchout_log[14] = "Not existing serial port";
                sysCaptions_switchout_log[15] = "*Átkapcsolás helyi műsorra indítása";
                sysCaptions_switchout_log[16] = "*Átkapcsolás külső műsorra indítása";
                sysCaptions_switchout_log[17] = "Timing activated";
                sysCaptions_switchout_log[18] = "Timing inactivated";
                sysCaptions_switchout_log[19] = "ORM xml diszpé letöltése";
                sysCaptions_switchout_log[20] = "ORM: paralell port command %(var1) arrived on register %(var2)";
                sysCaptions_switchout_log[21] = "ORM: file load into playlist";
                sysCaptions_switchout_log[22] = "ORM: closest block %(var1) is too far %(var2)";
                sysCaptions_switchout_log[23] = "ORM: closest block is %(var1) (%(var2))";
                sysCaptions_switchout_log[24] = "ORM: no items is this block";
                sysCaptions_switchout_log[25] = "ORM: playlist for %(var1) loaded";
                sysCaptions_switchout_log[26] = "ORM: total blocks: %(var1)";
                sysCaptions_switchout_log[27] = "ORM: total items: %(var1)";
                sysCaptions_switchout_log[28] = "ORM: preparing block for play";
                sysCaptions_switchout_log[29] = "ORM: item started";
                sysCaptions_switchout_log[30] = "ORM: Play PFL";
                sysCaptions_switchout_log[31] = "ORM: DTMF recognizer command arrived";

                sysCaptions_switchout_warning[1] = "*Nem megfelelő owner beállítás";
                sysCaptions_switchout_warning[2] = "*Nem megfelelő InputMaxVolume beállítás";
                sysCaptions_switchout_warning[3] = "*Állítsa be a megfelelő értékeket az AdminTools programban!";
                sysCaptions_switchout_warning[4] = "Please specify radio in ORM settings";

                sysCaptions_switchout_expression[0] = "Local program";
                sysCaptions_switchout_expression[1] = "External program";
                sysCaptions_switchout_expression[2] = "SwitchOver";
                sysCaptions_switchout_expression[3] = "*Lekapcsolás neve";
                sysCaptions_switchout_expression[6] = "Next local program";
                sysCaptions_switchout_expression[7] = "Next external program";
                sysCaptions_switchout_expression[8] = "%(var1) s";
                sysCaptions_switchout_expression[11] = "Volume position by timer table";
                sysCaptions_switchout_expression[12] = "Activate timer";
                sysCaptions_switchout_expression[13] = "Start Player on local";
                sysCaptions_switchout_expression[14] = "Stop Player on external";
                sysCaptions_switchout_expression[16] = "RS232 test";
                sysCaptions_switchout_expression[17] = "ORM test";
                sysCaptions_switchout_expression[18] = "Max. block distance";
                sysCaptions_switchout_expression[19] = "Buffer soundbyte";
                sysCaptions_switchout_expression[20] = "Status registers";
                sysCaptions_switchout_expression[21] = "Inverse commands";
                sysCaptions_switchout_expression[22] = "Serial port";
            }
            catch (Exception ex)
            {
                modCommon_ErrorLog.ErrorLogWrite("ERR", "setLanguageSwitchOut_English: " + ex.Message);
            }
        }

        public static void setLanguageSwitchOut_Hungarian()
        {
            try
            {
                sysCaptions_switchout_log[0] = "Player lejátszás indítása";
                sysCaptions_switchout_log[1] = "";
                sysCaptions_switchout_log[2] = "Player lejátszás megállítása";
                sysCaptions_switchout_log[3] = "Műsor indítása kézzel";
                sysCaptions_switchout_log[4] = "Program elindult";
                sysCaptions_switchout_log[5] = "Vezérlés műholdról";
                sysCaptions_switchout_log[6] = "Helyi ablak ellenőrzése";
                sysCaptions_switchout_log[7] = "Műsor kapcsolása";
                sysCaptions_switchout_log[8] = "Műsor indítása";
                sysCaptions_switchout_log[9] = "Nincs kapcsolat a Playerrel";
                sysCaptions_switchout_log[10] = "Az átkapcsolás helyi műsorra befejeződött";
                sysCaptions_switchout_log[11] = "Az átkapcsolás külső műsorra befejeződött";
                sysCaptions_switchout_log[12] = "Időzítések újraolvasása";
                sysCaptions_switchout_log[13] = "Újracsatlakozási kísérlet a Playerhez";
                sysCaptions_switchout_log[14] = "Nem létező soros port";
                sysCaptions_switchout_log[15] = "Átkapcsolás helyi műsorra indítása";
                sysCaptions_switchout_log[16] = "Átkapcsolás külső műsorra indítása";
                sysCaptions_switchout_log[17] = "Időzítés aktiválva";
                sysCaptions_switchout_log[18] = "Időzítés inaktiválva";
                sysCaptions_switchout_log[19] = "ORM: xml diszpé letöltése";
                sysCaptions_switchout_log[20] = "ORM: párhuzamos port parancs %(var1) érkezett a %(var2) regiszterre";
                sysCaptions_switchout_log[21] = "ORM: fájl betöltése műsorlistába";
                sysCaptions_switchout_log[22] = "ORM: a legközelebbi blokk (%(var1)) túl távol helyezkedik el (%(var2))";
                sysCaptions_switchout_log[23] = "ORM: a legközelebbi blokk %(var1) (%(var2))";
                sysCaptions_switchout_log[24] = "ORM: a blokk üres";
                sysCaptions_switchout_log[25] = "ORM: a %(var1) napra szóló műsorlista beolvasva";
                sysCaptions_switchout_log[26] = "ORM: összesen %(var1) db blokk";
                sysCaptions_switchout_log[27] = "ORM: összesen %(var1) db hanganyag";
                sysCaptions_switchout_log[28] = "ORM: műsorlista előkészítése lejátszásra";
                sysCaptions_switchout_log[29] = "ORM: tétel elindult";
                sysCaptions_switchout_log[30] = "ORM: belehallgatás indítása";
                sysCaptions_switchout_log[31] = "ORM: DTMF recognizer parancs érkezett";

                sysCaptions_switchout_warning[1] = "Nem megfelelő owner beállítás";
                sysCaptions_switchout_warning[2] = "Nem megfelelő InputMaxVolume beállítás";
                sysCaptions_switchout_warning[3] = "Állítsa be a megfelelő értékeket az AdminTools programban!";
                sysCaptions_switchout_warning[4] = "Állítsa be a radiót az ORM beállításokban";

                sysCaptions_switchout_expression[0] = "Helyi műsor";
                sysCaptions_switchout_expression[1] = "Külső műsor";
                sysCaptions_switchout_expression[2] = "Lekapcsolás";
                sysCaptions_switchout_expression[3] = "Lekapcsolás neve";
                sysCaptions_switchout_expression[6] = "Következő helyi műsor";
                sysCaptions_switchout_expression[7] = "Következő külső műsor";
                sysCaptions_switchout_expression[8] = "%(var1) mp";
                sysCaptions_switchout_expression[11] = "Lekapcsolások a táblázat alapján";
                sysCaptions_switchout_expression[12] = "Időzítő aktiválása";
                sysCaptions_switchout_expression[13] = "Player indítása helyi kapcsolásnál";
                sysCaptions_switchout_expression[14] = "Player stop külső kapcsolásnál";
                sysCaptions_switchout_expression[16] = "RS232 teszt";
                sysCaptions_switchout_expression[17] = "ORM teszt";
                sysCaptions_switchout_expression[18] = "Max. blokk távolság";
                sysCaptions_switchout_expression[19] = "Kitöltő hanganyag";
                sysCaptions_switchout_expression[20] = "Státusz regiszter";
                sysCaptions_switchout_expression[21] = "Inverz parancsok";
                sysCaptions_switchout_expression[22] = "Soros port";
            }
            catch (Exception ex)
            {
                modCommon_ErrorLog.ErrorLogWrite("ERR", "setLanguageSwitchOut_Hungarian: " + ex.Message);
            }
        }

        public static void setLanguageCaptions()
        {
            try
            {
                // UI logic removed - business logic only
            }
            catch (Exception ex)
            {
                modCommon_ErrorLog.ErrorLogWrite("ERR", "setLanguageCaptions: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_SwitchOut()
        {
            try
            {
                if (modCommon_Internationalisation.xmlLanguageArray_ID == null || modCommon_Internationalisation.xmlLanguageArray_ID.Length == 0)
                {
                    return;
                }

                for (int i = 0; i < modCommon_Internationalisation.xmlLanguageArray_ID.Length; i++)
                {
                    string thisKey = modCommon_Internationalisation.xmlLanguageArray_ID[i].Length >= 7 
                        ? modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(0, 7) 
                        : "";
                    
                    int thisID = 0;
                    if (modCommon_Internationalisation.xmlLanguageArray_ID[i].Length >= 10)
                    {
                        string idPart = modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(8, Math.Min(3, modCommon_Internationalisation.xmlLanguageArray_ID[i].Length - 8));
                        thisID = modCommon_Numeric.checkNumeric(idPart);
                    }

                    switch (thisKey)
                    {
                        case "swi_log":
                            if (thisID < sysCaptions_switchout_log.Length)
                                sysCaptions_switchout_log[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                            break;
                        case "swi_exp":
                            if (thisID < sysCaptions_switchout_expression.Length)
                                sysCaptions_switchout_expression[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                            break;
                        case "swi_wrn":
                            if (thisID < sysCaptions_switchout_warning.Length)
                                sysCaptions_switchout_warning[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                modCommon_ErrorLog.ErrorLogWrite("ERR", "fetchLanguageArray_SwitchOut: " + ex.Message);
            }
        }
    }
}

