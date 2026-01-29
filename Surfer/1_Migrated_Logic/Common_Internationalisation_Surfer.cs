```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_Surfer
    {
        public static string[] sysCaptions_surfer_start = new string[31];
        public static string[] sysCaptions_surfer_warning = new string[41];
        public static string[] sysCaptions_surfer_question = new string[41];
        public static string[] sysCaptions_surfer_expression = new string[71];

        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        modCommon_Internationalisation.setLanguageCommon_Hungarian();
                        setLanguageSurfer_Hungarian();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_Hungarian();
                        modCommon_Internationalisation_MusicScheduler.setLanguageMusicScheduler_Hungarian();
                        break;
                    default:
                        modCommon_Internationalisation.setLanguageCommon_English();
                        setLanguageSurfer_English();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_English();
                        modCommon_Internationalisation_MusicScheduler.setLanguageMusicScheduler_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                modCommon_ErrorLogging.ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageSurfer_English()
        {
            try
            {
                sysCaptions_surfer_start[1] = "List of performers ...";
                sysCaptions_surfer_start[2] = "List of style ...";
                sysCaptions_surfer_start[3] = "List of category ...";
                sysCaptions_surfer_start[4] = "List of languages ...";
                sysCaptions_surfer_start[5] = "List of tempo ...";
                sysCaptions_surfer_start[6] = "List of publisher ...";
                sysCaptions_surfer_start[7] = "List of authors ...";
                sysCaptions_surfer_start[8] = "List of songs ...";
                sysCaptions_surfer_start[9] = "Wav folders ...";
                sysCaptions_surfer_start[10] = "List of jingles ...";
                sysCaptions_surfer_start[11] = "CLX groups ...";
                sysCaptions_surfer_start[12] = "CLX pictures ...";
                sysCaptions_surfer_start[13] = "CLX RDS ...";
                sysCaptions_surfer_start[14] = "List of CLX ...";
                sysCaptions_surfer_start[15] = "List of voices ...";
                sysCaptions_surfer_start[16] = "";
                sysCaptions_surfer_start[17] = "Closing databases ...";
                sysCaptions_surfer_start[18] = "Loading other settings ...";
                sysCaptions_surfer_start[19] = "";
                sysCaptions_surfer_start[20] = "Starting Surfer ...";
                sysCaptions_surfer_start[21] = "Opening database";
                sysCaptions_surfer_start[22] = "Loading permissions";
                sysCaptions_surfer_start[23] = "Loading Jingle cart";
                sysCaptions_surfer_start[24] = "Loading Voice recorder";
                sysCaptions_surfer_start[25] = "Loading FadeEditor";

                sysCaptions_surfer_question[0] = "";
                sysCaptions_surfer_question[1] = "Would you like to reset points in selected track?";
                sysCaptions_surfer_question[2] = "Are you sure you want to delete the selected item from FadeEditor?";
                sysCaptions_surfer_question[3] = "Would you like to move dropin to track?";
                sysCaptions_surfer_question[4] = "";
                sysCaptions_surfer_question[5] = "";
                sysCaptions_surfer_question[6] = "";
                sysCaptions_surfer_question[7] = "";
                sysCaptions_surfer_question[8] = "";
                sysCaptions_surfer_question[9] = "";
                sysCaptions_surfer_question[10] = "";

                sysCaptions_surfer_expression[0] = "";
                sysCaptions_surfer_expression[1] = "Search";
                sysCaptions_surfer_expression[2] = "Advanced search";
                sysCaptions_surfer_expression[3] = "Last modified";
                sysCaptions_surfer_expression[4] = "State";
                sysCaptions_surfer_expression[5] = "";

                sysCaptions_surfer_expression[10] = "only today";
                sysCaptions_surfer_expression[11] = "last";
                sysCaptions_surfer_expression[12] = "title";
                sysCaptions_surfer_expression[13] = "length";
                sysCaptions_surfer_expression[14] = "modify";
                sysCaptions_surfer_expression[15] = "Total";
                sysCaptions_surfer_expression[16] = "item";
                sysCaptions_surfer_expression[17] = "no results";
                sysCaptions_surfer_expression[18] = "Folder";
                sysCaptions_surfer_expression[20] = "proporc.";
                sysCaptions_surfer_expression[21] = "performer";
                sysCaptions_surfer_expression[22] = "song";
                sysCaptions_surfer_expression[23] = "min. %(var1) minutes max: %(var2) minutes";
                sysCaptions_surfer_expression[24] = "Rövidítés (max 4)";
                sysCaptions_surfer_expression[25] = "Rövid infóban";
                sysCaptions_surfer_expression[26] = "%(var1). group";
                sysCaptions_surfer_expression[27] = "Type";
                sysCaptions_surfer_expression[28] = "RDS text";
            }
            catch (Exception ex)
            {
                modCommon_ErrorLogging.ErrorLogWrite("ERR", "setLanguageSurfer_English: " + ex.Message);
            }
        }

        public static void setLanguageSurfer_Hungarian()
        {
            try
            {
                sysCaptions_surfer_start[1] = "Előadók lista ...";
                sysCaptions_surfer_start[2] = "Stílus lista ...";
                sysCaptions_surfer_start[3] = "Kategória lista ...";
                sysCaptions_surfer_start[4] = "Nyelv lista ...";
                sysCaptions_surfer_start[5] = "Tempó lista ...";
                sysCaptions_surfer_start[6] = "Kiadó lista ...";
                sysCaptions_surfer_start[7] = "Szerző lista ...";
                sysCaptions_surfer_start[8] = "Dal lista ...";
                sysCaptions_surfer_start[9] = "Mp3 mappák ...";
                sysCaptions_surfer_start[10] = "Szignál lista ...";
                sysCaptions_surfer_start[11] = "CLX kategóriák ...";
                sysCaptions_surfer_start[12] = "CLX képek ...";
                sysCaptions_surfer_start[13] = "CLX RDS ...";
                sysCaptions_surfer_start[14] = "CLX lista ...";
                sysCaptions_surfer_start[15] = "Voice lista ...";
                sysCaptions_surfer_start[16] = "";
                sysCaptions_surfer_start[17] = "Adatbázisok lezárása ...";
                sysCaptions_surfer_start[18] = "Egyéb beállítások lekérdezése ...";
                sysCaptions_surfer_start[19] = "";
                sysCaptions_surfer_start[20] = "Program indítása ...";
                sysCaptions_surfer_start[21] = "Adatbázisok beolvasása";
                sysCaptions_surfer_start[22] = "Jogosultságok lekérdezése";
                sysCaptions_surfer_start[23] = "Jingle cart betöltése";
                sysCaptions_surfer_start[24] = "Voice recorder betöltése";
                sysCaptions_surfer_start[25] = "FadeEditor betöltése";

                sysCaptions_surfer_warning[0] = "";
                sysCaptions_surfer_warning[1] = "";
                sysCaptions_surfer_warning[2] = "";
                sysCaptions_surfer_warning[3] = "Ehhez a művelethez törölje a meglévő kihalkítási pontokat a track2-hez tartozó intervallumban";
                sysCaptions_surfer_warning[4] = "Ehhez a művelethez törölje a meglévő kihalkítási pontokat a dropIn-hez tartozó intervallumban";
                sysCaptions_surfer_warning[5] = "Mozgatáshoz kapcsolja ki a loop-ot!";
                sysCaptions_surfer_warning[6] = "A TRACK1-t nem lehet lecserélni!";
                sysCaptions_surfer_warning[7] = "";
                sysCaptions_surfer_warning[8] = "Szerkesztéshez kapcsolja ki a loop-ot!";
                sysCaptions_surfer_warning[9] = "A dropIn a tartományon kívül van!";
                sysCaptions_surfer_warning[10] = "CLX alá nem helyezhető dropIn!";
                sysCaptions_surfer_warning[11] = "Törléshez kapcsolja ki a loop-ot!";
                sysCaptions_surfer_warning[12] = "TRACK1 nem törölhető";

                sysCaptions_surfer_question[0] = "";
                sysCaptions_surfer_question[1] = "Alaphelyzetre állítja a halkítási pontokat?";
                sysCaptions_surfer_question[2] = "Biztos törli a keverőablakból?";
                sysCaptions_surfer_question[3] = "Áthelyezi a track-be?";
                sysCaptions_surfer_question[4] = "";
                sysCaptions_surfer_question[5] = "";
                sysCaptions_surfer_question[6] = "";
                sysCaptions_surfer_question[7] = "";
                sysCaptions_surfer_question[8] = "";
                sysCaptions_surfer_question[9] = "";
                sysCaptions_surfer_question[10] = "";

                sysCaptions_surfer_expression[0] = "";
                sysCaptions_surfer_expression[1] = "Keresés";
                sysCaptions_surfer_expression[2] = "Részletes kereső";
                sysCaptions_surfer_expression[3] = "Utolsó módosítás";
                sysCaptions_surfer_expression[4] = "Státusz";
                sysCaptions_surfer_expression[5] = "";

                sysCaptions_surfer_expression[10] = "csak mai";
                sysCaptions_surfer_expression[11] = "utolsó";
                sysCaptions_surfer_expression[12] = "cím";
                sysCaptions_surfer_expression[13] = "hossz";
                sysCaptions_surfer_expression[14] = "módosítás";
                sysCaptions_surfer_expression[15] = "Összesen";
                sysCaptions_surfer_expression[16] = "tétel";
                sysCaptions_surfer_expression[17] = "Nincs találat";
                sysCaptions_surfer_expression[18] = "Mappa";
                sysCaptions_surfer_expression[20] = "arány";
                sysCaptions_surfer_expression[21] = "előadó";
                sysCaptions_surfer_expression[22] = "dal";
                sysCaptions_surfer_expression[23] = "min. %(var1) perc max: %(var2) perc";
                sysCaptions_surfer_expression[24] = "Rövidítés (max 4)";
                sysCaptions_surfer_expression[25] = "Rövid infóban";
                sysCaptions_surfer_expression[26] = "%(var1). csoport";
                sysCaptions_surfer_expression[27] = "Típus";
                sysCaptions_surfer_expression[28] = "RDS szöveg";
            }
            catch (Exception ex)
            {
                modCommon_ErrorLogging.ErrorLogWrite("ERR", "setLanguageSurfer_Hungarian: " + ex.Message);
            }
        }

        public static void setCaptionsSoundBrowserInSurfer()
        {
            try
            {
            }
            catch (Exception ex)
            {
                modCommon_ErrorLogging.ErrorLogWrite("ERR", "setCaptionsSoundBrowserInSurfer: " + ex.Message);
            }
        }

        public static void setLanguageCaptions_SoundBrowserAccordingToSettings(object callerForm)
        {
            try
            {
            }
            catch (Exception ex)
            {
                modCommon_ErrorLogging.ErrorLogWrite("ERR", "setLanguageCaptions_SoundBrowserAccordingToSettings: " + ex.Message);
            }
        }

        public static void setLanguageCaptions_SoundBrowser(object callerForm)
        {
            try
            {
            }
            catch (Exception ex)
            {
                modCommon_ErrorLogging.ErrorLogWrite("ERR", "setLanguageCaptions_SoundBrowser: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_Surfer()
        {
            try
            {
                int i;
                string thisKey;
                int thisID;

                if (modCommon_Internationalisation.xmlLanguageArray_ID == null)
                {
                    return;
                }

                for (i = 0; i < modCommon_Internationalisation.xmlLanguageArray_ID.Length; i++)
                {
                    if (modCommon_Internationalisation.xmlLanguageArray_ID[i].Length < 7)
                        continue;

                    thisKey = modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(0, 7);
                    
                    string idPart = "";
                    if (modCommon_Internationalisation.xmlLanguageArray_ID[i].Length >= 11)
                    {
                        idPart = modCommon_Internationalisation.xmlLanguageArray_ID[i].Substring(8, Math.Min(3, modCommon_Internationalisation.xmlLanguageArray_ID[i].Length - 8));
                    }
                    
                    thisID = modCommon_Utilities.checkNumeric(idPart);

                    switch (thisKey)
                    {
                        case "srf_sta":
                            if (thisID < sysCaptions_surfer_start.Length)
                                sysCaptions_surfer_start[thisID] = modCommon_Internationalisation.xmlLanguageArray_Text[i];
                            break;

                        case "srf_wrn":
                            if (thisID
