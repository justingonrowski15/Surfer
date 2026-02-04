
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommonInternationalisation_MusicScheduler
    {
        public static string[] sysMessages_selector_warning = new string[21];
        public static string[] sysMessages_selector_question = new string[11];
        public static string[] sysCaptions_selector_expression = new string[31];

        public static void setLanguageMusicScheduler_English()
        {
            try
            {
                sysMessages_selector_warning[0] = "MusicScheduler is already running !";
                sysMessages_selector_warning[1] = "Please select Style!";
                sysMessages_selector_warning[2] = "Please select tempo";
                sysMessages_selector_warning[3] = "Please select Language";
                sysMessages_selector_warning[4] = "Please select FIT value (1-10)";
                sysMessages_selector_warning[5] = "Please load or create new music structure!";
                sysMessages_selector_warning[6] = "Can't find PlaylistEditor!";
                sysMessages_selector_warning[7] = "Can't find PlaylistEditor receiver.";
                sysMessages_selector_warning[8] = "Invalid radio data";
                sysMessages_selector_warning[9] = "Can't play song!";
                sysMessages_selector_warning[10] = "Please add a title to music structure!";
                sysMessages_selector_warning[11] = "Please choose the music structure!";
                sysMessages_selector_warning[12] = "Please specify: is this song available in Player (Yes/No)";
                sysMessages_selector_warning[13] = "Please specify: is this song enabled in automatic scheduling (Yes/No)";
                sysMessages_selector_warning[14] = "Please select category";
                sysMessages_selector_warning[15] = "Please load or create new music structure!";
                sysMessages_selector_warning[16] = "You must save actual clock structure first!";
                sysMessages_selector_warning[17] = "Please select one or more songs!" + Environment.NewLine + "CTRL + items in list";
                sysMessages_selector_warning[18] = "Missing values in music scheduler!";
                sysMessages_selector_warning[19] = "Song position: ";

                sysMessages_selector_question[0] = "Do You want to delete jingle group from selected clock?";
                sysMessages_selector_question[1] = "The structure already exists. Do you want to overwrite it?";
                sysMessages_selector_question[2] = "Do You want to delete music structure?";
                sysMessages_selector_question[3] = "Do You want to change songs selected songs data?";
                sysMessages_selector_question[4] = "Do You want to delete selected jingles from group?";
                sysMessages_selector_question[5] = "Do You want to delete selected songs from HIT category?";
                sysMessages_selector_question[6] = "Do You want to remove selected songs from database?";

                sysCaptions_selector_expression[1] = "Exporting %(var1).th clock";
                sysCaptions_selector_expression[2] = "Clocks";
                sysCaptions_selector_expression[3] = "Category settings";
                sysCaptions_selector_expression[4] = "Grouping - songs";
                sysCaptions_selector_expression[5] = "Grouping - jingles";
                sysCaptions_selector_expression[6] = "Create new music structure";
                sysCaptions_selector_expression[7] = "Structures:";
                sysCaptions_selector_expression[8] = "Save music structure";
                sysCaptions_selector_expression[9] = "Save music structure as ...";
                sysCaptions_selector_expression[10] = "Load music structure";
                sysCaptions_selector_expression[11] = "Please select music structure: ";
                sysCaptions_selector_expression[12] = "(%var1). clock";
                sysCaptions_selector_expression[13] = "Song max. frequency";
                sysCaptions_selector_expression[14] = "Performer max. frequency";
                sysCaptions_selector_expression[15] = "Deviation from yesterday";
                sysCaptions_selector_expression[16] = "Abbrev.";
                sysCaptions_selector_expression[17] = "*Szignálok az órában";
                sysCaptions_selector_expression[18] = "cnt";
                sysCaptions_selector_expression[19] = "not in Player";
                sysCaptions_selector_expression[20] = "SELECTED: ";
                sysCaptions_selector_expression[21] = "Automatic selection";
                sysCaptions_selector_expression[22] = "Not in automatic selection";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageMusicScheduler_English: " + ex.Message);
            }
        }

        public static void setLanguageMusicScheduler_Hungarian()
        {
            try
            {
                sysMessages_selector_warning[0] = "Már fut a program!";
                sysMessages_selector_warning[1] = "Válassza ki a stílust";
                sysMessages_selector_warning[2] = "Válassza ki a tempót";
                sysMessages_selector_warning[3] = "Válassza ki a nyelvet";
                sysMessages_selector_warning[4] = "Válassza ki a FIT értéket (1-10)";
                sysMessages_selector_warning[5] = "Készítsen el vagy töltsön be egy meglévő struktúrát!";
                sysMessages_selector_warning[6] = "Nem találom a PlaylistEditort!";
                sysMessages_selector_warning[7] = "Nem találom az Editor fogadó felületét.";
                sysMessages_selector_warning[8] = "Hibás rádió adatok";
                sysMessages_selector_warning[9] = "A hanganyagot nem sikerül lejátszani!";
                sysMessages_selector_warning[10] = "Nevezze el a struktúrát!";
                sysMessages_selector_warning[11] = "Válasszon a struktúrák közül!";
                sysMessages_selector_warning[12] = "Válassza ki, hogy szerepelhet- a Player listában (Igen/Nem)";
                sysMessages_selector_warning[13] = "Válassza ki, hogy engedélyezett-e (Igen/Nem)";
                sysMessages_selector_warning[14] = "Válasszon ki egy kategóriát";
                sysMessages_selector_warning[16] = "Óraváltás előtt mentse el az aktuális óra struktúráját!";
                sysMessages_selector_warning[17] = "Válassza ki az változtatni kívánt dalokat!" + Environment.NewLine + "kiválasztás: CTRL + dal a listában";
                sysMessages_selector_warning[18] = "Hiányosak a beállítások zenei struktúrában";
                sysMessages_selector_warning[19] = "Dal sorrend: ";

                sysMessages_selector_question[0] = "Törli a szignálcsoportot az órából?";
                sysMessages_selector_question[1] = "A megadott néven már létezik struktúra, felülírja?";
                sysMessages_selector_question[2] = "Biztos törli a struktúrát?";
                sysMessages_selector_question[3] = "Biztos megváltoztatja a dalok adatait?";
                sysMessages_selector_question[4] = "Törli a kiválasztott szignálokat a csoportból?";
                sysMessages_selector_question[5] = "Törli a kiválasztott dalokat a kiemelt csoportból?";
                sysMessages_selector_question[6] = "Törli a kiválasztott dalokat az adatbázisból?";

                sysCaptions_selector_expression[1] = "%(var1). óra struktúra exportálása";
                sysCaptions_selector_expression[2] = "Szempontok";
                sysCaptions_selector_expression[3] = "Kategória beállítások";
                sysCaptions_selector_expression[4] = "Csoportosítás - dalok";
                sysCaptions_selector_expression[5] = "Csoportosítás - szignálok";
                sysCaptions_selector_expression[6] = "Új zenei struktúra mentése";
                sysCaptions_selector_expression[7] = "A struktúra megnevezése:";
                sysCaptions_selector_expression[8] = "Struktúra mentése";
                sysCaptions_selector_expression[9] = "Struktúra mentése másként";
                sysCaptions_selector_expression[10] = "Struktúra beolvasása";
                sysCaptions_selector_expression[11] = "Válasszon struktúrát: ";
                sysCaptions_selector_expression[12] = "(%var1). óra";
                sysCaptions_selector_expression[13] = "Dal max. gyakoriság";
                sysCaptions_selector_expression[14] = "Előadó max. gyako.";
                sysCaptions_selector_expression[15] = "Eltérés a tegnapitól";
                sysCaptions_selector_expression[16] = "Rövidítés";
                sysCaptions_selector_expression[17] = "Szignálok az órában";
                sysCaptions_selector_expression[18] = "darab";
                sysCaptions_selector_expression[19] = "Tiltás listában";
                sysCaptions_selector_expression[20] = "KIVÁLASZTVA: ";
                sysCaptions_selector_expression[21] = "Automatikus szerkesztésben";
                sysCaptions_selector_expression[22] = "Nem szerkeszthető";
                sysCaptions_selector_expression[23] = "";
                sysCaptions_selector_expression[24] = "";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageMusicScheduler_Hungarian: " + ex.Message);
            }
        }

        public static void setCaptionsMusicScheduler()
        {
            try
            {
                // UI operations removed - business logic only
                // This method would require refactoring to separate UI concerns
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCaptionsMusicScheduler: " + ex.Message);
            }
        }

        public static void setCaptionsSaveHourStructure()
        {
            try
            {
                // UI operations removed - business logic only
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setCaptionsSaveHourStructure: " + ex.Message);
            }
        }

        public static void fetchLanguageArray_MusicScheduler()
        {
            try
            {
                if (modCommonInternationalisation.xmlLanguageArray_ID == null || modCommonInternationalisation.xmlLanguageArray_ID.Length == 0)
                {
                    return;
                }

                for (int i = 0; i < modCommonInternationalisation.xmlLanguageArray_ID.Length; i++)
                {
                    string thisKey = modCommonInternationalisation.xmlLanguageArray_ID[i].Length >= 7 
                        ? modCommonInternationalisation.xmlLanguageArray_ID[i].Substring(0, 7) 
                        : "";
                    
                    int thisID = 0;
                    if (modCommonInternationalisation.xmlLanguageArray_ID[i].Length >= 10)
                    {
                        string idPart = modCommonInternationalisation.xmlLanguageArray_ID[i].Substring(8, 3);
                        thisID = modCommon.checkNumeric(idPart);
                    }

                    switch (thisKey)
                    {
                        case "mus_wrn":
                            if (thisID < sysMessages_selector_warning.Length)
                                sysMessages_selector_warning[thisID] = modCommonInternationalisation.xmlLanguageArray_Text[i];
                            break;
                        case "mus_qst":
                            if (thisID < sysMessages_selector_question.Length)
                                sysMessages_selector_question[thisID] = modCommonInternationalisation.xmlLanguageArray_Text[i];
                            break;
                        case "mus_exp":
                            if (thisID < sysCaptions_selector_expression.Length)
                                sysCaptions_selector_expression[thisID] = modCommonInternationalisation.xmlLanguageArray_Text[i];
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "fetchLanguageArray_MusicScheduler: " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            modCommon.ErrorLogWrite(level, message);
        }
    }
}

