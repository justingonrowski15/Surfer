```csharp
using System;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalization_NewsOwn
    {
        public static string[] sysCaptions_news_warning = new string[61];
        public static string[] sysCaptions_news_question = new string[61];
        public static string[] sysCaptions_news_expression = new string[61];
        public static string[] sysCaptions_news_form = new string[51];
        public static string[] sysCaptions_news_dispo = new string[31];

        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        modCommon_Internationalization.setLanguageCommon_Hungarian();
                        setLanguageNews_Hungarian();
                        modMetadata_Internationalization.setLanguageMetadata_Hungarian();
                        modMusicScheduler_Internationalization.setLanguageMusicScheduler_Hungarian();
                        break;
                    default:
                        modCommon_Internationalization.setLanguageCommon_English();
                        setLanguageNews_English();
                        modMetadata_Internationalization.setLanguageMetadata_English();
                        modMusicScheduler_Internationalization.setLanguageMusicScheduler_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageNews_English()
        {
            try
            {
                // question english
                sysCaptions_news_question[0] = "Would you like to make a copy from selected news?";
                sysCaptions_news_question[1] = "Are you sure you want to delete selected news?";
                sysCaptions_news_question[2] = "news imported";
                sysCaptions_news_question[3] = "News list saved";
                sysCaptions_news_question[4] = "Összeítés készítése és mentése fájlba";
                sysCaptions_news_question[5] = "Are you sure you want to delete selected interview from news?";
                sysCaptions_news_question[6] = "Dispo is locked!\nWould You like to unlock?";
                sysCaptions_news_question[7] = "A hírhez interjú is tartozik!\nBlokkba helyezi az interjút is?";
                sysCaptions_news_question[8] = "Menti a hírt?";
                sysCaptions_news_question[9] = "This news has expired";
                sysCaptions_news_question[10] = "Would You like to place it into block?";
                sysCaptions_news_question[11] = "This news is valid from";
                sysCaptions_news_question[12] = "Yes = not archived dispo\nNo = archived dispo";
                sysCaptions_news_question[13] = "Are you sure you want to delete selected news from dispo?";
                sysCaptions_news_question[14] = "";
                sysCaptions_news_question[15] = "";
                sysCaptions_news_question[16] = "Are you sure you want to edit selected sound?";
                sysCaptions_news_question[17] = "Are you sure you want to delete selected sound?";
                sysCaptions_news_question[18] = "Teljes szöveg vagy szótöredék";
                sysCaptions_news_question[19] = "";
                sysCaptions_news_question[20] = "Are you sure you want to close dispo?";

                // warning english
                sysCaptions_news_warning[0] = "Please select news category first!";
                sysCaptions_news_warning[1] = "Please save dispo before You close News";
                sysCaptions_news_warning[2] = "Bezárás előtt mentse a diszpót";
                sysCaptions_news_warning[3] = "Please select newsreader first!";
                sysCaptions_news_warning[4] = "Please select newsreader first!";
                sysCaptions_news_warning[5] = "Unable to play selected sound, probably it was deleted.";
                sysCaptions_news_warning[6] = "Please save dispo first!";
                sysCaptions_news_warning[7] = "Please save dispo first!";
                sysCaptions_news_warning[8] = "Please save dispo first!";
                sysCaptions_news_warning[9] = "A headline blokkot már használja: ";
                sysCaptions_news_warning[10] = "Selected block is already in use!";
                sysCaptions_news_warning[11] = "Nincs találat";
                sysCaptions_news_warning[12] = "A hír nem található!";
                sysCaptions_news_warning[13] = "A kép feltöltő program (42Image) nem található";
                sysCaptions_news_warning[14] = "Nincs engedélyezve az azonnali internetes frissítés!";
                sysCaptions_news_warning[15] = "Hiba történt az adatbázis lekérdezése során. Forduljon a rendszeradminisztrátorhoz!";
                sysCaptions_news_warning[16] = "Hibás műsorlista";
                sysCaptions_news_warning[17] = "Nincs még szerkesztett műsorlista!";
                sysCaptions_news_warning[18] = "törölve: ";
                sysCaptions_news_warning[19] = "A csoport diszpója üres!";
                sysCaptions_news_warning[20] = "Ez a funkció ezen a munkaállomáson nem elérhető!";
                sysCaptions_news_warning[21] = "";
                sysCaptions_news_warning[22] = "";
                sysCaptions_news_warning[23] = "A headline műveletek nem engedélyezettek, mert a headline blokkot használja: ";
                sysCaptions_news_warning[24] = "A headline blokkot jelenleg senki sem használja\nA headline műveletekhez zárja be a blokkot és kapcsolja be a headline-t!";
                sysCaptions_news_warning[25] = "A diszpó archivált, ezért a blokkok tartalma nem módosítható!";
                sysCaptions_news_warning[26] = "A hanganyag felvételéhez vagy szerkesztéséhez válasszon hírt a listából!";
                sysCaptions_news_warning[27] = "A hanganyag felvételéhez vagy szerkesztéséhez válasszon hírolvasót";
                sysCaptions_news_warning[28] = "Az átmeneti mappa nem található!";
                sysCaptions_news_warning[29] = "Felvételhez válasszon ki hírt!";
                sysCaptions_news_warning[30] = "Már létezik hanganyag!";
                sysCaptions_news_warning[31] = "Válassza ki a hírolvasót!";
                sysCaptions_news_warning[32] = " ";
                sysCaptions_news_warning[33] = "Felülírja?";
                sysCaptions_news_warning[34] = "Ez a funkció a 42News jelenlegi változatában nem működik!";
                sysCaptions_news_warning[35] = "Válassza ki azt a hírcsoportot, amelyhez hozzá szeretné adni az új hír kategóriát";
                sysCaptions_news_warning[36] = "Válassza ki azt a hír kategóriát, amelyhez hozzá szeretné adni az új hír alkategóriát";
                sysCaptions_news_warning[37] = "Nevezze el az új kategóriát!";
                sysCaptions_news_warning[38] = "Nevezze el az új alkategóriát!";
                sysCaptions_news_warning[39] = "Nevezze el az új hírforrást!";
                sysCaptions_news_warning[40] = "Válassza ki azt a hírcsoportot, amelyhez hozzá szeretné adni az új hírt!";

                // INTERACTION info english
                sysCaptions_news_expression[0] = "";
                sysCaptions_news_expression[1] = "Search";
                sysCaptions_news_expression[2] = "";
                sysCaptions_news_expression[3] = "Save news list into file";
                sysCaptions_news_expression[4] = "News list";
                sysCaptions_news_expression[5] = "News list (dispo archive) ";
                sysCaptions_news_expression[6] = "total: ";
                sysCaptions_news_expression[7] = "";
                sysCaptions_news_expression[8] = "interview";
                sysCaptions_news_expression[9] = "news";
                sysCaptions_news_expression[10] = "Delete: ";
                sysCaptions_news_expression[11] = "Válassza ki a nyomtatandó blokkokat!";
                sysCaptions_news_expression[12] = "Zárja be a korábban készített átmeneti forgatókönyvet!";
                sysCaptions_news_expression[13] = "A helyesírás-ellenőrzés megtörtént.";
                sysCaptions_news_expression[14] = "Aktualizáltuk a következő hírek hanganyagát: ";
                sysCaptions_news_expression[15] = "Válassza ki az összetett hír elemeit!";
                sysCaptions_news_expression[16] = "and";
                sysCaptions_news_expression[17] = "Voice list";
                sysCaptions_news_expression[18] = "Newsreaders";
                sysCaptions_news_expression[19] = "Newsreader";
                sysCaptions_news_expression[20] = "Creation date";
                sysCaptions_news_expression[21] = "valid";
                sysCaptions_news_expression[22] = "refresh";
                sysCaptions_news_expression[23] = "in list";
                sysCaptions_news_expression[24] = "draft";
                sysCaptions_news_expression[25] = "dispo";
                sysCaptions_news_expression[26] = "order by";
                sysCaptions_news_expression[30] = "Show blocks";
                sysCaptions_news_expression[31] = "Hide blocks";
                sysCaptions_news_expression[32] = "Show preview";
                sysCaptions_news_expression[33] = "Hide preview";

                // form english
                sysCaptions_news_form[0] = "";
                sysCaptions_news_form[1] = "Title";
                sysCaptions_news_form[2] = "Number";
                sysCaptions_news_form[3] = "News ID";
                sysCaptions_news_form[4] = "Headline ID";
                sysCaptions_news_form[5] = "Text ID";
                sysCaptions_news_form[6] = "Radio";
                sysCaptions_news_form[7] = "News group";
                sysCaptions_news_form[8] = "Category";
                sysCaptions_news_form[9] = "Subcategory";
                sysCaptions_news_form[10] = "Created";
                sysCaptions_news_form[11] = "Modified";
                sysCaptions_news_form[12] = "Voice gr.";
                sysCaptions_news_form[13] = "Interview gr.";
                sysCaptions_news_form[14] = "In list";
                sysCaptions_news_form[15] = "Draft";
                sysCaptions_news_form[16] = "Validity";
                sysCaptions_news_form[17] = "Headline";
                sysCaptions_news_form[18] = "Text";
                sysCaptions_news_form[19] = "Without underlay";
                sysCaptions_news_form[20] = "On internet";
                sysCaptions_news_form[21] = "On teletext";
                sysCaptions_news_form[22] = "From dispo";
                sysCaptions_news_form[23] = "Interval";
                sysCaptions_news_form[24] = "Interview";
                sysCaptions_news_form[25] = "News source";
                sysCaptions_news_form[26] = "Keys";
                sysCaptions_news_form[27] = "Upload picture";
                sysCaptions_news_form[28] = "Background";
                sysCaptions_news_form[29] = "Source";
                sysCaptions_news_form[30] = "More";
                sysCaptions_news_form[31] = "On the air";
                sysCaptions_news_form[40] = "New";
                sysCaptions_news_form[41] = "Cancel";
                sysCaptions_news_form[42] = "Edit";
                sysCaptions_news_form[43] = "Save";
                sysCaptions_news_form[44] = "Copy";
                sysCaptions_news_form[45] = "Delete";
                sysCaptions_news_form[46] = "OK";
                sysCaptions_news_form[47] = "";
                sysCaptions_news_form[48] = "Listen interview";
                sysCaptions_news_form[49] = "Add interview";
                sysCaptions_news_form[50] = "Deletion of interview";

                // dispo english
                sysCaptions_news_dispo[0] = "Open dispo";
                sysCaptions_news_dispo[1] = "Save dispo";
                sysCaptions_news_dispo[2] = "New dispo";
                sysCaptions_news_dispo[3] = "Print dispo";
                sysCaptions_news_dispo[4] = "Close dispo";
                sysCaptions_news_dispo[5] = "Összes hírblokk megtekintése";
                sysCaptions_news_dispo[6] = "Hírolvasó ablak";
                sysCaptions_news_dispo[7] = "GROUP";
                sysCaptions_news_dispo[8] = "block";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageNews_English: " + ex.Message);
            }
        }

        public static void setLanguageNews_Hungarian()
        {
            try
            {
                // INTERACTION question hungarian
                sysCaptions_news_question[0] = "Másolatot készít a hírből?";
                sysCaptions_news_question[1] = "Biztos törli a hírt?";
                sysCaptions_news_question[2] = " hír importálva";
                sysCaptions_news_question[3] = "A lista mentve";
                sysCaptions_news_question[4] = "Összesítés készítése és mentése fájlba";
                sysCaptions_news_question[5] = "Törli az interjút a hírből?";
                sysCaptions_news_question[6] = "A diszpó le van zárva!\nEngedélyezi?";
                sysCaptions_news_question[7] = "A hírhez interjú is tartozik!\nBlokkba helyezi az interjút is?";
                sysCaptions_news_question[8] = "Menti a hírt?";
                sysCaptions_news_question[9] = "A hír lejárt ";
                sysCa
