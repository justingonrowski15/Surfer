```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class ModCommonInternationalisationCommercials
    {
        public static string[] sysCaptions_commercials_tooltiptext = new string[31];
        public static string[] sysCaptions_commercials_details = new string[61];
        public static string[] sysCaptions_commercials_billing = new string[81];
        public static string[] sysCaptions_commercials_framework = new string[61];
        public static string[] sysCaptions_commercials_sheet = new string[61];
        public static string[] sysCaptions_commercials_warning = new string[81];
        public static string[] sysCaptions_commercials_question = new string[61];
        public static string[] sysCaptions_commercials_button = new string[61];
        public static string[] sysCaptions_commecials_expression = new string[211];

        public static void SetLanguage(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        ModCommonInternationalisation.SetLanguageCommon_Hungarian();
                        SetLanguageCommercials_Hungarian();
                        ModCommonInternationalisationMetadata.SetLanguageMetadata_Hungarian();
                        ModCommonInternationalisationMusicScheduler.SetLanguageMusicScheduler_English();
                        break;
                    default:
                        ModCommonInternationalisation.SetLanguageCommon_English();
                        SetLanguageCommercials_English();
                        ModCommonInternationalisationMetadata.SetLanguageMetadata_English();
                        ModCommonInternationalisationMusicScheduler.SetLanguageMusicScheduler_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                ModCommonErrors.ErrorLogWrite("ERR", $"setLanguage: {ex.Message}");
            }
        }

        public static void SetLanguageCommercials_English()
        {
            try
            {
                // main buttons tooltip text English
                sysCaptions_commercials_tooltiptext[0] = "List all orders";
                sysCaptions_commercials_tooltiptext[1] = "Search order [CTRL]+[F]";
                sysCaptions_commercials_tooltiptext[2] = "Find order";
                sysCaptions_commercials_tooltiptext[3] = "New order";
                sysCaptions_commercials_tooltiptext[5] = "Edit order";
                sysCaptions_commercials_tooltiptext[6] = "Save order";
                sysCaptions_commercials_tooltiptext[7] = "Save as new order";
                sysCaptions_commercials_tooltiptext[8] = "Delete order";
                sysCaptions_commercials_tooltiptext[10] = "Open dispo";
                sysCaptions_commercials_tooltiptext[11] = "Save dispo";
                sysCaptions_commercials_tooltiptext[12] = "Save as new dispo";
                sysCaptions_commercials_tooltiptext[13] = "Add new block";
                sysCaptions_commercials_tooltiptext[14] = "New dispo";
                sysCaptions_commercials_tooltiptext[15] = "Delete";
                sysCaptions_commercials_tooltiptext[16] = "Print dispo";
                sysCaptions_commercials_tooltiptext[17] = "Close dispo";
                sysCaptions_commercials_tooltiptext[18] = "Backup dispo";
                sysCaptions_commercials_tooltiptext[19] = "";
                sysCaptions_commercials_tooltiptext[20] = "Add sound";
                sysCaptions_commercials_tooltiptext[22] = "Edit sound";
                sysCaptions_commercials_tooltiptext[23] = "Save sound to database";
                sysCaptions_commercials_tooltiptext[24] = "Delete sound from database";
                sysCaptions_commercials_tooltiptext[25] = "Search sound";

                // main buttons English
                sysCaptions_commercials_button[0] = "ADS";
                sysCaptions_commercials_button[1] = "BLOCKS";
                sysCaptions_commercials_button[2] = "ORDERS";
                sysCaptions_commercials_button[3] = "SOUNDS";
                sysCaptions_commercials_button[4] = "refresh";
                sysCaptions_commercials_button[5] = "NOTES";
                sysCaptions_commercials_button[6] = "templates";
                sysCaptions_commercials_button[7] = "check";
                sysCaptions_commercials_button[8] = "ATTACH";
                sysCaptions_commercials_button[9] = "ATTACH";
                sysCaptions_commercials_button[10] = "FILTER";
                sysCaptions_commercials_button[11] = "ALL";
                sysCaptions_commercials_button[12] = "Auto dispo";
                sysCaptions_commercials_button[13] = "On Air plan";
                sysCaptions_commercials_button[14] = "reservations";
                sysCaptions_commercials_button[15] = "DISPO";
                sysCaptions_commercials_button[16] = "ONTHEAIR";
                sysCaptions_commercials_button[17] = "";
                sysCaptions_commercials_button[18] = "details";
                sysCaptions_commercials_button[19] = "EXIT";
                sysCaptions_commercials_button[20] = "Planned text";
                sysCaptions_commercials_button[21] = "Final text";
                sysCaptions_commercials_button[22] = "Instructions";
                sysCaptions_commercials_button[23] = "Load template";
                sysCaptions_commercials_button[24] = "Save dispo to template";
                sysCaptions_commercials_button[25] = "Template settings";
                sysCaptions_commercials_button[26] = "Copy block settings";
                sysCaptions_commercials_button[27] = "Edit dispo zones";
                sysCaptions_commercials_button[28] = "CHECK";
                sysCaptions_commercials_button[29] = "DELETED";
                sysCaptions_commercials_button[30] = "REGENERATE";
                sysCaptions_commercials_button[31] = "recall Message";
                sysCaptions_commercials_button[32] = "SELECT ALL";
                sysCaptions_commercials_button[33] = "PRINT";
                sysCaptions_commercials_button[34] = "FILTERS";
                sysCaptions_commercials_button[35] = "RESULT";
                sysCaptions_commercials_button[36] = "save Message";
                sysCaptions_commercials_button[37] = "send Message";
                sysCaptions_commercials_button[38] = "update Today";
                sysCaptions_commercials_button[39] = "Producer";
                sysCaptions_commercials_button[40] = "Invoicing";
                sysCaptions_commercials_button[41] = "Megnyitás";
                sysCaptions_commercials_button[42] = "Szerkesztés";
                sysCaptions_commercials_button[43] = "Nyomtatás";
                sysCaptions_commercials_button[44] = "Nyomt. nézet";
                sysCaptions_commercials_button[45] = "Exportálás";
                sysCaptions_commercials_button[46] = "Telj. igazolás";
                sysCaptions_commercials_button[47] = "Új eladó";
                sysCaptions_commercials_button[48] = "Regenerate dispo";

                // common display English
                sysCaptions_commecials_expression[0] = "Orders";
                sysCaptions_commecials_expression[1] = "Dispositions";
                sysCaptions_commecials_expression[2] = "actual";
                sysCaptions_commecials_expression[3] = "Number";
                sysCaptions_commecials_expression[4] = "Campaign";
                sysCaptions_commecials_expression[5] = "Client";
                sysCaptions_commecials_expression[6] = "Classification";
                sysCaptions_commecials_expression[7] = "Agent";
                sysCaptions_commecials_expression[8] = "Category";
                sysCaptions_commecials_expression[9] = "Block type";
                sysCaptions_commecials_expression[10] = "Planned text";
                sysCaptions_commecials_expression[11] = "To produce";
                sysCaptions_commecials_expression[12] = "Actor";
                sysCaptions_commecials_expression[13] = "Interval";
                sysCaptions_commecials_expression[14] = "";
                sysCaptions_commecials_expression[15] = "";
                sysCaptions_commecials_expression[16] = "strict";
                sysCaptions_commecials_expression[17] = "first";
                sysCaptions_commecials_expression[20] = "";
                sysCaptions_commecials_expression[21] = "";
                sysCaptions_commecials_expression[22] = "";
                sysCaptions_commecials_expression[23] = "no joined sound";
                sysCaptions_commecials_expression[24] = "";
                sysCaptions_commecials_expression[25] = "order";
                sysCaptions_commecials_expression[27] = "add actor ";
                sysCaptions_commecials_expression[28] = "Customer";
                sysCaptions_commecials_expression[31] = "";
                sysCaptions_commecials_expression[32] = "Campaign interval";
                sysCaptions_commecials_expression[33] = "on air";
                sysCaptions_commecials_expression[34] = "total";
                sysCaptions_commecials_expression[35] = "play";
                sysCaptions_commecials_expression[36] = "commercials";
                sysCaptions_commecials_expression[37] = "blocks";
                sysCaptions_commecials_expression[38] = "Summary";
                sysCaptions_commecials_expression[39] = "";
                sysCaptions_commecials_expression[40] = "";
                sysCaptions_commecials_expression[41] = "";
                sysCaptions_commecials_expression[42] = "Save template";
                sysCaptions_commecials_expression[43] = "Enter template name";
                sysCaptions_commecials_expression[44] = "Load template";
                sysCaptions_commecials_expression[45] = "Please, select template";
                sysCaptions_commecials_expression[46] = "On air";
                sysCaptions_commecials_expression[47] = "Textual";
                sysCaptions_commecials_expression[48] = "Interval";
                sysCaptions_commecials_expression[49] = "dispo zones";
                sysCaptions_commecials_expression[50] = "zone";
                sysCaptions_commecials_expression[51] = "Edit disposition zones";
                sysCaptions_commecials_expression[52] = "Templates";
                sysCaptions_commecials_expression[53] = "Time";
                sysCaptions_commecials_expression[54] = "Title";
                sysCaptions_commecials_expression[55] = "Compilation";
                sysCaptions_commecials_expression[56] = "Block type";
                sysCaptions_commecials_expression[57] = "Max. length";
                sysCaptions_commecials_expression[58] = "Set title";
                sysCaptions_commecials_expression[59] = "Block settings";
                sysCaptions_commecials_expression[60] = "Calendar";
                sysCaptions_commecials_expression[61] = "MOD";
                sysCaptions_commecials_expression[62] = "Interval";
                sysCaptions_commecials_expression[63] = "Sound";
                sysCaptions_commecials_expression[64] = "During whole campaign";
                sysCaptions_commecials_expression[65] = "In interval";
                sysCaptions_commecials_expression[72] = "Sound intervals for: ";
                sysCaptions_commecials_expression[73] = "add new interval";
                sysCaptions_commecials_expression[74] = "DEL";
                sysCaptions_commecials_expression[66] = "Play";
                sysCaptions_commecials_expression[67] = "Remember path";
                sysCaptions_commecials_expression[68] = " on the air";
                sysCaptions_commecials_expression[69] = "Disposition text";
                sysCaptions_commecials_expression[71] = "Save to file";
                sysCaptions_commecials_expression[75] = "Please select sounds for summary!";
                sysCaptions_commecials_expression[76] = "Delete order from dispo";
                sysCaptions_commecials_expression[77] = "TEXT";
                sysCaptions_commecials_expression[78] = "CLOSE";
                sysCaptions_commecials_expression[79] = "Category";
                sysCaptions_commecials_expression[80] = "Classification";
                sysCaptions_commecials_expression[81] = "Clients";
                sysCaptions_commecials_expression[82] = "Agents";
                sysCaptions_commecials_expression[83] = "Actors";
                sysCaptions_commecials_expression[84] = "Modify dispo by templates";
                sysCaptions_commecials_expression[85] = "First day";
                sysCaptions_commecials_expression[86] = "";
                sysCaptions_commecials_expression[87] = "Total: %(var1) days";
                sysCaptions_commecials_expression[88] = "Total: %(var1) hours %(var2) minutes %(var3) seconds";
                sysCaptions_commecials_expression[89] = "";
                sysCaptions_commecials_expression[90] = "Vary date";
                sysCaptions_commecials_expression[91] = "Fix date";
                sysCaptions_commecials_expression[92] = "Pattern";
                sysCaptions_commecials_expression[93] = "total";
                sysCaptions_commecials_expression[94] = "";
                sysCaptions_commecials_expression[95] = "Missing %(var1) termines";
                sysCaptions_commecials_expression[96] = "%(var1) termines more than must!";
                sysCaptions_commecials_expression[97] = "A diszponált időpontok száma nem egyezik meg \na megrendelésben megadott elhangzások számával!\n\n Időpontok: %(var1) \nMegrendelés: %(var2)\n %(var3)";
                sysCaptions_commecials_expression[98] = "Összesen: %(var1) nap %(var2) sugárzás";
                sysCaptions_commecials_expression[99] = "Összesen: %(var1) sugárzás";
                sysCaptions_commecials_expression[100] = "Template";
                sysCaptions_commecials_expression[101] = "Total on air";
                sysCaptions_commecials_expression[102] = "Total %(var1) termines from %(var2)( %(var3) termines)";
                sysCaptions_commecials_expression[103] = "Statistics";
                sysCaptions_commecials_expression[104] = "Open day dispo";
                sysCaptions
