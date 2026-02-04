```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_SimpleCLX
    {
        public static string[] sysCaptions_simpleclx_log = new string[31];
        public static string[] sysCaptions_simpleclx_warning = new string[21];
        public static string[] sysCaptions_simpleclx_question = new string[21];
        public static string[] sysCaptions_simpleclx_expression = new string[51];

        public static void setLanguage(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        modCommon_Internationalisation.setLanguageCommon_Hungarian();
                        setLanguageSimpleCLX_Hungarian();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_Hungarian();
                        modCommon_Internationalisation_Permissions.setLanguagePermissions_Hungarian();
                        break;
                    default:
                        modCommon_Internationalisation.setLanguageCommon_English();
                        setLanguageSimpleCLX_English();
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

        public static void setLanguageSimpleCLX_English()
        {
            try
            {
                sysCaptions_simpleclx_log[1] = "Deleted files in backup dir";
                sysCaptions_simpleclx_log[2] = "Can't delete files in backup folder!";
                sysCaptions_simpleclx_log[3] = "No early arrived files";
                sysCaptions_simpleclx_log[4] = "Early files moved back";
                sysCaptions_simpleclx_log[5] = "Later files moved back";
                sysCaptions_simpleclx_log[6] = "Can't copy file";
                sysCaptions_simpleclx_log[7] = "*Régi műsor";
                sysCaptions_simpleclx_log[8] = "Nincs még műsor ezen a napon";
                sysCaptions_simpleclx_log[9] = "Műsorban nincs ilyen maszk";
                sysCaptions_simpleclx_log[10] = "Második kísérlet";

                sysCaptions_simpleclx_log[11] = "Nem sikerült létrehozni a fájlt";
                sysCaptions_simpleclx_log[12] = "Átkerült a LATER mappába";
                sysCaptions_simpleclx_log[13] = "Műsorban nincs ilyen Wav";
                sysCaptions_simpleclx_log[14] = "Nem sikerült létrehozni a mappát";
                sysCaptions_simpleclx_log[15] = "Feldolgoznám a fájlt, de csak teszt üzemmód";
                sysCaptions_simpleclx_log[16] = "Egy korábbi nap fájlja érkezett";
                sysCaptions_simpleclx_log[17] = "Nincs egyetlen definiált import maszk sem";
                sysCaptions_simpleclx_log[18] = "A fájl nem felelt meg egyik maszknak sem";
                sysCaptions_simpleclx_log[19] = "";
                sysCaptions_simpleclx_log[20] = "";

                sysCaptions_simpleclx_warning[1] = "Invalid path!";
                sysCaptions_simpleclx_warning[2] = "Can't find folder: ";
                sysCaptions_simpleclx_warning[3] = "Folder is empty: ";
                sysCaptions_simpleclx_warning[4] = "Please, check selected path!";
                sysCaptions_simpleclx_warning[5] = "None selected sound!";

                sysCaptions_simpleclx_warning[6] = "Default source and target DATA folders must differ!";
                sysCaptions_simpleclx_warning[7] = "*A backup mappa nem egyezhet meg az import mappával!";
                sysCaptions_simpleclx_warning[8] = "*Nem sikerült létrehozni a backup mappát";
                sysCaptions_simpleclx_warning[9] = "*Nem sikerült létrehozni a BACKUPWAV mappát";

                sysCaptions_simpleclx_warning[10] = "You have selected CLX as output type, you don't have to specify clx import folder\nPlease, enter output file name or pattern!";
                sysCaptions_simpleclx_warning[11] = "Please specify folder in DATA-MP3 and output file name!";
                sysCaptions_simpleclx_warning[12] = "Please specify full path for output file!";

                sysCaptions_simpleclx_question[0] = "Are you sure you want to delete the selected item from block?";
                sysCaptions_simpleclx_question[1] = "Are you sure you wan't to delete selected task?";

                sysCaptions_simpleclx_expression[0] = "Select default source folder";
                sysCaptions_simpleclx_expression[1] = "Selected sound: ";
                sysCaptions_simpleclx_expression[2] = "not selected";
                sysCaptions_simpleclx_expression[3] = "Can't save CLX block\nBlock is not actual anymore";
                sysCaptions_simpleclx_expression[4] = "Please, set target Voice group!";
                sysCaptions_simpleclx_expression[5] = "Select import source folder";
                sysCaptions_simpleclx_expression[6] = "Select backup folder";
                sysCaptions_simpleclx_expression[7] = "";
                sysCaptions_simpleclx_expression[8] = "Load day";

                sysCaptions_simpleclx_expression[9] = "List";
                sysCaptions_simpleclx_expression[10] = "Clear Log";
                sysCaptions_simpleclx_expression[11] = "All events";
                sysCaptions_simpleclx_expression[12] = "Imported";

                sysCaptions_simpleclx_expression[13] = "CLX import source";
                sysCaptions_simpleclx_expression[14] = "WAV import source";
                sysCaptions_simpleclx_expression[15] = "Import events";
                sysCaptions_simpleclx_expression[16] = "Import errors";

                sysCaptions_simpleclx_expression[17] = "Import folder";
                sysCaptions_simpleclx_expression[18] = "Backup folder";
                sysCaptions_simpleclx_expression[19] = "disable CLX";

                sysCaptions_simpleclx_expression[20] = "only test";
                sysCaptions_simpleclx_expression[21] = "CLX import";
                sysCaptions_simpleclx_expression[22] = "Import by pattern and create specified output file";
                sysCaptions_simpleclx_expression[23] = "Source";
                sysCaptions_simpleclx_expression[24] = "Type";
                sysCaptions_simpleclx_expression[25] = "Target";
                sysCaptions_simpleclx_expression[26] = "Frequency";
                sysCaptions_simpleclx_expression[27] = "DeleteOriginal";
                sysCaptions_simpleclx_expression[28] = "Enabled";
                sysCaptions_simpleclx_expression[29] = "DayFilter";

                sysCaptions_simpleclx_expression[30] = "next";
                sysCaptions_simpleclx_expression[31] = "code";
                sysCaptions_simpleclx_expression[32] = "time";
                sysCaptions_simpleclx_expression[33] = "last action";

                sysCaptions_simpleclx_expression[34] = "event";
                sysCaptions_simpleclx_expression[35] = "detailed";
                sysCaptions_simpleclx_expression[36] = "try";
                sysCaptions_simpleclx_expression[37] = "Input file or pattern";
                sysCaptions_simpleclx_expression[38] = "Output file or pattern";
                sysCaptions_simpleclx_expression[39] = "Days of week";

                sysCaptions_simpleclx_expression[40] = "Exporting aborted";
                sysCaptions_simpleclx_expression[41] = "*Hanganyag hozzáadása";
                sysCaptions_simpleclx_expression[42] = "Exporting %(var1)";
            }
            catch (Exception ex)
            {
                modCommon_ErrorLog.ErrorLogWrite("ERR", "setLanguageSimpleCLX_English: " + ex.Message);
            }
        }

        public static void setLanguageSimpleCLX_Hungarian()
        {
            try
            {
                sysCaptions_simpleclx_log[1] = "Deleted files in backup dir";
                sysCaptions_simpleclx_log[2] = "Nem sikerült törölni a fájlokat a Backup mappában!";
                sysCaptions_simpleclx_log[3] = "Nincsenek korán érkező fájlok";
                sysCaptions_simpleclx_log[4] = "A korán érkező fájlokat visszamásoltam az import mappába";
                sysCaptions_simpleclx_log[5] = "A későn érkezett fájlokat visszamásoltam az import mappába";
                sysCaptions_simpleclx_log[6] = "Nem sikerült a fájl másolása";
                sysCaptions_simpleclx_log[7] = "*Régi műsor";
                sysCaptions_simpleclx_log[8] = "Nincs még műsor ezen a napon";
                sysCaptions_simpleclx_log[9] = "Műsorban nincs ilyen maszk";
                sysCaptions_simpleclx_log[10] = "Második kísérlet";

                sysCaptions_simpleclx_log[11] = "Nem sikerült létrehozni a fájlt";
                sysCaptions_simpleclx_log[12] = "Átkerült a LATER mappába";
                sysCaptions_simpleclx_log[13] = "Műsorban nincs ilyen Wav";
                sysCaptions_simpleclx_log[14] = "Nem sikerült létrehozni a mappát";
                sysCaptions_simpleclx_log[15] = "Feldolgoznám a fájlt, de csak teszt üzemmód";
                sysCaptions_simpleclx_log[16] = "Egy korábbi nap fájlja érkezett";
                sysCaptions_simpleclx_log[17] = "Nincs egyetlen definiált import maszk sem";
                sysCaptions_simpleclx_log[18] = "A fájl nem felelt meg egyik maszknak sem";
                sysCaptions_simpleclx_log[19] = "";
                sysCaptions_simpleclx_log[20] = "";

                sysCaptions_simpleclx_warning[1] = "Hibás elérési út";
                sysCaptions_simpleclx_warning[2] = "Nem található a mappa: ";
                sysCaptions_simpleclx_warning[3] = "A mappa üres: ";
                sysCaptions_simpleclx_warning[4] = "Ellenőrizze a mappa elérési útját!";
                sysCaptions_simpleclx_warning[5] = "Nem választott ki fájlt!";

                sysCaptions_simpleclx_warning[6] = "A hanganyagok forrása mappa és a DATA célmappa nem egyezhet meg!";
                sysCaptions_simpleclx_warning[7] = "A backup mappa nem egyezhet meg az import mappával!";
                sysCaptions_simpleclx_warning[8] = "Nem sikerült létrehozni a backup mappát";
                sysCaptions_simpleclx_warning[9] = "Nem sikerült létrehozni a BACKUPWAV mappát";

                sysCaptions_simpleclx_warning[10] = "You have selected CLX as output type, you don't have to specify clx import folder\nPlease, enter output file name or pattern!";
                sysCaptions_simpleclx_warning[11] = "Please specify folder in DATA-MP3 and output file name!";
                sysCaptions_simpleclx_warning[12] = "Adja meg a kimenő fájl teljes elérési útját!";

                sysCaptions_simpleclx_question[0] = "Biztos törli a műsorelemet a blokkból?";
                sysCaptions_simpleclx_question[1] = "Biztos törli a kiválasztott feladatot?";

                sysCaptions_simpleclx_expression[0] = "Alapértelmezett forrás mappa beállítása";
                sysCaptions_simpleclx_expression[1] = "Kiválasztott hanganyag: ";
                sysCaptions_simpleclx_expression[2] = "nincs kiválasztott hanganyag";
                sysCaptions_simpleclx_expression[3] = "A blokk nem lett mentve, mert aktualitását veszítette";
                sysCaptions_simpleclx_expression[4] = "Válassza ki a cél Voice csoportot!";
                sysCaptions_simpleclx_expression[5] = "Import mappa beállítása";
                sysCaptions_simpleclx_expression[6] = "Háttér mappa beállítása";
                sysCaptions_simpleclx_expression[7] = "";
                sysCaptions_simpleclx_expression[8] = "Nap beolvasása";

                sysCaptions_simpleclx_expression[9] = "Listáz";
                sysCaptions_simpleclx_expression[10] = "Napló törl.";
                sysCaptions_simpleclx_expression[11] = "Minden esemény";
                sysCaptions_simpleclx_expression[12] = "Importált";

                sysCaptions_simpleclx_expression[13] = "CLX import forrás";
                sysCaptions_simpleclx_expression[14] = "WAV import forrás";
                sysCaptions_simpleclx_expression[15] = "Importálási események";
                sysCaptions_simpleclx_expression[16] = "Importálási hibák";
                sysCaptions_simpleclx_expression[17] = "Import mappa";
                sysCaptions_simpleclx_expression[18] = "Backup mappa";
                sysCaptions_simpleclx_expression[19] = "CLX tiltása";

                sysCaptions_simpleclx_expression[20] = "csak teszt";
                sysCaptions_simpleclx_expression[21] = "CLX import";
                sysCaptions_simpleclx_expression[22] = "Import by pattern and create specified output file";
                sysCaptions_simpleclx_expression[23] = "Forrás";
                sysCaptions_simpleclx_expression[24] = "Típus";
                sysCaptions_simpleclx_expression[25] = "Cél";
                sysCaptions_simpleclx_expression[26] = "Gyakoriság";
                sysCaptions_simpleclx_expression[27] = "EredetiTöröl";
                sysCaptions_simpleclx_expression[28] = "Engedélyezve";
                sysCaptions_simpleclx_expression[29] = "NapFilter";

                
