```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommonInternationalisation_NewMedia
    {
        public static string[] sysCaptions_newmedia_log = new string[51];
        public static string[] sysCaptions_newmedia_warning = new string[61];
        public static string[] sysCaptions_newmedia_question = new string[61];
        public static string[] sysCaptions_newmedia_expression = new string[61];

        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        setLanguageCommon_Hungarian();
                        setLanguageNewMedia_Hungarian();
                        setLanguageMetadata_Hungarian();
                        break;
                    default:
                        setLanguageCommon_English();
                        setLanguageNewMedia_English();
                        setLanguageMetadata_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageNewMedia_English()
        {
            try
            {
                sysCaptions_newmedia_log[1] = "on";
                sysCaptions_newmedia_log[2] = "off";
                sysCaptions_newmedia_log[3] = "*manuális onair XML készítés";
                sysCaptions_newmedia_log[4] = "*manuális hírek XML készítés";
                sysCaptions_newmedia_log[5] = "listening";
                sysCaptions_newmedia_log[6] = "*képújság hírek manuális készítése";
                sysCaptions_newmedia_log[7] = "*képújság hírek készítése";
                sysCaptions_newmedia_log[8] = "*képújság hírek elkészítve";
                sysCaptions_newmedia_log[9] = "*hiba történt a képújság hírek készítése során";
                sysCaptions_newmedia_log[10] = "create news XML";
                sysCaptions_newmedia_log[11] = "copy news XML";
                sysCaptions_newmedia_log[12] = "upload news XML";
                sysCaptions_newmedia_log[13] = "*nincs még internetre szánt hír";
                sysCaptions_newmedia_log[14] = "*a hírek XML készítése során hiba történt";
                sysCaptions_newmedia_log[15] = "*nincs új érvényes hír";
                sysCaptions_newmedia_log[16] = "can't find in dispo";
                sysCaptions_newmedia_log[17] = "*diszpó alapján";
                sysCaptions_newmedia_log[18] = "Upload OnAir XML file";
                sysCaptions_newmedia_log[19] = "*Nem található az eredeti XML fájl a 42net közös mappájában";
                sysCaptions_newmedia_log[20] = "RDS file is missing";
                sysCaptions_newmedia_log[21] = "Upload OnAir XML10 file";
                sysCaptions_newmedia_log[22] = "FTP is disabled";
                sysCaptions_newmedia_log[23] = "FTP is busy";
                sysCaptions_newmedia_log[24] = "next";
                sysCaptions_newmedia_log[25] = "*FTP újrainicializálás";
                sysCaptions_newmedia_log[26] = "*Az RDS beállítás hiányos";
                sysCaptions_newmedia_log[27] = "*Az RDS beállítás rendben van";
                sysCaptions_newmedia_log[28] = "*FTP kapcsolat bontva";
                sysCaptions_newmedia_log[29] = "target directory successfully set";
                sysCaptions_newmedia_log[30] = "upload file";
                sysCaptions_newmedia_log[31] = "No FTP connection";
                sysCaptions_newmedia_log[32] = "connected to FTP";
                sysCaptions_newmedia_log[33] = "*Könyvtár lekérdezve";
                sysCaptions_newmedia_log[34] = "*Könyvtár beállítva";
                sysCaptions_newmedia_log[35] = "*Fájl sikeresen feltöltve";
                sysCaptions_newmedia_log[36] = "*Nem sikerült a feltöltés";
                sysCaptions_newmedia_log[37] = "%(var1) file uploaded successfull";
                sysCaptions_newmedia_log[40] = "creating XML files for ORM";
                sysCaptions_newmedia_log[41] = "total %(var1) new XML files created";
                sysCaptions_newmedia_log[42] = "Upload ORM XML";
                sysCaptions_newmedia_log[43] = "*nincs új ORM XML diszpó";
                sysCaptions_newmedia_log[44] = "creating %(var1)";
                sysCaptions_newmedia_log[45] = "creating XML files for ORM manually";
                sysCaptions_newmedia_log[46] = "creating target directory";

                sysCaptions_newmedia_question[1] = "*Kilép vagy figyelő üzemmódba helyezi a programot?\n" +
                                "Igen = Kilépés\n" +
                                "Nem = Figyelés";
                sysCaptions_newmedia_question[2] = "*Frissíti most az OnAir infót?";
                sysCaptions_newmedia_question[3] = "*Frissíti most a news XML-t?";
                sysCaptions_newmedia_question[4] = "*Frissíti most a képújság híreit?";
                sysCaptions_newmedia_question[5] = "*Frissíti most az ORM xml diszpókat?";

                sysCaptions_newmedia_warning[1] = "*A képújság hírek kimenő mappája nem található!";
                sysCaptions_newmedia_warning[2] = "*Ez a funkció nem elérhető!";
                sysCaptions_newmedia_warning[3] = "*Az FTP foglat, próbja meg később!";
                sysCaptions_newmedia_warning[4] = "*Nem találom a %(var1) mappát";

                sysCaptions_newmedia_expression[1] = "*Azok a hírek lesznek az XML-ben, amelyek:\n" +
                         "be van jelölve interneten\n" +
                         "a hír érvénnyeség vége később van, mint a beállított nap vége (nem kerülnek be feleslegesen a lejárt hírek, de megjelennek az esetleges módosítások)\n" +
                         "mód:\n" +
                         "diszpóból: a hír az első diszponált időtől kezdve és a beállított érvényességi időpontig lesz elérhető az interneten.\n" +
                         "rádió rövid neve: a hír a kiválasztott rádió xml-jében lesz elérhető az érvényességi időintervallumon belül.\n" +
                         "mind: a hír minden rádió xml-jében lesz elérhető az érvényességi időintervallumon belül.";
                sysCaptions_newmedia_expression[2] = "*A lista elkészült!";
                sysCaptions_newmedia_expression[3] = "insertSongs";
                sysCaptions_newmedia_expression[4] = "insertPerformers";
                sysCaptions_newmedia_expression[5] = "clear log";
                sysCaptions_newmedia_expression[6] = "previous %(var1)";
                sysCaptions_newmedia_expression[7] = "next %(var1)";
                sysCaptions_newmedia_expression[8] = "MySQL songs";
                sysCaptions_newmedia_expression[9] = "MySQL performers";
                sysCaptions_newmedia_expression[10] = "back";
                sysCaptions_newmedia_expression[11] = "rds file";
                sysCaptions_newmedia_expression[12] = "rds copy folder";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setLanguageNewMedia_English: " + ex.Message);
            }
        }

        public static void setLanguageNewMedia_Hungarian()
        {
            try
            {
                sysCaptions_newmedia_log[1] = "bekapcsolva";
                sysCaptions_newmedia_log[2] = "kikapcsolva";
                sysCaptions_newmedia_log[3] = "manuális onair XML készítés";
                sysCaptions_newmedia_log[4] = "manuális hírek XML készítés";
                sysCaptions_newmedia_log[5] = "figyelés";
                sysCaptions_newmedia_log[6] = "képújság hírek manuális készítése";
                sysCaptions_newmedia_log[7] = "képújság hírek készítése";
                sysCaptions_newmedia_log[8] = "képújság hírek elkészítve";
                sysCaptions_newmedia_log[9] = "hiba történt a képújság hírek készítése során";
                sysCaptions_newmedia_log[10] = "hírek XML készítése";
                sysCaptions_newmedia_log[11] = "hírek másolása";
                sysCaptions_newmedia_log[12] = "hírek feltöltése";
                sysCaptions_newmedia_log[13] = "nincs még internetre szánt hír";
                sysCaptions_newmedia_log[14] = "a hírek XML készítése során hiba történt";
                sysCaptions_newmedia_log[15] = "nincs új érvényes hír";
                sysCaptions_newmedia_log[16] = "nincs diszpóban";
                sysCaptions_newmedia_log[17] = "diszpó alapján";
                sysCaptions_newmedia_log[18] = "On Air XML fájl feltöltése";
                sysCaptions_newmedia_log[19] = "Nem található az eredeti XML fájl a 42net közös mappájában";
                sysCaptions_newmedia_log[20] = "Nincs beállított RDS fájl";
                sysCaptions_newmedia_log[21] = "On Air XML10 fájl feltöltése";
                sysCaptions_newmedia_log[22] = "FTP tiltva";
                sysCaptions_newmedia_log[23] = "Az FTP foglalt";
                sysCaptions_newmedia_log[24] = "köv";
                sysCaptions_newmedia_log[25] = "FTP újrainicializálás";
                sysCaptions_newmedia_log[26] = "Az RDS beállítás hiányos";
                sysCaptions_newmedia_log[27] = "Az RDS beállítás rendben van";
                sysCaptions_newmedia_log[28] = "FTP kapcsolat bontva";
                sysCaptions_newmedia_log[29] = "célkönyvtár beállítása";
                sysCaptions_newmedia_log[30] = "fájl feltöltése";
                sysCaptions_newmedia_log[31] = "Nincs FTP kapcsolat";
                sysCaptions_newmedia_log[32] = "FTP csatlakoztatva";
                sysCaptions_newmedia_log[33] = "Könyvtár lekérdezve";
                sysCaptions_newmedia_log[34] = "Könyvtár beállítva";
                sysCaptions_newmedia_log[35] = "Fájl sikeresen feltöltve";
                sysCaptions_newmedia_log[36] = "Nem sikerült a feltöltés";
                sysCaptions_newmedia_log[37] = "%(var1) fájl sikeresen feltöltve";
                sysCaptions_newmedia_log[38] = "";
                sysCaptions_newmedia_log[39] = "";
                sysCaptions_newmedia_log[40] = "XML diszpók készítése ORM részére";
                sysCaptions_newmedia_log[41] = "összesen %(var1) új XML diszpó létrehozva";
                sysCaptions_newmedia_log[42] = "ORM XML diszpók feltöltése";
                sysCaptions_newmedia_log[43] = "nincs új ORM XML diszpó";
                sysCaptions_newmedia_log[44] = "%(var1) készítése";
                sysCaptions_newmedia_log[45] = "manuális XML diszpók készítése ORM részére";
                sysCaptions_newmedia_log[46] = "könyvtár létrehozása";
                sysCaptions_newmedia_log[47] = "";
                sysCaptions_newmedia_log[48] = "";
                sysCaptions_newmedia_log[49] = "";

                sysCaptions_newmedia_question[1] = "Kilép vagy figyelő üzemmódba helyezi a programot?\n" +
                                "Igen = Kilépés\n" +
                                "Nem = Figyelés";
                sysCaptions_newmedia_question[2] = "Frissíti most az OnAir infót?";
                sysCaptions_newmedia_question[3] = "Frissíti most a news XML-t?";
                sysCaptions_newmedia_question[4] = "Frissíti most a képújság híreit?";
                sysCaptions_newmedia_question[5] = "Frissíti most az ORM xml diszpókat?";

                sysCaptions_newmedia_warning[1] = "A képújság hírek kimenő mappája nem található!";
                sysCaptions_newmedia_warning[2] = "Ez a funkció nem elérhető!";
                sysCaptions_newmedia_warning[3] = "Az FTP foglat, próbja meg később!";
                sysCaptions_newmedia_warning[4] = "Nem találom a %(var1) mappát";
                sysCaptions_newmedia_warning[5] = "";
                sysCaptions_newmedia_warning[6] = "";
                sysCaptions_newmedia_warning[7] = "";
                sysCaptions_newmedia_warning[8] = "";
                sysCaptions_newmedia_warning[9] = "";
                sysCaptions_newmedia_warning[10] = "";
                sysCaptions_newmedia_warning[11] = "";
                sysCaptions_newmedia_warning[12] = "";
                sysCaptions_newmedia_warning[13] = "";
                sysCaptions_newmedia_warning[14] = "";
                sysCaptions_newmedia_warning[15] = "";
                sysCaptions_newmedia_warning[16] = "";
                sysCaptions_newmedia_warning[17] = "";
