
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_Reporter
    {
        public static string[] sysCaption_reporter_custom_list_item = new string[21];
        public static string[] sysTag_reporter_custom_list_item = new string[22];
        public static string[] sysCaption_reporter_custom_list_display = new string[21];
        public static string[] sysCaptions_reporter_expression = new string[31];

        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        modCommon_Internationalisation.setLanguageCommon_Hungarian();
                        setLanguageReporter_Hungarian();
                        break;
                    default:
                        modCommon_Internationalisation.setLanguageCommon_English();
                        setLanguageReporter_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageReporter_English()
        {
            try
            {
                sysCaption_reporter_custom_list_item[0] = "";
                sysCaption_reporter_custom_list_item[1] = "ID";
                sysCaption_reporter_custom_list_item[2] = "Performer";
                sysCaption_reporter_custom_list_item[3] = "Title";
                sysCaption_reporter_custom_list_item[4] = "Version";
                sysCaption_reporter_custom_list_item[5] = "Publisher";
                sysCaption_reporter_custom_list_item[6] = "Author";
                sysCaption_reporter_custom_list_item[7] = "Year";
                sysCaption_reporter_custom_list_item[8] = "Language";
                sysCaption_reporter_custom_list_item[9] = "Length";
                sysCaption_reporter_custom_list_item[10] = "PlayLength";
                sysCaption_reporter_custom_list_item[11] = "PlayDay";
                sysCaption_reporter_custom_list_item[12] = "PlayTime";
                sysCaption_reporter_custom_list_item[13] = "AirCode";
                sysCaption_reporter_custom_list_item[14] = "Style";
                sysCaption_reporter_custom_list_item[15] = "Album";
                sysCaption_reporter_custom_list_item[16] = "Origin";
                sysCaption_reporter_custom_list_item[17] = "EndOfPlayTime";
                sysCaption_reporter_custom_list_item[18] = "";
                sysCaption_reporter_custom_list_item[19] = "";
                sysCaption_reporter_custom_list_item[20] = "";

                sysTag_reporter_custom_list_item[0] = "";
                sysTag_reporter_custom_list_item[1] = "id";
                sysTag_reporter_custom_list_item[2] = "performer";
                sysTag_reporter_custom_list_item[3] = "title";
                sysTag_reporter_custom_list_item[4] = "version";
                sysTag_reporter_custom_list_item[5] = "publisher";
                sysTag_reporter_custom_list_item[6] = "author";
                sysTag_reporter_custom_list_item[7] = "year";
                sysTag_reporter_custom_list_item[8] = "language";
                sysTag_reporter_custom_list_item[9] = "length";
                sysTag_reporter_custom_list_item[10] = "playlength";
                sysTag_reporter_custom_list_item[11] = "playday";
                sysTag_reporter_custom_list_item[12] = "playTime";
                sysTag_reporter_custom_list_item[13] = "airCode";
                sysTag_reporter_custom_list_item[14] = "style";
                sysTag_reporter_custom_list_item[15] = "album";
                sysTag_reporter_custom_list_item[16] = "origin";
                sysTag_reporter_custom_list_item[17] = "endOfPlayTime";
                sysTag_reporter_custom_list_item[18] = "free1";
                sysTag_reporter_custom_list_item[19] = "free2";
                sysTag_reporter_custom_list_item[20] = "free3";

                sysCaption_reporter_custom_list_display[0] = "MUSIC";
                sysCaption_reporter_custom_list_display[1] = "Text files(*.txt)|*.txt";
                sysCaption_reporter_custom_list_display[2] = "Save playlist to file";
                sysCaption_reporter_custom_list_display[3] = "Upper case";
                sysCaption_reporter_custom_list_display[4] = "Foreign";
                sysCaption_reporter_custom_list_display[5] = "Domestic";
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", "setLanguageReporter_English: " + ex.Message);
            }
        }

        public static void setLanguageReporter_Hungarian()
        {
            try
            {
                sysCaption_reporter_custom_list_item[0] = "";
                sysCaption_reporter_custom_list_item[1] = "Azonosító";
                sysCaption_reporter_custom_list_item[2] = "Előadó";
                sysCaption_reporter_custom_list_item[3] = "Mű­cím (er.)";
                sysCaption_reporter_custom_list_item[4] = "Mű­cím (fo.)";
                sysCaption_reporter_custom_list_item[5] = "Hangfelvételkiadó";
                sysCaption_reporter_custom_list_item[6] = "Szerző";
                sysCaption_reporter_custom_list_item[7] = "Év";
                sysCaption_reporter_custom_list_item[8] = "Nyelv";
                sysCaption_reporter_custom_list_item[9] = "Mű­időtartam";
                sysCaption_reporter_custom_list_item[10] = "Felhasznált idő­tarttam";
                sysCaption_reporter_custom_list_item[11] = "Felhasználás dátuma";
                sysCaption_reporter_custom_list_item[12] = "Felhasználás időpontja";
                sysCaption_reporter_custom_list_item[13] = "Elhangzás jellemzője";
                sysCaption_reporter_custom_list_item[14] = "Stílus";
                sysCaption_reporter_custom_list_item[15] = "Album";
                sysCaption_reporter_custom_list_item[16] = "Származás";
                sysCaption_reporter_custom_list_item[17] = "Felvétel vége";
                sysCaption_reporter_custom_list_item[18] = "";
                sysCaption_reporter_custom_list_item[19] = "";
                sysCaption_reporter_custom_list_item[20] = "";

                sysTag_reporter_custom_list_item[0] = "";
                sysTag_reporter_custom_list_item[1] = "id";
                sysTag_reporter_custom_list_item[2] = "performer";
                sysTag_reporter_custom_list_item[3] = "title";
                sysTag_reporter_custom_list_item[4] = "version";
                sysTag_reporter_custom_list_item[5] = "publisher";
                sysTag_reporter_custom_list_item[6] = "author";
                sysTag_reporter_custom_list_item[7] = "year";
                sysTag_reporter_custom_list_item[8] = "language";
                sysTag_reporter_custom_list_item[9] = "length";
                sysTag_reporter_custom_list_item[10] = "playlength";
                sysTag_reporter_custom_list_item[11] = "playday";
                sysTag_reporter_custom_list_item[12] = "playTime";
                sysTag_reporter_custom_list_item[13] = "airCode";
                sysTag_reporter_custom_list_item[14] = "style";
                sysTag_reporter_custom_list_item[15] = "album";
                sysTag_reporter_custom_list_item[16] = "origin";
                sysTag_reporter_custom_list_item[17] = "endOfPlayTime";
                sysTag_reporter_custom_list_item[18] = "free1";
                sysTag_reporter_custom_list_item[19] = "free2";
                sysTag_reporter_custom_list_item[20] = "free3";

                sysCaption_reporter_custom_list_display[0] = "ZENE";
                sysCaption_reporter_custom_list_display[1] = "Szövegfájlok(*.txt)|*.txt";
                sysCaption_reporter_custom_list_display[2] = "Játszási lista mentése fájlba";
                sysCaption_reporter_custom_list_display[3] = "Nagy betűk";
                sysCaption_reporter_custom_list_display[4] = "Külföldi";
                sysCaption_reporter_custom_list_display[5] = "Hazai";

                sysCaptions_reporter_expression[1] = "";
            }
            catch (Exception ex)
            {
                ErrorLog.ErrorLogWrite("ERR", "setLanguageReporter_Hungarian: " + ex.Message);
            }
        }
    }
}

