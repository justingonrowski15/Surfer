```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class ModCommonInternationalisation
    {
        // interactions
        public static string[] SysCaptions_common_warning = new string[51];
        public static string[] SysCaptions_common_question = new string[51];
        public static string[] SysCaptions_common_expression = new string[171];
        public static string[] SysCaptions_common_browser = new string[61];
        public static string[] SysCaptions_common_dialog = new string[21];
        public static string[] SysDayNormal = new string[8];
        public static string[] SysDay3Digits = new string[8];
        public static string[] SysDay1Digit = new string[8];
        public static string[] SysTimeExpression = new string[5];
        public static string[] ProbaCaptions = new string[11];

        public static string GetLoginDisplayText(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        return GlobalVariables.DefApplicationName + " betöltése...";
                    default:
                        return "Initializing " + GlobalVariables.DefApplicationName + "...";
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "getLoginDisplayText: " + ex.Message);
                return string.Empty;
            }
        }

        public static void SetLanguageCommon_English()
        {
            try
            {
                // days English
                SysDayNormal[1] = "Sunday";
                SysDayNormal[2] = "Monday";
                SysDayNormal[3] = "Tuesday";
                SysDayNormal[4] = "Wednesday";
                SysDayNormal[5] = "Thursday";
                SysDayNormal[6] = "Friday";
                SysDayNormal[7] = "Saturday";

                SysDay3Digits[1] = "SUN";
                SysDay3Digits[2] = "MON";
                SysDay3Digits[3] = "TUE";
                SysDay3Digits[4] = "WED";
                SysDay3Digits[5] = "THU";
                SysDay3Digits[6] = "FRI";
                SysDay3Digits[7] = "SAT";

                SysDay1Digit[1] = "Su";
                SysDay1Digit[2] = "Mo";
                SysDay1Digit[3] = "Tu";
                SysDay1Digit[4] = "We";
                SysDay1Digit[5] = "Th";
                SysDay1Digit[6] = "Fr";
                SysDay1Digit[7] = "Sa";

                SysTimeExpression[0] = "seconds";
                SysTimeExpression[1] = "minutes";
                SysTimeExpression[2] = "hours";
                SysTimeExpression[3] = "hour";
                SysTimeExpression[4] = "hour";

                // browser
                SysCaptions_common_browser[0] = "";
                SysCaptions_common_browser[1] = "Performer";
                SysCaptions_common_browser[2] = "Title";
                SysCaptions_common_browser[3] = "Version";
                SysCaptions_common_browser[4] = "Info";
                SysCaptions_common_browser[5] = "Length";
                SysCaptions_common_browser[6] = "Time";
                SysCaptions_common_browser[7] = "Category";
                SysCaptions_common_browser[8] = "Style";
                SysCaptions_common_browser[9] = "Tempo";
                SysCaptions_common_browser[10] = "Language";
                SysCaptions_common_browser[11] = "Year";
                SysCaptions_common_browser[12] = "BPM";
                SysCaptions_common_browser[13] = "Fit";
                SysCaptions_common_browser[14] = "In list";
                SysCaptions_common_browser[15] = "Automatic selection";
                SysCaptions_common_browser[16] = "Folders";
                SysCaptions_common_browser[17] = "Jingle category";
                SysCaptions_common_browser[18] = "CLX category";
                SysCaptions_common_browser[19] = "Voice category";
                SysCaptions_common_browser[20] = "Title";
                SysCaptions_common_browser[21] = "Recorded";
                SysCaptions_common_browser[22] = "Jingle";
                SysCaptions_common_browser[23] = "Intro";
                SysCaptions_common_browser[24] = "Compilation";
                SysCaptions_common_browser[25] = "Date";
                SysCaptions_common_browser[26] = "Created";
                SysCaptions_common_browser[27] = "Modified";
                SysCaptions_common_browser[28] = "Data";
                SysCaptions_common_browser[29] = "Event";
                SysCaptions_common_browser[30] = "All stations";
                SysCaptions_common_browser[31] = "All songs";
                SysCaptions_common_browser[32] = "All jingles";
                SysCaptions_common_browser[33] = "All CLX";
                SysCaptions_common_browser[34] = "All voices";
                SysCaptions_common_browser[35] = "Not categorized";
                SysCaptions_common_browser[36] = "Not categorized songs";
                SysCaptions_common_browser[37] = "Not categorized jingles";
                SysCaptions_common_browser[38] = "Not categorized CLX";
                SysCaptions_common_browser[39] = "Not categorized voices";
                SysCaptions_common_browser[40] = "*A dal adatbázis üres";
                SysCaptions_common_browser[41] = "*A szignál adatbázis üres";
                SysCaptions_common_browser[42] = "*A clx adatbázis üres";
                SysCaptions_common_browser[43] = "*A voice adatbázis üres";
                SysCaptions_common_browser[44] = "Duration";

                // warnings
                SysCaptions_common_warning[0] = "No such user found!";
                SysCaptions_common_warning[1] = "Please check your username and password!";
                SysCaptions_common_warning[2] = "You may not have permission to use this program!";
                SysCaptions_common_warning[3] = "Please contact system administrator!";
                SysCaptions_common_warning[4] = "Can't find system file!";
                SysCaptions_common_warning[5] = "*Nem adott meg adatot!";
                SysCaptions_common_warning[6] = "This application is already running!";
                SysCaptions_common_warning[7] = "New version is now available!\nWe suggest you get the newest release!";
                SysCaptions_common_warning[8] = "No hardware key! Application will terminate!";
                SysCaptions_common_warning[9] = "Can't find system database!\nPlease check your network and database settings!";
                SysCaptions_common_warning[10] = "Can't find system directory!\nPlease check your network settings!\nApplication switches to local profile.";
                SysCaptions_common_warning[11] = "Missing system DLL";
                SysCaptions_common_warning[12] = "Invalid system DLL";
                SysCaptions_common_warning[13] = "Can't find MusicScheduler system file!\nPlease contact system administrator!";
                SysCaptions_common_warning[14] = "Program can't start. Please check your regional settings!";
                SysCaptions_common_warning[15] = "Can't find log file!";
                SysCaptions_common_warning[16] = "Can't find 42net path in local!";
                SysCaptions_common_warning[17] = "Can't find 42net path on server!";
                SysCaptions_common_warning[18] = "Outdated application version!";
                SysCaptions_common_warning[19] = "Can't find";
                SysCaptions_common_warning[20] = ">> Corrupt file: ";
                SysCaptions_common_warning[21] = "Please check soundcard settings in AdminTools!";
                SysCaptions_common_warning[22] = "PFL is disabled on this workstation!";
                SysCaptions_common_warning[23] = "Warning";
                SysCaptions_common_warning[24] = "You have no access to the data";
                SysCaptions_common_warning[25] = "Hiba történt az adatbázis lekérdezése során. Forduljon a rendszeradminisztrátorhoz!";
                SysCaptions_common_warning[26] = "Please fill required fields!";
                SysCaptions_common_warning[27] = "No match found";
                SysCaptions_common_warning[28] = "Cannot load file";
                SysCaptions_common_warning[29] = "Cannot export file";
                SysCaptions_common_warning[30] = "*Ezen a napon nincs elkészített műsor";
                SysCaptions_common_warning[31] = "Can't play sound!";
                SysCaptions_common_warning[32] = "Can't initialize digital sound system!";
                SysCaptions_common_warning[33] = "*Nincs kapcsolat az adatbázissal!";
                SysCaptions_common_warning[34] = "*Nincs a feltételnek megfelelő dal";
                SysCaptions_common_warning[35] = "*Nincs a feltételnek megfelelő szignál";
                SysCaptions_common_warning[36] = "System dll for handling asio does not exists";
                SysCaptions_common_warning[37] = "Can't initialize ASIO sound system!";
                SysCaptions_common_warning[38] = "Can't initialize recording device!";
                SysCaptions_common_warning[39] = "Can't find folder!";
                SysCaptions_common_warning[40] = "*Hibásan megadott intervallum!";
                SysCaptions_common_warning[41] = "*A megadott elérési út nem található";
                SysCaptions_common_warning[42] = "Sorry, the license key has expired. Please contact your 42NET distributor!";
                SysCaptions_common_warning[43] = "The license key has expired";
                SysCaptions_common_warning[44] = "Please, select CLX category";
                SysCaptions_common_warning[45] = "Can't start play on soundcard";
                SysCaptions_common_warning[46] = "Can't change flow mode, because it's disabled in settings!";

                // questions
                SysCaptions_common_question[1] = "Are you sure you want to exit?";
                SysCaptions_common_question[2] = "Would You like to delete?";
                SysCaptions_common_question[3] = "Are you sure you want to delete the selected item from playlist?";
                SysCaptions_common_question[4] = "Are you sure you want to delete the selected item from clx block?";
                SysCaptions_common_question[5] = "Would You like to delete selected playlist items?";

                // expressions
                SysCaptions_common_expression[0] = "Day start";
                SysCaptions_common_expression[1] = ". clock start";
                SysCaptions_common_expression[2] = "Day end";
                SysCaptions_common_expression[3] = "song";
                SysCaptions_common_expression[4] = "none";
                SysCaptions_common_expression[5] = ". clock";
                SysCaptions_common_expression[6] = "<not defined>";
                SysCaptions_common_expression[7] = "Y";
                SysCaptions_common_expression[8] = "N";
                SysCaptions_common_expression[9] = "days";
                SysCaptions_common_expression[10] = "Yes";
                SysCaptions_common_expression[11] = "No";
                SysCaptions_common_expression[12] = "show";
                SysCaptions_common_expression[13] = "hide";
                SysCaptions_common_expression[14] = "error";
                SysCaptions_common_expression[15] = "Reserve songs";
                SysCaptions_common_expression[16] = "OK";
                SysCaptions_common_expression[17] = "CANCEL";
                SysCaptions_common_expression[18] = "DELETE";
                SysCaptions_common_expression[19] = "beginning";
                SysCaptions_common_expression[20] = "underlay";
                SysCaptions_common_expression[21] = "ending";
                SysCaptions_common_expression[22] = "breaking";
                SysCaptions_common_expression[24] = "Abbrev. (max 4)";
                SysCaptions_common_expression[25] = "Short info";
                SysCaptions_common_expression[26] = "Group %(var1)";
                SysCaptions_common_expression[27] = "Type";
                SysCaptions_common_expression[28] = "RDS text";
                SysCaptions_common_expression[30] = "Songs";
                SysCaptions_common_expression[31] = "Jingles";
                SysCaptions_common_expression[32] = "Wavs";
                SysCaptions_common_expression[33] = "CLX";
                SysCaptions_common_expression[34] = "Voice";
                SysCaptions_common_expression[35] = "Info";
                SysCaptions_common_expression[40] = "NAME:";
                SysCaptions_common_expression[41] = "PASSWORD:";
                SysCaptions_common_expression[42] = "Login";
                SysCaptions_common_expression[43] = "Cancel";
                SysCaptions_common_expression[44] = "Save";
                SysCaptions_common_expression[45] = "No";
                SysCaptions_common_expression[46] = "Play";
                SysCaptions_common_expression[47] = "Kilép";
                SysCaptions_common_expression[48] = "All";
                SysCaptions_common_expression[49] = "Clear";
                SysCaptions_common_expression[50] = "Commercials";
                SysCaptions_common_expression[51] = "Teaser";
                SysCaptions_common_expression[52] = "New";
                SysCaptions_common_expression[53] = "Short name";
                SysCaptions_common_expression[54] = "Logo";
                SysCaptions_common_expression[55] = "Default language";
                SysCaptions_common_expression[56] = "News";
                SysCaptions_common_expression[57] = "Playlist";
                SysCaptions_common_expression[58] = "Templates";
                SysCaptions_common_expression[59] = "Import";
                SysCaptions_common_expression[60] = "View";
                SysCaptions_
