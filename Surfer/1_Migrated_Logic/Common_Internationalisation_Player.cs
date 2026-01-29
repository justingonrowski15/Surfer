```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class ModCommon_Internationalisation_Player
    {
        // log
        public static string[] sysCaptions_player_log = new string[121];

        // login
        public static string[] sysCaptions_player_start = new string[52];

        // interaction
        public static string[] sysCaptions_player_warning = new string[71];
        public static string[] sysCaptions_player_question = new string[31];
        public static string[] sysCaptions_player_expression = new string[131];

        public static void setLanguagePlayer_English()
        {
            try
            {
                // LOGIN English
                sysCaptions_player_start[0] = "Loading Player...";
                sysCaptions_player_start[1] = "Player database...";
                sysCaptions_player_start[2] = "Sound system...";
                sysCaptions_player_start[3] = "Other settings...";
                sysCaptions_player_start[4] = "Songs database...";
                sysCaptions_player_start[5] = "Player database...";
                sysCaptions_player_start[6] = "Player3...";
                sysCaptions_player_start[7] = "Radio data ...";
                sysCaptions_player_start[8] = "Enviroment settings ...";
                sysCaptions_player_start[9] = "Waveform settings ...";
                sysCaptions_player_start[10] = "Enviroment settings 1 ...";
                sysCaptions_player_start[11] = "Enviroment settings 2 ...";
                sysCaptions_player_start[12] = "Enviroment settings 3 ...";
                sysCaptions_player_start[13] = "Importing songs database...";
                sysCaptions_player_start[14] = "Importing jingle groups...";
                sysCaptions_player_start[15] = "Importing jingle compilations ...";
                sysCaptions_player_start[16] = "Importing jingle database .. ";
                sysCaptions_player_start[17] = "Jingle cart ...";
                sysCaptions_player_start[18] = "Importing CLX groups ...";
                sysCaptions_player_start[19] = "Importing CLX compilations ...";
                sysCaptions_player_start[20] = "Importing Voice groups ...";
                sysCaptions_player_start[21] = "News jobs ...";
                sysCaptions_player_start[22] = "Commercials jobs ...";
                sysCaptions_player_start[23] = "Jingle cart ...";
                sysCaptions_player_start[24] = "Loading playlist ...";
                sysCaptions_player_start[25] = "Loading CLX times ...";
                sysCaptions_player_start[26] = "Loading news ...";
                sysCaptions_player_start[27] = "Loading commercials...";
                sysCaptions_player_start[28] = "Loading FadeEditor ...";
                sysCaptions_player_start[29] = "Loading SoundBrowser ...";
                sysCaptions_player_start[31] = "List of performers ...";
                sysCaptions_player_start[32] = "List of style ...";
                sysCaptions_player_start[33] = "List of category ...";
                sysCaptions_player_start[34] = "List of languages ...";
                sysCaptions_player_start[35] = "List of tempo ...";
                sysCaptions_player_start[36] = "List of publisher ...";
                sysCaptions_player_start[37] = "List of authors ...";
                sysCaptions_player_start[38] = "List of songs ...";
                sysCaptions_player_start[39] = "Wav folders ...";
                sysCaptions_player_start[40] = "List of jingles ...";
                sysCaptions_player_start[41] = "CLX groups ...";
                sysCaptions_player_start[42] = "CLX pictures ...";
                sysCaptions_player_start[43] = "CLX RDS ...";
                sysCaptions_player_start[44] = "List of CLX ...";
                sysCaptions_player_start[45] = "List of voices ...";
                sysCaptions_player_start[46] = "List of EXT voices ...";
                sysCaptions_player_start[47] = "Closing databases ...";
                sysCaptions_player_start[48] = "Other settings ...";
                sysCaptions_player_start[49] = "Loading Receditor ...";
                sysCaptions_player_start[50] = "Start Player ...";

                // INTERACTIONS warnings English
                sysCaptions_player_warning[0] = "";
                sysCaptions_player_warning[1] = "";
                sysCaptions_player_warning[2] = "";
                sysCaptions_player_warning[3] = "";
                sysCaptions_player_warning[4] = "";
                sysCaptions_player_warning[5] = "";
                sysCaptions_player_warning[6] = "";
                sysCaptions_player_warning[7] = "";
                sysCaptions_player_warning[8] = "";
                sysCaptions_player_warning[9] = "";
                sysCaptions_player_warning[10] = "";
                sysCaptions_player_warning[11] = "";
                sysCaptions_player_warning[12] = "";
                sysCaptions_player_warning[13] = "";
                sysCaptions_player_warning[14] = "";
                sysCaptions_player_warning[15] = "";
                sysCaptions_player_warning[16] = "";
                sysCaptions_player_warning[17] = "Move items in playlist\nYou must close FIX START settings first (OK button)";
                sysCaptions_player_warning[18] = "";
                sysCaptions_player_warning[19] = "You can't delete clock start";
                sysCaptions_player_warning[20] = "Refresh of following LOCKED clocks was unsuccessful:";
                sysCaptions_player_warning[21] = "Playlist is created in previous version of 42NET. Please contact your system administrator!";
                sysCaptions_player_warning[22] = "Load/save playlist\nYou must close FadeEditor first (OK button)";
                sysCaptions_player_warning[23] = "FIX START setttings\nYou must close FadeEditor first (OK button)";
                sysCaptions_player_warning[24] = "You must specify later time than actual!";
                sysCaptions_player_warning[25] = "";
                sysCaptions_player_warning[26] = "";
                sysCaptions_player_warning[27] = "";
                sysCaptions_player_warning[28] = "";
                sysCaptions_player_warning[29] = "";
                sysCaptions_player_warning[30] = "";
                sysCaptions_player_warning[31] = "Pick a date!";
                sysCaptions_player_warning[32] = "Please stop play before quitting!";
                sysCaptions_player_warning[33] = "Please save changes before quitting!";
                sysCaptions_player_warning[34] = "Current radio playlist: ";
                sysCaptions_player_warning[35] = "Before You load commercials, You must load playlist: ";
                sysCaptions_player_warning[36] = "Before You load news, You must load playlist: ";
                sysCaptions_player_warning[37] = "";
                sysCaptions_player_warning[38] = "";
                sysCaptions_player_warning[39] = "";
                sysCaptions_player_warning[40] = "Missing commercials dispo!";
                sysCaptions_player_warning[41] = "Deleting blocks";
                sysCaptions_player_warning[42] = "Missing station logo";
                sysCaptions_player_warning[43] = "Can't find logo ";
                sysCaptions_player_warning[44] = "";
                sysCaptions_player_warning[45] = "";
                sysCaptions_player_warning[46] = "No prep. playlist";
                sysCaptions_player_warning[47] = "Can't find default clx group of commercials. Please, check CLX group settings!";
                sysCaptions_player_warning[48] = "";
                sysCaptions_player_warning[49] = "";
                sysCaptions_player_warning[50] = "";
                sysCaptions_player_warning[51] = "";
                sysCaptions_player_warning[52] = "CHECK THIS PLAYLIST ITEM!!!";
                sysCaptions_player_warning[53] = "This item is set to fix start.\nPlease, delete fix timing first!";
                sysCaptions_player_warning[54] = "";
                sysCaptions_player_warning[55] = "";
                sysCaptions_player_warning[56] = "";
                sysCaptions_player_warning[57] = "";
                sysCaptions_player_warning[58] = " !!! CHECK THIS ITEM IN FadeEditor!!!";
                sysCaptions_player_warning[59] = "You can't replace Commercials CLX";
                sysCaptions_player_warning[60] = "You can't edit Commercials CLX";
                sysCaptions_player_warning[61] = "Refresh Wav item in playlist\nYou must close FadeEditor first (OK button)";
                sysCaptions_player_warning[62] = "start jingle missing: ";
                sysCaptions_player_warning[63] = "loop jingle missing:";
                sysCaptions_player_warning[64] = "ending jingle missing: ";
                sysCaptions_player_warning[65] = "";
                sysCaptions_player_warning[66] = "You can't replace this Playlist item!\nIt is set to must play";
                sysCaptions_player_warning[67] = "";

                // INTERACTIONS question English
                sysCaptions_player_question[0] = "Player is already running!\nDo you really want to run program in separate instance?";
                sysCaptions_player_question[1] = "Please, check soundcard settings in AdminTools!";
                sysCaptions_player_question[2] = "";
                sysCaptions_player_question[3] = "";
                sysCaptions_player_question[4] = "";
                sysCaptions_player_question[5] = "";
                sysCaptions_player_question[6] = "";
                sysCaptions_player_question[7] = "";
                sysCaptions_player_question[8] = "";
                sysCaptions_player_question[9] = "";
                sysCaptions_player_question[10] = "";
                sysCaptions_player_question[11] = "Would you like to reenable selected playlist item?";
                sysCaptions_player_question[12] = "You must close FadeEditor first (OK button). Would you like to proceed?";
                sysCaptions_player_question[13] = "";
                sysCaptions_player_question[14] = "";
                sysCaptions_player_question[15] = "Attempt to click panic button, are you sure?";
                sysCaptions_player_question[16] = "Caution, play will stop!";
                sysCaptions_player_question[17] = "Restart connections?";
                sysCaptions_player_question[18] = "";
                sysCaptions_player_question[19] = "";
                sysCaptions_player_question[20] = "Would you like to set Next item by actual time?";
                sysCaptions_player_question[21] = "Would you like to set Player to OnAir mode?";
                sysCaptions_player_question[22] = "Would you like to set Player to Online Editor mode?";
                sysCaptions_player_question[23] = "Surfer is disabled on this workstation\nWould you like to enable temporary Surfer?";

                // INTERACTIONS expression English
                sysCaptions_player_expression[0] = "Load playlist";
                sysCaptions_player_expression[1] = "All day";
                sysCaptions_player_expression[2] = "Commercials";
                sysCaptions_player_expression[3] = "News";
                sysCaptions_player_expression[4] = "Change DATE";
                sysCaptions_player_expression[5] = "Settings";
                sysCaptions_player_expression[6] = "Scroll enabled";
                sysCaptions_player_expression[7] = "Level meters on";
                sysCaptions_player_expression[8] = "Mixer controls enabled";
                sysCaptions_player_expression[9] = "Insert item with double click";
                sysCaptions_player_expression[10] = "PLAY commands with keyboard";
                sysCaptions_player_expression[11] = "";
                sysCaptions_player_expression[12] = "";
                sysCaptions_player_expression[13] = "";
                sysCaptions_player_expression[14] = "";
                sysCaptions_player_expression[15] = "";
                sysCaptions_player_expression[16] = "Big intro display";
                sysCaptions_player_expression[17] = "Fix start with FadeOut";
                sysCaptions_player_expression[20] = "System settings";
                sysCaptions_player_expression[21] = "Reload system settings";
                sysCaptions_player_expression[22] = "";
                sysCaptions_player_expression[23] = "Panic button !!!";
                sysCaptions_player_expression[24] = "Reconnect";
                sysCaptions_player_expression[25] = "EXIT";
                sysCaptions_player_expression[26] = "";
                sysCaptions_player_expression[27] = "";
                sysCaptions_player_expression[28] = "";
                sysCaptions_player_expression[29] = "OPTIONS";
                sysCaptions_player_expression[30] = "MIXER";
                sysCaptions_player_expression[31] = "CLX";
                sysCaptions_player_expression[32] = "TEXT";
                sysCaptions_player_expression[33] = "PLAYLIST";
                sysCaptions_player_expression[34] = "LOG";
                sysCaptions_player_expression[35] = "SWITCH";
                sysCaptions_player_expression[36] = "RESRV";
                sysCaptions_player_expression[37] = "";
                sysCaptions_player_expression[38] = "save previous clock";
                sysCaptions_player_expression[39] = "save %(var1) clock";
                sysCaptions_player_expression[40] = "load %(var1). clock";
                sysCaptions_player_expression[41] = "load clocks from %(var1)";
                sysCaptions_player_expression[42] = "lock clock %(var1)";
                sysCaptions_player_expression[43] = "unlock clock %(var1)";
                sysCaptions_player_expression[44] = "Next fix item";
                sysCaptions_player_expression[45] = "copy clock %(var1)";
                sysCaptions_player_expression[46] = "late";
                sysCaptions_player_expression[47] = "plus";
                sysCaptions_player_expression[48] = "paste clock %(var1) to clock %(var2)";
                sysCaptions_player_expression[49] = "time counter";
                sysCaptions_player_expression[50] = "PREP. PLAYLIST";
                sysCaptions_player_expression[60] = "In %(var1) playlist loaded in %(var2) seconds";
                sysCaptions_player_expression[64] = "In %(var1) between %(var2) and %(var3), %(var4) commercials loaded in %(var5) seconds";
                sysCaptions_player_expression[65] = "In %(var1) between %(var2
