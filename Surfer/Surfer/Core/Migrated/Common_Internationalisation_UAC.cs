```csharp
using System;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_UAC
    {
        public static string[] sysCap_Perm_01_AdminTools = new string[31];
        public static string[] sysCap_Perm_02_Player = new string[31];
        public static string[] sysCap_Perm_03_PlaylistEditor = new string[31];
        public static string[] sysCap_Perm_04_Surfer = new string[31];
        public static string[] sysCap_Perm_05_StationCheck = new string[31];
        public static string[] sysCap_Perm_06_MusicScheduler = new string[31];
        public static string[] sysCap_Perm_07_NewMedia = new string[31];
        public static string[] sysCap_Perm_08_Commercials = new string[41];
        public static string[] sysCap_Perm_09_News = new string[31];
        public static string[] sysCap_Perm_10_SimpleCLX = new string[31];
        public static string[] sysCap_Perm_11_Reporter = new string[31];
        public static string[] sysCap_Perm_11_12_MAM = new string[71];

        public static void selLanguagePermission_Concat()
        {
            try
            {
                sysCap_Perm_04_Surfer[2] = modCommon_Internationalisation.sysCaptions_common_expression[64];
                sysCap_Perm_04_Surfer[3] = modCommon_Internationalisation.sysCaptions_common_expression[64] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[30];
                sysCap_Perm_04_Surfer[4] = modCommon_Internationalisation.sysCaptions_common_expression[64] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[31];
                sysCap_Perm_04_Surfer[5] = modCommon_Internationalisation.sysCaptions_common_expression[64] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[32];
                sysCap_Perm_04_Surfer[6] = modCommon_Internationalisation.sysCaptions_common_expression[64] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[33];
                sysCap_Perm_04_Surfer[7] = modCommon_Internationalisation.sysCaptions_common_expression[64] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[34];

                sysCap_Perm_11_12_MAM[2] = modCommon_Internationalisation.sysCaptions_common_expression[71] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[30];
                sysCap_Perm_11_12_MAM[3] = modCommon_Internationalisation.sysCaptions_common_expression[71] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[31];
                sysCap_Perm_11_12_MAM[4] = modCommon_Internationalisation.sysCaptions_common_expression[71] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[33];
                sysCap_Perm_11_12_MAM[5] = modCommon_Internationalisation.sysCaptions_common_expression[71] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[34];
                sysCap_Perm_11_12_MAM[6] = modCommon_Internationalisation.sysCaptions_common_expression[71] + ": " + modCommon_Internationalisation.sysCaptions_common_expression[50];

                sysCap_Perm_11_12_MAM[10] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[31];

                sysCap_Perm_11_12_MAM[11] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[33];
                sysCap_Perm_11_12_MAM[12] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[34];
                sysCap_Perm_11_12_MAM[13] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[35];
                sysCap_Perm_11_12_MAM[14] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[36];
                sysCap_Perm_11_12_MAM[15] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[37];
                sysCap_Perm_11_12_MAM[16] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[38];
                sysCap_Perm_11_12_MAM[17] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[32];
                sysCap_Perm_11_12_MAM[18] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[256];
                sysCap_Perm_11_12_MAM[19] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[40];
                sysCap_Perm_11_12_MAM[20] = modCommon_Internationalisation.sysCaptions_common_expression[30] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[41];

                sysCap_Perm_11_12_MAM[21] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[31];
                sysCap_Perm_11_12_MAM[22] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[33];
                sysCap_Perm_11_12_MAM[23] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[34];
                sysCap_Perm_11_12_MAM[24] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[35];
                sysCap_Perm_11_12_MAM[25] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[36];
                sysCap_Perm_11_12_MAM[26] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[37];
                sysCap_Perm_11_12_MAM[27] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[38];
                sysCap_Perm_11_12_MAM[28] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[32];
                sysCap_Perm_11_12_MAM[29] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[256];
                sysCap_Perm_11_12_MAM[30] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[40];

                sysCap_Perm_11_12_MAM[31] = modCommon_Internationalisation.sysCaptions_common_expression[31] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[41];
                sysCap_Perm_11_12_MAM[33] = modCommon_Internationalisation.sysCaptions_common_expression[33] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[256];

                sysCap_Perm_11_12_MAM[40] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[31];

                sysCap_Perm_11_12_MAM[41] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[33];
                sysCap_Perm_11_12_MAM[42] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[34];
                sysCap_Perm_11_12_MAM[43] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[35];
                sysCap_Perm_11_12_MAM[44] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[36];
                sysCap_Perm_11_12_MAM[45] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[37];
                sysCap_Perm_11_12_MAM[46] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[38];
                sysCap_Perm_11_12_MAM[47] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[32];
                sysCap_Perm_11_12_MAM[48] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[256];
                sysCap_Perm_11_12_MAM[49] = modCommon_Internationalisation.sysCaptions_common_expression[34] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[41];
                sysCap_Perm_11_12_MAM[50] = modCommon_Internationalisation.sysCaptions_common_expression[50] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[31];

                sysCap_Perm_11_12_MAM[51] = modCommon_Internationalisation.sysCaptions_common_expression[50] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[33];
                sysCap_Perm_11_12_MAM[52] = modCommon_Internationalisation.sysCaptions_common_expression[50] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[34];
                sysCap_Perm_11_12_MAM[53] = modCommon_Internationalisation.sysCaptions_common_expression[50] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[35];
                sysCap_Perm_11_12_MAM[54] = modCommon_Internationalisation.sysCaptions_common_expression[50] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[36];
                sysCap_Perm_11_12_MAM[55] = modCommon_Internationalisation.sysCaptions_common_expression[50] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[37];
                sysCap_Perm_11_12_MAM[56] = modCommon_Internationalisation.sysCaptions_common_expression[50] + ": " + modCommon_Internationalisation.sysCaptions_common_metadata[38];
            }
            catch (Exception ex)
            {
                modCommon_Logging.ErrorLogWrite("ERR", "selLanguagePermission_Concat: " + ex.Message);
            }
        }

        public static void setLanguagePermissions_English()
        {
            try
            {
                selLanguagePermission_Concat();

                sysCap_Perm_01_AdminTools[2] = "Path settings";
                sysCap_Perm_01_AdminTools[3] = "*Rádió adatainak szerkesztése";
                sysCap_Perm_01_AdminTools[4] = "User Access Control";
                sysCap_Perm_01_AdminTools[5] = "Commercials settings";
                sysCap_Perm_01_AdminTools[6] = "News settings";
                sysCap_Perm_01_AdminTools[7] = "Player settings";
                sysCap_Perm_01_AdminTools[8] = "Reporter settings";
                sysCap_Perm_01_AdminTools[9] = "RDS settings";
                sysCap_Perm_01_AdminTools[10] = "SwitchOut settings";
                sysCap_Perm_01_AdminTools[11] = "View log";
                sysCap_Perm_01_AdminTools[12] = "Synchronization tasks";
                sysCap_Perm_01_AdminTools[13] = "Synchronization application";
                sysCap_Perm_01_AdminTools[14] = "View versions";
                sysCap_Perm_01_AdminTools[15] = "Recording mode settings";
                sysCap_Perm_01_AdminTools[16] = "Surfer
