using System;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class ModCommonInternationalisationEditor
    {
        public static string[] SysCaptionsEditorMenuPlaylist = new string[22];
        public static string[] SysCaptionsEditorMenuTemplates = new string[22];
        public static string[] SysCaptionsEditorMenuImport = new string[21];
        public static string[] SysCaptionsEditorMenuWindow = new string[10];
        public static string[] SysCaptionsEditorMenuTools = new string[21];
        public static string[] SysCaptionsEditorMenuOthers = new string[9];

        public static string[] SysCaptionsEditorTemplatesettings = new string[31];
        public static string[] SysCaptionsEditorCheckclxsettings = new string[21];
        public static string[] SysCaptionsEditorDeletefromplaylist = new string[21];
        public static string[] SysCaptionsEditorReservesongs = new string[11];
        public static string[] SysCaptionsEditorFixstartsettings = new string[13];

        public static string[] SysCaptionsEditorImport = new string[61];
        public static string[] SysCaptionsEditorStatistics = new string[61];
        public static string[] SysCaptionsEditorSelection = new string[61];

        public static string[] SysCaptionsEditorWarning = new string[41];
        public static string[] SysCaptionsEditorQuestion = new string[51];
        public static string[] SysCaptionsEditorExpression = new string[101];

        public static void SetLanguage(int index)
        {
            try
            {
                switch (index)
                {
                    case 0:
                        ModCommonInternationalisation.SetLanguageCommonHungarian();
                        SetLanguageEditorHungarian();
                        ModCommonInternationalisationMetadata.SetLanguageMetadataHungarian();
                        ModCommonInternationalisationPermissions.SetLanguagePermissionsHungarian();
                        ModCommonInternationalisationMusicScheduler.SetLanguageMusicSchedulerEnglish();
                        break;
                    default:
                        ModCommonInternationalisation.SetLanguageCommonEnglish();
                        SetLanguageEditorEnglish();
                        ModCommonInternationalisationMetadata.SetLanguageMetadataEnglish();
                        ModCommonInternationalisationPermissions.SetLanguagePermissionsEnglish();
                        ModCommonInternationalisationMusicScheduler.SetLanguageMusicSchedulerEnglish();
                        break;
                }
            }
            catch (Exception ex)
            {
                ModCommonBasic.ErrorLogWrite("PLAYER-ERR", $"setLanguage: {ex.Message}");
            }
        }

        public static void SetLanguageEditorEnglish()
        {
            try
            {
                SysCaptionsEditorMenuPlaylist[0] = "New playlist";
                SysCaptionsEditorMenuPlaylist[1] = "Load playlist";
                SysCaptionsEditorMenuPlaylist[2] = "Save";
                SysCaptionsEditorMenuPlaylist[3] = "Save as";
                SysCaptionsEditorMenuPlaylist[4] = "Save as template";
                SysCaptionsEditorMenuPlaylist[5] = "Save as temporary playlist";
                SysCaptionsEditorMenuPlaylist[6] = "Switch templates";
                SysCaptionsEditorMenuPlaylist[7] = "New playlist (automatic)";
                SysCaptionsEditorMenuPlaylist[8] = "Playlist statistics";
                SysCaptionsEditorMenuPlaylist[9] = "Clone playlist";
                SysCaptionsEditorMenuPlaylist[10] = "Create more days at once";
                SysCaptionsEditorMenuPlaylist[11] = "Export sound";
                SysCaptionsEditorMenuPlaylist[12] = "Save as backup playlist";

                SysCaptionsEditorMenuTemplates[0] = "New playlist template";
                SysCaptionsEditorMenuTemplates[1] = "Load playlist template";
                SysCaptionsEditorMenuTemplates[2] = "Save playlist template";
                SysCaptionsEditorMenuTemplates[4] = "Edit playlist template";

                SysCaptionsEditorMenuImport[0] = "Import song structure";
                SysCaptionsEditorMenuImport[1] = "Import songs from playlist";
                SysCaptionsEditorMenuImport[2] = "Import songs from external selectors ";
                SysCaptionsEditorMenuImport[3] = "Import songs to database";
                SysCaptionsEditorMenuImport[4] = "Import temporary playlist";
                SysCaptionsEditorMenuImport[5] = "Load news and commercials";
                SysCaptionsEditorMenuImport[7] = "Import Cue points";
                SysCaptionsEditorMenuImport[8] = "Import jingles and commercials";
                SysCaptionsEditorMenuImport[9] = "Import/Export";
                SysCaptionsEditorMenuImport[10] = "Export database";

                SysCaptionsEditorMenuWindow[1] = "Sound database";
                SysCaptionsEditorMenuWindow[2] = "Statistics";
                SysCaptionsEditorMenuWindow[3] = "Change songs";
                SysCaptionsEditorMenuWindow[4] = "Rotation";
                SysCaptionsEditorMenuWindow[5] = "Notepad";
                SysCaptionsEditorMenuWindow[6] = "Playlist helper";
                SysCaptionsEditorMenuWindow[8] = "Template helper";

                SysCaptionsEditorMenuTools[1] = "Check songs";
                SysCaptionsEditorMenuTools[2] = "Check length";
                SysCaptionsEditorMenuTools[3] = "Check rotation";
                SysCaptionsEditorMenuTools[4] = "Check cue points";
                SysCaptionsEditorMenuTools[5] = "Check CLX compilations";
                SysCaptionsEditorMenuTools[6] = "Check fix items";
                SysCaptionsEditorMenuTools[7] = "Delete templates";
                SysCaptionsEditorMenuTools[8] = "Playlist: restore points";
                SysCaptionsEditorMenuTools[9] = "Ideiglenes műsorlisták karbantartása";
                SysCaptionsEditorMenuTools[10] = "Check clocks";
                SysCaptionsEditorMenuTools[11] = "Stop all sound";
                SysCaptionsEditorMenuTools[13] = "Repair performers";

                SysCaptionsEditorMenuOthers[0] = "Print actual playlist";
                SysCaptionsEditorMenuOthers[2] = "Log - check commercials";
                SysCaptionsEditorMenuOthers[3] = "Log - check rotation";
                SysCaptionsEditorMenuOthers[4] = "Top lists";
                SysCaptionsEditorMenuOthers[7] = "Log - any item";
                SysCaptionsEditorMenuOthers[8] = "Else";

                SysCaptionsEditorTemplatesettings[0] = "Template settings";
                SysCaptionsEditorTemplatesettings[1] = "Songs and jingles";
                SysCaptionsEditorTemplatesettings[2] = "Structure from MusicScheduler";
                SysCaptionsEditorTemplatesettings[3] = "Custom";
                SysCaptionsEditorTemplatesettings[4] = "nr of songs";
                SysCaptionsEditorTemplatesettings[5] = "length of songs";
                SysCaptionsEditorTemplatesettings[6] = "Music structure";
                SysCaptionsEditorTemplatesettings[7] = "jingles freq.";
                SysCaptionsEditorTemplatesettings[8] = "length of jingles";
                SysCaptionsEditorTemplatesettings[9] = "selected";
                SysCaptionsEditorTemplatesettings[10] = "all";
                SysCaptionsEditorTemplatesettings[11] = "Template from Commercials";
                SysCaptionsEditorTemplatesettings[12] = "Template";
                SysCaptionsEditorTemplatesettings[15] = "Songs first";
                SysCaptionsEditorTemplatesettings[16] = "Jingles first";
                SysCaptionsEditorTemplatesettings[18] = "Songs and jingles";
                SysCaptionsEditorTemplatesettings[19] = "Commercials";

                SysCaptionsEditorDeletefromplaylist[0] = "Delete items from playlist";
                SysCaptionsEditorDeletefromplaylist[5] = "All CLX";
                SysCaptionsEditorDeletefromplaylist[6] = "All commercial CLX";
                SysCaptionsEditorDeletefromplaylist[7] = "Empty commercial CLX";
                SysCaptionsEditorDeletefromplaylist[9] = "Other items";
                SysCaptionsEditorDeletefromplaylist[10] = "Template items (O, J, d, s)";
                SysCaptionsEditorDeletefromplaylist[11] = "Interval";

                SysCaptionsEditorCheckclxsettings[0] = "Check CLX compilations";
                SysCaptionsEditorCheckclxsettings[1] = "List CLX items";
                SysCaptionsEditorCheckclxsettings[3] = "Actualize compilations";
                SysCaptionsEditorCheckclxsettings[4] = "Wrong settings";
                SysCaptionsEditorCheckclxsettings[10] = "Amennyiben változtatott a műsorelemek beállításain (pl. hanganyagot cserált), ez a funkció aktualizálja a műsorelemeket.\nElvégzi az aktualizálást?\"";
                SysCaptionsEditorCheckclxsettings[11] = "Check OK!";
                SysCaptionsEditorCheckclxsettings[12] = "No such CLX";
                SysCaptionsEditorCheckclxsettings[14] = "Please load playlist or template You wish to check!";

                SysCaptionsEditorSelection[0] = "Automatic selection";
                SysCaptionsEditorSelection[1] = "Start selection";
                SysCaptionsEditorSelection[2] = "Song preference";
                SysCaptionsEditorSelection[4] = "Selecting songs";
                ModCommonInternationalisation.SysTimeExpression[3] = "clock";
                SysCaptionsEditorSelection[7] = "The selection is complete.";
                SysCaptionsEditorSelection[10] = "Oldest play";
                SysCaptionsEditorSelection[11] = "Infrequent";
                SysCaptionsEditorSelection[12] = "No preference";
                SysCaptionsEditorSelection[13] = "If no match found";
                SysCaptionsEditorSelection[14] = "Choose from category";
                SysCaptionsEditorSelection[15] = "Leave empty";
                SysCaptionsEditorSelection[16] = "Log selection process";
                SysCaptionsEditorSelection[17] = "Jingles frequency";
                SysCaptionsEditorSelection[18] = "Force 3rd try";
                SysCaptionsEditorSelection[19] = "OK";
                SysCaptionsEditorSelection[20] = "[day filter     :";
                SysCaptionsEditorSelection[21] = "[ previous day  :";
                SysCaptionsEditorSelection[22] = "clock] prev play:";
                SysCaptionsEditorSelection[23] = "[ song distance:";
                SysCaptionsEditorSelection[24] = "clock] last play:";
                SysCaptionsEditorSelection[25] = "[ perf distance:";
                SysCaptionsEditorSelection[26] = "clock] last play:";
                SysCaptionsEditorSelection[27] = "[perf2 distance:";
                SysCaptionsEditorSelection[28] = "[perf3 distance:";
                SysCaptionsEditorSelection[29] = "logged category:";
                SysCaptionsEditorSelection[30] = "logged selection";
                SysCaptionsEditorSelection[31] = "Selecting jingles";
                SysCaptionsEditorSelection[32] = "Rotation in:";
                SysCaptionsEditorSelection[33] = "onair + playlist";
                SysCaptionsEditorSelection[34] = "only playlist";
                SysCaptionsEditorSelection[35] = "Look up days";
                SysCaptionsEditorSelection[36] = "External selector";
                SysCaptionsEditorSelection[37] = "Trim overflowed on save";
                SysCaptionsEditorSelection[38] = "Todays rotation";
                SysCaptionsEditorSelection[39] = "Hook intervals:";
                SysCaptionsEditorSelection[40] = "Select music structure";
                SysCaptionsEditorSelection[41] = "All day";
                SysCaptionsEditorSelection[42] = "Selected clocks";
                SysCaptionsEditorSelection[43] = "Every clock";
                SysCaptionsEditorSelection[44] = "Delete";

                SysCaptionsEditorFixstartsettings[0] = "Playlist item settings";
                SysCaptionsEditorFixstartsettings[3] = "AUT STA";
                SysCaptionsEditorFixstartsettings[4] = "DELETE";
                SysCaptionsEditorFixstartsettings[5] = "CLX group";
                SysCaptionsEditorFixstartsettings[6] = "Compilation";
                SysCaptionsEditorFixstartsettings[7] = "Announcer";
                SysCaptionsEditorFixstartsettings[8] = "Show";
                SysCaptionsEditorFixstartsettings[9] = "Must play";
                SysCaptionsEditorFixstartsettings[10] = "Voice group";
                SysCaptionsEditorFixstartsettings[11] = "Start mode";

                SysCaptionsEditorImport[0] = "Import songs";
                SysCaptionsEditorImport[3] = "Shuffle";
                SysCaptionsEditorImport[6] = "File";
                SysCaptionsEditorImport[7] = "Original files from server";
                SysCaptionsEditorImport[8] = "Copy files to export folder";
                SysCaptionsEditorImport[9] = "Path in file";
                SysCaptionsEditorImport[11] = "Output type";
                SysCaptionsEditorImport[14] = "create teaser (if available)";
                SysCaptionsEditorImport[15] = "name file by:";
                SysCaptionsEditorImport[16] = "original title";
                SysCaptionsEditorImport[17] = "42net ID";
                SysCaptionsEditorImport[18] = "current order";
                SysCaptionsEditorImport[19] = "convert to mp3";
                SysCaptionsEditorImport[20] = "Teaser path";
                SysCaptionsEditorImport[21] = "Picture path";
                SysCaptionsEditorImport[30] = "Delimiter";
                SysCaptionsEditorImport[31] = "Automatic external ID";
                SysCaptionsEditorImport[32] = "Import folder";
                SysCaptionsEditorImport[33] = "Own folder";
                SysCaptionsEditor
