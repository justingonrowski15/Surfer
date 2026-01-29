```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modCommon_Internationalisation_AdminTools
    {
        public static string[] sysCaptions_admintools_news = new string[41];
        public static string[] sysCaptions_admintools_commercials = new string[21];
        public static string[] sysCaptions_admintools_uac = new string[81];
        public static string[] sysCaptions_admintools_player = new string[41];
        public static string[] sysCaptions_admintools_reporter = new string[11];
        public static string[] sysCaptions_admintools_log = new string[11];
        public static string[] sysCaptions_admintools_versions = new string[11];
        public static string[] sysCaptions_admintools_surfer = new string[21];
        public static string[] sysCaptions_admintools_recorder = new string[11];
        public static string[] sysCaptions_admintools_switchout = new string[31];
        public static string[] sysCaptions_admintools_rds = new string[21];
        public static string[] sysCaptions_admintools_newmedia = new string[41];
        public static string[] sysCaptions_admintools_languages = new string[31];
        public static string[] sysCaptions_admintools_warning = new string[31];
        public static string[] sysCaptions_admintools_question = new string[21];
        public static string[] sysCaptions_admintools_expression = new string[61];
        public static string[] sysCaptions_admintools_jobs = new string[21];

        public static void setLanguage(int Index)
        {
            try
            {
                switch (Index)
                {
                    case 0:
                        modCommon_Internationalisation.setLanguageCommon_Hungarian();
                        setLanguageAdmintools_Hungarian();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_Hungarian();
                        modCommon_Internationalisation_Player.setLanguagePlayer_Hungarian();
                        modCommon_Internationalisation_MusicScheduler.setLanguageMusicScheduler_Hungarian();
                        modCommon_Internationalisation_Permissions.selLanguagePermission_Concat();
                        modCommon_Internationalisation_Permissions.setLanguagePermissions_Hungarian();
                        break;
                    default:
                        modCommon_Internationalisation.setLanguageCommon_English();
                        setLanguageAdmintools_English();
                        modCommon_Internationalisation_Metadata.setLanguageMetadata_English();
                        modCommon_Internationalisation_Player.setLanguagePlayer_English();
                        modCommon_Internationalisation_MusicScheduler.setLanguageMusicScheduler_English();
                        modCommon_Internationalisation_Permissions.selLanguagePermission_Concat();
                        modCommon_Internationalisation_Permissions.setLanguagePermissions_English();
                        break;
                }
            }
            catch (Exception ex)
            {
                modCommon_Logging.ErrorLogWrite("ERR", "setLanguage: " + ex.Message);
            }
        }

        public static void setLanguageAdmintools_English()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("setLanguageAdmintools_English");

                sysCaptions_admintools_jobs[0] = "General";
                sysCaptions_admintools_jobs[1] = "Paths";
                sysCaptions_admintools_jobs[2] = "Radio";
                sysCaptions_admintools_jobs[3] = "Language";
                sysCaptions_admintools_jobs[4] = "Users";
                sysCaptions_admintools_jobs[5] = "Programs";
                sysCaptions_admintools_jobs[6] = "System";
                sysCaptions_admintools_jobs[7] = "Mode";
                sysCaptions_admintools_jobs[8] = "Logs";
                sysCaptions_admintools_jobs[9] = "Archiving";
                sysCaptions_admintools_jobs[10] = "Versions";

                sysCaptions_admintools_commercials[0] = "Would You like to delete dispo zones?";
                sysCaptions_admintools_commercials[1] = "Would You like to save dispo zones?";
                sysCaptions_admintools_commercials[2] = "Dispo zones";
                sysCaptions_admintools_commercials[3] = "Day templates";
                sysCaptions_admintools_commercials[4] = "Fixed playlist item";
                sysCaptions_admintools_commercials[5] = "*Reklámblokkok szerkesztésének tiltása a Playerben";
                sysCaptions_admintools_commercials[6] = "Excell import";
                sysCaptions_admintools_commercials[7] = "Elérési utak (nem szerkeszthető)";
                sysCaptions_admintools_commercials[8] = "*Tételek száma";
                sysCaptions_admintools_commercials[9] = "*Listázás";

                sysCaptions_admintools_uac[0] = "User Access Control";
                sysCaptions_admintools_uac[1] = "*Felhasználók";
                sysCaptions_admintools_uac[2] = "*Felhasználó";
                sysCaptions_admintools_uac[3] = "*Felhasználói csoport";
                sysCaptions_admintools_uac[4] = "*Felhasználói csoportok";
                sysCaptions_admintools_uac[5] = "*Csoport";
                sysCaptions_admintools_uac[6] = "*Szűrési feltételek";
                sysCaptions_admintools_uac[7] = "*Vezetéknév";
                sysCaptions_admintools_uac[8] = "*Utónév";
                sysCaptions_admintools_uac[9] = "*Bejelentkezési név";
                sysCaptions_admintools_uac[10] = "*Beosztás";
                sysCaptions_admintools_uac[11] = "*Felelős vezető";
                sysCaptions_admintools_uac[12] = "*Állomás";
                sysCaptions_admintools_uac[13] = "*Részleg";
                sysCaptions_admintools_uac[14] = "*Épület";
                sysCaptions_admintools_uac[15] = "*Emelet";
                sysCaptions_admintools_uac[16] = "*Ajtó";
                sysCaptions_admintools_uac[17] = "*Telefonszám";
                sysCaptions_admintools_uac[18] = "*Mellék";
                sysCaptions_admintools_uac[19] = "*Mobiltelefon";
                sysCaptions_admintools_uac[20] = "*Céges mobil";
                sysCaptions_admintools_uac[21] = "*Email";
                sysCaptions_admintools_uac[22] = "*Alap adatok";
                sysCaptions_admintools_uac[23] = "*Egyéb adatok";
                sysCaptions_admintools_uac[24] = "*Jogosultságok";
                sysCaptions_admintools_uac[25] = "*Felhasználó képe";
                sysCaptions_admintools_uac[26] = "*Kép hozzáadása";
                sysCaptions_admintools_uac[27] = "*Megjegyzés";
                sysCaptions_admintools_uac[28] = "*Jogosultság lejár";
                sysCaptions_admintools_uac[29] = "*Többszörös login engedélyezése";
                sysCaptions_admintools_uac[30] = "*Új felhasználó";
                sysCaptions_admintools_uac[31] = "*engedélyezett felhasználók: %(var1)\ntiltott felhasználók:  %(var2)";
                sysCaptions_admintools_uac[32] = "*Aktív felhasználók";
                sysCaptions_admintools_uac[33] = "*Ad import";
                sysCaptions_admintools_uac[34] = "*Státusz";
                sysCaptions_admintools_uac[35] = "*Jelszó";
                sysCaptions_admintools_uac[36] = "*Név";
                sysCaptions_admintools_uac[37] = "*A csoport tagjai";
                sysCaptions_admintools_uac[38] = "*Csoport";
                sysCaptions_admintools_uac[39] = "*Hitelesítés módja";
                sysCaptions_admintools_uac[40] = "*Hitelesítés Active Directory alapján";
                sysCaptions_admintools_uac[41] = "*Rádió hozzáférés";
                sysCaptions_admintools_uac[42] = "*Kategória adatok";
                sysCaptions_admintools_uac[43] = "*Modulok és funkciók";
                sysCaptions_admintools_uac[44] = "*Billentyűparancsok";
                sysCaptions_admintools_uac[45] = "*Program modulok";
                sysCaptions_admintools_uac[46] = "*Új csoport";
                sysCaptions_admintools_uac[50] = "Task";
                sysCaptions_admintools_uac[51] = "*Dal kategóriák és hanganyagok";
                sysCaptions_admintools_uac[52] = "*Szignál kategóriák és hanganyagok";
                sysCaptions_admintools_uac[53] = "*CLX kategóriák és műsorelemek";
                sysCaptions_admintools_uac[54] = "*Voice kategóriák és hanganyagok";
                sysCaptions_admintools_uac[55] = "*Hír csoportok és kategóriák";
                sysCaptions_admintools_uac[60] = "VIS";
                sysCaptions_admintools_uac[61] = "MOD";
                sysCaptions_admintools_uac[62] = "NEW";
                sysCaptions_admintools_uac[63] = "DEL";
                sysCaptions_admintools_uac[64] = "ONA";
                sysCaptions_admintools_uac[65] = "Access";
                sysCaptions_admintools_uac[66] = "Function";
                sysCaptions_admintools_uac[70] = "*Jelszó megadása";
                sysCaptions_admintools_uac[71] = "*Jelszó csere";
                sysCaptions_admintools_uac[72] = "*Nem egyezik a két jelszó!";
                sysCaptions_admintools_uac[73] = "*A jelszó hossza %(var1) és %(var2) karakter között lehet!";
                sysCaptions_admintools_uac[74] = "*Jelszó újra";

                sysCaptions_admintools_player[1] = "*Szoftveres mixelés";
                sysCaptions_admintools_player[3] = "*Előadó/Dal figyelmeztetés";
                sysCaptions_admintools_player[4] = "*Playlist betűméret";
                sysCaptions_admintools_player[5] = "2 sor";
                sysCaptions_admintools_player[6] = "*Multi playlist betűméret n/cs";
                sysCaptions_admintools_player[7] = "*Hangkártya beállítások (saját gép)";
                sysCaptions_admintools_player[8] = "*FaderStart aktív";
                sysCaptions_admintools_player[9] = "*Inverz parancsok";
                sysCaptions_admintools_player[10] = "*Közös beállítások";
                sysCaptions_admintools_player[11] = "Crossfade";

                sysCaptions_admintools_surfer[1] = "*Surfer CartsWall beállítások (saját)";
                sysCaptions_admintools_surfer[2] = "*CartsWall 1/2 beállítások (saját)";
                sysCaptions_admintools_surfer[3] = "Items";
                sysCaptions_admintools_surfer[4] = "*Keresési találatok megjelenítése a browser ablakban";
                sysCaptions_admintools_surfer[5] = "*Sound Browser (közös beállítás)";

                sysCaptions_admintools_recorder[1] = "*Hangkártya beállítások (saját gép)";
                sysCaptions_admintools_recorder[2] = "*Felvételnél figyelmeztetés ha nincs elmentve";
                sysCaptions_admintools_recorder[3] = "*Biztonsági másolat készítése";
                sysCaptions_admintools_recorder[4] = "Blue";
                sysCaptions_admintools_recorder[5] = "Orange";
                sysCaptions_admintools_recorder[6] = "Waveform color";

                sysCaptions_admintools_switchout[1] = "Common settings";
                sysCaptions_admintools_switchout[2] = "*Lekapcsolások időzítése";
                sysCaptions_admintools_switchout[3] = "*Player beállítások (saját gép)";
                sysCaptions_admintools_switchout[4] = "This station uses SwitchOut";
                sysCaptions_admintools_switchout[5] = "Player is";
                sysCaptions_admintools_switchout[6] = "Slave computer";
                sysCaptions_admintools_switchout[7] = "Slave port";
                sysCaptions_admintools_switchout[9] = "SwitchOut is enabled";
                sysCaptions_admintools_switchout[10] = "Player host computer";
                sysCaptions_admintools_switchout[11] = "Player port";
                sysCaptions_admintools_switchout[12] = "Volume position by timer table";
                sysCaptions_admintools_switchout[13] = "Activate timer";
                sysCaptions_admintools_switchout[14] = "Start Player on local";
                sysCaptions_admintools_switchout[15] = "Stop Player on external";
                sysCaptions_admintools_switchout[16] = "Local/external captions";
                sysCaptions_admintools_switchout[17] = "Switch fade in/out time";
                sysCaptions_admintools_switchout[18] = "Serial port";
                sysCaptions_admintools_switchout[19] = "Control string";
                sysCaptions_admintools_switchout[20] = "*Hangkártya beállítások (csak saját gépen)";
                sysCaptions_admintools_switchout[21] = "Input ID";
                sysCaptions_admintools_switchout[22] = "player socket figyelés";

                sysCaptions_admintools_news[1] = "Spelling check done.";
                sysCaptions_admintools_news[2] = "Word is not found";
                sysCaptions_admintools_news[3] = "News groups and categories";
                sysCaptions_admintools_news[4] = "News group settings";
                sysCaptions_admintools_news[5] = "News group";
                sysCaptions_admintools_news[6] = "Prefix";
                sysCaptions_admintools_news[7] = "*Reklámblokkok nem szerkeszthet a 42news programban, válasszon másik clx kategóriát!";
                sysCaptions_admintools_news[8]
