
using System;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUsers_Permissions_Extract_06_MusicScheduler
    {
        public static void setPermissionLayout_06_MusicScheduler()
        {
            try
            {
                var frm = frm42selector.Instance;
                
                // tab 0
                frm.ToolbarStructures.Visible = GlobalPermissions.PERM_APP_06_mus_settings;
                
                // tab 1
                frm.cboSongCat.Enabled = GlobalPermissions.PERM_APP_06_mus_settings;
                frm.cboHighCat.Enabled = GlobalPermissions.PERM_APP_06_mus_settings;
                
                // tab 2
                frm.btnRaiseCategoryReceiver.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnCountCategoryReceiver.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnSourceIsCategory.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                
                frm.btnRaiseStyleReceiver.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnCountStyleReceiver.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnSourceIsStyle.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                
                frm.btnRaiseTempoReceiver.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnCountTempoReceiver.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnSourceIsTempo.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                
                frm.btnRaiseLanguageReceiver.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnCountLanguageReceiver.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnSourceIsLanguage.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                
                frm.btnSourceIsFit.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnSourceIsAct.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                frm.btnSourceIsInList.Enabled = GlobalPermissions.PERM_APP_06_mus_songs;
                
                // tab 3
                frm.btnCountJingleGroupReceiver.Enabled = GlobalPermissions.PERM_APP_06_mus_jingles;
                frm.btnSourceIsJingleGroup.Enabled = GlobalPermissions.PERM_APP_06_mus_jingles;
                frm.btnSourceIsAutomaticSelection.Enabled = GlobalPermissions.PERM_APP_06_mus_jingles;
                frm.btnSourceIsRadio.Enabled = GlobalPermissions.PERM_APP_06_mus_jingles;
                
                frm.btnCompactJingles[1].Enabled = GlobalPermissions.PERM_APP_06_mus_jingles;
                frm.btnCompactJingles[2].Enabled = GlobalPermissions.PERM_APP_06_mus_jingles;
                frm.btnCompactJingles[3].Enabled = GlobalPermissions.PERM_APP_06_mus_jingles;
                frm.btnCompactJingles[4].Enabled = GlobalPermissions.PERM_APP_06_mus_jingles;
            }
            catch (Exception ex)
            {
                ErrorLogger.ErrorLogWrite("ERR", $"setPermissionLayout_08_MusicScheduler: {ex.HResult}  {ex.Message}");
            }
        }
    }
}

