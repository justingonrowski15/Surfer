
using System;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUsers_Permissions_Extract_03_PlaylistEditor
    {
        public static void setPermissionLayout_03_PlaylistEditor_MainForm(Form selForm)
        {
            try
            {
                dynamic form = selForm;
                
                if (GlobalPermissions.PERM_APP_03_ped_playlist == true)
                {
                    form.MenuPLaylist.Enabled = true;
                    
                    if (GlobalSettings.defEnableCreatingMorePlaylistAtOnce == 1)
                    {
                        form.Menu_Playlist_MorePlaylistsAtOnce.Visible = true;
                    }
                    else
                    {
                        form.Menu_Playlist_MorePlaylistsAtOnce.Visible = false;
                    }
                
                    if (GlobalSettings.nrOfRadios > 1)
                    {
                        form.Menu_Playlist_Clone.Visible = true;  // added 20110427 for plaza radio
                    }
                    else
                    {
                        form.Menu_Playlist_Clone.Visible = false;
                    }
                }
                else
                {
                    form.MenuPLaylist.Enabled = false;
                }
                
                if (GlobalPermissions.PERM_APP_03_ped_templates == true)
                {
                    form.MenuTemplates.Enabled = true;
                    
                    form.Menu_Templates_edit.Enabled = false;
                    form.Menu_Templates_savetemplate.Enabled = false;
                }
                else
                {
                    form.MenuTemplates.Enabled = false;
                }
                
                if (GlobalPermissions.PERM_APP_03_ped_importexport == true)
                {
                    form.MenuImport.Enabled = true;
                    form.MenuImport_CueSettings.Enabled = false;
                }
                else
                {
                    form.MenuImport.Enabled = false;
                }
                
                if (GlobalPermissions.PERM_APP_03_ped_windows == true)
                {
                    form.MenuWindow.Enabled = true;
                    // show/hide menu items
                    form.MenuWindow_AddToPlaylistHelper.Checked = true;
                    form.MenuWindow_AddToTemplateHelper.Checked = false;
                    form.MenuWindow_AddToTemplateHelper.Enabled = false;
                }
                else
                {
                    form.MenuWindow.Enabled = false;
                }
                
                if (GlobalPermissions.PERM_APP_03_ped_maintenance == true)
                {
                    form.MenuTools.Enabled = true;
                    
                    if (GlobalSettings.adminUser == false)
                    {
                        form.MenuTools_Admin.Visible = false;
                    }
                    else
                    {
                        form.MenuTools_Admin.Visible = true;
                    }
                }
                else
                {
                    form.MenuTools.Enabled = false;
                }
                
                if (GlobalPermissions.PERM_APP_03_ped_log == true)
                {
                    form.MenuOthers.Enabled = true;
                }
                else
                {
                    form.MenuOthers.Enabled = false;
                }
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"Settings setPermissionLayout_03_PlaylistEditor_MainForm: {ex.GetHashCode()}  {ex.Message}");
            }
        }

        public static void setPermissionLayout_03_PlaylistEditor_SoundSource(Form selForm)
        {
            try
            {
                // Debug.Print "PERM_APP_12_mam_flag_D " & PERM_APP_12_mam_flag_D
                // Debug.Print "PERM_APP_12_mam_flag_S " & PERM_APP_12_mam_flag_S
                // Debug.Print "PERM_APP_12_mam_flag_C " & PERM_APP_12_mam_flag_C
                // Debug.Print "PERM_APP_12_mam_flag_V " & PERM_APP_12_mam_flag_V
                
                dynamic form = selForm;
                
                form.btnMam[0].ToolTipText = "A dal adatai a MAM-ban";
                form.btnMam[2].ToolTipText = "A szignál adatai a MAM-ban";
                form.btnMam[3].ToolTipText = "A clx adatai a MAM-ban";
                form.btnMam[4].ToolTipText = "A voice adatai a MAM-ban";
                
                form.btnMamPlus[0].ToolTipText = "Új dal felvitele";
                form.btnMamPlus[2].ToolTipText = "Új szignál felvitele";
                form.btnMamPlus[3].ToolTipText = "Új clx készítése";
                form.btnMamPlus[4].ToolTipText = "Új voice felvitele";
                
                if (GlobalPermissions.PERM_APP_12_mam_flag_D == true)
                {
                    form.btnMam[0].Tag = "";
                    form.btnMam[0].Visible = true;
                    
                    form.btnMamPlus[0].Tag = "";
                    form.btnMamPlus[0].Visible = true;
                    // Set .btnMamSearch(0).Picture = .imlSoundSource.ListImages(4).Picture
                }
                else
                {
                    form.btnMam[0].Tag = "disabled";
                    form.btnMam[0].Visible = false;
                    
                    form.btnMamPlus[0].Tag = "disabled";
                    form.btnMamPlus[0].Visible = false;
                    
                    // Set .btnMam(0).Picture = .imlSoundSource.ListImages(12).Picture
                    // Set .btnMamSearch(0).Picture = .imlSoundSource.ListImages(4).Picture
                }
                
                if (GlobalPermissions.PERM_APP_12_mam_flag_S == true)
                {
                    form.btnMam[2].Tag = "";
                    form.btnMam[2].Visible = true;
                    
                    form.btnMamPlus[2].Tag = "";
                    form.btnMamPlus[2].Visible = true;
                    
                    // Set .btnMam(2).Picture = .imlSoundSource.ListImages(4).Picture
                }
                else
                {
                    form.btnMam[2].Tag = "disabled";
                    form.btnMam[2].Visible = false;
                    
                    form.btnMamPlus[2].Tag = "disabled";
                    form.btnMamPlus[2].Visible = false;
                    // Set .btnMam(2).Picture = .imlSoundSource.ListImages(12).Picture
                }
                
                if (GlobalPermissions.PERM_APP_12_mam_flag_C == true)
                {
                    form.btnMam[3].Tag = "";
                    form.btnMam[3].Visible = true;
                    
                    form.btnMamPlus[3].Tag = "";
                    form.btnMamPlus[3].Visible = true;
                    // Set .btnMam(3).Picture = .imlSoundSource.ListImages(4).Picture
                }
                else
                {
                    form.btnMam[3].Tag = "disabled";
                    form.btnMam[3].Visible = false;
                    
                    form.btnMamPlus[3].Tag = "disabled";
                    form.btnMamPlus[3].Visible = false;
                    // Set .btnMam(3).Picture = .imlSoundSource.ListImages(12).Picture
                }
                
                if (GlobalPermissions.PERM_APP_12_mam_flag_V == true)
                {
                    form.btnMam[4].Tag = "";
                    form.btnMam[4].Visible = true;
                    
                    form.btnMamPlus[4].Tag = "";
                    form.btnMamPlus[4].Visible = true;
                    
                    // Set .btnMam(4).Picture = .imlSoundSource.ListImages(4).Picture
                }
                else
                {
                    form.btnMam[4].Tag = "disabled";
                    form.btnMam[4].Visible = false;
                    
                    form.btnMamPlus[4].Tag = "disabled";
                    form.btnMamPlus[4].Visible = false;
                    // Set .btnMam(4).Picture = .imlSoundSource.ListImages(12).Picture
                }
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", $"Settings setPermissionLayout_03_PlaylistEditor_SoundSource: {ex.GetHashCode()}  {ex.Message} {ex.StackTrace}");
            }
        }
    }
}

