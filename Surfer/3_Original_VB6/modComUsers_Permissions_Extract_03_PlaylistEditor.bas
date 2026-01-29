Attribute VB_Name = "modComUsers_Permissions_Extract_03_PlaylistEditor"
Option Explicit

Public Sub setPermissionLayout_03_PlaylistEditor_MainForm(ByVal selForm As Form)
On Error GoTo ErrorHandler
    
    With selForm
        
        If PERM_APP_03_ped_playlist = True Then
            .MenuPLaylist.Enabled = True
            
            If defEnableCreatingMorePlaylistAtOnce = 1 Then
                .Menu_Playlist_MorePlaylistsAtOnce.Visible = True
            Else
                .Menu_Playlist_MorePlaylistsAtOnce.Visible = False
            End If
        
            If nrOfRadios > 1 Then
                .Menu_Playlist_Clone.Visible = True  ' added 20110427 for plaza radio
            Else
                .Menu_Playlist_Clone.Visible = False
            End If
        
        Else
            .MenuPLaylist.Enabled = False
        End If
        
        If PERM_APP_03_ped_templates = True Then
            .MenuTemplates.Enabled = True
            
            .Menu_Templates_edit.Enabled = False
            .Menu_Templates_savetemplate.Enabled = False
        Else
            .MenuTemplates.Enabled = False
        End If
        
        If PERM_APP_03_ped_importexport = True Then
            .MenuImport.Enabled = True
            .MenuImport_CueSettings.Enabled = False
        Else
            .MenuImport.Enabled = False
        End If
        
        If PERM_APP_03_ped_windows = True Then
            .MenuWindow.Enabled = True
            'show/hide menu items
            .MenuWindow_AddToPlaylistHelper.Checked = True
            .MenuWindow_AddToTemplateHelper.Checked = False
            .MenuWindow_AddToTemplateHelper.Enabled = False
        Else
            .MenuWindow.Enabled = False
        End If
        
        If PERM_APP_03_ped_maintenance = True Then
            .MenuTools.Enabled = True
            
            If adminUser = False Then
                .MenuTools_Admin.Visible = False
            Else
                .MenuTools_Admin.Visible = True
            End If
            
        Else
            .MenuTools.Enabled = False
        End If
        
        If PERM_APP_03_ped_log = True Then
            .MenuOthers.Enabled = True
        Else
            .MenuOthers.Enabled = False
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionLayout_03_PlaylistEditor_MainForm: " & Err.Number & "  " & Err.Description)
End Sub

Public Sub setPermissionLayout_03_PlaylistEditor_SoundSource(ByVal selForm As Form)
On Error GoTo ErrorHandler
    
    'Debug.Print "PERM_APP_12_mam_flag_D " & PERM_APP_12_mam_flag_D
    'Debug.Print "PERM_APP_12_mam_flag_S " & PERM_APP_12_mam_flag_S
    'Debug.Print "PERM_APP_12_mam_flag_C " & PERM_APP_12_mam_flag_C
    'Debug.Print "PERM_APP_12_mam_flag_V " & PERM_APP_12_mam_flag_V
    
    
    
    With selForm
        .btnMam(0).ToolTipText = "A dal adatai a MAM-ban"
        .btnMam(2).ToolTipText = "A szignál adatai a MAM-ban"
        .btnMam(3).ToolTipText = "A clx adatai a MAM-ban"
        .btnMam(4).ToolTipText = "A voice adatai a MAM-ban"
        
        .btnMamPlus(0).ToolTipText = "Új dal felvitele"
        .btnMamPlus(2).ToolTipText = "Új szignál felvitele"
        .btnMamPlus(3).ToolTipText = "Új clx készítése"
        .btnMamPlus(4).ToolTipText = "Új voice felvitele"
        
        
        If PERM_APP_12_mam_flag_D = True Then
            .btnMam(0).Tag = ""
            .btnMam(0).Visible = True
            
            .btnMamPlus(0).Tag = ""
            .btnMamPlus(0).Visible = True
            'Set .btnMamSearch(0).Picture = .imlSoundSource.ListImages(4).Picture
        Else
            .btnMam(0).Tag = "disabled"
            .btnMam(0).Visible = False
            
            .btnMamPlus(0).Tag = "disabled"
            .btnMamPlus(0).Visible = False
            
            'Set .btnMam(0).Picture = .imlSoundSource.ListImages(12).Picture
            'Set .btnMamSearch(0).Picture = .imlSoundSource.ListImages(4).Picture
        End If
        
        If PERM_APP_12_mam_flag_S = True Then
            .btnMam(2).Tag = ""
            .btnMam(2).Visible = True
            
            .btnMamPlus(2).Tag = ""
            .btnMamPlus(2).Visible = True
            
            'Set .btnMam(2).Picture = .imlSoundSource.ListImages(4).Picture
        Else
            .btnMam(2).Tag = "disabled"
            .btnMam(2).Visible = False
            
            .btnMamPlus(2).Tag = "disabled"
            .btnMamPlus(2).Visible = False
            'Set .btnMam(2).Picture = .imlSoundSource.ListImages(12).Picture
        End If
        
        If PERM_APP_12_mam_flag_C = True Then
            .btnMam(3).Tag = ""
            .btnMam(3).Visible = True
            
            .btnMamPlus(3).Tag = ""
            .btnMamPlus(3).Visible = True
            'Set .btnMam(3).Picture = .imlSoundSource.ListImages(4).Picture
        Else
            .btnMam(3).Tag = "disabled"
            .btnMam(3).Visible = False
            
            .btnMamPlus(3).Tag = "disabled"
            .btnMamPlus(3).Visible = False
            'Set .btnMam(3).Picture = .imlSoundSource.ListImages(12).Picture
        End If
        
        If PERM_APP_12_mam_flag_V = True Then
            .btnMam(4).Tag = ""
            .btnMam(4).Visible = True
            
            .btnMamPlus(4).Tag = ""
            .btnMamPlus(4).Visible = True
            
            'Set .btnMam(4).Picture = .imlSoundSource.ListImages(4).Picture
        Else
            .btnMam(4).Tag = "disabled"
            .btnMam(4).Visible = False
            
            .btnMamPlus(4).Tag = "disabled"
            .btnMamPlus(4).Visible = False
            'Set .btnMam(4).Picture = .imlSoundSource.ListImages(12).Picture
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionLayout_03_PlaylistEditor_SoundSource: " & Err.Number & "  " & Err.Description & " " & Erl)
End Sub
