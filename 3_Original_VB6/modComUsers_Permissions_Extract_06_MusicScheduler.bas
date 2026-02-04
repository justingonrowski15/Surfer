Attribute VB_Name = "modComUsers_Permissions_Extract_06_MusicScheduler"
Option Explicit

Public Sub setPermissionLayout_06_MusicScheduler()
On Error GoTo ErrorHandler
     
    With frm42selector
        ' tab 0
        .ToolbarStructures.Visible = PERM_APP_06_mus_settings
        
        ' tab 1
        .cboSongCat.Enabled = PERM_APP_06_mus_settings
        .cboHighCat.Enabled = PERM_APP_06_mus_settings
        
        ' tab 2
        .btnRaiseCategoryReceiver.Enabled = PERM_APP_06_mus_songs
        .btnCountCategoryReceiver.Enabled = PERM_APP_06_mus_songs
        .btnSourceIsCategory.Enabled = PERM_APP_06_mus_songs
       
        .btnRaiseStyleReceiver.Enabled = PERM_APP_06_mus_songs
        .btnCountStyleReceiver.Enabled = PERM_APP_06_mus_songs
        .btnSourceIsStyle.Enabled = PERM_APP_06_mus_songs
        
        .btnRaiseTempoReceiver.Enabled = PERM_APP_06_mus_songs
        .btnCountTempoReceiver.Enabled = PERM_APP_06_mus_songs
        .btnSourceIsTempo.Enabled = PERM_APP_06_mus_songs
        
        .btnRaiseLanguageReceiver.Enabled = PERM_APP_06_mus_songs
        .btnCountLanguageReceiver.Enabled = PERM_APP_06_mus_songs
        .btnSourceIsLanguage.Enabled = PERM_APP_06_mus_songs
        
        .btnSourceIsFit.Enabled = PERM_APP_06_mus_songs
        .btnSourceIsAct.Enabled = PERM_APP_06_mus_songs
        .btnSourceIsInList.Enabled = PERM_APP_06_mus_songs
        
        ' tab 3
        .btnCountJingleGroupReceiver.Enabled = PERM_APP_06_mus_jingles
        .btnSourceIsJingleGroup.Enabled = PERM_APP_06_mus_jingles
        .btnSourceIsAutomaticSelection.Enabled = PERM_APP_06_mus_jingles
        .btnSourceIsRadio.Enabled = PERM_APP_06_mus_jingles
        
        .btnCompactJingles(1).Enabled = PERM_APP_06_mus_jingles
        .btnCompactJingles(2).Enabled = PERM_APP_06_mus_jingles
        .btnCompactJingles(3).Enabled = PERM_APP_06_mus_jingles
        .btnCompactJingles(4).Enabled = PERM_APP_06_mus_jingles
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setPermissionLayout_08_MusicScheduler: " & Err.Number & "  " & Err.Description)
End Sub
