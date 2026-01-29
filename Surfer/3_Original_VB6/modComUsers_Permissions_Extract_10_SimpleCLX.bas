Attribute VB_Name = "modComUsers_Permissions_Extract_10_SimpleCLX"
Option Explicit

Public Sub setPermissionLayout_10_SimpleCLX(ByVal searchForm As Form)
On Error GoTo ErrorHandler
    
    With searchForm
        ' blocks
        .cmdSetDate.Enabled = PERM_APP_10_smp_blocks
        .cboCLXGroups.Enabled = PERM_APP_10_smp_blocks
        .cmdRefresh(0).Enabled = PERM_APP_10_smp_blocks
        .cmdRefresh(1).Enabled = PERM_APP_10_smp_blocks
        .cboVoiceGroups.Enabled = PERM_APP_10_smp_blocks
        
        .cmdSetDefaultSource.Enabled = PERM_APP_10_smp_blocks_wavsource
        .cmdExportSettings.Enabled = PERM_APP_10_smp_blocks_export_settings
        
        'import
        .cmdStartStopWatch.Enabled = PERM_APP_10_smp_import_clx_startstop
        .cmdStartStopWatch_ImportWavs.Enabled = PERM_APP_10_smp_import_wav_startstop
        
        ' settings
        .cmdSetImportSource.Enabled = PERM_APP_10_smp_import_settings
        .cmdSetImportBackupPath.Enabled = PERM_APP_10_smp_import_settings
        
        
        
        .btnSystem(0).Enabled = PERM_APP_10_smp_blocks
        .btnSystem(1).Enabled = PERM_APP_10_smp_import_clx
        .btnSystem(2).Enabled = PERM_APP_10_smp_import_settings
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "Settings setPermissionLayout_10_SimpleCLX: " & Err.Number & "  " & Err.Description)
End Sub
