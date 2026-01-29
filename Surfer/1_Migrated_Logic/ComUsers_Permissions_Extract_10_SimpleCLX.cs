
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUsers_Permissions_Extract_10_SimpleCLX
    {
        public static void setPermissionLayout_10_SimpleCLX(dynamic searchForm)
        {
            try
            {
                // blocks
                searchForm.cmdSetDate.Enabled = PermissionsModule.PERM_APP_10_smp_blocks;
                searchForm.cboCLXGroups.Enabled = PermissionsModule.PERM_APP_10_smp_blocks;
                searchForm.cmdRefresh[0].Enabled = PermissionsModule.PERM_APP_10_smp_blocks;
                searchForm.cmdRefresh[1].Enabled = PermissionsModule.PERM_APP_10_smp_blocks;
                searchForm.cboVoiceGroups.Enabled = PermissionsModule.PERM_APP_10_smp_blocks;
                
                searchForm.cmdSetDefaultSource.Enabled = PermissionsModule.PERM_APP_10_smp_blocks_wavsource;
                searchForm.cmdExportSettings.Enabled = PermissionsModule.PERM_APP_10_smp_blocks_export_settings;
                
                // import
                searchForm.cmdStartStopWatch.Enabled = PermissionsModule.PERM_APP_10_smp_import_clx_startstop;
                searchForm.cmdStartStopWatch_ImportWavs.Enabled = PermissionsModule.PERM_APP_10_smp_import_wav_startstop;
                
                // settings
                searchForm.cmdSetImportSource.Enabled = PermissionsModule.PERM_APP_10_smp_import_settings;
                searchForm.cmdSetImportBackupPath.Enabled = PermissionsModule.PERM_APP_10_smp_import_settings;
                
                searchForm.btnSystem[0].Enabled = PermissionsModule.PERM_APP_10_smp_blocks;
                searchForm.btnSystem[1].Enabled = PermissionsModule.PERM_APP_10_smp_import_clx;
                searchForm.btnSystem[2].Enabled = PermissionsModule.PERM_APP_10_smp_import_settings;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Settings setPermissionLayout_10_SimpleCLX: " + ex.Message);
            }
        }
        
        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
        }
    }
    
    internal static class PermissionsModule
    {
        internal static bool PERM_APP_10_smp_blocks;
        internal static bool PERM_APP_10_smp_blocks_wavsource;
        internal static bool PERM_APP_10_smp_blocks_export_settings;
        internal static bool PERM_APP_10_smp_import_clx_startstop;
        internal static bool PERM_APP_10_smp_import_wav_startstop;
        internal static bool PERM_APP_10_smp_import_settings;
        internal static bool PERM_APP_10_smp_import_clx;
    }
}

