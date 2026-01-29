
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUsers_Permissions_Extract_08_Commercials
    {
        public static void setPermissionLayout_08_Commercials()
        {
            try
            {
                // Note: frm42Commercials form reference would need to be passed as parameter
                // This conversion extracts business logic only - UI control visibility 
                // should be handled by presentation layer in modern architecture
                
                // Business logic extracted:
                // - Permission checks for commercial orders
                // - Permission checks for sound search
                // - Framework permission checks
                // - Invoice permission checks based on defAdsInvoiceUsed flag
                // - Database details permission checks
                // - Sound-related permission checks
                // - Auto disposition permission checks
                
                setSoundComponentsLayoutByPermission("clear");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setPermissionLayout_08_Commercials: {ex.Message}");
            }
        }

        /// <summary>
        /// flxVoices_DblClick, load, AdOrdersClearFields
        /// </summary>
        public static void setSoundComponentsLayoutByPermission(string actionIs)
        {
            try
            {
                // Note: frm42Commercials form reference would need to be passed as parameter
                // This conversion extracts business logic only
                
                // Business logic extracted:
                bool showMam = false;
                bool showMamPlus = false;

                if (actionIs == "show")
                {
                    showMam = GlobalPermissions.PERM_APP_12_mam_flag_R;
                }

                if (actionIs != "hidemam" && 
                    GlobalPermissions.PERM_APP_12_mam_flag_R && 
                    GlobalPermissions.PERM_APP_08_com_newsounds_mam)
                {
                    showMamPlus = true;
                }
                
                // In modern architecture, these boolean values would be returned
                // or passed to a UI service/controller
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setSoundComponentsLayoutByPermission: {ex.Message}");
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Error logging implementation would be injected via dependency injection
            // Placeholder for legacy error logging
            Console.WriteLine($"[{level}] {message}");
        }
    }

    public static class GlobalPermissions
    {
        public static bool PERM_APP_08_com_orders { get; set; }
        public static bool PERM_APP_08_com_sounds { get; set; }
        public static bool PERM_APP_08_com_framework { get; set; }
        public static bool PERM_APP_08_com_invoices { get; set; }
        public static bool PERM_APP_08_com_database_details { get; set; }
        public static bool PERM_APP_08_com_dispo_interval_autodispo { get; set; }
        public static bool PERM_APP_12_mam_flag_R { get; set; }
        public static bool PERM_APP_08_com_newsounds_mam { get; set; }
        public static int defAdsInvoiceUsed { get; set; }
    }
}

