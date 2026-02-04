```csharp
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUsers_Permissions_Extract
    {
        public static string[] tempPermissionCommandThisApp_All;
        public static string[] permissionCommandThisApp;

        public static string[] tempPermissionCommandMam_All;
        public static string[] permissionCommandMAM;

        public static string[] tempPermissionCommandDataAll_Radio;
        public static string[] tempPermissionCommandDataAll_SongCategories;
        public static string[] tempPermissionCommandDataAll_JingleGroups;
        public static string[] tempPermissionCommandDataAll_CLXGroups;
        public static string[] tempPermissionCommandDataAll_VoiceGroups;

        public static bool[] radioArray_VIS;

        public static bool CAN_ADD_NEW_SONG;

        public static bool[] songCategoryArray_CAT_VIS;
        public static bool[] songCategoryArray_CAT_MOD;
        public static bool[] songCategoryArray_CAT_DEL;
        public static string QUERY_songCategory_CAT_VIS;

        public static bool[] songCategoryArray_ITEM_VIS;
        public static bool[] songCategoryArray_ITEM_MOD;
        public static bool[] songCategoryArray_ITEM_NEW;
        public static bool[] songCategoryArray_ITEM_DEL;
        public static bool[] songCategoryArray_ITEM_AIR;
        public static string QUERY_songCategory_ITEM_VIS;

        public static bool CAN_ADD_NEW_JINGLE;

        public static bool[] jingleGroupArray_CAT_VIS;
        public static bool[] jingleGroupArray_CAT_MOD;
        public static bool[] jingleGroupArray_CAT_DEL;
        public static string QUERY_jingleGroup_CAT_VIS;

        public static bool[] jingleGroupArray_ITEM_VIS;
        public static bool[] jingleGroupArray_ITEM_MOD;
        public static bool[] jingleGroupArray_ITEM_NEW;
        public static bool[] jingleGroupArray_ITEM_DEL;
        public static bool[] jingleGroupArray_ITEM_AIR;
        public static string QUERY_jingleGroup_ITEM_VIS;

        public static bool CAN_ADD_NEW_CLX;

        public static bool[] clxGroupArray_CAT_VIS;
        public static bool[] clxGroupArray_CAT_MOD;
        public static bool[] clxGroupArray_CAT_DEL;
        public static string QUERY_clxGroup_CAT_VIS;

        public static bool[] clxGroupArray_ITEM_VIS;
        public static bool[] clxGroupArray_ITEM_MOD;
        public static bool[] clxGroupArray_ITEM_NEW;
        public static bool[] clxGroupArray_ITEM_DEL;
        public static bool[] clxGroupArray_ITEM_AIR;
        public static string QUERY_clxGroup_ITEM_VIS;

        public static bool CAN_ADD_NEW_VOICE;

        public static bool[] voiceGroupArray_CAT_VIS;
        public static bool[] voiceGroupArray_CAT_MOD;
        public static bool[] voiceGroupArray_CAT_DEL;
        public static string QUERY_voiceGroup_CAT_VIS;

        public static bool[] voiceGroupArray_ITEM_VIS;
        public static bool[] voiceGroupArray_ITEM_MOD;
        public static bool[] voiceGroupArray_ITEM_NEW;
        public static bool[] voiceGroupArray_ITEM_DEL;
        public static bool[] voiceGroupArray_ITEM_AIR;
        public static string QUERY_voiceGroup_ITEM_VIS;

        public static bool CAN_ADD_NEW_AD;

        public static bool PERM_APP_01_adm_path;
        public static bool PERM_APP_01_adm_radiodata;
        public static bool PERM_APP_01_adm_users;
        public static bool PERM_APP_01_adm_commercials;
        public static bool PERM_APP_01_adm_news;
        public static bool PERM_APP_01_adm_player;
        public static bool PERM_APP_01_adm_reporter;
        public static bool PERM_APP_01_adm_voicerecorder;
        public static bool PERM_APP_01_adm_rds;
        public static bool PERM_APP_01_adm_switchout;
        public static bool PERM_APP_01_adm_log;
        public static bool PERM_APP_01_adm_archiving;
        public static bool PERM_APP_01_adm_syncprogram;
        public static bool PERM_APP_01_adm_version;
        public static bool PERM_APP_01_adm_mode;
        public static bool PERM_APP_01_adm_surfer;
        public static bool PERM_APP_01_adm_newmedia;

        public static bool PERM_APP_03_ped_playlist;
        public static bool PERM_APP_03_ped_templates;
        public static bool PERM_APP_03_ped_importexport;
        public static bool PERM_APP_03_ped_view;
        public static bool PERM_APP_03_ped_windows;
        public static bool PERM_APP_03_ped_maintenance;
        public static bool PERM_APP_03_ped_log;

        public static bool PERM_APP_04_sur_browser;
        public static bool PERM_APP_04_sur_browser_admin;
        public static bool PERM_APP_04_sur_fadeeditor;
        public static bool PERM_APP_04_sur_jinglepalette;
        public static bool PERM_APP_04_sur_voiceeditor;

        public static bool PERM_APP_06_mus_settings;
        public static bool PERM_APP_06_mus_songs;
        public static bool PERM_APP_06_mus_jingles;

        public static bool PERM_APP_08_com_orders;
        public static bool PERM_APP_08_com_sounds;
        public static bool PERM_APP_08_com_newsounds_mam;
        public static bool PERM_APP_08_com_sounds_export;
        public static bool PERM_APP_08_com_database_details;
        public static bool PERM_APP_08_com_dispo;
        public static bool PERM_APP_08_com_dispo_interval;
        public static bool PERM_APP_08_com_dispo_interval_autodispo;
        public static bool PERM_APP_08_com_templatesettings;
        public static bool PERM_APP_08_com_invoices;
        public static bool PERM_APP_08_com_invoices_settings;
        public static bool PERM_APP_08_com_framework;

        public static bool PERM_APP_09_nws_newslist;
        public static bool PERM_APP_09_nws_edit;
        public static bool PERM_APP_09_nws_blocks;
        public static bool PERM_APP_09_nws_read;
        public static bool PERM_APP_09_nws_voicelist;

        public static bool PERM_APP_10_smp_blocks;
        public static bool PERM_APP_10_smp_blocks_export;
        public static bool PERM_APP_10_smp_blocks_export_settings;
        public static bool PERM_APP_10_smp_blocks_wavsource;
        public static bool PERM_APP_10_smp_import_clx;
        public static bool PERM_APP_10_smp_import_clx_startstop;
        public static bool PERM_APP_10_smp_import_wav_startstop;
        public static bool PERM_APP_10_smp_import_settings;

        public static bool PERM_APP_12_prg;
        public static bool PERM_APP_12_mam_flag_D;
        public static bool PERM_APP_12_mam_flag_S;
        public static bool PERM_APP_12_mam_flag_C;
        public static bool PERM_APP_12_mam_flag_V;
        public static bool PERM_APP_12_mam_flag_R;

        public static bool PERM_APP_12_mam_00_D;
        public static bool PERM_APP_12_mam_01_D;
        public static bool PERM_APP_12_mam_02_D;
        public static bool PERM_APP_12_mam_03_D;
        public static bool PERM_APP_12_mam_04_D;
        public static bool PERM_APP_12_mam_05_D;
        public static bool PERM_APP_12_mam_06_D;
        public static bool PERM_APP_12_mam_07_D;
        public static bool PERM_APP_12_mam_08_D;
        public static bool PERM_APP_12_mam_09_D;
        public static bool PERM_APP_12_mam_10_D;

        public static bool PERM_APP_12_mam_00_S;
        public static bool PERM_APP_12_mam_01_S;
        public static bool PERM_APP_12_mam_02_S;
        public static bool PERM_APP_12_mam_03_S;
        public static bool PERM_APP_12_mam_04_S;
        public static bool PERM_APP_12_mam_05_S;
        public static bool PERM_APP_12_mam_06_S;
        public static bool PERM_APP_12_mam_07_S;
        public static bool PERM_APP_12_mam_08_S;
        public static bool PERM_APP_12_mam_09_S;
        public static bool PERM_APP_12_mam_10_S;

        public static bool PERM_APP_12_mam_07_C;
        public static bool PERM_APP_12_mam_08_C;

        public static bool PERM_APP_12_mam_00_V;
        public static bool PERM_APP_12_mam_01_V;
        public static bool PERM_APP_12_mam_02_V;
        public static bool PERM_APP_12_mam_03_V;
        public static bool PERM_APP_12_mam_04_V;
        public static bool PERM_APP_12_mam_05_V;
        public static bool PERM_APP_12_mam_06_V;
        public static bool PERM_APP_12_mam_07_V;
        public static bool PERM_APP_12_mam_08_V;
        public static bool PERM_APP_12_mam_10_V;

        public static bool PERM_APP_12_mam_00_R;
        public static bool PERM_APP_12_mam_01_R;
        public static bool PERM_APP_12_mam_02_R;
        public static bool PERM_APP_12_mam_03_R;
        public static bool PERM_APP_12_mam_04_R;
        public static bool PERM_APP_12_mam_05_R;
        public static bool PERM_APP_12_mam_06_R;

        public static void setPermissionBooleanValues_01_AdminTools()
        {
            try
            {
                PERM_APP_01_adm_path = false;
                PERM_APP_01_adm_radiodata = false;
                PERM_APP_01_adm_users = false;
                PERM_APP_01_adm_commercials = false;
                PERM_APP_01_adm_news = false;
                PERM_APP_01_adm_player = false;
                PERM_APP_01_adm_reporter = false;
                PERM_APP_01_adm_voicerecorder = false;
                PERM_APP_01_adm_rds = false;
                PERM_APP_01_adm_switchout = false;
                PERM_APP_01_adm_log = false;
                PERM_APP_01_adm_archiving = false;
                PERM_APP_01_adm_syncprogram = false;
                PERM_APP_01_adm_version = false;
                PERM_APP_01_adm_mode = false;
                PERM_APP_01_adm_surfer = false;
                PERM_APP_01_adm_newmedia = false;

                if (modComUsers_GlobalVariables.adminUser)
                {
                    PERM_APP_01_adm_path = true;
                    PERM_APP_01_adm_radiodata = true;
                    PERM_APP_01_adm_users = true;
                    PERM_APP_01_adm_commercials = true;
                    PERM_APP_01_adm_news = true;
                    PERM_APP_01_adm_player = true;
                    PERM_APP_01_adm_reporter = true;
                    PERM_APP_01_adm_voicerecorder = true;
                    PERM_APP_01_adm_rds = true;
                    PERM_APP_01_adm_switchout = true;
                    PERM_APP_01_adm_log = true;
                    PERM_APP_01_adm_archiving = true;
                    PERM_APP_01_adm_syncprogram = true;
                    PERM_APP_01_adm_version = true;
                    PERM_APP_01_adm_mode = true;
                    PERM_APP_01_adm_surfer = true;
                    PERM_APP_01_adm_newmedia = true;
                    return;
                }

                if (permissionCommandThisApp != null)
                {
                    for (int i = 0; i < permissionCommandThisApp.Length; i++)
                    {
                        if (permissionCommandThisApp[i] == "adm_path") PERM_APP_01_adm_path = true;
                        if (permissionCommandThisApp[i] == "adm_radiodata") PERM_APP_01_adm_radiodata = true;
                        if (permissionCommandThisApp[i] == "adm_users") PERM_APP_01_adm_users = true;
                        if (permissionCommandThisApp[i] == "adm_commercials") PERM_APP_01_adm_commercials = true;
                        if (permissionCommandThisApp[i] == "adm_news") PERM_APP_01_adm_news = true;
                        if (permissionCommandThisApp[i] == "adm_player") PERM_APP_01_adm_player = true;
                        if (permissionCommandThisApp[i] == "adm_reporter") PERM_APP_01_adm_reporter = true;
                        if (permissionCommandThisApp[i] == "adm_voicerecorder") PERM_APP_01_adm_voicerecorder = true;
                        if (permissionCommandThisApp[i] == "adm_rds") PERM_APP_01_adm_rds = true;
                        if (permissionCommandThisApp[i] == "adm_switchout") PERM_APP_01_a
