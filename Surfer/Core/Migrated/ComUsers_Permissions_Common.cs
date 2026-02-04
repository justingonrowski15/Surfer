```csharp
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComUsersPermissionsCommon
    {
        // this is used in application itself:
        public static string[] appPermission_code;
        public static string[] appPermission_type;
        public static string[] appPermission_value;

        public static int[] permission_ordr_01_AdminTools = new int[21];
        public static string[] permission_code_01_AdminTools = new string[21];
        public static string[] permission_task_01_AdminTools = new string[21];
        public static string[] permission_type_01_AdminTools = new string[21];

        public static int[] permission_ordr_02_Player = new int[21];
        public static string[] permission_code_02_Player = new string[21];
        public static string[] permission_task_02_Player = new string[21];
        public static string[] permission_type_02_Player = new string[21];

        public static int[] permission_ordr_03_PlaylistEditor = new int[21];
        public static string[] permission_code_03_PlaylistEditor = new string[21];
        public static string[] permission_task_03_PlaylistEditor = new string[21];
        public static string[] permission_type_03_PlaylistEditor = new string[21];

        public static int[] permission_ordr_04_Surfer = new int[21];
        public static string[] permission_code_04_Surfer = new string[21];
        public static string[] permission_task_04_Surfer = new string[21];
        public static string[] permission_type_04_Surfer = new string[21];

        public static int[] permission_ordr_05_StationCheck = new int[21];
        public static string[] permission_code_05_StationCheck = new string[21];
        public static string[] permission_task_05_StationCheck = new string[21];
        public static string[] permission_type_05_StationCheck = new string[21];

        public static int[] permission_ordr_06_MusicScheduler = new int[21];
        public static string[] permission_code_06_MusicScheduler = new string[21];
        public static string[] permission_task_06_MusicScheduler = new string[21];
        public static string[] permission_type_06_MusicScheduler = new string[21];

        public static int[] permission_ordr_07_NewMedia = new int[21];
        public static string[] permission_code_07_NewMedia = new string[21];
        public static string[] permission_task_07_NewMedia = new string[21];
        public static string[] permission_type_07_NewMedia = new string[21];

        public static int[] permission_ordr_08_Commercials = new int[41];
        public static string[] permission_code_08_Commercials = new string[41];
        public static string[] permission_task_08_Commercials = new string[41];
        public static string[] permission_type_08_Commercials = new string[41];

        public static string[] permission_ordr_09_News = new string[21];
        public static string[] permission_code_09_News = new string[21];
        public static string[] permission_task_09_News = new string[21];
        public static string[] permission_type_09_News = new string[21];

        public static string[] permission_ordr_10_SimpleCLX = new string[21];
        public static string[] permission_code_10_SimpleCLX = new string[21];
        public static string[] permission_task_10_SimpleCLX = new string[21];
        public static string[] permission_type_10_SimpleCLX = new string[21];

        public static string[] permission_ordr_11_Reporter = new string[21];
        public static string[] permission_code_11_Reporter = new string[21];
        public static string[] permission_task_11_Reporter = new string[21];
        public static string[] permission_type_11_Reporter = new string[21];

        public static string[] permission_ordr_12_Mam = new string[61];
        public static string[] permission_code_12_Mam = new string[61];
        public static string[] permission_task_12_Mam = new string[61];
        public static string[] permission_type_12_Mam = new string[61];

        public static string[] appLogActionTypeArray = new string[21];
        public static string[] appLogActionEventArray = new string[51];

        public static void AddThisPermissionTask(int appID, int order, int taskID, string taskCode, string taskTitle, string taskType)
        {
            try
            {
                switch (appID)
                {
                    case 1:
                        if (!string.IsNullOrEmpty(permission_code_01_AdminTools[taskID]))
                        {
                            // Already in use admintools: ID: taskID code: permission_code_01_AdminTools[taskID]
                        }
                        permission_ordr_01_AdminTools[taskID] = order;
                        permission_code_01_AdminTools[taskID] = taskCode;
                        permission_task_01_AdminTools[taskID] = taskTitle;
                        permission_type_01_AdminTools[taskID] = taskType;
                        break;

                    case 2:
                        if (!string.IsNullOrEmpty(permission_code_02_Player[taskID]))
                        {
                            // Already in use player
                        }
                        permission_ordr_02_Player[taskID] = order;
                        permission_code_02_Player[taskID] = taskCode;
                        permission_task_02_Player[taskID] = taskTitle;
                        permission_type_02_Player[taskID] = taskType;
                        break;

                    case 3:
                        if (!string.IsNullOrEmpty(permission_code_03_PlaylistEditor[taskID]))
                        {
                            // Already in use playlisteditor
                        }
                        permission_ordr_03_PlaylistEditor[taskID] = order;
                        permission_code_03_PlaylistEditor[taskID] = taskCode;
                        permission_task_03_PlaylistEditor[taskID] = taskTitle;
                        permission_type_03_PlaylistEditor[taskID] = taskType;
                        break;

                    case 4:
                        if (!string.IsNullOrEmpty(permission_code_04_Surfer[taskID]))
                        {
                            // Already in use surfer
                        }
                        permission_ordr_04_Surfer[taskID] = order;
                        permission_code_04_Surfer[taskID] = taskCode;
                        permission_task_04_Surfer[taskID] = taskTitle;
                        permission_type_04_Surfer[taskID] = taskType;
                        break;

                    case 5:
                        if (!string.IsNullOrEmpty(permission_code_05_StationCheck[taskID]))
                        {
                            // Already in use stationcheck
                        }
                        permission_ordr_05_StationCheck[taskID] = order;
                        permission_code_05_StationCheck[taskID] = taskCode;
                        permission_task_05_StationCheck[taskID] = taskTitle;
                        permission_type_05_StationCheck[taskID] = taskType;
                        break;

                    case 6:
                        if (!string.IsNullOrEmpty(permission_code_06_MusicScheduler[taskID]))
                        {
                            // Already in use musicscheduler
                        }
                        permission_ordr_06_MusicScheduler[taskID] = order;
                        permission_code_06_MusicScheduler[taskID] = taskCode;
                        permission_task_06_MusicScheduler[taskID] = taskTitle;
                        permission_type_06_MusicScheduler[taskID] = taskType;
                        break;

                    case 7:
                        if (!string.IsNullOrEmpty(permission_code_07_NewMedia[taskID]))
                        {
                            // Already in use newmedia
                        }
                        permission_ordr_07_NewMedia[taskID] = order;
                        permission_code_07_NewMedia[taskID] = taskCode;
                        permission_task_07_NewMedia[taskID] = taskTitle;
                        permission_type_07_NewMedia[taskID] = taskType;
                        break;

                    case 8:
                        if (!string.IsNullOrEmpty(permission_code_08_Commercials[taskID]))
                        {
                            // Already in use commercials
                        }
                        permission_ordr_08_Commercials[taskID] = order;
                        permission_code_08_Commercials[taskID] = taskCode;
                        permission_task_08_Commercials[taskID] = taskTitle;
                        permission_type_08_Commercials[taskID] = taskType;
                        break;

                    case 9:
                        if (!string.IsNullOrEmpty(permission_code_09_News[taskID]))
                        {
                            // Already in use news
                        }
                        permission_ordr_09_News[taskID] = order.ToString();
                        permission_code_09_News[taskID] = taskCode;
                        permission_task_09_News[taskID] = taskTitle;
                        permission_type_09_News[taskID] = taskType;
                        break;

                    case 10:
                        if (!string.IsNullOrEmpty(permission_code_10_SimpleCLX[taskID]))
                        {
                            // Already in use simpleclx
                        }
                        permission_ordr_10_SimpleCLX[taskID] = order.ToString();
                        permission_code_10_SimpleCLX[taskID] = taskCode;
                        permission_task_10_SimpleCLX[taskID] = taskTitle;
                        permission_type_10_SimpleCLX[taskID] = taskType;
                        break;

                    case 11:
                        if (!string.IsNullOrEmpty(permission_code_11_Reporter[taskID]))
                        {
                            // Already in use reporter
                        }
                        permission_ordr_11_Reporter[taskID] = order.ToString();
                        permission_code_11_Reporter[taskID] = taskCode;
                        permission_task_11_Reporter[taskID] = taskTitle;
                        permission_type_11_Reporter[taskID] = taskType;
                        break;

                    case 12:
                        if (!string.IsNullOrEmpty(permission_code_12_Mam[taskID]))
                        {
                            // Already in use mam
                        }
                        permission_ordr_12_Mam[taskID] = order.ToString();
                        permission_code_12_Mam[taskID] = taskCode;
                        permission_task_12_Mam[taskID] = taskTitle;
                        permission_type_12_Mam[taskID] = taskType;
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Settings addThisPermissionTask: " + ex.Message);
            }
        }

        public static void FillAppLogActionTypeArray()
        {
            try
            {
                appLogActionTypeArray[1] = "login";
                appLogActionTypeArray[2] = "settings";
                appLogActionTypeArray[3] = "editing";
                appLogActionTypeArray[4] = "program";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "fillAppLogActionTypeArray: " + ex.Message);
            }
        }

        public static void FillAppLogActionEventArray()
        {
            try
            {
                appLogActionEventArray[1] = "program indítása";
                appLogActionEventArray[2] = "sikeres azonosítás";
                appLogActionEventArray[3] = "program elindult";
                appLogActionEventArray[4] = "kilépés";
                appLogActionEventArray[5] = "megnyitás";
                appLogActionEventArray[6] = "bezárás";
                appLogActionEventArray[7] = "sikertelen azonosítás";
                appLogActionEventArray[8] = "kilépés";
                appLogActionEventArray[10] = "megnyitás";
                appLogActionEventArray[11] = "új hozzáadása";
                appLogActionEventArray[12] = "módosítás";
                appLogActionEventArray[13] = "törlés";
                appLogActionEventArray[14] = "belehallgatás";
                appLogActionEventArray[15] = "listázás";
                appLogActionEventArray[16] = "mentés";
                appLogActionEventArray[17] = "létező felülírása";
                appLogActionEventArray[18] = "tétel törlése";
                appLogActionEventArray[19] = "új tétel hozzáadása";
                appLogActionEventArray[20] = "sikertelen megnyitás";
                appLogActionEventArray[21] = "új létrehozása";
                appLogActionEventArray[22] = "külső selector fájl importálása";
                appLogActionEventArray[23] = "belehallgatás";
                appLogActionEventArray[24] = "belehallgatás stop";
                appLogActionEventArray[25] = "felvétel készítése";
                appLogActionEventArray[26] = "bezár";
                appLogActionEventArray[27] = "bezár és lakat";
                appLogActionEventArray[28] = "mentés másként";
                appLogActionEventArray[30] = "távoli kijelentkeztetés";
                appLogActionEventArray[31] = "indítás";
                appLogActionEventArray[32] = "leállítás";
                appLogActionEventArray[33] = "automatikus indítás";
                appLogActionEventArray[35] = "új blokk hozzáadása";
                appLogActionEventArray[36] = "blokk módosítása";
                appLogActionEventArray[37] = "blokk törlése";
                appLogActionEventArray[40] = "diszpó megnyitása";
                appLogActionEventArray[41] = "diszpó bezárása";
                appLogActionEventArray[42] = "diszpó sorrend módosítása";
                appLogActionEventArray[43] = "diszpó mentése";
                appLogActionEventArray[44] = "intervallum módosítása";
                appLogActionEventArray[48] = "hanganyag exportálása";
                appLogActionEventArray[49] = "törölt elemek";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "fillAppLogActionEventArray: " + ex.Message);
            }
        }

        public static void AddTasksToPermissions_01_AdminTools()
        {
            try
            {
                // vis, ope, mod, new, del, air
                AddThisPermissionTask(1, 1, 1, "prg", "Program: Admintools", "V");
                AddThisPermissionTask(1, 2, 2, "adm_path", SysCapPerm01AdminTools.GetCaption(2), "VM");
                AddThisPermissionTask(1, 3, 3, "adm_radiodata", SysCapPerm01AdminTools.GetCaption(3), "VMND");
                AddThisPermissionTask(1, 4, 4, "adm_users", SysCapPerm01AdminTools.GetCaption(4), "VOMND");
                AddThisPermissionTask(1, 5, 5, "adm_commercials", SysCapPerm01AdminTools.GetCaption(5), "VMD");
                AddThisPermissionTask(1, 6, 6, "adm_news", SysCapPerm01AdminTools.GetCaption(6), "VMND");
                AddThisPermissionTask(1, 7, 7, "adm_player",
