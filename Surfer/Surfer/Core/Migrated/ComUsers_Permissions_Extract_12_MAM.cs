
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUsers_Permissions_Extract_12_MAM
    {
        public static void setPermissionLayout_12_Mam(object searchForm)
        {
            try
            {
                dynamic form = searchForm;
                form.btnFlagButton[0].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_D;
                form.btnFlagButton[1].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_S;
                form.btnFlagButton[2].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_C;
                form.btnFlagButton[3].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_V;
                form.btnFlagButton[4].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_R;
            }
            catch (Exception ex)
            {
                ErrorHandler.ErrorLogWrite("ERR", $"Settings setPermissionLayout_12_Mam: {ex.Message}");
            }
        }

        public static int getFirstAvailableFlagButtonByPermission()
        {
            try
            {
                if (GlobalPermissions.PERM_APP_12_mam_flag_D == true)
                {
                    return 0;
                }
                else if (GlobalPermissions.PERM_APP_12_mam_flag_S == true)
                {
                    return 1;
                }
                else if (GlobalPermissions.PERM_APP_12_mam_flag_C == true)
                {
                    return 2;
                }
                else if (GlobalPermissions.PERM_APP_12_mam_flag_V == true)
                {
                    return 3;
                }
                else if (GlobalPermissions.PERM_APP_12_mam_flag_R == true)
                {
                    return 4;
                }
                else
                {
                    return -1;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.ErrorLogWrite("ERR", $"Settings getFirstAvailablePermissionFlagButton: {ex.Message}");
                return -1;
            }
        }

        public static int getFirstAvailableFieldGroupByFlagIndexAndPermission(int buttonIndex)
        {
            try
            {
                switch (buttonIndex)
                {
                    case 0: // songs
                        if (GlobalPermissions.PERM_APP_12_mam_00_D == true)
                        {
                            return 0;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_01_D == true)
                        {
                            return 1;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_02_D == true)
                        {
                            return 2;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_03_D == true)
                        {
                            return 3;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_04_D == true)
                        {
                            return 4;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_05_D == true)
                        {
                            return 5;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_06_D == true)
                        {
                            return 6;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_07_D == true)
                        {
                            return 7;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_08_D == true)
                        {
                            return 8;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_09_D == true)
                        {
                            return 9;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_10_D == true)
                        {
                            return 10;
                        }
                        else
                        {
                            return -1;
                        }

                    case 1: // jingles
                        if (GlobalPermissions.PERM_APP_12_mam_00_S == true)
                        {
                            return 0;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_01_S == true)
                        {
                            return 1;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_02_S == true)
                        {
                            return 2;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_03_S == true)
                        {
                            return 3;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_04_S == true)
                        {
                            return 4;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_05_S == true)
                        {
                            return 5;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_06_S == true)
                        {
                            return 6;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_07_S == true)
                        {
                            return 7;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_08_S == true)
                        {
                            return 8;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_09_S == true)
                        {
                            return 9;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_10_S == true)
                        {
                            return 10;
                        }
                        else
                        {
                            return -1;
                        }

                    case 3: // clx
                        if (GlobalPermissions.PERM_APP_12_mam_07_C == true)
                        {
                            return 7;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_08_C == true)
                        {
                            return 8;
                        }
                        else
                        {
                            return -1;
                        }

                    case 4: // voices
                        if (GlobalPermissions.PERM_APP_12_mam_00_V == true)
                        {
                            return 0;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_01_V == true)
                        {
                            return 1;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_02_V == true)
                        {
                            return 2;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_03_V == true)
                        {
                            return 3;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_04_V == true)
                        {
                            return 4;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_05_V == true)
                        {
                            return 5;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_06_V == true)
                        {
                            return 6;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_07_V == true)
                        {
                            return 7;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_08_V == true)
                        {
                            return 8;
                        }
                        else if (GlobalPermissions.PERM_APP_12_mam_10_V == true)
                        {
                            return 10;
                        }
                        else
                        {
                            return -1;
                        }

                    default:
                        return -1;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.ErrorLogWrite("ERR", $"Settings getFirstAvailableFieldGroupByFlagIndexAndPermission: {ex.Message}");
                return -1;
            }
        }

        public static void getFirstAvailablePermissionButton(string selFlag)
        {
            try
            {
            }
            catch (Exception ex)
            {
                ErrorHandler.ErrorLogWrite("ERR", $"Settings getFirstAvailablePermissionButton: {ex.Message}");
            }
        }

        public static void setPermissionLayout_12_Mam_SearchForm(object searchForm)
        {
            try
            {
                dynamic form = searchForm;
                form.btnSearchFlagButton[0].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_D;
                form.btnSearchFlagButton[1].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_S;
                form.btnSearchFlagButton[2].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_C;
                form.btnSearchFlagButton[3].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_V;
            }
            catch (Exception ex)
            {
                ErrorHandler.ErrorLogWrite("ERR", $"Settings setPermissionLayout_12_Mam_SearchForm: {ex.Message}");
            }
        }
    }
}

