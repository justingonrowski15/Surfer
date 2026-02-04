
using System;
using System.IO;

namespace Surfer.Core.LegacyLogic
{
    public static class modComSettings_Player
    {
        public static void checkStationSettings(int stationNR)
        {
            try
            {
                string oldFile = string.Empty;
                string oldAppPath = string.Empty;
                string checkIniFile = string.Empty;

                switch (stationNR)
                {
                    case 1:
                        modGlobals.INIFileName = modGlobals.defLocalSettingsPath + "42Player_station1.ini";
                        oldFile = @"C:\42Player\initial\42Player_station1.ini";
                        break;
                    case 2:
                        modGlobals.INIFileName = modGlobals.defLocalSettingsPath + "42Player_station2.ini";
                        oldFile = @"C:\42Player\initial\42Player_station2.ini";
                        break;
                    case 3:
                        modGlobals.INIFileName = modGlobals.defLocalSettingsPath + "42Player_station3.ini";
                        oldFile = @"C:\42Player\initial\42Player_station3.ini";
                        break;
                    case 4:
                        modGlobals.INIFileName = modGlobals.defLocalSettingsPath + "42Player_station4.ini";
                        oldFile = @"C:\42Player\initial\42Player_station4.ini";
                        break;
                }

                // if not found, obviously is on old space (C:\42Player\initial\
                if (modFileOperations.sFileExist(modGlobals.INIFileName) == false)
                {
                    if (modFileOperations.sFileExist(oldFile) == true)
                    {
                        modFileOperations.moveOldFileToLocalSettings(oldFile, modGlobals.INIFileName);
                    }
                    else
                    {
                        if (modFileOperations.sFileExist(modGlobals.INIFileNameCommon) == true)
                        {
                            copyDuplicateFromFirstIni(modGlobals.INIFileNameCommon, modGlobals.INIFileName);
                        }
                        else
                        {
                            modErrorLog.ErrorLogWrite("", modGlobals.INIFileName + " missing, can't create copy even from main " + modGlobals.INIFileNameCommon);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("SETTINGS - ERR", "checkStationSettings: " + ex.Message);
            }
        }

        private static void copyDuplicateFromFirstIni(string sourceFile, string targetFile)
        {
            try
            {
                File.Copy(sourceFile, targetFile, true);
            }
            catch (Exception ex)
            {
                modErrorLog.ErrorLogWrite("SETTINGS - ERR", "copyDuplicateFromFirstIni: " + ex.Message);
            }
        }
    }
}

