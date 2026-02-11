using System;
using System.IO;

namespace Surfer.Services;

/// <summary>
/// App/player settings paths and init (Core-style ComSettings, cross-platform).
/// Uses Environment.GetFolderPath; no Win32 P/Invoke.
/// </summary>
public static class SettingsService
{
    public static string DefApplicationDataCommon { get; set; } = string.Empty;
    public static string DefDocumentsDataCommon { get; set; } = string.Empty;
    public static string DefCommonSettingsPath { get; set; } = string.Empty;
    public static string DefApplicationSettingsPath { get; set; } = string.Empty;
    public static string DefLocalSettingsPath { get; set; } = string.Empty;
    public static string DefLocalTmpPath { get; set; } = string.Empty;
    public static string DefLocalLogPath { get; set; } = string.Empty;
    public static string DefLocalDataPath { get; set; } = string.Empty;
    public static string DefLocalDocumentsPath { get; set; } = string.Empty;
    public static string DefErrorLogPath { get; set; } = string.Empty;

    /// <summary>Check and create local settings directories; set paths. Call at startup.</summary>
    public static void CheckAndCreateLocalSettings(string thisApp)
    {
        try
        {
            var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            var commonDocs = Environment.GetFolderPath(Environment.SpecialFolder.CommonDocuments);
            if (string.IsNullOrEmpty(localAppData))
                localAppData = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile) ?? "", ".config");
            if (string.IsNullOrEmpty(commonDocs))
                commonDocs = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments) ?? "", "42net");

            DefApplicationDataCommon = Path.Combine(localAppData, "42net") + Path.DirectorySeparatorChar;
            DefDocumentsDataCommon = Path.Combine(commonDocs.Replace("\0", ""), "42net") + Path.DirectorySeparatorChar;

            // Local settings (INI, cache, etc.) are stored in the application directory
            DefLocalSettingsPath = ConfigService.LocalSettingsPath.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            ConfigService.EnsureDirectory(DefLocalSettingsPath);

            DefLocalTmpPath = Path.Combine(DefApplicationDataCommon, "data-tmp") + Path.DirectorySeparatorChar;
            ConfigService.EnsureDirectory(DefLocalTmpPath);

            DefLocalDocumentsPath = Path.Combine(DefDocumentsDataCommon, thisApp) + Path.DirectorySeparatorChar;
            ConfigService.EnsureDirectory(DefLocalDocumentsPath);

            DefLocalLogPath = Path.Combine(DefApplicationDataCommon, "log", thisApp) + Path.DirectorySeparatorChar;
            ConfigService.EnsureDirectory(DefLocalLogPath);

            DefLocalDataPath = Path.Combine(DefApplicationDataCommon, "data") + Path.DirectorySeparatorChar;
            ConfigService.EnsureDirectory(DefLocalDataPath);

            DefErrorLogPath = Path.Combine(DefApplicationDataCommon, "error", thisApp) + Path.DirectorySeparatorChar;
            ConfigService.EnsureDirectory(DefErrorLogPath);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("SETTINGS - ERR", "CheckAndCreateLocalSettings: " + ex.Message);
        }
    }

    /// <summary>Core: ComSettings_Player checkStationSettings – ensure player station INI exists; copy from common if missing.</summary>
    public static void CheckStationSettings(int stationNr)
    {
        try
        {
            if (stationNr < 1 || stationNr > 4) return;
            var iniPath = ConfigService.GetPlayerStationIniPath(stationNr);
            if (File.Exists(iniPath)) return;
            var commonPath = ConfigService.CommonIniPath;
            if (File.Exists(commonPath))
                SurferOwnFunctions.CopyFile("CheckStationSettings", commonPath, iniPath);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("SETTINGS - ERR", "CheckStationSettings: " + ex.Message);
        }
    }

    /// <summary>Check that application path exists; return false if not.</summary>
    public static bool CheckApplicationPath(bool toContinue)
    {
        try
        {
            var appPath = ConfigGlobals.DefApplicationPath;
            var commonPath = ConfigGlobals.DefCommonPath;
            if (!string.IsNullOrEmpty(appPath) && !Directory.Exists(appPath))
                return false;
            if (!string.IsNullOrEmpty(commonPath) && !Directory.Exists(commonPath))
                return false;
            return true;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("SETTINGS - ERR", "CheckApplicationPath: " + ex.Message);
            return false;
        }
    }
}
