using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading.Tasks;

namespace Surfer.Services;

/// <summary>
/// Cross-platform INI/config service (replaces Core ComININews / kernel32 GetPrivateProfileString).
/// Uses file-based INI format; paths via Environment.GetFolderPath.
/// </summary>
public static class ConfigService
{
    public const string IniFileNameSurfer = "42Surfer.ini";
    public const string IniFileNameCommon = "42Player.ini";
    public const string IniFileNameExternal = "42External.ini";

    private static string? _localSettingsPath;

    /// <summary>Base path for local settings (e.g. AppData\Local\42net\localsettings\).</summary>
    public static string LocalSettingsPath => _localSettingsPath ??= GetLocalSettingsPath();

    /// <summary>Full path to common INI (e.g. ...\localsettings\42Player.ini).</summary>
    public static string CommonIniPath => Path.Combine(LocalSettingsPath, IniFileNameCommon);

    /// <summary>Full path to Surfer INI (e.g. ...\localsettings\42Surfer.ini).</summary>
    public static string SurferIniPath => Path.Combine(LocalSettingsPath, IniFileNameSurfer);

    /// <summary>Player station INI path (Core: ComSettings_Player checkStationSettings). Station 1-4.</summary>
    public static string GetPlayerStationIniPath(int stationNr)
    {
        if (stationNr < 1 || stationNr > 4) stationNr = 1;
        return Path.Combine(LocalSettingsPath, $"42Player_station{stationNr}.ini");
    }

    private static string GetLocalSettingsPath()
    {
        var basePath = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        if (string.IsNullOrEmpty(basePath))
            basePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".config");
        var path = Path.Combine(basePath, "42net", "localsettings");
        EnsureDirectory(path);
        return path;
    }

    /// <summary>Read a value from an INI file. Returns empty string if key/section/file missing.</summary>
    public static string ReadIni(string filePath, string section, string key, string defaultValue = "")
    {
        try
        {
            if (!File.Exists(filePath))
                return defaultValue;
            var content = File.ReadAllText(filePath, Encoding.UTF8);
            return ParseIniValue(content, section, key) ?? defaultValue;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CONFIG", $"ReadIni: {ex.Message}");
            return defaultValue;
        }
    }

    /// <summary>Read a value from an INI file asynchronously.</summary>
    public static async Task<string> ReadIniAsync(string filePath, string section, string key, string defaultValue = "")
    {
        try
        {
            if (!File.Exists(filePath))
                return defaultValue;
            var content = await File.ReadAllTextAsync(filePath, Encoding.UTF8).ConfigureAwait(false);
            return ParseIniValue(content, section, key) ?? defaultValue;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CONFIG", $"ReadIniAsync: {ex.Message}");
            return defaultValue;
        }
    }

    /// <summary>Write a key=value under [section]. Creates file/section if needed.</summary>
    public static void WriteIni(string filePath, string section, string key, string value)
    {
        try
        {
            var dict = new Dictionary<string, Dictionary<string, string>>();
            if (File.Exists(filePath))
            {
                var content = File.ReadAllText(filePath, Encoding.UTF8);
                ParseIni(content, dict);
            }

            if (!dict.ContainsKey(section))
                dict[section] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            dict[section][key] = value;

            WriteIniFile(filePath, dict);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CONFIG", $"WriteIni: {ex.Message}");
        }
    }

    private static string? ParseIniValue(string content, string section, string key)
    {
        var dict = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
        ParseIni(content, dict);
        if (dict.TryGetValue(section, out var sect) && sect.TryGetValue(key, out var val))
            return val;
        return null;
    }

    private static void ParseIni(string content, Dictionary<string, Dictionary<string, string>> dict)
    {
        string? currentSection = null;
        foreach (var rawLine in content.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
        {
            var line = rawLine.Trim();
            if (line.StartsWith("[", StringComparison.Ordinal) && line.EndsWith("]", StringComparison.Ordinal))
            {
                currentSection = line.Substring(1, line.Length - 2).Trim();
                if (!dict.ContainsKey(currentSection))
                    dict[currentSection] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                continue;
            }
            var eq = line.IndexOf('=');
            if (eq > 0 && currentSection != null)
            {
                var k = line.Substring(0, eq).Trim();
                var v = line.Substring(eq + 1).Trim();
                dict[currentSection][k] = v;
            }
        }
    }

    private static void WriteIniFile(string filePath, Dictionary<string, Dictionary<string, string>> dict)
    {
        EnsureDirectory(Path.GetDirectoryName(filePath)!);
        var sb = new StringBuilder();
        foreach (var (section, keys) in dict)
        {
            sb.AppendLine($"[{section}]");
            foreach (var (k, v) in keys)
                sb.AppendLine($"{k}={v}");
            sb.AppendLine();
        }
        File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
    }

    /// <summary>Ensure directory exists.</summary>
    public static void EnsureDirectory(string path)
    {
        if (string.IsNullOrEmpty(path)) return;
        try
        {
            if (!Directory.Exists(path))
                Directory.CreateDirectory(path);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CONFIG", $"EnsureDirectory: {ex.Message}");
        }
    }

    /// <summary>Read common startup values into static globals (App path, WAN, RemoteHost, etc.).</summary>
    public static void ReadIniStartup()
    {
        try
        {
            ConfigGlobals.DefApplicationPath = ReadIni(CommonIniPath, "App", "Path", "");
            ConfigGlobals.DefCommonPath = ReadIni(CommonIniPath, "App", "CommonPath", "");
            var langIdx = SurferOwnFunctions.CheckNumeric(ReadIni(CommonIniPath, "App", "Language", "1"));
            I18nService.LanguageIndex = langIdx == 0 ? 0 : 1;
            ConfigGlobals.DefExtAppPath = ReadIni(CommonIniPath, "App", "ExtPath", "");
            ConfigGlobals.DefAccessViaInternet = SurferOwnFunctions.CheckNumeric(ReadIni(CommonIniPath, "App", "WAN", "0"));
            ConfigGlobals.DefAccessRemotehost = ReadIni(CommonIniPath, "App", "RemoteHost", "");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CONFIG", $"ReadIniStartup: {ex.Message}");
        }
    }

    /// <summary>Read common startup values into static globals asynchronously.</summary>
    public static async Task ReadIniStartupAsync()
    {
        try
        {
            ConfigGlobals.DefApplicationPath = await ReadIniAsync(CommonIniPath, "App", "Path", "").ConfigureAwait(false);
            ConfigGlobals.DefCommonPath = await ReadIniAsync(CommonIniPath, "App", "CommonPath", "").ConfigureAwait(false);
            var langRaw = await ReadIniAsync(CommonIniPath, "App", "Language", "1").ConfigureAwait(false);
            var langIdx = SurferOwnFunctions.CheckNumeric(langRaw);
            I18nService.LanguageIndex = langIdx == 0 ? 0 : 1;
            ConfigGlobals.DefExtAppPath = await ReadIniAsync(CommonIniPath, "App", "ExtPath", "").ConfigureAwait(false);
            var wanRaw = await ReadIniAsync(CommonIniPath, "App", "WAN", "0").ConfigureAwait(false);
            ConfigGlobals.DefAccessViaInternet = SurferOwnFunctions.CheckNumeric(wanRaw);
            ConfigGlobals.DefAccessRemotehost = await ReadIniAsync(CommonIniPath, "App", "RemoteHost", "").ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("CONFIG", $"ReadIniStartupAsync: {ex.Message}");
        }
    }
}

/// <summary>Global config values read from INI (mirrors Core GlobalVariables for App/Paths).</summary>
public static class ConfigGlobals
{
    public static string DefApplicationPath = string.Empty;
    public static string DefCommonPath = string.Empty;
    public static string DefExtAppPath = string.Empty;
    public static int DefAccessViaInternet;
    public static string DefAccessRemotehost = string.Empty;
}
