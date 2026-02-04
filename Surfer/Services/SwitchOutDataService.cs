using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Data.SqlClient;

namespace Surfer.Services;

/// <summary>
/// Core-style SwitchOut / Copy (ModSwitchOutCopy). SetRadioArray, ProcessCopyAdDispoAndFiles – grid edit, path persist, file copy.
/// </summary>
public static class SwitchOutDataService
{
    public const string IniSectionSwitchOut = "SwitchOut";
    const string RadioPathKeyPrefix = "RadioPath_";
    const string RadioRemoteKeyPrefix = "RadioRemote_";

    /// <summary>Radio entry for grid (Core: flxRadioPaths – Radio ID, Title, IsRemote, Path). Path is editable.</summary>
    public class RadioItem
    {
        public int RadioId { get; set; }
        public string Title { get; set; } = string.Empty;
        public string ShortTitle { get; set; } = string.Empty;
        public bool IsRemote { get; set; }
        public string Path { get; set; } = string.Empty;
    }

    /// <summary>Load radio list from structure DB (strRadios); load Path and IsRemote from INI.</summary>
    public static (IReadOnlyList<RadioItem> Radios, string? Error) GetRadioList()
    {
        var list = new List<RadioItem>();
        try
        {
            var connStr = DatabaseService.BuildConnectionString("d42Structure");
            using var conn = new SqlConnection(connStr);
            conn.Open();
            using var cmd = new SqlCommand("SELECT radioID, title, shTitle FROM strRadios ORDER BY radioID", conn);
            using var r = cmd.ExecuteReader();
            while (r.Read())
            {
                var radioId = r.IsDBNull(0) ? 0 : r.GetInt32(0);
                var item = new RadioItem
                {
                    RadioId = radioId,
                    Title = r.IsDBNull(1) ? "" : r.GetString(1),
                    ShortTitle = r.IsDBNull(2) ? "" : r.GetString(2)
                };
                item.Path = ConfigService.ReadIni(ConfigService.SurferIniPath, IniSectionSwitchOut, RadioPathKeyPrefix + radioId, "");
                item.IsRemote = ConfigService.ReadIni(ConfigService.SurferIniPath, IniSectionSwitchOut, RadioRemoteKeyPrefix + radioId, "0").Trim() == "1";
                list.Add(item);
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("SWITCHOUT", $"GetRadioList: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>Save radio paths and IsRemote to INI so they persist (Core: defRemoteSwitchOutServerPath).</summary>
    public static void SaveRadioPaths(IEnumerable<RadioItem> radios)
    {
        try
        {
            foreach (var r in radios)
            {
                ConfigService.WriteIni(ConfigService.SurferIniPath, IniSectionSwitchOut, RadioPathKeyPrefix + r.RadioId, r.Path ?? "");
                ConfigService.WriteIni(ConfigService.SurferIniPath, IniSectionSwitchOut, RadioRemoteKeyPrefix + r.RadioId, r.IsRemote ? "1" : "0");
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("SWITCHOUT", $"SaveRadioPaths: {ex.Message}");
        }
    }

    /// <summary>Core: ProcessCopyAdDispoAndFiles – create target dirs and copy .ad (and .len if present) for today + 9 days.</summary>
    public static (bool Ok, string? Error) ProcessCopyDispo(int radioId, string radioShortName, string targetBasePath)
    {
        try
        {
            var path = string.IsNullOrWhiteSpace(targetBasePath) ? Path.Combine(ConfigGlobals.DefCommonPath, "SwitchOut") : targetBasePath.Trim();
            path = path.TrimEnd(Path.DirectorySeparatorChar, '/') + Path.DirectorySeparatorChar;

            var normalDispo = Path.Combine(path, "42NET", "commertials", radioShortName) + Path.DirectorySeparatorChar;
            var xmlDispo = Path.Combine(path, "42NET", "commertials", radioShortName + "_ORM_WEB") + Path.DirectorySeparatorChar;
            var filesPath = Path.Combine(path, "DATA-COMMERCIALS") + Path.DirectorySeparatorChar;

            ConfigService.EnsureDirectory(normalDispo);
            ConfigService.EnsureDirectory(xmlDispo);
            ConfigService.EnsureDirectory(filesPath);

            var commonPath = (ConfigGlobals.DefCommonPath ?? "").TrimEnd(Path.DirectorySeparatorChar, '/');
            if (string.IsNullOrEmpty(commonPath)) commonPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "42net");
            var sourceCommertials = Path.Combine(commonPath, "commertials");
            const string masterRadio = "novisad";

            for (int d = 0; d <= 9; d++)
            {
                var thisDate = DateTime.Today.AddDays(d);
                var yyMMdd = thisDate.ToString("yyMMdd");
                var sourceAd = Path.Combine(sourceCommertials, radioShortName, $"{radioShortName}{yyMMdd}.ad");
                if (File.Exists(sourceAd))
                {
                    var targetAd = Path.Combine(normalDispo.TrimEnd(Path.DirectorySeparatorChar), $"{radioShortName}{yyMMdd}.ad");
                    if (!string.Equals(sourceAd, targetAd, StringComparison.OrdinalIgnoreCase))
                        SurferOwnFunctions.CopyFile("SwitchOut", sourceAd, targetAd);
                }

                var sourceLen = Path.Combine(sourceCommertials, masterRadio, $"{masterRadio}{yyMMdd}.len");
                if (File.Exists(sourceLen))
                {
                    var targetLen = Path.Combine(normalDispo.TrimEnd(Path.DirectorySeparatorChar), $"{radioShortName}{yyMMdd}.len");
                    SurferOwnFunctions.CopyFile("SwitchOut", sourceLen, targetLen);
                }
            }

            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("SWITCHOUT", $"ProcessCopyDispo: {ex.Message}");
            return (false, ex.Message);
        }
    }
}
