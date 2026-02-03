using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Data.SqlClient;

namespace Surfer.Services;

/// <summary>
/// Core-style SwitchOut / Copy (ModSwitchOutCopy). SetRadioArray, ProcessCopyAdDispoAndFiles – no Win32.
/// </summary>
public static class SwitchOutDataService
{
    /// <summary>Radio entry for grid (Core: radioArray, radioTitleArray).</summary>
    public class RadioItem
    {
        public int RadioId { get; set; }
        public string Title { get; set; } = string.Empty;
        public string ShortTitle { get; set; } = string.Empty;
    }

    /// <summary>Load radio list from structure DB (strRadios). Returns empty if table missing.</summary>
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
                list.Add(new RadioItem
                {
                    RadioId = r.IsDBNull(0) ? 0 : r.GetInt32(0),
                    Title = r.IsDBNull(1) ? "" : r.GetString(1),
                    ShortTitle = r.IsDBNull(2) ? "" : r.GetString(2)
                });
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("SWITCHOUT", $"GetRadioList: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>Core: ProcessCopyAdDispoAndFiles – ensure dispo and file paths exist (no file copy).</summary>
    public static (bool Ok, string? Error) ProcessCopyDispo(int radioId, string radioShortName, string basePath)
    {
        try
        {
            var path = string.IsNullOrEmpty(basePath) ? Path.Combine(ConfigGlobals.DefCommonPath, "SwitchOut") : basePath;
            path = path.TrimEnd(Path.DirectorySeparatorChar, '/') + Path.DirectorySeparatorChar;

            var normalDispo = path + "42NET" + Path.DirectorySeparatorChar + "commertials" + Path.DirectorySeparatorChar + radioShortName + Path.DirectorySeparatorChar;
            var xmlDispo = path + "42NET" + Path.DirectorySeparatorChar + "commertials" + Path.DirectorySeparatorChar + radioShortName + "_ORM_WEB" + Path.DirectorySeparatorChar;
            var filesPath = path + "DATA-COMMERCIALS" + Path.DirectorySeparatorChar;

            ConfigService.EnsureDirectory(normalDispo);
            ConfigService.EnsureDirectory(xmlDispo);
            ConfigService.EnsureDirectory(filesPath);

            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("SWITCHOUT", $"ProcessCopyDispo: {ex.Message}");
            return (false, ex.Message);
        }
    }
}
