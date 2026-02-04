using System;
using System.IO;

namespace Surfer.Services;

/// <summary>
/// Resolves database item IDs to file paths for Songs, Jingles, Voices.
/// Core: get42SoundPath, getTotalPathBySoundPath.
/// </summary>
public static class SoundPathService
{
    /// <summary>Try to get file path for a song by dataID. Returns null if path cannot be resolved or file does not exist.</summary>
    public static string? TryGetSongPath(long dataId)
    {
        var basePath = ConfigService.ReadIni(ConfigService.CommonIniPath, "Songs", "SoundPath", "");
        if (string.IsNullOrWhiteSpace(basePath))
        {
            var appPath = !string.IsNullOrWhiteSpace(ConfigGlobals.DefApplicationPath)
                ? ConfigGlobals.DefApplicationPath
                : ConfigService.ReadIni(ConfigService.CommonIniPath, "App", "Path", "");
            basePath = Path.Combine(appPath, "data-songs");
        }
        return TryGetPath(basePath, "D", dataId, "mp3", "wav");
    }

    /// <summary>Try to get file path for a jingle by dataID. Returns null if path cannot be resolved or file does not exist.</summary>
    public static string? TryGetJinglePath(long dataId)
    {
        var basePath = ConfigService.ReadIni(ConfigService.CommonIniPath, "Jingles", "SoundPath", "");
        if (string.IsNullOrWhiteSpace(basePath))
        {
            var appPath = !string.IsNullOrWhiteSpace(ConfigGlobals.DefApplicationPath)
                ? ConfigGlobals.DefApplicationPath
                : ConfigService.ReadIni(ConfigService.CommonIniPath, "App", "Path", "");
            basePath = Path.Combine(appPath, "data-jingles");
        }
        return TryGetPath(basePath, "S", dataId, "mp3", "wav");
    }

    /// <summary>Try to get file path for a voice by dataID. Returns null if path cannot be resolved or file does not exist.</summary>
    public static string? TryGetVoicePath(long dataId)
    {
        var basePath = ConfigService.ReadIni(ConfigService.CommonIniPath, "Voices", "SoundPath", "");
        if (string.IsNullOrWhiteSpace(basePath))
        {
            var appPath = !string.IsNullOrWhiteSpace(ConfigGlobals.DefApplicationPath)
                ? ConfigGlobals.DefApplicationPath
                : ConfigService.ReadIni(ConfigService.CommonIniPath, "App", "Path", "");
            basePath = Path.Combine(appPath, "data-voice");
        }
        return TryGetPath(basePath, "V", dataId, "mp3", "wav");
    }

    private static string? TryGetPath(string basePath, string flag, long dataId, params string[] extensions)
    {
        if (string.IsNullOrWhiteSpace(basePath) || dataId <= 0) return null;
        var subPath = Get42SoundPath(flag, dataId);
        if (string.IsNullOrEmpty(subPath)) return null;
        var parts = subPath.Replace('/', Path.DirectorySeparatorChar).Replace('\\', Path.DirectorySeparatorChar).Split(Path.DirectorySeparatorChar, StringSplitOptions.RemoveEmptyEntries);
        var baseFull = Path.Combine(basePath.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar), Path.Combine(parts));
        foreach (var ext in extensions)
        {
            var fullPath = baseFull + "." + ext;
            if (File.Exists(fullPath)) return fullPath;
        }
        return null;
    }

    /// <summary>Core: get42SoundPath – builds subpath from flag and id.</summary>
    private static string Get42SoundPath(string flag, long playId)
    {
        var id = playId.ToString().Trim();
        return id.Length switch
        {
            1 => $"{flag}0000000\\{flag}000000{id}",
            2 => $"{flag}0000000\\{flag}00000{id}",
            3 => $"{flag}0000{id[0]}00\\{flag}0000{id}",
            4 => $"{flag}000{id.Substring(0, 2)}00\\{flag}000{id}",
            5 => $"{flag}00{id.Substring(0, 3)}00\\{flag}00{id}",
            6 => $"{flag}0{id.Substring(0, 4)}00\\{flag}0{id}",
            7 => $"{flag}{id.Substring(0, 5)}0\\{flag}{id}",
            _ => string.Empty
        };
    }
}
